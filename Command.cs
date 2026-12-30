using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading;
using Autodesk.Revit.Attributes;
using Autodesk.Revit.DB;
using Autodesk.Revit.DB.Events;
using Autodesk.Revit.UI;
using Autodesk.Revit.UI.Events;
using ClosedXML.Excel;
using RevitApp = Autodesk.Revit.ApplicationServices.Application;
using WF = System.Windows.Forms;
using SD = System.Drawing;

namespace FamilyExcelExporter
{
    // =====================================================================
    // 명령
    // =====================================================================
    public class CommandAvailability : IExternalCommandAvailability
    {
        // 열린 문서가 없어도 실행 가능
        public bool IsCommandAvailable(UIApplication applicationData, CategorySet selectedCategories)
        {
            return true;
        }
    }

    [Transaction(TransactionMode.Manual)]
    [Regeneration(RegenerationOption.Manual)]
    public class Command : IExternalCommand
    {
        private const string Title = "Family Excel Exporter";

        public Result Execute(ExternalCommandData commandData, ref string message, ElementSet elements)
        {
            AppDomain.CurrentDomain.AssemblyResolve += ResolveFromAddinFolder;
            try
            {
                return Run(commandData.Application);
            }
            catch (Exception ex)
            {
                TaskDialog.Show(Title, "오류로 중단되었습니다.\n\n" + ex.Message);
                return Result.Failed;
            }
            finally
            {
                AppDomain.CurrentDomain.AssemblyResolve -= ResolveFromAddinFolder;
            }
        }

        // ClosedXML 하위 DLL의 버전 차이를 애드인 폴더의 DLL로 해결
        private static Assembly ResolveFromAddinFolder(object sender, ResolveEventArgs args)
        {
            string name = new AssemblyName(args.Name).Name;
            string folder = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            string path = Path.Combine(folder, name + ".dll");
            return File.Exists(path) ? Assembly.LoadFrom(path) : null;
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static Result Run(UIApplication uiapp)
        {
            var owner = new WindowOwner(uiapp.MainWindowHandle);
            string[] files;
            string excelPath;

            using (var open = new WF.OpenFileDialog())
            {
                open.Title = "분석할 RVT 파일 선택";
                open.Filter = "Revit Files (*.rvt)|*.rvt";
                open.Multiselect = true;
                if (open.ShowDialog(owner) != WF.DialogResult.OK) return Result.Cancelled;
                files = open.FileNames
                    .OrderBy(Path.GetFileName, StringComparer.CurrentCultureIgnoreCase)
                    .ToArray();
            }

            HashSet<FamilyKind> kinds = KindDialog.Ask(owner);
            if (kinds == null) return Result.Cancelled;

            using (var save = new WF.SaveFileDialog())
            {
                save.Title = "엑셀 저장 위치 지정";
                save.Filter = "Excel Workbook (*.xlsx)|*.xlsx";
                save.DefaultExt = "xlsx";
                save.FileName = "FamilyList.xlsx";
                if (save.ShowDialog(owner) != WF.DialogResult.OK) return Result.Cancelled;
                excelPath = save.FileName;
            }

            // 장시간 분석 후 저장에 실패하지 않도록 먼저 확인
            if (IsLocked(excelPath))
            {
                TaskDialog.Show(Title, "저장할 엑셀 파일이 열려 있거나 쓸 수 없습니다.\n파일을 닫은 뒤 다시 실행하십시오.\n\n" + excelPath);
                return Result.Cancelled;
            }

            var log = new FailureLog(excelPath);
            var results = new List<FileResult>();
            bool aborted = false;
            RevitFileAnalyzer analyzer;
            string savedPath = null;
            string saveError = null;

            using (var progress = new ProgressWindow(files.Length))
            {
                using (analyzer = new RevitFileAnalyzer(uiapp, log, kinds))
                {
                    for (int i = 0; i < files.Length && !progress.CancelRequested; i++)
                    {
                        // 닫히지 않은 문서가 남아 있으면 다음 파일을 열지 않고 중단
                        if (!analyzer.RetryUnclosed())
                        {
                            aborted = true;
                            break;
                        }
                        progress.Report(i, Path.GetFileName(files[i]));
                        results.Add(analyzer.Analyze(files[i]));
                    }
                }

                string[] unprocessed = aborted ? files.Skip(results.Count).ToArray() : new string[0];
                if (aborted)
                {
                    log.Write("처리 중단", "닫히지 않은 문서가 있어 다음 " + unprocessed.Length
                        + "개 파일을 처리하지 않았습니다.\n" + string.Join("\n", unprocessed));
                }

                // 처리 결과가 0건이어도 Summary 시트가 있는 엑셀을 저장
                progress.ReportSaving(results.Count);
                try
                {
                    savedPath = ExcelReport.Save(results, excelPath, unprocessed);
                }
                catch (Exception ex)
                {
                    saveError = ex.Message;
                    log.Write(excelPath, "엑셀 저장 실패: " + ex);
                }
            }

            ShowResult(files.Length, results, aborted, analyzer.UnclosedMessages, savedPath, saveError, log);
            return saveError == null ? Result.Succeeded : Result.Failed;
        }

        private static void ShowResult(int total, List<FileResult> results, bool aborted,
            List<string> unclosed, string savedPath, string saveError, FailureLog log)
        {
            int failed = results.Count(r => !r.Success);
            int remaining = total - results.Count;
            bool cancelled = !aborted && remaining > 0;
            var sb = new StringBuilder();
            sb.AppendLine("선택 파일: " + total + "개");
            sb.AppendLine("성공: " + (results.Count - failed) + "개");
            sb.AppendLine("실패: " + failed + "개");
            if (cancelled) sb.AppendLine("취소로 미처리: " + remaining + "개");
            if (aborted) sb.AppendLine("문서 닫기 실패로 미처리: " + remaining + "개");
            if (unclosed.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine("닫히지 않은 문서:");
                foreach (string m in unclosed) sb.AppendLine("- " + m);
                sb.AppendLine("Revit을 재시작한 뒤 다시 실행하십시오.");
            }
            sb.AppendLine();
            if (savedPath != null) sb.AppendLine("엑셀: " + savedPath);
            else sb.AppendLine("엑셀 저장 실패: " + saveError);
            if (log.Created) sb.AppendLine("실패 로그: " + log.FilePath);
            if (log.WriteError != null) sb.AppendLine("로그 기록 실패: " + log.WriteError);

            var dialog = new TaskDialog(Title)
            {
                MainInstruction = saveError != null ? "엑셀 저장에 실패했습니다."
                    : aborted ? "문서를 닫지 못해 처리를 중단했습니다."
                    : cancelled ? "사용자 요청으로 중단했습니다." : "처리가 완료되었습니다.",
                MainContent = sb.ToString(),
                CommonButtons = TaskDialogCommonButtons.Close
            };
            dialog.Show();
        }

        private static bool IsLocked(string path)
        {
            if (!File.Exists(path)) return false;
            try
            {
                using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) return false;
            }
            catch (IOException) { return true; }
            catch (UnauthorizedAccessException) { return true; }
        }

        private sealed class WindowOwner : WF.IWin32Window
        {
            public WindowOwner(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; }
        }
    }

    // =====================================================================
    // 추출 대상 선택
    // =====================================================================
    public enum FamilyKind { None, Loadable, InPlace, System, Detail, Cad, Other }

    public static class KindDialog
    {
        // Revit을 종료할 때까지 마지막 선택 유지
        private static HashSet<FamilyKind> _last = new HashSet<FamilyKind>
        {
            FamilyKind.Loadable, FamilyKind.InPlace, FamilyKind.System
        };

        // 취소 시 null
        public static HashSet<FamilyKind> Ask(WF.IWin32Window owner)
        {
            var items = new[]
            {
                Tuple.Create(FamilyKind.Loadable, "로드 가능 패밀리"),
                Tuple.Create(FamilyKind.InPlace, "내부편집 패밀리"),
                Tuple.Create(FamilyKind.System, "시스템 패밀리 (벽, 바닥, 배관, 덕트 등)"),
                Tuple.Create(FamilyKind.Detail, "상세 항목"),
                Tuple.Create(FamilyKind.Cad, "DWG 등 CAD 파일"),
                Tuple.Create(FamilyKind.Other, "기타 (그룹, 이미지, 점 구름, 조합, 설비 설정)")
            };

            using (var form = new WF.Form())
            {
                form.Text = "추출 대상 선택";
                form.ClientSize = new SD.Size(380, 235);
                form.FormBorderStyle = WF.FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.ShowInTaskbar = false;
                form.StartPosition = WF.FormStartPosition.CenterScreen;
                form.Font = new SD.Font("Malgun Gothic", 9f);

                var ok = new WF.Button { Left = 180, Top = 192, Width = 90, Height = 28, Text = "확인", DialogResult = WF.DialogResult.OK };
                var cancel = new WF.Button { Left = 276, Top = 192, Width = 90, Height = 28, Text = "취소", DialogResult = WF.DialogResult.Cancel };
                var boxes = new List<WF.CheckBox>();
                foreach (Tuple<FamilyKind, string> item in items)
                {
                    var box = new WF.CheckBox
                    {
                        Left = 18, Top = 14 + boxes.Count * 28, Width = 345, Height = 24,
                        Text = item.Item2, Tag = item.Item1, Checked = _last.Contains(item.Item1)
                    };
                    box.CheckedChanged += (s, e) => ok.Enabled = boxes.Any(b => b.Checked);
                    boxes.Add(box);
                }
                form.Controls.AddRange(boxes.ToArray());
                form.Controls.AddRange(new WF.Control[] { ok, cancel });
                form.AcceptButton = ok;
                form.CancelButton = cancel;

                if (form.ShowDialog(owner) != WF.DialogResult.OK) return null;
                _last = new HashSet<FamilyKind>(boxes.Where(b => b.Checked).Select(b => (FamilyKind)b.Tag));
                return _last;
            }
        }
    }

    // =====================================================================
    // 데이터
    // =====================================================================
    public sealed class TypeRow
    {
        public string Category;
        public string Family;
        public string Type;
        public int Count;
    }

    public sealed class FileResult
    {
        public string FileName;
        public string SheetName;
        public string Error;
        public string GroupKey = "";
        public List<TypeRow> Rows = new List<TypeRow>();
        public bool Success { get { return Error == null; } }
    }

    // =====================================================================
    // 실패 로그 (엑셀과 같은 폴더, 실패가 있을 때만 생성)
    // =====================================================================
    public sealed class FailureLog
    {
        public FailureLog(string excelPath)
        {
            string name = Path.GetFileNameWithoutExtension(excelPath) + "_실패로그_"
                + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".txt";
            FilePath = Path.Combine(Path.GetDirectoryName(excelPath), name);
        }

        public string FilePath { get; }
        public bool Created { get; private set; }
        public string WriteError { get; private set; }

        // 도중에 Revit이 종료되어도 남도록 발생 즉시 기록
        public void Write(string target, string reason)
        {
            try
            {
                string time = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                File.AppendAllText(FilePath,
                    "[" + time + "] " + target + Environment.NewLine
                    + "    " + reason.Replace("\r\n", "\n").Replace("\n", Environment.NewLine + "    ")
                    + Environment.NewLine + Environment.NewLine,
                    new UTF8Encoding(true));
                Created = true;
            }
            catch (Exception ex)
            {
                WriteError = ex.Message;
            }
        }
    }

    // =====================================================================
    // RVT 열기 및 추출
    // =====================================================================
    public sealed class RevitFileAnalyzer : IDisposable
    {
        private readonly UIApplication _uiapp;
        private readonly RevitApp _app;
        private readonly FailureLog _log;
        private readonly HashSet<FamilyKind> _kinds;
        private readonly List<string> _messages = new List<string>();
        private readonly List<UnclosedDocument> _unclosed = new List<UnclosedDocument>();
        private readonly string _tempFolder =
            Path.Combine(Path.GetTempPath(), "FamilyExcelExporter_" + Guid.NewGuid().ToString("N"));

        public RevitFileAnalyzer(UIApplication uiapp, FailureLog log, HashSet<FamilyKind> kinds)
        {
            _kinds = kinds;
            _uiapp = uiapp;
            _app = uiapp.Application;
            _log = log;
            _uiapp.DialogBoxShowing += OnDialogBoxShowing;
            try
            {
                _app.FailuresProcessing += OnFailuresProcessing;
            }
            catch
            {
                _uiapp.DialogBoxShowing -= OnDialogBoxShowing;
                throw;
            }
        }

        public void Dispose()
        {
            try
            {
                if (!RetryUnclosed())
                {
                    foreach (UnclosedDocument u in _unclosed)
                        _log.Write(u.Path, "종료 시 재시도에도 문서가 닫히지 않음: " + u.Reason);
                }
                DeleteTemp();
            }
            finally
            {
                try
                {
                    _uiapp.DialogBoxShowing -= OnDialogBoxShowing;
                }
                finally
                {
                    _app.FailuresProcessing -= OnFailuresProcessing;
                }
            }
        }

        public FileResult Analyze(string path)
        {
            var result = new FileResult { FileName = Path.GetFileNameWithoutExtension(path) };
            Document doc = null;
            _messages.Clear();

            try
            {
                doc = OpenFromDisk(path);
                if (doc == null) throw new InvalidOperationException("파일을 열 수 없습니다.");
                Extract(doc, result);
            }
            catch (Exception ex)
            {
                Fail(result, path, string.IsNullOrWhiteSpace(ex.Message) ? ex.GetType().Name : ex.Message,
                    ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (doc != null)
                {
                    string closeError = TryClose(doc);
                    if (closeError != null)
                    {
                        _unclosed.Add(new UnclosedDocument { Document = doc, Path = path, Reason = closeError });
                        Fail(result, path, "파일 닫기 실패: " + closeError, "파일 닫기 실패: " + closeError);
                    }
                }
                DeleteTemp();
            }
            return result;
        }

        // 결과 상태(Summary)와 실패 로그를 항상 함께 기록
        private void Fail(FileResult result, string path, string error, string detail)
        {
            result.Rows.Clear();
            result.GroupKey = "";
            result.Error = result.Error == null ? error : result.Error + " / " + error;
            if (_messages.Count > 0) detail += "\n표시된 메시지: " + string.Join(" / ", _messages.Distinct());
            _log.Write(path, detail);
        }

        // 성공 시 null, 실패 시 사유 반환 (Close는 예외 없이 false를 반환할 수도 있음)
        private static string TryClose(Document doc)
        {
            try
            {
                return doc.Close(false) ? null : "Revit이 문서를 닫지 않았습니다.";
            }
            catch (Exception ex)
            {
                return string.IsNullOrWhiteSpace(ex.Message) ? ex.GetType().Name : ex.Message;
            }
        }

        // 이 애드인이 열었으나 닫지 못한 문서를 다시 닫음. 남은 문서가 없으면 true
        public bool RetryUnclosed()
        {
            _unclosed.RemoveAll(u =>
            {
                string reason = TryClose(u.Document);
                if (reason != null) u.Reason = reason;
                return reason == null;
            });
            return _unclosed.Count == 0;
        }

        public List<string> UnclosedMessages
        {
            get { return _unclosed.Select(u => Path.GetFileName(u.Path) + ": " + u.Reason).ToList(); }
        }

        private sealed class UnclosedDocument
        {
            public Document Document;
            public string Path;
            public string Reason;
        }

        // 항상 디스크에 저장된 내용을 분석. 이미 열린 문서는 건드리지 않고 임시 복사본을 사용
        private Document OpenFromDisk(string path)
        {
            List<Document> before = _app.Documents.Cast<Document>().ToList();
            if (before.Any(d => string.Equals(d.PathName, path, StringComparison.OrdinalIgnoreCase)))
                return OpenDocument(CopyToTemp(path));

            Document doc = OpenDocument(path);
            // 드라이브 문자/UNC처럼 경로 표기만 다른 열린 문서가 반환된 경우
            return doc != null && before.Any(d => d.Equals(doc)) ? OpenDocument(CopyToTemp(path)) : doc;
        }

        private string CopyToTemp(string path)
        {
            Directory.CreateDirectory(_tempFolder);
            string copy = Path.Combine(_tempFolder, Path.GetFileName(path));
            using (var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var target = new FileStream(copy, FileMode.Create, FileAccess.Write))
            {
                source.CopyTo(target);
            }
            return copy;
        }

        private void DeleteTemp()
        {
            try
            {
                if (Directory.Exists(_tempFolder)) Directory.Delete(_tempFolder, true);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        private Document OpenDocument(string path)
        {
            bool workshared = false;
            bool later = false;
            try
            {
                using (BasicFileInfo info = BasicFileInfo.Extract(path))
                {
                    workshared = info.IsWorkshared;
                    later = info.IsSavedInLaterVersion;
                }
            }
            catch (Exception)
            {
                // 정보를 읽지 못하면 그대로 열어 실제 오류를 확인
            }

            if (later) throw new InvalidOperationException("Revit 2023보다 상위 버전에서 저장된 파일입니다.");
            if (!workshared) return _app.OpenDocumentFile(path);

            // 작업공유 파일이 섞여 있어도 원본 중앙 파일에 영향을 주지 않음
            var options = new OpenOptions
            {
                DetachFromCentralOption = DetachFromCentralOption.DetachAndPreserveWorksets
            };
            return _app.OpenDocumentFile(ModelPathUtils.ConvertUserVisiblePathToModelPath(path), options);
        }

        private void Extract(Document doc, FileResult result)
        {
            var counts = new Dictionary<ElementId, int>();
            var cadTypes = new HashSet<ElementId>();
            var cadCategories = new HashSet<ElementId>();
            foreach (Element e in new FilteredElementCollector(doc).WhereElementIsNotElementType())
            {
                Category category = e.Category;
                ElementId typeId = e.GetTypeId();
                if (e is ImportInstance)
                {
                    // 실제 CAD 가져오기/링크가 사용하는 타입과 전용 카테고리(양수 ID)를 기록
                    if (typeId != null && typeId != ElementId.InvalidElementId) cadTypes.Add(typeId);
                    if (category != null && category.Id.IntegerValue > 0) cadCategories.Add(category.Id);
                }
                if (category == null || (category.CategoryType != CategoryType.Model && !IsDetail(category))) continue;
                if (typeId == null || typeId == ElementId.InvalidElementId) continue;
                counts.TryGetValue(typeId, out int n);
                counts[typeId] = n + 1;
            }

            var keys = new HashSet<string>(StringComparer.Ordinal);
            foreach (Element e in new FilteredElementCollector(doc).WhereElementIsElementType())
            {
                if (!(e is ElementType et) || !_kinds.Contains(Classify(et, cadTypes, cadCategories))) continue;

                counts.TryGetValue(et.Id, out int count);
                var row = new TypeRow
                {
                    Category = et.Category.Name ?? "",
                    Family = et.FamilyName ?? "",
                    Type = et.Name ?? "",
                    Count = count
                };
                result.Rows.Add(row);

                string key = row.Category + "|" + row.Family;
                if (!(et is FamilySymbol)) key += "|" + row.Type;
                keys.Add(key);
            }

            StringComparer order = StringComparer.CurrentCulture;
            result.Rows = result.Rows
                .OrderBy(r => r.Category, order)
                .ThenBy(r => r.Family, order)
                .ThenBy(r => r.Type, order)
                .ToList();
            result.GroupKey = string.Join("\n", keys.OrderBy(k => k, StringComparer.Ordinal));
        }

        private static FamilyKind Classify(ElementType et, HashSet<ElementId> cadTypes, HashSet<ElementId> cadCategories)
        {
            Category category = et.Category;
            if (category == null) return FamilyKind.None;
            if (IsDetail(category)) return FamilyKind.Detail;
            if (category.CategoryType != CategoryType.Model) return FamilyKind.None;

            int id = category.Id.IntegerValue;
            if (et is RevitLinkType || id == (int)BuiltInCategory.OST_RvtLinks) return FamilyKind.None;

            // CAD는 실제 가져오기 요소의 타입/전용 카테고리 또는 CAD 파일명으로 판정 (양수 ID만으로는 판정하지 않음)
            var symbol = et as FamilySymbol;
            if (et is CADLinkType || cadTypes.Contains(et.Id) || cadCategories.Contains(category.Id)
                || id == (int)BuiltInCategory.OST_ImportObjectStyles
                || (id > 0 && IsCadName(category.Name))
                || (et.GetType() == typeof(ElementType) && (IsCadName(et.Name) || IsCadName(et.FamilyName))))
                return FamilyKind.Cad;

            if (symbol != null) return symbol.Family.IsInPlace ? FamilyKind.InPlace : FamilyKind.Loadable;

            // Project Browser의 '패밀리' 목록에 없는 항목
            if (et is GroupType || et is ImageType || et is PointCloudType || et is AssemblyType
                || et is Autodesk.Revit.DB.Electrical.DistributionSysType
                || et is Autodesk.Revit.DB.Electrical.VoltageType
                || id == (int)BuiltInCategory.OST_IOSModelGroups
                || id == (int)BuiltInCategory.OST_RasterImages
                || id == (int)BuiltInCategory.OST_HVAC_Load_Space_Types
                || id == (int)BuiltInCategory.OST_HVAC_Load_Building_Types
                || string.IsNullOrWhiteSpace(et.FamilyName)) return FamilyKind.Other;

            return FamilyKind.System;
        }

        private static bool IsDetail(Category category)
        {
            return category.Id.IntegerValue == (int)BuiltInCategory.OST_DetailComponents;
        }

        // "도면.dwg", 중복 시 붙는 "도면.dwg (2)" 형식
        private static bool IsCadName(string name)
        {
            return name != null && System.Text.RegularExpressions.Regex.IsMatch(name,
                @"\.(dwg|dxf|dgn|sat|skp|3dm)(\s*\(\d+\))?$",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        }

        // 파일 열기 중 나타나는 창 자동 닫기
        private void OnDialogBoxShowing(object sender, DialogBoxShowingEventArgs e)
        {
            const int Ok = 1, Cancel = 2, No = 7, IgnoreAndContinue = 1002;

            if (e is TaskDialogShowingEventArgs task)
            {
                _messages.Add(task.DialogId + " " + task.Message);
                if (task.DialogId == "TaskDialog_Unresolved_References"
                    && e.OverrideResult(IgnoreAndContinue)) return;
            }
            else if (e is MessageBoxShowingEventArgs box)
            {
                _messages.Add(box.Message);
                int buttons = box.DialogType & 0xF;
                bool yesNo = buttons == 3 || buttons == 4;
                if (e.OverrideResult(yesNo ? No : Ok)) return;
            }
            else
            {
                _messages.Add(e.DialogId);
            }

            if (!e.OverrideResult(Ok)) e.OverrideResult(Cancel);
        }

        // 경고는 무시, 오류는 요소를 삭제하지 않고 해당 파일을 실패 처리
        private void OnFailuresProcessing(object sender, FailuresProcessingEventArgs e)
        {
            FailuresAccessor accessor = e.GetFailuresAccessor();
            bool hasError = false;
            foreach (FailureMessageAccessor failure in accessor.GetFailureMessages())
            {
                if (failure.GetSeverity() == FailureSeverity.Warning)
                {
                    accessor.DeleteWarning(failure);
                }
                else
                {
                    hasError = true;
                    _messages.Add(failure.GetDescriptionText());
                }
            }
            e.SetProcessingResult(hasError
                ? FailureProcessingResult.ProceedWithRollBack
                : FailureProcessingResult.Continue);
        }
    }

    // =====================================================================
    // 엑셀 작성
    // =====================================================================
    public static class ExcelReport
    {
        private const string SummaryName = "Summary";

        public static string Save(List<FileResult> results, string path, string[] unprocessed = null)
        {
            using (var wb = new XLWorkbook())
            {
                wb.Style.Font.FontName = "Malgun Gothic";
                wb.Style.Font.FontSize = 10;

                AssignSheetNames(results);
                IXLWorksheet summary = wb.Worksheets.Add(SummaryName);
                foreach (FileResult r in results) WriteFileSheet(wb.Worksheets.Add(r.SheetName), r);
                WriteSummary(wb, summary, results, unprocessed ?? new string[0]);

                try
                {
                    wb.SaveAs(path);
                    return path;
                }
                catch (IOException)
                {
                    // 분석 중 엑셀 파일이 열린 경우 다른 이름으로 저장
                    string alternative = Path.Combine(Path.GetDirectoryName(path),
                        Path.GetFileNameWithoutExtension(path) + "_"
                        + DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".xlsx");
                    wb.SaveAs(alternative);
                    return alternative;
                }
            }
        }

        private static void WriteFileSheet(IXLWorksheet ws, FileResult r)
        {
            if (!r.Success)
            {
                WriteHeader(ws, "파일명", "오류 메시지");
                ws.Cell(2, 1).SetValue(Clean(r.FileName));
                ws.Cell(2, 2).SetValue(Clean(r.Error));
                Finish(ws, 2, 2);
                return;
            }

            WriteHeader(ws, "카테고리", "패밀리명", "타입명", "배치개수");
            int row = 2;
            foreach (TypeRow t in r.Rows)
            {
                ws.Cell(row, 1).SetValue(Clean(t.Category));
                ws.Cell(row, 2).SetValue(Clean(t.Family));
                ws.Cell(row, 3).SetValue(Clean(t.Type));
                ws.Cell(row, 4).Value = t.Count;
                row++;
            }
            Finish(ws, row - 1, 4);
        }

        private static void WriteSummary(XLWorkbook wb, IXLWorksheet ws, List<FileResult> results,
            string[] unprocessed)
        {
            WriteHeader(ws, "그룹", "그룹 내 파일 수", "원본 파일명", "시트명", "추출 항목 수", "상태");

            var groups = results.Where(r => r.Success)
                .GroupBy(r => r.GroupKey, StringComparer.Ordinal)
                .Select(g => g.OrderBy(r => r.FileName, StringComparer.CurrentCulture).ToList())
                .OrderByDescending(g => g.Count)
                .ThenBy(g => g[0].FileName, StringComparer.CurrentCulture)
                .ToList();

            int row = 2;
            for (int i = 0; i < groups.Count; i++)
            {
                foreach (FileResult r in groups[i])
                {
                    ws.Cell(row, 1).SetValue("Group " + (i + 1));
                    ws.Cell(row, 2).Value = groups[i].Count;
                    WriteSummaryRow(wb, ws, row, r);
                    row++;
                }
            }

            foreach (FileResult r in results.Where(x => !x.Success))
            {
                ws.Cell(row, 1).SetValue("-");
                WriteSummaryRow(wb, ws, row, r);
                ws.Range(row, 1, row, 6).Style.Font.FontColor = XLColor.Red;
                row++;
            }

            // 문서 닫기 실패로 중단되어 열지 않은 파일 (개별 시트 없음)
            foreach (string file in unprocessed)
            {
                ws.Cell(row, 1).SetValue("-");
                ws.Cell(row, 3).SetValue(Clean(Path.GetFileNameWithoutExtension(file)));
                ws.Cell(row, 6).SetValue("미처리 (문서 닫기 실패로 중단)");
                row++;
            }
            Finish(ws, row - 1, 6);
        }

        private static void WriteSummaryRow(XLWorkbook wb, IXLWorksheet ws, int row, FileResult r)
        {
            ws.Cell(row, 3).SetValue(Clean(r.FileName));
            IXLCell link = ws.Cell(row, 4);
            link.SetValue(r.SheetName);
            link.Hyperlink = new XLHyperlink("'" + r.SheetName.Replace("'", "''") + "'!A1");
            ws.Cell(row, 5).Value = r.Rows.Count;
            ws.Cell(row, 6).SetValue(r.Success ? "성공" : Clean(r.Error));
        }

        private static void WriteHeader(IXLWorksheet ws, params string[] headers)
        {
            for (int i = 0; i < headers.Length; i++) ws.Cell(1, i + 1).SetValue(headers[i]);
            IXLRange range = ws.Range(1, 1, 1, headers.Length);
            range.Style.Font.Bold = true;
            range.Style.Fill.BackgroundColor = XLColor.LightSteelBlue;
        }

        private static void Finish(IXLWorksheet ws, int lastRow, int lastColumn)
        {
            ws.Range(1, 1, lastRow, lastColumn).SetAutoFilter();
            ws.SheetView.FreezeRows(1);
            ws.Columns(1, lastColumn).AdjustToContents();
        }

        // 첫 번째 '_'와 세 번째 '_' 사이 문자열 사용, 31자 이내, 중복 시 _1, _2
        public static void AssignSheetNames(List<FileResult> results)
        {
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { SummaryName, "History" };
            foreach (FileResult r in results)
            {
                string[] parts = r.FileName.Split('_');
                string raw = parts.Length >= 4 ? parts[1] + "_" + parts[2] : r.FileName;
                string name = new string(raw.Where(c => "\\/?*[]:".IndexOf(c) < 0 && !char.IsControl(c)).ToArray());
                name = Cut(name.Trim(' ', '\''), 31);
                if (name.Length == 0) name = "Sheet";

                string candidate = name;
                for (int n = 1; !used.Add(candidate); n++)
                {
                    string suffix = "_" + n.ToString(CultureInfo.InvariantCulture);
                    candidate = Cut(name, 31 - suffix.Length) + suffix;
                }
                r.SheetName = candidate;
            }
        }

        private static string Cut(string s, int max)
        {
            return s.Length <= max ? s : s.Substring(0, max).TrimEnd(' ', '\'');
        }

        // 엑셀에 저장할 수 없는 제어 문자 제거 및 셀 길이 제한
        private static string Clean(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            string cleaned = new string(s.Where(c => c == '\n' || !char.IsControl(c)).ToArray());
            return cleaned.Length <= 32000 ? cleaned : cleaned.Substring(0, 32000);
        }
    }

    // =====================================================================
    // 진행률 창 (별도 스레드: 파일을 여는 동안에도 취소 버튼 동작)
    // =====================================================================
    public sealed class ProgressWindow : IDisposable
    {
        private readonly Thread _thread;
        private readonly ManualResetEventSlim _ready = new ManualResetEventSlim(false);
        private readonly int _total;
        private WF.Form _form;
        private WF.Label _count;
        private WF.Label _file;
        private WF.ProgressBar _bar;
        private WF.Button _cancel;
        private volatile bool _cancelRequested;
        private volatile bool _closing;

        public ProgressWindow(int total)
        {
            _total = total;
            _thread = new Thread(ThreadMain) { IsBackground = true, Name = "FamilyExcelExporter.Progress" };
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();
            _ready.Wait(5000);
        }

        public bool CancelRequested { get { return _cancelRequested; } }

        public void Report(int done, string fileName)
        {
            Post(() =>
            {
                _bar.Value = done;
                _count.Text = "진행: " + (done + 1) + " / " + _total;
                _file.Text = fileName;
            });
        }

        public void ReportSaving(int done)
        {
            Post(() =>
            {
                _bar.Value = done;
                _count.Text = "엑셀 저장 중";
                _file.Text = "";
                _cancel.Enabled = false;
            });
        }

        public void Dispose()
        {
            _closing = true;
            Post(() => _form.Close());
            _thread.Join(5000);
        }

        private void Post(Action action)
        {
            try
            {
                if (_form != null && _form.IsHandleCreated) _form.BeginInvoke(action);
            }
            catch (InvalidOperationException)
            {
                // 창이 이미 닫힌 경우
            }
        }

        private void RequestCancel()
        {
            _cancelRequested = true;
            _cancel.Enabled = false;
            _cancel.Text = "취소 중";
            _count.Text = "현재 파일까지 처리한 뒤 중단합니다.";
        }

        private void ThreadMain()
        {
            _form = new WF.Form
            {
                Text = "Family Excel Exporter",
                ClientSize = new SD.Size(480, 135),
                FormBorderStyle = WF.FormBorderStyle.FixedSingle,
                MaximizeBox = false,
                StartPosition = WF.FormStartPosition.CenterScreen,
                TopMost = true,
                Font = new SD.Font("Malgun Gothic", 9f)
            };
            _count = new WF.Label { Left = 15, Top = 12, Width = 450, Height = 20, Text = "준비 중" };
            _file = new WF.Label { Left = 15, Top = 36, Width = 450, Height = 20, AutoEllipsis = true };
            _bar = new WF.ProgressBar { Left = 15, Top = 62, Width = 450, Height = 20, Maximum = Math.Max(1, _total) };
            _cancel = new WF.Button { Left = 375, Top = 95, Width = 90, Height = 28, Text = "취소" };
            _cancel.Click += (s, e) => RequestCancel();
            _form.Controls.AddRange(new WF.Control[] { _count, _file, _bar, _cancel });
            _form.FormClosing += (s, e) =>
            {
                if (_closing) return;
                e.Cancel = true;
                if (_cancel.Enabled) RequestCancel();
            };
            _form.Shown += (s, e) => _ready.Set();
            WF.Application.Run(_form);
            _form.Dispose();
        }
    }
}
