# Runs the Excel writer on .NET Framework without Revit (ASCII only: Windows PowerShell 5.1)
param([string]$Bin, [string]$Out)
$ErrorActionPreference = 'Stop'
$code = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using FamilyExcelExporter;
public static class ExcelTest
{
    public static string Go(string bin, string output)
    {
        AppDomain.CurrentDomain.AssemblyResolve += delegate(object s, ResolveEventArgs a) {
            string p = Path.Combine(bin, new AssemblyName(a.Name).Name + ".dll");
            return File.Exists(p) ? Assembly.LoadFrom(p) : null;
        };
        return Inner(output);
    }
    static string[] special = { "=T0", "0123", "TRUE", "2020-01-01", "'q", "1/2" , "100%" };
    static FileResult Make(string name, string key, int rows)
    {
        FileResult r = new FileResult();
        r.FileName = name; r.GroupKey = key;
        for (int i = 0; i < rows; i++) {
            TypeRow t = new TypeRow();
            t.Category = "\uBC30\uAD00"; t.Family = "\uBC30\uAD00 \uC720\uD615"; t.Type = i < special.Length ? special[i] : "=T" + i; t.Count = i;
            r.Rows.Add(t);
        }
        return r;
    }
    static string Inner(string output)
    {
        List<FileResult> l = new List<FileResult>();
        l.Add(Make("V-1L_SOLO_PXX_X_S0", "k1", 3));
        l.Add(Make("V-1L_UYSAX_PXX_X_S0", "k2", 3000));
        l.Add(Make("V-2L_UYSAX_PXX_X_S0", "k2", 2));
        l.Add(Make("O'Neil file", "k3", 0));
        FileResult bad = Make("V-3L_BAD_PXX_X_S0", "", 0);
        bad.Error = "cannot open";
        l.Add(bad);
        ExcelReport.Save(new List<FileResult>(), output + ".empty.xlsx");
        List<FileResult> f = new List<FileResult>();
        for (int i = 0; i < 60; i++) {
            FileResult r = Make("V-1L_FAIL_PXX_X_S" + i, "", 0);
            r.Error = "error " + i;
            f.Add(r);
        }
        ExcelReport.Save(f, output + ".failed.xlsx");
        List<FileResult> one = new List<FileResult>();
        one.Add(Make("V-1L_DONE_PXX_X_S0", "k", 1));
        ExcelReport.Save(one, output + ".aborted.xlsx", new string[] { "C:\\x\\left1.rvt", "C:\\x\\left2.rvt" });
        return ExcelReport.Save(l, output);
    }
}
'@
$bin = (Resolve-Path $Bin).Path
Add-Type -TypeDefinition $code -ReferencedAssemblies (Join-Path $bin 'FamilyExcelExporter.dll')
[ExcelTest]::Go($bin, $Out)
