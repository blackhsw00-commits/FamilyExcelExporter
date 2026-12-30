# FamilyExcelExporter (Revit 2023)

여러 `.rvt` 파일의 모델 패밀리/타입/배치개수를 엑셀 1개로 추출하는 애드인입니다.

## 설치

1. Actions 탭의 최신 `build` 실행에서 `FamilyExcelExporter-Revit2023` 다운로드
2. zip 파일 우클릭 -> 속성 -> `차단 해제` 체크 -> 확인
3. 압축을 풀어 나온 `FamilyExcelExporter.addin`과 `FamilyExcelExporter` 폴더를 `%AppData%\Autodesk\Revit\Addins\2023`에 넣기
4. Revit 2023 재시작 -> `애드인` 탭 -> `외부 도구` -> `Family Excel Exporter`

## 동작 기준

- 실행할 때 추출 대상을 선택. 기본값은 로드 가능/내부편집/시스템 패밀리이며, 상세 항목/DWG/기타는 체크한 경우에만 포함
- RVT 링크는 항상 제외
- 그룹 비교도 선택한 대상만 사용
- 미배치 타입도 목록과 그룹 비교에 포함
- 실패가 있을 때만 엑셀과 같은 폴더에 `엑셀이름_실패로그_날짜_시간.txt` 생성
- 취소하면 현재 파일까지 처리한 뒤 그때까지의 결과를 저장 (0건이면 Summary 시트만 있는 엑셀)
- Revit에 이미 열려 있는 파일은 디스크에 저장된 내용을 임시 복사본으로 분석하고, 열린 문서는 변경하거나 닫지 않음
- 파일을 닫지 못하면 추출 내용은 버리고 실패로 처리. 재시도에도 닫히지 않으면 중단하고 남은 파일은 Summary에 `미처리`로 표시
