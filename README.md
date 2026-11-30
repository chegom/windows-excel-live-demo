# 엑셀 두 개를 연결하는 1시간 실습

Python 브릿지가 **원본 Excel의 값**을 읽고 **대상 Excel의 입력 칸**에 넣는 과정을 화면에서 보여줍니다. AI API나 웹 서버는 필요 없습니다.

## 준비물

- Windows 10/11
- 데스크톱 Microsoft Excel
- Python 3 (`py -3 --version`으로 확인)

## 실행

PowerShell에서:

```powershell
git clone https://github.com/chegom/windows-excel-live-demo.git
cd windows-excel-live-demo
py -3 -m pip install -r requirements.txt
py -3 bridge.py
```

Git이 없다면 GitHub의 **Code → Download ZIP**으로 받아 압축을 풀어도 됩니다. 설치 후에는 `start_bridge.bat`을 더블클릭해 실행할 수 있습니다.

## 실습 순서

1. 브릿지 창에서 **파일 열기·매칭**을 누릅니다. 처음 실행할 때 가상 `source.xlsx`와 `target.xlsx`가 `samples` 폴더에 만들어집니다. Excel 두 파일이 열립니다.
2. 브릿지 표에서 `발전소명`, `대표자`, `설비용량`이 대상 `입력` 시트의 셀과 연결된 것을 확인합니다. 대상 셀을 바꾸려면 표의 셀 주소를 **더블클릭**합니다.
3. **Excel에 입력 실행**을 누릅니다. 대상의 복사본이 만들어지고, 세 값이 약 1초 간격으로 입력됩니다.
4. Excel의 **신청서** 시트에서 수식으로 연결된 값도 바뀌었는지 확인합니다. 결과 파일은 `output` 폴더에 저장됩니다.
5. `samples/source.xlsx`의 값 하나를 바꾸고 저장한 뒤 브릿지에서 다시 **파일 열기·매칭 → 실행**을 해봅니다.

원본 Excel의 A열은 항목명, B열은 값입니다. 대상 Excel의 `입력` 시트는 D열에 항목명, 같은 행 F열에 입력 칸이 있습니다. 브릿지는 **항목명이 같은 행을 자동 연결**합니다. 맞지 않는 항목은 빈 대상 셀로 표시되며, 더블클릭해 직접 주소를 지정할 수 있습니다.

## 강사용 1시간 구성

- 15분: 두 파일과 자동 매칭 시연
- 25분: 참가자 실행 및 원본 값 변경
- 10분: 대상 셀 주소 변경 후 다시 실행
- 10분: 자기 업무의 원본·대상 항목을 어떻게 연결할지 토의

## 범위와 주의

이 프로그램은 작은 실습 파일을 위한 예시입니다. 아무 Excel 파일에서나 입력 칸을 정확히 알아내지는 않습니다. 실제 업무 파일을 쓰려면 원본의 항목·값 구조와 대상 시트의 항목·입력 칸 구조에 맞춰 연결 규칙을 바꿔야 합니다. 대상 파일은 직접 수정하지 않고 `output`에 복사본을 만든 뒤 값을 넣습니다.

### 문제가 생기면

- `No module named win32com`: `py -3 -m pip install -r requirements.txt`를 다시 실행하세요.
- Excel 창이 안 열림: 웹 Excel이 아닌 데스크톱 Microsoft Excel이 설치돼 있어야 합니다.
- 브릿지에 값이 안 나옴: Excel 두 파일을 닫고 브릿지를 다시 실행하세요.
