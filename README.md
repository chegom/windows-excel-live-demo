# Windows Excel 자동 입력 실습

가상 CSV 파일을 읽고, **Microsoft Excel 화면에서** `입력` 시트의 셀이 차례로 채워지는 모습을 보여주는 1시간 실습입니다. AI API, 웹 서버, 화면 좌표 클릭은 사용하지 않습니다.

## 준비물

- Windows 10/11
- 데스크톱 Microsoft Excel
- Python 3 (`py -3 --version`으로 확인)

## 5분 실행

PowerShell에서 저장소를 내려받은 뒤:

```powershell
git clone https://github.com/chegom/windows-excel-live-demo.git
cd windows-excel-live-demo
py -3 -m pip install -r requirements.txt
py -3 demo.py --dry-run
py -3 demo.py
```

Git이 없다면 GitHub 페이지에서 **Code → Download ZIP**으로 받아 압축을 풀고, PowerShell에서 해당 폴더로 이동하세요.

마지막 명령은 Excel을 열어 셀을 0.7초 간격으로 채우고 `output/demo_result.xlsx`로 저장합니다. `run_windows.bat`을 더블클릭해도 마지막 명령을 실행할 수 있습니다. CSV의 `값` 열을 바꾼 뒤 다시 실행하면 다른 결과를 볼 수 있습니다.

## 실습 흐름 (약 1시간)

1. **10분:** `sample_source.csv`의 항목과 값을 보고 가상 값 한 개 바꾸기
2. **10분:** `--dry-run`으로 어느 값이 `입력` 시트의 어느 셀에 갈지 확인
3. **15분:** Excel 화면에서 자동 입력 과정을 보고 `신청서 예시` 시트의 수식 결과 확인
4. **15분:** `demo.py`의 `FIELDS` 목록에 항목 하나를 추가하고 CSV에도 같은 항목 추가
5. **10분:** `--template`에 실제 양식 파일을 지정해 복사본에 입력해보기 (파일이 있는 경우)

실제 양식을 쓰는 명령 예시:

```powershell
py -3 demo.py --template "C:\Users\me\Downloads\썬랩 허가진행 양식.xlsx"
```

실제 양식은 저장소에 포함하지 않습니다. 실습 스크립트는 원본 파일을 덮어쓰지 않고 `output/demo_result.xlsx`에 별도 저장합니다. 원본 양식에 있던 다른 예시값과 수식 오류는 자동으로 고치지 않습니다.

## 원리

`sample_source.csv`의 **항목**을 `demo.py`의 `FIELDS` 목록과 비교해 셀 주소를 찾습니다. `pywin32`가 Windows Excel의 자동화 인터페이스를 사용해 실제 셀에 값을 씁니다. 다른 형식의 CSV를 사용하려면 항목 이름을 이 목록과 맞춰야 합니다.

## 흔한 문제

- `No module named win32com`: `py -3 -m pip install -r requirements.txt`를 실행하세요.
- Excel이 열리지 않음: 데스크톱 Microsoft Excel 설치 여부를 확인하세요. 웹 Excel만으로는 실행되지 않습니다.
- `입력` 시트를 찾을 수 없음: 실제 양식의 시트명이 정확히 `입력`인지 확인하세요.
- 값이 너무 빨리 바뀜: `py -3 demo.py --delay 1.5`로 실행하세요.

이 실습은 가상 정보로 자동 입력을 보여줍니다. 허가 서류 제출 전에 모든 내용과 수식 결과를 사람이 확인해야 합니다.
