# CSV 인코딩 변환기 (UTF-8 BOM)

CSV 파일을 드래그앤드롭하면 **Windows Excel에서 한글이 깨지지 않는**
`UTF-8 with BOM` 형식으로 변환해 새 파일로 저장하는 GUI 프로그램입니다.
macOS와 Windows에서 동일한 코드로 동작합니다.

## 구성 파일

```
main.py            # GUI 실행부, 드래그앤드롭 / 파일 선택 처리
converter.py        # 인코딩 감지, 변환, 출력 파일명 생성, 예외 처리
requirements.txt     # 의존 패키지 목록
README.md           # 이 문서
```

## 1. 설치 방법

Python 3.9 이상을 권장합니다.

```bash
# (선택) 가상환경 생성
python3 -m venv venv
source venv/bin/activate      # Windows는 venv\Scripts\activate

# 패키지 설치
pip install -r requirements.txt
```

## 2. 실행 방법

```bash
python main.py
```

Windows에서는 `python` 대신 `py` 또는 `python.exe`를 사용해야 할 수 있습니다.

## 3. 사용 방법

1. 프로그램을 실행하면 가운데에 "CSV 파일을 여기에 드래그앤드롭 하세요"라는
   안내 문구가 있는 창이 뜹니다.
2. 변환할 `.csv` 파일을 창 가운데 영역으로 끌어다 놓습니다. (여러 개 동시 가능)
3. 드래그앤드롭이 안 되는 환경이라면 **"파일 선택"** 버튼으로 CSV 파일을
   골라도 됩니다.
4. 변환이 끝나면 하단 로그 영역에 결과가 표시됩니다.
   - 성공: 원본 파일명 / 감지된 인코딩 / 저장된 파일 경로
   - 실패: 원본 파일명 / 실패 사유
5. 기본적으로 변환된 파일은 원본과 같은 폴더에 `원본파일명_utf8_bom.csv`로
   저장됩니다. 같은 이름이 이미 있으면 `_1`, `_2` ... 순서로 자동으로 번호가
   붙습니다.
6. **"원본 파일과 같은 폴더에 저장"** 체크박스를 해제하면 **"찾아보기..."**
   버튼으로 원하는 출력 폴더를 직접 지정할 수 있습니다. 지정한 폴더는
   프로그램을 껐다 켜도 기억됩니다.
7. **"출력 폴더 열기"** 버튼을 누르면 가장 최근에 변환한 파일이 있는 폴더가
   파일 탐색기(Finder / 탐색기)로 열립니다. 이 경로는 프로그램을 껐다 켜도
   기억됩니다.
8. **"Excel(.xlsx) 파일로도 저장"** 체크박스를 켜면 `원본파일명_utf8_bom.csv`와
   함께 `원본파일명.xlsx`도 같이 생성됩니다 (기존 CSV 변환은 그대로
   유지되고, xlsx는 추가로 생성되는 옵션입니다). xlsx 파일명도 중복되면
   `_1`, `_2` ... 로 자동 증가합니다.

### 테스트용 CSV 파일로 동작 확인하기

한글이 포함된 EUC-KR(CP949) 인코딩 CSV 파일을 하나 만들어 테스트해볼 수
있습니다.

```bash
python3 - <<'PY'
with open("sample_cp949.csv", "w", encoding="cp949", newline="") as f:
    f.write("이름,나이,도시\r\n홍길동,30,서울\r\n김영희,25,부산\r\n")
PY
```

생성된 `sample_cp949.csv`를 프로그램 창에 드래그앤드롭하면
`sample_cp949_utf8_bom.csv`가 만들어집니다. 이 파일을 Windows의
Excel에서 더블클릭으로 열었을 때 한글이 정상적으로 보이면 성공입니다.
(macOS에서는 텍스트 편집기나 `file` 명령으로 BOM이 붙었는지 확인할 수
있습니다: `file sample_cp949_utf8_bom.csv` → `UTF-8 (with BOM) text`)

## 4. Windows Excel에서 한글이 깨지지 않는 원리

Windows의 엑셀은 확장자가 `.csv`인 파일을 더블클릭으로 열 때, 파일 안에
**UTF-8 BOM**(`EF BB BF`로 시작하는 3바이트)이 있는지를 보고 인코딩을
판단합니다.

- BOM이 없는 순수 UTF-8 CSV → 엑셀이 시스템 기본 코드페이지(한국어 Windows는
  보통 CP949/EUC-KR 계열)로 잘못 해석해서 한글이 깨집니다.
- BOM이 있는 UTF-8(`utf-8-sig`) CSV → 엑셀이 UTF-8로 정확히 인식해서
  한글이 정상적으로 표시됩니다.

이 프로그램은 원본 CSV의 실제 인코딩(UTF-8, CP949, EUC-KR, Shift_JIS 등)을
자동으로 감지해 올바르게 디코딩한 뒤, 내용은 전혀 바꾸지 않고
`utf-8-sig`로 다시 인코딩하여 저장합니다. 이 과정에서 줄바꿈만
Windows 표준인 `\r\n`으로 통일하며, 구분자·따옴표·컬럼 구조는 절대
변경하지 않습니다.

## 5. Excel(.xlsx) 변환 옵션

CSV → UTF-8 BOM 변환과 별개로, **"Excel(.xlsx) 파일로도 저장"** 체크박스를
켜면 같은 정책(원본 미수정, 같은/지정 폴더 저장, 파일명 중복 시 자동 번호
증가, 예외 발생 시 GUI 알림)으로 `.xlsx` 파일도 함께 만들 수 있습니다.

- xlsx는 컨테이너 자체가 UTF-8 기반 XML이므로, BOM 유무와 무관하게 Excel이
  항상 정확한 인코딩으로 읽습니다. 즉 xlsx로 저장하면 한글 깨짐 문제 자체가
  구조적으로 발생하지 않습니다.
- 행/열 구분을 위해 `csv` 모듈로 구분자(쉼표/세미콜론/탭 등을 자동 감지)를
  나누기만 하고, 각 셀 값은 원본 텍스트 그대로 **문자열**로 저장합니다.
  숫자나 날짜로 임의 변환하지 않으므로, `0012`처럼 앞에 0이 붙은 값이나
  긴 숫자가 Excel에 의해 자동으로 바뀌는 문제도 없습니다.
- `openpyxl` 패키지가 설치되어 있지 않으면 체크박스가 비활성화되고,
  `pip install openpyxl` 안내 툴팁이 표시됩니다.

## 6. PyInstaller로 실행 파일 만들기

```bash
pip install pyinstaller
```

### macOS용 앱(.app) 만들기

```bash
pyinstaller --noconfirm --windowed --onefile \
  --name "CSV인코딩변환기" \
  main.py
```

결과물은 `dist/CSV인코딩변환기` (또는 `dist/CSV인코딩변환기.app`,
`--windowed` 옵션 사용 시)에 생성됩니다.

### Windows용 실행 파일(.exe) 만들기

Windows 환경(또는 Windows 가상머신)에서 실행해야 합니다.

```bash
pyinstaller --noconfirm --windowed --onefile ^
  --name "CSV인코딩변환기" ^
  main.py
```

결과물은 `dist\CSV인코딩변환기.exe`에 생성됩니다.

> PyInstaller는 각 OS에서 실행해야 해당 OS용 실행 파일이 만들어집니다.
> 즉, macOS에서 빌드하면 macOS용, Windows에서 빌드하면 Windows용
> 실행 파일이 만들어집니다 (크로스 컴파일 불가).

### 참고

- `--onefile` 옵션은 실행 파일 하나로 배포하기 편하지만 최초 실행 속도가
  느려질 수 있습니다. 빠른 실행이 더 중요하다면 `--onefile`을 빼고
  `--onedir`(기본값) 방식으로 배포하세요.
- PySide6를 PyInstaller가 제대로 인식하지 못하는 경우
  `pip install --upgrade pyinstaller`로 최신 버전을 사용하면 대부분
  해결됩니다.
# csv-macOS2Windows
