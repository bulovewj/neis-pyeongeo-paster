# NEIS 평어 자동 붙여넣기

엑셀에 적은 평어를 **NEIS 입력칸에 학생 순서대로 자동으로 붙여넣는** Windows 프로그램입니다.
한글은 키보드로 입력하지 않고 클립보드 붙여넣기(Ctrl+V)로 넣기 때문에 글자가 깨지지 않습니다.

## 내려받기

[Releases](../../releases) 에서 `NEIS-pyeongeo-paster_v1.0.zip`을 받아 압축을 풀고
`NEIS평어붙여넣기.exe`를 실행하세요. 설치나 Python이 필요 없습니다.

> 처음 실행할 때 "Windows의 PC 보호" 창이 뜨면 **[추가 정보] → [실행]** 을 누르세요.
> 코드 서명이 없는 프로그램이라 나오는 안내입니다.

## 주요 기능

- **과목별 시트 양식** — 국어·사회·도덕·수학·과학·실과·체육·음악·미술·영어·창체·여분1·여분2.
  시트 이름을 바꾸면 바꾼 이름이 그대로 과목 이름이 됩니다.
- **불러온 내용 확인** — 과목마다 표로 미리 보고 확인해야 시작할 수 있습니다.
  빠진 번호, 줄바꿈, NEIS 1500바이트 초과를 알려 줍니다.
- **범위 선택** — 시작 번호~끝 번호만 붙여넣기.
- **학생마다** 클립보드 복사 → Ctrl+V → TAB 3회(바꿀 수 있음) → 1초 대기.
- **5명마다 '계속할까요?'** — [물어보지 않기]를 누르면 끝까지 진행.
- **안전장치**
  - ESC 키 또는 마우스를 화면 모서리로 옮기면 즉시 멈춤
  - TAB 뒤 칸이 입력칸이 아니거나, 다른 종류·다른 줄의 칸이면 붙여넣기 전에 멈춤
    (NEIS 칸 이름의 'N행'으로 바로 다음 줄인지 확인)
  - 붙여넣은 뒤 칸의 내용이 평어와 같은지 확인
  - 이미 내용이 있는 칸에서는 멈춤 (선택하면 덮어쓰기)
  - NEIS 표의 마지막 학생에서 저절로 끝남
- **결과 알림** — 어디까지 붙여넣었는지, 멈춘 이유, 다음 시작 번호.
  자세한 과정은 `진단기록.txt`에 남습니다.

## 사용 순서

1. [양식 내보내기]로 엑셀 양식을 저장하고 과목 시트에 번호·평어를 적습니다.
2. [파일 불러오기] → 과목 고르기 → 표 확인 → [내용 확인 완료].
3. NEIS에서 같은 교과(목)를 조회하고, 시작 학생의 입력칸을 클릭해 둡니다.
4. [▶ 시작] → 5초 뒤 시작합니다.
5. 끝나면 NEIS에서 확인하고 **[저장]** 을 직접 누르세요.

`연습용_NEIS화면.html`을 브라우저로 열면 NEIS와 비슷한 화면에서 미리 연습할 수 있습니다.

## 소스로 실행하기

```powershell
py -3 -m pip install -r requirements.txt
py -3 neis_paster.py
```

또는 `실행.bat`을 두 번 누르세요.

## exe 만들기

```powershell
py -3 -m pip install pyinstaller
$A="$PWD\build_assets"; py -3 -m PyInstaller --noconfirm --clean --onefile --windowed --name "NEIS평어붙여넣기" --icon "$A\app.ico" --version-file "$A\version_info.txt" --collect-all uiautomation --collect-submodules comtypes --exclude-module PIL --exclude-module numpy --workpath "$A\work" --specpath $A --distpath "$PWD\dist" neis_paster.py
```

## 주의

- Windows 전용입니다. NEIS(4세대) + Microsoft Edge / Chrome에서 확인했습니다.
- 평어 파일과 기록 파일에는 학생 정보가 들어 있으니 공유하지 마세요.
- 붙여넣은 내용은 반드시 NEIS 화면에서 확인한 뒤 저장하세요.
