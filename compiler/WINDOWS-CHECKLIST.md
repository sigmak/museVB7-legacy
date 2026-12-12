# VB7 Windows 검증 체크리스트 (v0.2.0)

Linux에서는 컴파일·크기·헤드리스 코어까지만 검증됐다. 아래는
Windows 10/11에서 직접 확인해야 하는 항목을 한곳에 모은 것이다.
이 문서가 기존에 흩어져 있던 체크리스트를 대신한다.

## 준비

- [ ] .NET 10 Desktop Runtime 설치 (IDE와 만든 프로그램 실행용)
- [ ] (배포 옵션 single-file/self-contained를 쓸 때만) .NET 10 SDK 설치
- [ ] 릴리스 zip `VB7-v0.2.0-win-x64.zip`을 풀거나, 저장소에서
      `compiler\package-release.ps1` 실행
- [ ] Visual Studio 2026 Community에서 `compiler\VB7.slnx`가
      오류 없이 열리는지 (선택)

## IDE 첫 실행

- [ ] `VB7.IDE.exe` 실행 → 새 프로젝트 대화상자가 뜬다
- [ ] 창이 흐리지 않다 (배율 125%/150%에서도 확인, PerMonitorV2)
- [ ] 최근 프로젝트 메뉴가 동작한다 (두 번째 실행부터)

## 새 프로젝트 → 디자인 → 코드 → Make → 실행 (명령줄 없이)

- [ ] Standard EXE 템플릿으로 새 프로젝트 생성
- [ ] 팔레트에서 컨트롤 추가 (클릭과 드래그 둘 다)
- [ ] 컨트롤 드래그 이동/크기 조절, 8방향 핸들, 정렬 가이드선
- [ ] 고무줄 다중 선택, 정렬, z-order, 복제/삭제, undo/redo
- [ ] 줌 50–200%에서 캔버스가 깨지지 않는다
- [ ] Object Inspector: 속성 검색, 콤보 셀, 색상 대화상자, Events 탭
- [ ] 컨트롤 더블클릭 → 코드 탭으로 이동해 핸들러 스텁 생성
- [ ] 코드 편집기: 구문 강조, 줄 번호, 찾기/바꾸기(Ctrl+F/H),
      줄 이동(Ctrl+G), 개체/프로시저 드롭다운
- [ ] 디자인/코드 탭 전환 (F7 / Shift+F7)
- [ ] F5 실행 → 만든 프로그램 창이 뜬다
- [ ] Make → 폴더를 골라 exe 생성, 경로/크기 보고 확인
- [ ] 일부러 문법 오류를 내고 오류 목록 더블클릭 → 파일/줄로 점프
- [ ] 프로젝트 속성: 이름/exe 이름/시작 폼/배포 형태 변경 후
      Save All → 다시 열면 유지된다

## 샘플 프로젝트 10개

`samples\` 폴더의 각 `.vbp`를 IDE에서 열어 Make하고 실행한다.

- [ ] 01 Calculator — 버튼으로 12+30=42
- [ ] 02 Notepad — 저장/불러오기 왕복
- [ ] 03 TodoList — 추가/삭제/비우기
- [ ] 04 Clock — 타이머로 시각 갱신
- [ ] 05 FileCopy — DotNet 파일 복사
- [ ] 06 JsonReader — JSON 생성/읽기
- [ ] 07 HttpGet — 실제 HTTP GET (네트워크 필요)
- [ ] 08 ArraySort — 정렬 결과 표시
- [ ] 09 ErrorHandling — 오류 번호 표시
- [ ] 10 FormNavigation — 폼 이동/복귀, 메뉴 동작

## 디자이너 단독 실행 (선택)

- [ ] `VB7.Designer.exe`로 `.frm` 열기 → 편집 → 저장 →
      파일이 VB6 형식으로 유지되는지
- [ ] 디자이너 Compile(Ctrl+Shift+B)/Run(F5)

## 배포 옵션

프로젝트 속성에서 배포 형태를 바꿔 Make한다. 크기표는
`DEPLOYMENT.md` 참조.

- [ ] framework (기본): exe+dll 6개 파일, 약 264KB
- [ ] single-file: exe 하나, 약 277KB (SDK 필요)
- [ ] self-contained: 폴더 약 114MB, 런타임 없는 PC에서 실행
- [ ] self-contained-compressed: exe 하나 약 49MB, 런타임 없는
      PC에서 실행, 첫 실행 속도 체감 확인
- [ ] SDK가 없는 상태에서 single-file Make → 이해할 수 있는
      오류 메시지가 나온다

## 깨끗한 PC 확인

- [ ] .NET 10 Desktop Runtime만 있는 PC에서 IDE 실행
- [ ] 런타임이 없는 PC에서 framework exe 실행 시 안내가 뜨는지
- [ ] 런타임이 없는 PC에서 self-contained exe 실행
- [ ] 배율 150%에서 만든 프로그램 창이 흐리지 않다
