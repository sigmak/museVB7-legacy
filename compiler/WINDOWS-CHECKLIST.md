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
- [ ] 대화상자를 취소하면 종료되지 않고 빈 IDE가 열린다.
      File ▸ New/Open/Recent가 동작하고, 빈 IDE를 닫으면 종료된다
- [ ] 대화상자의 "Open Existing…"으로 기존 `.vbp`를 열 수 있다
- [ ] 참조 파일이 없는 `.vbp`를 열면 누락 파일 목록이 뜬다
- [ ] 같은 이름 프로젝트가 있는 폴더에 새로 만들면 덮어쓸지 묻고,
      취소하면 기존 파일이 그대로다
- [ ] 오른쪽 Toolbox가 항상 보인다 (View ▸ Toolbox / Ctrl+Alt+X
      토글). 디자인 탭이 아닐 때는 안내 문구가 뜬다
- [ ] Toolbox 모든 항목 글자 앞에 자기 아이콘이 있다
      (Standard/Additional/.NET/Dialogs 전부, 그룹별 색상 글리프).
      배율 150%/200%에서도 아이콘이 흐리지 않고 선명하다
      (DPI 픽셀 크기로 다시 그림). 상단 검색에 "tree"를 치면
      TreeView만 아이콘과 함께 남고, 지우면 전체가 돌아온다.
      항목을 클릭하면 선택 표시가 남고 hover 표시와 겹치지 않는다
- [ ] 참조로 추가한 .NET 커스텀 컨트롤은 원래
      ToolboxBitmap 아이콘이 도구상자에 뜨고, 아이콘이 없는
      컨트롤은 이름 이니셜 타일(둥근 사각형)이 뜬다. OCX 항목은
      .ocx 아이콘/비트맵이 뜨거나 이니셜 다이아몬드 타일이 뜬다
      (빈칸인 항목이 없다)
- [ ] 창이 흐리지 않다 (배율 125%/150%에서도 확인, PerMonitorV2)
- [ ] 최근 프로젝트 메뉴가 동작한다 (두 번째 실행부터)

## 새 프로젝트 → 디자인 → 코드 → Make → 실행 (명령줄 없이)

- [ ] Standard EXE 템플릿으로 새 프로젝트 생성
- [ ] 시작 직후(탭을 바꾸지 않은 상태) Toolbox 클릭/드래그로
      컨트롤 추가가 되고 Object Inspector에 속성이 뜬다
- [ ] 팔레트에서 컨트롤 추가 (클릭과 드래그 둘 다, Frame 안에도)
- [ ] 컨트롤을 클릭만 하면 제자리에서 선택만 된다 (튀지 않는다).
      드래그하면 마우스 이동량만큼 정확히 움직인다
- [ ] 컨트롤 드래그 이동/크기 조절, 8방향 핸들, 정렬 가이드선
- [ ] 크기 조절 잡기 쉬움: 핸들(9px)뿐 아니라 선택 테두리 전체
      (안팎 8px 밴드)와 모서리 주변에서 크기 조절 커서가 안정적으로
      뜨고, 잡아 끌면 커서가 고정된 채 W×H 크기 표시가 따라온다.
      줌 50%에서도, 배율 150%에서도 잡기 어렵지 않다. 폼 테두리도
      같은 방식으로 크기 조절된다. 드래그 중 Esc를 누르면 원래
      크기로 돌아가고 undo 단계가 남지 않는다
- [ ] 고무줄 다중 선택, 정렬, z-order, 복제/삭제, undo/redo
- [ ] 줌 50–200%에서 캔버스가 깨지지 않는다
- [ ] Object Inspector: 헤더에 선택 컴포넌트 이름/타입 표시,
      값 셀 클릭으로 바로 편집, 속성·이벤트 검색, 카테고리
      (Layout/Appearance/Behavior/Data/Misc) 접기/펴기, 설정된
      값 굵게 표시, 콤보 셀, 숫자 스핀, 색상 스와치+대화상자,
      Font 행 더블클릭 폰트 대화상자, Events 탭 더블클릭 →
      핸들러 이동. 편집하면 캔버스에 즉시 반영되고 더티 표시
- [ ] Toolbox .NET 그룹: TreeView/ListView/DateTimePicker/
      NumericUpDown/RichTextBox/ProgressBar/TrackBar/MonthCalendar
      추가·선택·드래그·속성 편집이 되고 Make 후 실행된다
- [ ] TabControl 추가 시 TabPage 2개가 생기고, 페이지 안에
      컨트롤을 넣어 실행하면 탭 전환이 된다
- [ ] TabControl을 클릭해 선택·드래그·크기 조절해도 예외 없이
      동작한다 (선택 프레임/그립은 오버레이에 표시; 2026-12-13
      "TabControl에 Panel을 추가할 수 없습니다" 크래시 수정 확인).
      탭 헤더 위로 컨트롤을 드래그해 놓으면 선택된 페이지 안에
      들어간다. 디자이너 예외가 나도 메시지+Output 로그 후
      IDE가 계속 실행된다
- [ ] SplitContainer 추가 시 패널 2개가 생기고, 패널 안에
      컨트롤을 넣어 실행하면 스플리터 드래그가 된다
- [ ] ToolStrip/StatusStrip에 버튼/라벨을 추가하면 스트립 안에
      표시되고 클릭 핸들러가 동작한다
- [ ] NotifyIcon/대화상자 추가 시 폼 아래 컴포넌트 트레이에
      표시되고, 코드에서 ShowDialog()가 동작한다
- [ ] 컨트롤 더블클릭 → 코드 탭으로 이동해 핸들러 스텁 생성
- [ ] 코드 편집기: 구문 강조, 줄 번호, 찾기/바꾸기(Ctrl+F/H),
      줄 이동(Ctrl+G), 개체/프로시저 드롭다운
- [ ] 디자인/코드 탭 전환 (F7 / Shift+F7)
- [ ] F5 실행 → 만든 프로그램 창이 뜬다
- [ ] Make → 폴더를 골라 exe 생성, 경로/크기 보고 확인
- [ ] `bin/`에는 실행 파일만 있고(생성 .cs 없음), 중간 산출물은
      프로젝트 옆 `obj/`에 있다. 프로젝트 속성 "Keep generated
      C#"를 켜면 .cs가 출력 폴더에 남는다
- [ ] 일부러 문법 오류를 내고 오류 목록 더블클릭 → 파일/줄로 점프
- [ ] 프로젝트 속성: 이름/exe 이름/시작 폼/배포 형태 변경 후
      Save All → 다시 열면 유지된다
- [ ] 프로젝트 속성 버전 정보: 파일 버전, 설명/회사/제품/저작권
      입력 → Make → **Project1.exe** 파일 속성 > 자세히에 파일
      설명/파일 버전/제품 이름/제품 버전/저작권/회사가 표시된다
      (framework 기본 모드 포함; single-file/self-contained도
      동일). ExeName을 바꿨으면 바뀐 이름의 exe에서 확인한다.
      .vbp에 MajorVer/VersionCompanyName 등 VB6 키로 저장된다
- [ ] 자동 증가 켜고 Make를 두 번 하면 버전이 1.0.1 → 1.0.2로
      올라가고 .vbp RevisionVer가 갱신된다. 빌드 실패 시에는
      오르지 않는다

## Dock/Anchors + 상태 표시줄 (2026-12-13)

- [ ] 아무 비주얼 컨트롤이나 선택하면 Object Inspector Layout에
      Dock 콤보(None/Top/Bottom/Left/Right/Fill)와 Anchors 행이
      보인다 (Label/TextBox/Frame/TreeView/커스텀 컨트롤 포함;
      폼 자체·Timer·메뉴에는 없다)
- [ ] Dock=Top으로 바꾸면 컨트롤이 폼 위쪽에 붙어 너비가 폼을
      따라가고, 폼 크기를 바꾸면 함께 늘어난다. Fill 컨트롤은
      남은 공간을 차지한다. 여러 개를 도킹하면 순서대로 쌓인다
- [ ] Dock된 컨트롤은 드래그해도 움직이지 않고(선택만), 자유로운
      쪽 변(Top 도킹이면 아래 변)에서만 크기 핸들/커서가 뜨며
      Fill은 크기 핸들이 없다. Dock=None으로 되돌리면 원래대로
      드래그/크기 조절이 된다
- [ ] Anchors 행의 +를 클릭하면 Top/Bottom/Left/Right 체크박스
      하위 행이 펼쳐지고, 체크를 바꾸면 요약(`[Top, Left]`)이
      갱신되며 -로 접힌다. 검색창에 Anchors를 치면 펼쳐져 보인다
- [ ] Anchors에 Right+Bottom을 켜고 폼 크기를 바꾸면 컨트롤이
      오른쪽 아래 모서리를 따라 움직인다. Left+Right를 켜면
      너비가 함께 늘어난다
- [ ] Dock을 설정하면 Anchors 행이 회색으로 비활성화되고
      툴팁으로 이유가 보인다. Dock=None이면 다시 편집된다
- [ ] Make 후 실행해 폼 크기를 바꿔도 디자인 화면과 같은
      Dock/Anchors 동작을 한다
- [ ] 폼/코드 탭 영역 하단 문서 상태 표시줄에 문서 이름과
      `Ln x, Col y`, Insert, CRLF, UTF-8, VB6 세그먼트가 보이고,
      캐럿 이동/선택(선택 글자 수 표시)/문서 전환/디자인 탭
      전환을 따라 갱신된다. 디자인 탭에서는 선택 컨트롤 요약 +
      CRLF/인코딩만 보인다. IDE 맨 아래 바에는 메시지+Git만
      남는다 (탐색기/도구상자/인스펙터 도킹이 깨지지 않는다)
- [ ] Insert 키를 누르면 세그먼트가 Overwrite로 바뀌고 실제로
      글자가 덮어써진다 (줄 끝에서는 삽입). 세그먼트 클릭으로도
      토글된다. 다른 문서로 바꿔도 모드가 유지된다
- [ ] CP949/CRLF 레거시 VB6 프로젝트를 열면 상태 표시줄에
      `ANSI (CP949)`와 CRLF가 뜨고 한글 캡션/주석이 깨지지 않으며,
      수정 후 저장해도 파일이 CP949/CRLF 그대로다 (메모장으로
      확인). Make도 한글 그대로 컴파일된다
- [ ] 인코딩 세그먼트 클릭 → UTF-8로 변환 → 더티 표시 → 저장
      하면 파일이 UTF-8로 바뀌고 세그먼트도 바뀐다. 줄바꿈
      세그먼트 클릭으로 CRLF↔LF 변환도 마찬가지다
- [ ] CP949로 표현할 수 없는 문자(예: ₩, 이모지)가 든 파일을
      ANSI (CP949)로 변환하려 하면 거부 메시지와 함께 문자가
      표시되고 파일은 바뀌지 않는다
- [ ] Git 브랜치/변경 수 세그먼트가 IDE 맨 아래 바에 계속
      표시된다

## 외부 DLL/OCX 참조 + 커스텀 컨트롤

- [ ] 탐색기에 References 노드가 보이고, Project ▸ Add
      Reference… 대화상자가 .NET / COM·OCX / Current 탭으로 뜬다
- [ ] .NET 탭에서 WinForms 컨트롤이 든 dll을 고르면 어셈블리
      이름/버전과 컨트롤 목록이 뜨고(컨트롤 미리 체크), OK하면
      도구상자 Custom 그룹(Standard 바로 아래, 자동 스크롤)에
      나타난다. 탭을 오가도 체크가 유지되고, Cancel하면 아무것도
      바뀌지 않는다
- [ ] Custom 컨트롤을 폼에 올리면 실제 컨트롤 모양으로 그려지고,
      Object Inspector에 그 타입의 속성/이벤트가 뜬다. 속성 변경이
      캔버스에 반영되고, 더블클릭하면 핸들러 스텁이 생긴다
- [ ] Make → exe 실행 시 커스텀 컨트롤이 동작하고, 참조 dll이
      bin/에 함께 있다. 다른 폴더로 복사해도 실행된다
- [ ] 참조 dll을 지우거나 이름을 바꾸면 디자이너에 이름 적힌
      플레이스홀더가 뜨고 IDE가 죽지 않는다. Make는 참조 없음
      오류를 명확히 낸다
- [ ] 코드에서 `DotNet.Call("내.타입", "메서드", ...)`로 참조
      어셈블리 타입을 호출해 동작한다
- [ ] COM/OCX 탭을 열면 잠시 후 등록된 COM/OCX 목록이 뜬다
      (이름/버전/32-bit·64-bit 표시/경로). MSCOMCTL.OCX 같은
      32비트 OCX가 32-bit로 보이고, 검색(예: "common controls")과
      Controls only 토글이 동작한다. 체크 → OK →
      찾아보기 없이 참조가 추가되고 도구상자 Custom 그룹에
      나타나며, 다시 열면 미리 체크되어 있고 OCX 이름/경로 칸도
      채워져 있다. 검색/필터를 바꿔도 체크가 사라지지 않고,
      체크 해제 → OK하면 참조와 도구상자 항목이 함께 사라진다.
      Cancel하면 기존 설정 그대로다. .vbp에
      Object={GUID}#버전#0; 전체경로 줄이 생긴다
- [ ] COM/OCX 탭에서 .ocx를 등록하면 Custom 그룹에 coclass마다
      항목이 뜨고, 폼에 올리면 실제 컨트롤이 그려진다
      (플레이스홀더 아님). 단, 32비트 OCX는 IDE도 win-x86으로
      실행해야 한다(아래 ActiveX 호스팅 항목 참조)
- [ ] 참조 대화상자를 열면 설치된 DLL/OCX 목록이 탭을 오가지
      않아도 바로(로딩 표시 후) 뜨고, 탭 제목에 개수가 보인다.
      대화상자 크기를 바꿀 수 있고, 목록에 가로/세로 스크롤바가
      있으며, 긴 파일명/경로는 스크롤하거나 마우스를 올리면
      툴팁으로 전체가 보인다
- [ ] 프로젝트 속성 대화상자가 General/Build/Version Information
      탭으로 나뉘고, 크기를 바꾸거나 배율을 올려도 필드가
      잘리지 않는다
- [ ] **Farpoint Spread 8.0 (OLEDB) 32비트 OCX**를 등록 목록에서
      선택하고 OK를 눌러도 IDE가 죽지 않는다 (2026-12-13
      ExecutionEngineException 재확인: x64 IDE에서 선택→OK,
      도구상자 Custom 그룹에 fpSpread 항목이 뜨고, 폼에 올리면
      플레이스홀더+win-x86 안내가 뜬다. x86 IDE로 다시 열면
      실제 Spread 그리드가 그려지고 MaxCols/MaxRows 등 속성이
      인스펙터에 뜬다)
- [ ] **Farpoint Spread FPSPRU80 타입 라이브러리 모델 로드**
      (2026-12-13 재확인: win-x86 헬퍼가
      `Internal CLR error 0x80131506` /
      `MngdSafeArrayMarshaler`에서 죽어 FPSPRU801이
      플레이스홀더로만 보이던 문제 수정 — `ITypeInfo::GetNames`의
      BSTR* 배열을 SAFEARRAY로 마샬링하던 선언을 고침).
      x86 IDE에서 FPSPRU80 참조를 추가하면 헬퍼가 죽지 않고
      모델이 로드돼 도구상자에 fpSpread 항목이 뜨고, 폼에
      올리면 실제 Spread가 그려지며, 열거형
      (ScrollBars 등)/속성/이벤트가 인스펙터에 뜬다.
      Output에 "type-library helper crashed"가 없어야 한다
- [ ] **Farpoint Spread 전체 기능**: 폼의 Spread에서
      MaxCols/MaxRows를 인스펙터로 바꾸고, 코드에서
      `spr.Col = 1`, `spr.Row = 1`, `spr.Text = "hello"`가
      동작하고, LeaveCell/EditMode 등 이벤트 핸들러가
      파라미터와 함께 호출되며, 우클릭 Properties...로
      Spread 자체 속성 페이지가 열린다. 열거형 속성
      (예: ScrollBars)이 인스펙터 콤보에 이름으로 뜨고,
      코드에서 상수 이름을 쓸 수 있다.
- [ ] **속성 페이지 동기화**: Spread 속성 페이지에서 값을
      바꾸고(예: MaxCols/행 높이/폰트) 확인을 누르면 문서가
      dirty가 되고 Output에 "property-page edits synced"
      로그가 뜬다. 인스펙터에 새 값이 보이고, 저장 후 폼을
      다시 열어도(그리고 Make한 exe에서도) 바뀐 값이
      유지된다. .frm 옆에 .frx가 생기고 OleObjectBlob
      참조가 들어간다. 실행 취소 한 번으로 동기화 전
      상태로 돌아간다. 동사(About/커스텀 디자이너)로 바꾼
      값도 같은 방식으로 동기화된다.
- [ ] **속성 페이지 동기화 회귀** (2026-12-14: 모델 비교
      동기화가 fpSpread 기본값·휘발성 상태 약 300개를
      .frm에 쓰고, 폰트 창을 닫으면 ActiveCol 재적용 실패로
      플레이스홀더가 되던 문제 수정 — 다이얼로그 전
      스냅샷과 비교해 바뀐 값만 저장). x86 IDE에서
      fpSpread 우클릭 메뉴의 디자이너/속성 페이지와 폰트
      창을 열고 닫아도 실제 Spread가 그대로 떠 있고,
      Output 동기화 로그에는 실제로 바꾼 속성만 나열되며
      (ActiveCol/hWnd/Action 등 없음), 아무것도 안 바꾸고
      닫으면 문서가 dirty가 되지 않는다. 이미 오염된
      .frm(ActiveCol 등 저장됨)을 열어도 실제 Spread로
      열린다.
- [ ] **fpSpread 팝업 메뉴 동사 + 동기화 반복** (2026-12-14
      재확인: Properties...만 폰트 창이 뜨고 다른 메뉴는
      반응이 없으며 TypeOwnerDrawStyle 동기화/OleObjectBlob
      캡처 실패 로그가 반복되던 문제 수정 — DoVerb에 실제
      IOleClientSite를 전달하고, OLEIVERB_PROPERTIES(-7,
      Spread 자체 디자이너)를 범용 속성 프레임보다 우선하며,
      디자인 타임 적용이 실패한 속성은 기억해 재동기화하지
      않고, 블롭 캡처 실패는 한 번만 시도/기록한다). x86
      IDE에서 fpSpread 우클릭 후 각 메뉴(Cut/Copy/Paste/
      Delete, Bring to Front/Send to Back, Lock, Properties
      동사/About 등 동사, Properties)를 골라 각각 실제로
      실행되는지(Spread 디자이너/About 창이 뜨는지), 메뉴를
      여러 번 골라도 TypeOwnerDrawStyle 동기화 로그와
      OleObjectBlob 캡처 실패 로그가 반복되지 않고 문서가
      dirty가 되지 않는지 확인
- [ ] DLL/OCX를 선택하고 OK를 눌러도 IDE가 죽지 않는다
      (2026-12-13 StackOverflow 수정 재확인: .NET dll 선택→OK,
      등록된 OCX 체크→OK, .ocx 찾아보기→Add→OK 각각, 폼 디자인
      탭이 열린 상태에서도). OK를 빠르게 두 번 눌러도 한 번만
      적용된다

## 실제 ActiveX(OCX) 호스팅 + 비트수

준비: 알려진 32비트 OCX 하나(예: MSFLXGRD.OCX/MSCOMCTL.OCX,
Farpoint Spread 8.0)를 등록한다(regsvr32, 32비트 OCX는
SysWOW64의 regsvr32). 32비트 .NET 10 Desktop Runtime을
설치한다. **32비트 OCX는 win-x86 IDE에서 쓴다**: 릴리스
패키지의 `win-x86/VB7.IDE.exe`를 실행하거나, x64 IDE에서
32비트 OCX 프로젝트를 열 때 뜨는 "win-x86 IDE로 다시 열까요?"
안내에서 예를 누른다(소스 트리에서는 x86 IDE를 publish한 뒤
같은 프로젝트로 다시 연다). 만든 exe는 win-x86이며 대상 PC에
32비트 .NET 10 Desktop Runtime + OCX 등록이 필요하다.

- [ ] 32비트 OCX 참조를 추가하면 도구상자 Custom 그룹에
      coclass별 항목(예: MSFlexGrid)이 뜬다. 폼에 올리면 실제
      그리드가 그려진다(회색 플레이스홀더 아님)
- [ ] **x86 IDE에서 32비트 OCX(Farpoint Spread 8.0 포함)가
      실제 컨트롤로 뜬다** (2026-12-13 재확인: x86 IDE에서도
      플레이스홀더 사각형만 보이던 문제 수정 — 타입 라이브러리
      헬퍼가 PATH의 64비트 dotnet으로 실행돼 모델이 안 읽히던
      것). Output 패널에 "ActiveX: hosting real control …" 로그가
      남는다. 플레이스홀더가 뜨면 사각형 안에 구체적 이유
      (비트수 양쪽 값/CLSID/타입 라이브러리 로드 오류/활성화
      HRESULT)가 적혀 있고 Output에도 같은 내용이 남는다 —
      이유 없는 사각형이면 버그다
- [ ] **fpSpread 활성화 실패 진단** (2026-12-13 재확인:
      x86 IDE에서 fpSpread가 "registered, but this process is
      32-bit and an in-process OCX must match the host bitness"
      라는 잘못된 비트수 추측 메시지로 실패하던 문제 수정).
      이제 디자이너는 호스트를 부모에 앉힌 뒤(EndInit 후)
      생성을 강제하고, 라이선스 키(HKCR\Licenses\<CLSID>)를
      AxHost에 전달한다. 실제 Spread가 그려져야 한다. 그래도
      플레이스홀더면 이유에 서버 비트수+프로세스 비트수 양쪽,
      등록 서버 경로/레지스트리 뷰, HRESULT(예: 0x80040112
      CLASS_E_NOTLICENSED = 라이선스, 0x8007007E = 의존 DLL
      없음)가 적혀 있어야 한다 — 그 문구를 그대로 알려주면
      원인을 바로 좁힐 수 있다
- [ ] **fpSpread 디자이너 열기 크래시** (2026-12-13 재확인:
      x86 IDE로 프로젝트를 열면 `Internal CLR error 0x80131506` /
      `MngdSafeArrayMarshaler`가
      `VbAxHost IDispatch.GetIDsOfNames ← FlushQueue ←
      AxHost.EndInit`에서 발생해 IDE가 죽던 문제 수정 —
      `GetIDsOfNames`의 `string[]`/`[Out] int[]` 선언이
      SAFEARRAY로 마샬링되던 것을 LPOLESTR*/DISPID* 수동
      버퍼로 교체하고, IEnumConnectionPoints.Next/IStream
      Read·Write/IEnumVariant.Next의 배열 파라미터도 전부
      같은 방식으로 교체). x86 IDE에서 fpSpread가 있는
      프로젝트를 열면 죽지 않고 실제 Spread가 그려지며,
      큐에 쌓인 디자인 타임 속성(위치/크기 등)이 적용된다
- [ ] **fpSpread extender 속성** (2026-12-14 재확인: 실제
      호스팅은 시작됐지만 "FPUSpreadADO.fpSpread has no member
      'Height' (0x80020006)"로 활성화 실패 처리되던 문제 수정 —
      Height/Width/Left/Top/Visible/TabIndex/Tag/Name/Container
      등은 컨테이너가 제공하는 extender 속성이라 OCX에
      IDispatch로 보내면 안 된다. VB6/VS도 컨테이너에서
      처리한다). x86 IDE에서 fpSpread 폼을 열면 실제 Spread가
      .frm의 위치/크기대로 그려지고, 코드에서
      `fpSpread1.Height = 2400`, `fpSpread1.Visible = False`가
      호스트 bounds(twips)/Visible로 동작한다. 타입 라이브러리에
      없는 .frm 속성은 Output에 "has no member … skipped" 로그만
      남고 활성화는 실패하지 않는다
- [ ] **fpSpread 드래그 이동 + 우클릭 메뉴** (2026-12-14 재확인:
      실제 Spread가 표시되고 크기 조절은 되지만 마우스 드래그로
      이동이 안 되던 문제 수정 — OCX 자체 창이 마우스 메시지를
      가져가 디자이너 드래그가 시작되지 않았다. 이제 디자이너가
      메시지 필터로 가로채 선택/이동/더블클릭/우클릭을 처리하고
      OCX는 디자인 타임에 동작하지 않는다). x86 IDE에서
      fpSpread를 마우스로 끌어 이동할 수 있고(그리드 스냅/가이드
      표시), 클릭만 하면 선택만 되고 움직이지 않으며, 드래그 중
      Esc를 누르면 원래 위치로 돌아온다. 더블클릭하면 기본
      이벤트 핸들러로 이동한다. 우클릭하면 팝업 메뉴(Cut/Copy/
      Paste/Delete, Bring to Front/Send to Back, Lock, OCX
      Properties.../동사(About 등), Properties)가 뜨고,
      Properties...는 Spread 자체 속성 페이지를, 동사는 해당
      디자이너 창을 연다. 표준/.NET 커스텀 컨트롤과 폼 빈 곳
      우클릭도 같은 메뉴가 뜬다. Lock한 컨트롤은 드래그/크기
      조절이 안 되고, Ctrl+X/C/V 잘라내기/복사/붙여넣기가
      동작한다(붙여넣기는 새 이름+한 그리드 오프셋)
- [ ] **fpSpread 팝업 메뉴 선택 + 드래그 감각** (2026-12-14
      재확인: 우클릭 팝업에서 메뉴를 고르면
      ObjectDisposedException(ContextMenuStrip)이 뜨던 문제 수정
      — WinForms는 항목 Click보다 Closed를 먼저 발생시키는데
      Closed에서 메뉴를 Dispose하고 있었다. 이제 Dispose는
      Click 전달 뒤로 미뤄진다. 드래그는 제스처 중 디자이너가
      마우스를 소유해 화면 좌표로 추적하므로 표준 컨트롤과
      동일하게 동작한다). x86 IDE에서 fpSpread 우클릭 후 각
      메뉴(Cut/Copy/Paste/Delete, Bring to Front/Send to Back,
      Lock, Properties.../동사, Properties)를 골라 예외 없이
      실행되는지, 선택해 크기 조절 핸들이 표시된 상태에서
      컨트롤 안쪽 아무 곳이나 잡고 끌면 일반 컨트롤처럼
      부드럽게 이동하는지(안쪽에서는 이동 커서, 가장자리/핸들
      에서는 크기 조절 커서), 클릭만 하면 선택만 되고, 드래그
      중 Esc는 원래 위치로 돌아오는지 확인. 표준 컨트롤
      우클릭 메뉴 선택도 같은지 확인
- [ ] **OCX 이동 십자 커서 통일 + 디자인/런타임 구분**
      (2026-12-14 재확인: OCX마다 십자 이동 아이콘이 생기는
      것과 안 생기는 것이 있고, 안 생기는 것은 움직일 수도
      없었다 — WM_SETCURSOR를 OCX가 답해 커서를 되돌리거나,
      OCX 창이 호스트 래퍼의 자식이 아니면 마우스 소유자를
      놓쳤다. 이제 컨트롤 영역 전체를 기하학적으로 디자이너가
      소유한다). x86 IDE에서 서로 다른 OCX 몇 개를 올려
      선택 전/후 모두 안쪽에서 십자 이동 커서가 뜨고, 클릭
      한 번으로 선택+드래그 이동이 같은 동작으로 되는지,
      가장자리/핸들에서는 크기 조절 커서인지 확인. 디자인
      타임 클릭/드래그는 선택/이동만 되고 셀 선택 등 OCX
      내부 조작은 일어나지 않으며, 내부 디자이너는 우클릭
      동사/속성 페이지로만 열린다. F5/만든 exe에서는 OCX
      내부 조작(셀 선택/편집/스크롤)이 전부 동작한다
- [ ] **OCX 컨테이너 계약** (2026-12-14: 계약 전체 점검 —
      `OCX-CONTAINER-CONTRACT.md`). x86 IDE에서 fpSpread 폼을
      열면 실제 Spread가 표시되고(UserMode=False ambient),
      속성 페이지/자체 디자이너 동사가 열리고, 값을 바꾸고
      닫으면 바뀐 것만 저장되며 문서가 반복 dirty 되지 않는다.
      컨트롤이 스스로 속성을 바꾸면 인스펙터가 갱신되고
      dirty 표시가 된다(IPropertyNotifySink). 만든 exe에서
      OCX 멤버 호출/이벤트(ByRef Cancel 포함)가 동작한다
- [ ] Object Inspector에 타입 라이브러리의 속성(Rows/Cols 등)이
      OCX 카테고리로 뜨고, Rows를 바꾸면 캔버스의 실제 그리드
      행 수가 바뀐다. BackColor는 색상 선택, Font는 폰트
      대화상자로 편집된다
- [ ] Events 탭에 OCX 이벤트(Click/RowColChange 등)가 서명과
      함께 뜨고, 더블클릭하면 그 서명의 핸들러 스텁이 생긴다
- [ ] 코드에서 `grid.TextMatrix(0, 0) = "이름"`,
      `grid.AddItem "Alpha"`를 쓰고 Make → exe가 win-x86으로
      만들어지고(빌드 출력에 win-x86 명시) 실행하면 실제
      컨트롤이 동작한다. Click/RowColChange 핸들러가 불리고,
      ByRef Cancel 이벤트에서 Cancel=True가 편집을 막는다
- [ ] 폼을 저장했다 다시 열면 OCX 속성값이 유지된다(.frm 왕복)
- [ ] VB6에서 만든 .frm+.frx(OleObjectBlob 있음)를 열면 디자인
      타임 속성 상태가 실제 컨트롤에 로드된다
- [ ] 64비트 IDE로 같은 프로젝트를 열면 32비트 OCX는 이유와
      win-x86 안내 배너가 있는 플레이스홀더로 그려지고 IDE가
      죽지 않는다. Make 결과 exe는 그래도 win-x86이다
- [ ] x64 IDE에서 32비트 OCX 프로젝트를 열면 win-x86 IDE로 다시
      열지 묻고, 예를 누르면 같은 프로젝트가 x86 IDE에서 열린다
      (저장 안 한 변경이 있으면 먼저 묻는다). Project 메뉴의
      "32비트 OCX용 x86 IDE로 다시 시작…"으로도 된다
- [ ] 소스 트리에서 재시작을 누르면 진행 대화상자가 즉시 뜨고
      publish 로그가 실시간으로 흐른다(무반응 아님). 취소하면
      publish가 멈추고 취소 안내가 뜬다. 성공하면
      `%LOCALAPPDATA%\VB7\ide-cache\win-x86`에 캐시되어
      두 번째 클릭은 publish 없이 바로 x86 IDE가 열린다
- [ ] 32비트 .NET 10 Desktop Runtime이 없으면 publish 전에
      설치 안내(다운로드 주소 포함)가 뜬다. publish가 실패하면
      (예: NuGet 차단) dotnet 오류 꼬리가 대화상자에 그대로
      보이고 전체 로그는 Output 패널에 남는다
- [ ] OCX 등록을 해제하고 실행하면 CLSID와 regsvr32 안내가 든
      명확한 오류가 난다(조용한 빈 화면 아님). 디자이너에서는
      이유 적힌 플레이스홀더가 뜨고 죽지 않는다
- [ ] 참조 파일이 없거나 타입 라이브러리를 읽을 수 없으면
      플레이스홀더+빌드 경고로 떨어진다(조용히 넘어가지 않음)
- [ ] (64비트 OCX가 있으면) 64비트 OCX 프로젝트는 win-x64 exe가
      되고 64비트 IDE에서 실제 컨트롤이 그려진다. 32+64 혼합
      프로젝트는 명확한 컴파일 오류로 멈춘다
- [ ] publish 배포 형태(single-file/self-contained)도 win-x86으로
      퍼블리시되어 OCX 프로젝트가 동작한다. framework Make에서
      win-x86 apphost 팩이 없으면 안내 오류가 뜨고,
      `dotnet publish -r win-x86` 한 번 뒤에는 된다
- [ ] 디자이너에서 실제 OCX 표면을 클릭해 선택/이동/크기 조절이
      된다(OCX 자식 창이 마우스를 먹는 컨트롤이면 선택 프레임
      그립/인스펙터 선택기로 선택되는지 확인)
- [ ] VB6 프로젝트(Reference=/Object= 줄 있음)를 열면 References
      노드에 그대로 보이고, 저장해도 줄이 사라지지 않는다
- [ ] Current 탭에서 참조를 제거하고 OK하면 도구상자 Custom
      항목도 함께 사라진다 (Cancel하면 그대로 남는다)

## 소스 코드 버전 관리 (Git)

- [ ] 저장소가 아닌 프로젝트: Source Control ▸ Initialize
      Repository → `.gitignore`(bin/obj 제외)가 생기고 상태
      표시줄에 브랜치가 뜬다
- [ ] 파일 수정 후 탐색기에 `[M]`/`[?]` 마커와 상태 표시줄
      변경 수가 뜬다
- [ ] Commit… → 변경 목록+메시지 입력 → 커밋되고 상태가 clean
- [ ] 원격이 있는 저장소에서 Push/Pull 동작 (Pull은
      fast-forward만; 충돌 시 git 출력이 Output에 뜬다)
- [ ] git이 설치되지 않은 PC에서는 설치 안내 메시지가 뜬다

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

- [ ] framework (기본): exe+dll 6개 파일, 약 333KB (기본 아이콘 포함, 생성 .cs는 obj/에)
- [ ] single-file: exe 하나만, 약 305KB (SDK 필요, .cs도 안 남음)
- [ ] self-contained: 폴더 약 114MB, 런타임 없는 PC에서 실행
- [ ] self-contained-compressed: exe 하나 약 49MB, 런타임 없는
      PC에서 실행, 첫 실행 속도 체감 확인
- [ ] SDK가 없는 상태에서 single-file Make → 이해할 수 있는
      오류 메시지가 나온다

## 프로그램/폼 아이콘

- [ ] 아이콘을 설정하지 않고 Make → 탐색기/작업 표시줄에 VB7
      기본 아이콘(파란 V7)이 보인다 (빈/일반 아이콘 아님)
- [ ] 프로젝트 속성 → Icon Browse…로 .ico 선택 → 미리보기
      표시, 프로젝트 폴더에 파일 복사, Make 후 exe 아이콘이
      그 아이콘으로 바뀐다 (탐색기 + 작업 표시줄 + 폼 창)
- [ ] 프로젝트 아이콘 Clear → 다시 기본 아이콘 (또는 시작 폼
      아이콘)으로 돌아간다
- [ ] 폼 선택 → Object Inspector Icon 행 더블클릭 → .ico
      선택 → 디자이너 제목줄 아이콘 변경, 실행 시 그 폼 창만
      다른 아이콘, 다른 폼은 프로그램 아이콘
- [ ] 아이콘 파일을 지우고 Make → 어떤 파일이 없는지 알려주는
      오류가 나오고 잘못된 exe가 만들어지지 않는다
- [ ] 아이콘이 아닌 파일을 고르면 거부 메시지가 나온다
- [ ] VB7.IDE.exe 자체 아이콘이 탐색기/작업 표시줄/창 제목줄에
      기본 아이콘으로 보인다
- [ ] single-file/self-contained로 Make한 exe도 같은 아이콘이다

## ADO 데이터베이스 (MS-SQL)

- [ ] samples/11-Database를 열고 Make → bin에
      Microsoft.Data.SqlClient.dll 등 약 30파일이 함께 들어간다
      (DB 없는 프로젝트는 종전 6파일 그대로)
- [ ] MS-SQL Server(pubs DB)에 연결 문자열을 맞춰 Open →
      DataGrid에 authors 행이 뜨고 상태줄에 레코드 수가 보인다
- [ ] AddNew 버튼 → 새 행이 DB에 들어가고 그리드에 반영된다
- [ ] 틀린 서버/비밀번호로 Open → ADO 오류 번호와 설명이
      상태줄에 뜨고 프로그램이 죽지 않는다
- [ ] 통합 인증(SSPI)과 SQL 인증(User ID/Password) 둘 다 연결된다

## 깨끗한 PC 확인

- [ ] .NET 10 Desktop Runtime만 있는 PC에서 IDE 실행
- [ ] 런타임이 없는 PC에서 framework exe 실행 시 안내가 뜨는지
- [ ] 런타임이 없는 PC에서 self-contained exe 실행
- [ ] 배율 150%에서 만든 프로그램 창이 흐리지 않다
