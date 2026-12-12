# VB7 컴파일러 적합성 커버리지 감사

기준일: 2026-12-13. 목적: "VB6 호환성은 실제 프로젝트를 열어보고 실패를
보고받는 방식이 아니라, 로드맵대로 테스트 숫자로 증명한다"는 원칙의
진행 상황을 파일 단위 숫자로 기록한다.

## 숫자 요약

- 인터프리터 스펙 테스트: `fork/AvaloniaVisualBasic.Runtime.Tests/*.cs`
  `[Test]`/`[TestCase]` 속성 **525개**, 실제 실행 테스트 **522개**
  (`--list-tests` 실측). 차이 3개: OperatorTests.cs의 주석 처리된
  실수 Mod `[TestCase]` 2개(실행 안 됨)와, ArrayTests.cs
  `Array_Bound_OptionBase`의 `[TestCase]`와 중복된 `[Test]` 1개.
  이 문서의 파일별 숫자는 속성 개수 기준이라 OperatorTests는 101로
  적혀 있지만 실행 행은 99개다.
- 컴파일러 적합성 케이스: **166개** (Phase1 38 + Phase2 70 + Phase3 58),
  `tests/VB7.Conformance/`에서 VB6 스니펫을 컴파일·실행해 출력 비교.
- **1:1 등가가 아니다.** 적합성 케이스 1개가 인터프리터 행 여러 개를
  묶는다 (예: `ImpBoolTable` 1케이스 = 인터프리터 9행, Phase3 전체
  58케이스에 `Debug.Print` 단언 330여 개). 반대로 인터프리터 행 중
  일부는 아래 "남은 갭"처럼 아직 케이스가 없다.
- 그 외 하네스: 샘플 프로젝트 10/10, WinFormsCheck 26/26,
  DesignerCheck 23/23, IdeCheck 29/29 (`./run-conformance.sh`).

## 파일별 매핑

분류: 언어 = 컴파일러 언어 적합성 대상, .NET = DotNet 직접 호출,
폼 = 폼/컨트롤(WinFormsCheck·샘플·Windows 실기 확인 영역),
인터프리터 전용 = 컴파일러에 해당 없음, 샘플 = 샘플 하네스.

| 인터프리터 파일 | 속성 수 | 분류 | 컴파일러 커버리지 | 남은 갭 (행 수 추정) |
|---|---:|---|---|---|
| BuiltInFunctionsTests.cs | 110 | 언어 | Phase1~3에서 거의 전 행 묶음 검증 (Mid/UCase/Len/Left/Right/Trim/InStr/Replace/Split/Join/Val/Str/CStr/CInt/CLng/CDbl/CBool/CDate/IsNumeric/IsDate/IsNull/IsEmpty/Abs/Int/Fix/Round/Sqr/Rnd/Format/날짜/IIf/Choose/Switch, Null 전파 포함) | 약 5: Now/Date/Time은 비결정적이라 불변식만 검증, CDate·날짜 리터럴의 원본 출력 형식은 Format 경유로만 검증, Sqr(2)는 근사 검증 |
| OperatorTests.cs | 101 | 언어 | Phase3에서 전 행 묶음 검증 (Imp/Eqv/Not 진리표+Null, 비교 6종×6, 사칙·Mod·^·& 타입 혼합) | 약 6: 실수 Mod 행은 아래 "의도적 차이" 참조. Single/Double 결과 **타입** 구분은 출력으로 검증 불가(값만 검증) |
| DotNetBridgeTests.cs | 33 | .NET | Phase2 11케이스: 정적 호출/속성, List, TryParse out, JSON, HTTP GET/POST, CallGeneric, 파일 IO, 변수 이름 폴백, StringBuilder, 미지 메서드 컴파일 오류 | 약 18: 오버로드 선택(Abs), String.Join 배열 인자, Dictionary.TryGetValue out, Interlocked ref, 배열 원소 out, 리터럴 out 폐기, Call 문장형 TryParse, CallGeneric ToArray/Array.Empty/JSON/인자 수 오류/금지 타입, HttpPost Content-Type·연결 거부 440, 브리지 경유 53/429/438 오류 매핑(직접 호출로 바뀌어 일부는 컴파일 오류가 정상) |
| M6Phase2Tests.cs (클래스) | 33 | 언어 | Phase2 9케이스: 기본/Initialize/Property Get·Let·Set/Implements/WithEvents/ByRef 이벤트/Me/인스턴스 분리/모듈 간 호출 | 약 12: Public 변수 인스턴스 멤버, 인덱스 프로퍼티, 클래스 반환 함수, 클래스 인자 메서드, 모듈 레벨 Dim As New, 클래스 변수 경유 Implements, With New, With 인스턴스, Private 메서드 내부 호출, Is 동일 인스턴스, WithEvents 재지정 시 구독 해제, 구독자 없음 |
| ParamsPropertyTests.cs | 28 | 언어 | Phase1: 함수/재귀/ByRef·ByVal/Optional/ParamArray/프로퍼티(Phase2) | 약 12: Exit Function, 미지정 반환 기본값, 로컬 누수 없음, 잘못된 인자 수·Sub를 값으로 사용 시 컴파일 오류, ByRef 식 인자, ByRef 중첩 체인, 고정 인자+ParamArray, 빈 ParamArray UBound 오류, 인덱스 프로퍼티, Let 없는 대입 오류 |
| EnumTypeLikeRandomizeTests.cs | 24 | 언어 | Enum/UDT/Like/Randomize 재현성 (Phase1~3) | 약 6: Enum 음수·16진·멤버 참조 값, Type 전방 참조·미지 필드 오류·기본값, Randomize 수열의 정확한 값(인터프리터와 수열 자체는 다름, 재현성만 검증) |
| StatementTests.cs | 21 | 언어 | For/Exit For/Select Case/Const (Phase1~2) | 약 5: 루프 안 Exit Sub, Select Case 행 변형 일부 |
| SampleCorpusTests.cs | 20 | 샘플 | 샘플 하네스 10/10 컴파일+동작, WinFormsCheck 10/10 WinForms 컴파일 | 0 (방식만 다름). 단, 폼 실기 동작은 Windows 확인 대기 |
| ControlPropertiesTests.cs | 18 | 폼 | 샘플이 일부 행사 (ListBox 추가/삭제, Timer 라벨 등), WinFormsCheck 컴파일 검증 | 약 15: ListBox/ComboBox/TextBox(SelStart 등)/CheckBox/OptionButton/Timer/ScrollBar/Frame 프로퍼티 의미론의 헤드리스 검증 없음 |
| PictureBoxTests.cs | 17 | 폼 | RGB/QBColor 런타임 존재, LoadPicture 없음 파일 53 런타임 존재 (케이스 없음) | 약 15: Line/Circle/PSet/Cls/CurrentX·Y/ScaleWidth·Height/AutoSize 등 그리기 의미론은 Windows 실기 영역 |
| DoLoopTests.cs | 14 | 언어 | Do While/Loop Until/While-Wend/Exit Do 일부 | 약 8: Do Until 전위, Do Loop While/Until 후위 변형, 즉시 Exit Do, 음수 조건 등 |
| ErrorHandlingTests.cs | 14 | 언어 | Phase2 14케이스로 거의 1:1 | 약 2: Err.Number 대입, 미정의 레이블 컴파일 오류 |
| FileIOTests.cs | 13 | 언어 | Phase2 8케이스: 쓰기/읽기/Append/Write-Input/FreeFile/존/EOF/53/62/Reset | 약 4: Print 세미콜론, 닫힌 파일 52, Close 전체, FreeFile 최저 미사용 번호 |
| M6Phase1Tests.cs | 13 | 언어 | WithEvents/ByRef 이벤트, 모듈 변수, 변수 파일 번호 | 약 6: 표준 모듈 Event/WithEvents, .bas의 Attribute 문장, Call Sub() 빈 괄호, WithEvents 2개 순서, 핸들러 없음 |
| WithWhileEraseTests.cs | 13 | 언어 | With/While/Erase/ReDim Preserve (Phase2) | 약 6: 중첩 With, With 없는 멤버 오류 91, Erase 비배열 오류, ReDim Preserve 축소, 차원 변경 오류 9, 고정 배열 ReDim 오류 10 |
| BridgeTrimRootsTests.cs | 12 | 인터프리터 전용 | 해당 없음 (AOT 트림 디스크립터용; 컴파일러는 직접 호출이라 트림 목록 자체가 없음) | 0 |
| ArrayTests.cs | 10 | 언어 | 경계/ReDim/2차원/Array()/Erase/범위 오류 | 약 3: Option Base 1, 2차원 범위 밖 get/set, 미지정 크기 배열 |
| MenuTests.cs | 7 | 폼 | WinFormsCheck 컴파일 검증 | 약 7 (메서드 3개): Caption/Enabled/Checked/Visible 런타임, Click 디스패치 헤드리스 검증 없음 |
| OptionCompareTests.cs | 7 | 언어 | Text: =, <, InStr, Like, Select Case / Binary 기본 | 약 0~1: Binary InStr 기본값 명시 케이스 |
| MiscTests.cs | 4 | 언어 | Phase1 기본 케이스 | 0 |
| DataGridTests.cs | 13 | 폼 | WinForms 매핑 컴파일 수준 | 약 13: DataSource 바인딩/AddItem/RemoveItem/Text/오류 381 의미론 검증 없음 |

합계 525행 중, 언어·.NET 분류의 미커버 추정은 약 85행,
폼 분류의 헤드리스 미검증은 약 50행이다. 폼 분류는 "컴파일됨"과
"Windows에서 실제로 동작함"이 다르므로 Windows 체크리스트 확인이
별도로 필요하다.

## 의도적 차이 (인터프리터 스펙과 다르게 VB6를 따른 것)

- **실수 Mod**: 인터프리터는 `5.5 Mod 2 = 1.5` (실수 나머지).
  VB6는 Mod 피연산자를 먼저 정수로 반올림하므로 `5.5 Mod 2 = 0`
  (5.5→6). 컴파일러는 VB6를 따르며 `ModulusRoundingVb6` 케이스로
  고정했다. 인터프리터 쪽 행 6개는 이 지점에서 VB6와 다르다.
- **Power 근사값**: 인터프리터 행의 `3.5 ^ 2.5 = 22.9169`는 근사
  오차이며 실제값은 22.9177…이다. 케이스는 실제값으로 검증한다.
- **InStr 3인자 비교형** `InStr("HELLO", "ell", 1)`: VB6 문법에는
  없지만 인터프리터가 지원하므로 컴파일러도 받아준다 (해롭지 않은
  확장).

## 알려진 갭 (케이스 없음, 이유 포함)

- Null 산술 전파: `Null + 1`, `Null * 2`, `Null / 2` 등은 VB6에서
  Null이지만 현재는 0으로 계산된다. 비교/논리/&/문자열 내장함수의
  Null 전파는 Phase3에서 구현·검증했다.
- 타입 변수에 Null 대입: VB6 오류 94(Invalid use of Null)여야 하나
  현재는 0/""/False로 강제 변환된다.
- `Select Case Null`의 Case 매칭, `IsMissing`, `Mid` 문장형 대입
  (`Mid(s, 1, 2) = "x"`), `Len(UDT)`, Format의 Currency 등
  로케일 의존 이름 형식, Variant 안 Integer 리터럴의 서브타입
  보존(`Dim v As Variant: v = 5`의 VarType은 3으로 나옴, VB6는 2).
- 폼/컨트롤 의미론 전반 (위 표의 폼 분류): 헤드리스 검증이 없고
  Windows 실기 확인이 남아 있다.

## 다음 tranche 제안 (우선순위)

1. 언어 갭 중 행 수 큰 것: DotNet 직접 호출 나머지(약 18행),
   클래스 나머지(약 12행), Params/Property 나머지(약 12행).
2. Null 산술 전파 + 오류 94 (실제 VB6 프로젝트에서 자주 밟는 지점).
3. 폼 컨트롤 헤드리스 의미론 케이스 (ControlProperties/Menu/DataGrid)
   또는 Windows 체크리스트 실기 확인으로 대체 선언.
