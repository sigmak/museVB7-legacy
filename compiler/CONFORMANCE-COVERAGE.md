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
- 컴파일러 적합성 케이스: **254개** (Phase1 38 + Phase2 70 + Phase3 58 +
  Phase4 88, tranche 2),
  `tests/VB7.Conformance/`에서 VB6 스니펫을 컴파일·실행해 출력 비교.
- **1:1 등가가 아니다.** 적합성 케이스 1개가 인터프리터 행 여러 개를
  묶는다 (예: `ImpBoolTable` 1케이스 = 인터프리터 9행, Phase3 전체
  58케이스에 `Debug.Print` 단언 330여 개, Phase4 88케이스도 행
  묶음 방식). 반대로 인터프리터 행 중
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
| DotNetBridgeTests.cs | 33 | .NET | Phase2 11케이스 + Phase4 17케이스: 오버로드 선택(Abs/Max), String.Join VB 배열→params, Capacity 프로퍼티 쓰기, JSON 스칼라, HTTP 연결 거부 440·Content-Type, 없는 파일 53, TryParse False 시 out 0·배열 원소 out·리터럴 out 폐기·Call 문장형, Interlocked ref, Dictionary.TryGetValue 직접 멤버+없는 키, CallGeneric ToArray/Array.Empty/JSON | 0행 (단, 금지 타입 429·미지 멤버 438·CallGeneric 인자 수 오류는 아래 "의도적 차이"대로 리터럴 이름 기준 컴파일 오류) |
| M6Phase2Tests.cs (클래스) | 33 | 언어 | Phase2 9케이스 + Phase4 18케이스: Public 변수 멤버, Private 필드/메서드 외부 접근 438 컴파일 오류·내부 호출, Nothing 멤버 91, Is 동일 인스턴스, With 인스턴스/With New, 인덱스 프로퍼티, 클래스 반환 함수, 클래스 인자 메서드, 미지 메서드 438·Sub 값 사용·미지 클래스 New 컴파일 오류, 모듈 레벨 Dim As New, 클래스 변수 경유 Implements, Implements 멤버 누락 컴파일 오류, 구독자 없음·WithEvents 재지정 구독 해제, WithEvents As New 컴파일 오류 | 0행 |
| ParamsPropertyTests.cs | 28 | 언어 | Phase1~2 + Phase4 13케이스: 맨이름 0인자 함수, Exit Function, 미지정 반환 기본값, 로컬 누수 컴파일 오류, Sub/Function 호출형, Optional 기본값 없음, 인자 수 오류·Sub 값 사용 컴파일 오류, ByRef 식 인자·중첩 체인, 고정 인자+ParamArray, 모듈 프로퍼티 Get/Let/인덱스/Set, Let 없는 대입 컴파일 오류 | 0행 (빈 ParamArray의 UBound 의미는 아래 "의도적 차이") |
| EnumTypeLikeRandomizeTests.cs | 24 | 언어 | Phase1~3 + Phase4: Enum 음수·16진·멤버 참조 값·Dim 타입·식 사용, Type String/Boolean 필드·기본값·인스턴스 분리·With·전방 참조·미지 필드 컴파일 오류, Like 무매칭·대소문자·Null 전파·Option Compare Text, Randomize 재현성 | Randomize 수열의 정확한 값은 인터프리터(.NET `Random(seed)`)와 다를 수 있어 재현성·범위만 검증 (의도적 차이) |
| StatementTests.cs | 21 | 언어 | Phase1~2 + Phase4: For Step 음수/2·0회 반복·종료값, 루프 안 Exit Sub, Select Case 전 행 변형(목록/범위/Is/Else 우선순위), Const 식·로컬 Const | 0행 |
| SampleCorpusTests.cs | 20 | 샘플 | 샘플 하네스 10/10 컴파일+동작, WinFormsCheck 10/10 WinForms 컴파일 | 0 (방식만 다름). 단, 폼 실기 동작은 Windows 확인 대기 |
| ControlPropertiesTests.cs | 18 | 폼 | 샘플이 일부 행사 (ListBox 추가/삭제, Timer 라벨 등), WinFormsCheck 컴파일 검증 | **Windows 실기 확인으로 대체 선언** (아래 폼 행 선언 참조): ListBox/ComboBox/TextBox(SelStart 등)/CheckBox/OptionButton/Timer/ScrollBar/Frame 프로퍼티 의미론은 실제 WinForms 컨트롤 위에서만 의미가 있어 헤드리스 케이스를 만들지 않는다 |
| PictureBoxTests.cs | 17 | 폼 | Phase4 `RgbQbColorLoadPicture`: RGB/QBColor 값, LoadPicture 없는 파일 53·빈 경로 Nothing 헤드리스 검증 | **Windows 실기 확인으로 대체 선언**: Line/Circle/PSet/Cls/CurrentX·Y/ScaleWidth·Height/AutoSize 등 그리기 의미론 |
| DoLoopTests.cs | 14 | 언어 | Phase4 전 변형: 전위/후위 While·Until, Exit Do 3형+즉시 Exit+중간 변경, 처음부터 거짓, 1회 실행, 음수 조건, 임계값 | `Continue Do` 1행은 VB6에 없는 인터프리터 확장이라 포팅하지 않음 (의도적 차이) |
| ErrorHandlingTests.cs | 14 | 언어 | Phase2 + Phase4: Err.Number 대입, 미정의 레이블 컴파일 오류까지 전 행 | 0행 |
| FileIOTests.cs | 13 | 언어 | Phase2 8케이스 + Phase4: Print 세미콜론, 닫힌 파일 52, Close 전체, FreeFile 최저 미사용 번호, Write Boolean/Date 왕복까지 전 행 | 0행 |
| M6Phase1Tests.cs | 13 | 언어 | Phase2 + Phase4: WithEvents 2개 핸들러 순서(클래스 이벤트 형태), 미선언 이벤트 컴파일 오류, Attribute 헤더 무시+Public/Private 모듈 변수, Call Sub()/멤버 빈 괄호, 변수 파일 번호 미정의 컴파일 오류·비정수 13 | 표준 모듈 Event 선언+존재하지 않는 클래스 WithEvents 형태는 인터프리터 합성 모델이라 실제 클래스 모듈 형태로 대체 검증 (의도적 차이) |
| WithWhileEraseTests.cs | 13 | 언어 | Phase2 + Phase4: 중첩 With(Debug), While 거짓/Exit Sub, Erase 비배열 13, ReDim Preserve 축소, 차원 변경 9, 고정 배열 ReDim 10까지 전 행 (With 없는 멤버는 컴파일 오류로 고정) | 0행 |
| BridgeTrimRootsTests.cs | 12 | 인터프리터 전용 | 해당 없음 (AOT 트림 디스크립터용; 컴파일러는 직접 호출이라 트림 목록 자체가 없음) | 0 |
| ArrayTests.cs | 10 | 언어 | Phase1~3 + Phase4: Option Base 1, 2차원 범위 밖 get/set 9, 명시 하한, 미지정 크기+타입 ReDim까지 전 행 | 0행 |
| MenuTests.cs | 7 | 폼 | WinFormsCheck 컴파일 검증 | **Windows 실기 확인으로 대체 선언**: Caption/Enabled/Checked/Visible 런타임, Click 디스패치 |
| OptionCompareTests.cs | 7 | 언어 | Text: =, <, InStr, Like, Select Case / Phase4 Binary 명시: <, >, InStr 기본값까지 전 행 | 0행 |
| MiscTests.cs | 4 | 언어 | Phase1 기본 케이스 | 0 |
| DataGridTests.cs | 13 | 폼 | WinForms 매핑 컴파일 수준 | **Windows 실기 확인으로 대체 선언**: DataSource 바인딩/AddItem/RemoveItem/Text/오류 381 의미론 |

합계 525행 중, 언어·.NET 분류의 미커버는 tranche 2(Phase4 88케이스)로
**0행**이 됐다 (아래 의도적 차이로 형태가 바뀐 행 포함). 폼 분류
약 50행은 아래 선언대로 Windows 실기 확인 영역이다.

## 폼 행 선언 (tranche 2)

폼 분류 행(ControlProperties 18, PictureBox 17, Menu 7, DataGrid 13,
합계 55행 중 헤드리스 미검증 약 50행)은 실제 WinForms 컨트롤의
동작·그리기·이벤트 디스패치가 본질이라, 헤드리스 스텁 위 케이스로는
"컴파일됨" 이상을 증명하지 못한다. 따라서 이 행들은 적합성 케이스로
포팅하지 않고 **Windows 실기 확인(`WINDOWS-CHECKLIST.md`)으로 대체
선언**한다. 예외로 순수 함수인 RGB/QBColor와 LoadPicture 오류 53은
Phase4 `RgbQbColorLoadPicture`로 헤드리스 검증했다. 폼 행의 컴파일
수준 검증은 WinFormsCheck(샘플 10/10 WinForms 컴파일, 전 컨트롤 합성
폼)와 DesignerCheck가 담당한다.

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
- **DotNet 리터럴 이름 오류 429/438**: 인터프리터는 금지 타입(429)·
  미지 멤버(438)·CallGeneric 타입 인자 수 오류(438)를 런타임
  `Err.Number`로 잡지만, 컴파일러는 리터럴 타입/멤버 이름을 직접
  호출로 낮추므로 같은 상황이 **컴파일 오류**다 (더 이른 실패).
  변수 이름 폴백 경로와 파일 없음 53·연결 거부 440은 런타임 오류
  그대로다.
- **빈 ParamArray**: 인터프리터는 미할당 배열이라 `UBound`가 오류
  9지만, VB6와 컴파일러는 할당된 빈 배열이라 `UBound = -1`이다.
  `HowMany()` 결과 0은 양쪽 같다.
- **할당된 빈 배열 vs 미할당 배열**: `Array.Empty` 반환·동적 배열
  Erase 후 등 할당된 빈 배열은 `UBound = -1`, 선언만 한 동적 배열은
  `UBound` 오류 9 (VB6와 동일).
- **`CStr(Null)` 등 명시 변환**: VB6 오류 94. 내부 연결(`Null & "x"`)
  과 `Debug.Print Null`의 빈 출력은 그대로다.
- **Randomize 수열**: 인터프리터는 .NET `Random(seed).NextDouble()`
  수열을 스펙으로 삼지만, 컴파일러 런타임 수열의 정확한 값은
  보장하지 않는다. 같은 시드 재현성과 [0,1) 범위만 검증한다.
- **`Continue Do`**: VB6에 없는 인터프리터 확장이라 포팅하지 않았다.
- **표준 모듈 Event 합성 모델**: 인터프리터 M6Phase1의 표준 모듈
  Event 선언 + 존재하지 않는 클래스 WithEvents 형태는 실제 VB6
  형태가 아니므로, 클래스 모듈 이벤트 + WithEvents 2개 핸들러
  순서로 대체 검증했다.

## 알려진 갭 (케이스 없음, 이유 포함)

- (해결됨, tranche 2) Null 산술 전파(`+ - * / \ Mod ^` 단항 `-`
  포함)와 타입 변수·타입 인자·명시 변환의 Null 오류 94를 구현하고
  Phase4 4케이스로 고정했다.
- `Select Case Null`의 Case 매칭, `IsMissing`, `Mid` 문장형 대입
  (`Mid(s, 1, 2) = "x"`), `Len(UDT)`, Format의 Currency 등
  로케일 의존 이름 형식, Variant 안 Integer 리터럴의 서브타입
  보존(`Dim v As Variant: v = 5`의 VarType은 3으로 나옴, VB6는 2).
- 폼/컨트롤 의미론 전반 (위 표의 폼 분류): 헤드리스 검증이 없고
  Windows 실기 확인이 남아 있다.

## 다음 단계

언어·.NET 행 포팅은 tranche 2로 완료됐다. 남은 것은 폼 행의
Windows 실기 확인(위 선언)과, 스펙 행에 없는 알려진 갭
(`Select Case Null`, `IsMissing`, `Mid` 문장형 대입, `Len(UDT)`,
Format 로케일 이름, Variant Integer 서브타입)뿐이다.
