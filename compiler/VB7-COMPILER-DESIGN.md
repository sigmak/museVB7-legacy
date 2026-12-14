# VB7 재설계 — 컴파일러 방식 (PascalABC.NET 방식)

작성일: 2026-12-12
상태: 설계 + PoC 완료 (`compiler-poc/`). 기존 인터프리터는 그대로 두고,
이 방식은 병행(additive)으로 진행한다. 전환 여부는 사용자가 결정한다.

최종 목표는 변하지 않는다: **VB6 기능을 일반적으로 지원하고, VB6 코드가
.NET을 쓸 수 있게 한다.** Windows 전용, Visual Studio 2026 Community,
.NET 10.

---

## 1. 왜 인터프리터 방식은 exe 만들기가 복잡해졌나

PascalABC.NET이 심플한 이유는 구조가 정반대이기 때문이다.

| | PascalABC.NET | 현재 VB7 (인터프리터 포크) |
|---|---|---|
| 방식 | 진짜 컴파일러: Pascal → IL | 인터프리터: 실행할 때마다 VB6 코드를 해석 |
| exe 내용 | 컴파일된 내 코드만 | 인터프리터 전체 + 내 프로젝트(zip을 `.dll`로 위장) |
| 런타임 | PC에 깔린 .NET을 공유 | exe에 번들 (self-contained/AOT) |
| 화면 | Windows 기본 UI (WinForms) | Avalonia + SkiaSharp (크로스플랫폼, 네이티브 dll 동반) |
| exe 크기 | 수십~수백 KB | 약 35 MiB (AOT), 단일 파일 no-AOT 약 87 MiB |
| Make 과정 | 컴파일 한 번 | Standalone 런타임 퍼블리시 → 복사 → 트리밍 보존 목록 관리 |

즉 .NET이 개입해서 나빠진 게 아니다. **.NET을 쓰는 방식**이 반대였다.
원본 BAndysc/AvaloniaVisualBasic6는 "VB6 IDE를 Avalonia로 재현한
장난감 프로젝트"라서 인터프리터 + 크로스플랫폼 UI가 목적에 맞았지만,
"VB6 문법으로 C#처럼 exe를 만드는 도구"라는 우리 목표와는 구조가
어긋난다. M7에서 AOT와 IDE 자동 처리로 증상을 줄였지만, 근본 구조
(인터프리터 번들)는 그대로다.

## 2. 목표 구조

```
VB6 소스 (.vbp / .frm / .bas / .cls)
  │
  ├─ .frm 디자이너 부분 ──► 폼/컨트롤 모델 ──► WinForms 초기화 코드 생성
  │
  └─ 코드 부분 ──► 기존 ANTLR VB6 파서 (재사용)
                     │
                     ▼
                   AST + 의미 분석 (타입, 심볼, 변환 규칙)
                     │
                     ▼
                   C# 코드 생성
                     │
                     ▼
                   Roslyn 컴파일 ──► 프레임워크 종속 exe
                                      (작다. .NET 10 런타임이 깔린 PC에서 실행)
                                      + VB7.Runtime.dll (작은 런타임 라이브러리)
                                      + WinForms (Windows 기본 UI)
```

핵심 결정:

1. **C#을 중간 언어로 쓴다.** IL을 직접 만들지 않는다. Roslyn이
   최적화, 디버그 정보, 오류 진단을 다 해준다. 생성된 C#를 사용자가
   볼 수 있는 것도 장점이다 (PascalABC가 IL을 직접 만드는 것과 다른
   선택이지만, 우리 규모에서는 C# 경유가 훨씬 싸고 안전하다).
2. **프레임워크 종속이 기본이다.** exe는 apphost + 내 dll이라 수백 KB
   수준이다. .NET 10 런타임(Desktop Runtime)이 깔린 PC에서 바로 돈다.
   단일 파일/self-contained/AOT는 나중에 선택 옵션으로 붙인다
   (컴파일된 코드라 트리밍 문제도 인터프리터 때보다 훨씬 적다).
3. **화면은 WinForms다.** Windows 전용이므로 Avalonia/Skia 무게가
   필요 없다. VB6 컨트롤과 WinForms 컨트롤은 대응이 자연스럽다(§5).
4. **작은 런타임 라이브러리 `VB7.Runtime.dll`을 둔다.** C#에 1:1로
   대응하지 않는 VB6 의미(내장 함수, `Err`, 파일 입출력, `Variant`,
   날짜, `Format` 등)만 담는다. PascalABC의 런타임 라이브러리와 같은
   역할이다. 목표 크기 수백 KB 이내.

## 3. 기존 자산이 어떻게 이어지나

| 기존 자산 | 재설계에서의 역할 |
|---|---|
| ANTLR 문법 `VB6.g4` + 생성 파서 (`fork/AvaloniaVisualBasic.Runtime/Interpreter/Grammar/`) | **그대로 재사용.** PoC가 링크 참조로 이미 그렇게 한다. 파서는 방식과 무관하다. |
| 인터프리터 의미 (M2~M6에서 구현한 언어 동작) | **코드 생성 규칙의 명세.** "이 VB6 문장은 이렇게 동작해야 한다"가 이미 코드와 테스트로 확정돼 있다. |
| 테스트 522개 | **적합성(conformance) 명세.** §6의 방식으로 컴파일러 출력과 대조한다. |
| 샘플 10개 (`fork/examples/`) | 단계별 수용 기준. 각 단계에서 샘플이 컴파일되어 도는지 확인한다. |
| DotNet 다리 (`DotNet.Call` 등) | **대부분 불필요해진다.** 컴파일된 C#가 .NET을 직접 쓰기 때문이다. §4 참조. |
| Avalonia IDE/디자이너 | 당분간 유지. 최종적으로 디자이너는 WinForms 기반으로 교체하거나, IDE는 유지하고 Make만 컴파일러로 바꾸는 중간 단계도 가능하다(§7). |
| 인터프리터 자체 | 패리티(parity) 도달 전까지 **기준 구현(reference)이자 폴백**으로 유지. 삭제하지 않는다. |

## 4. VB6 코드에서 .NET 쓰기 — 다리는 어떻게 되나

컴파일 방식에서는 .NET 호출이 그냥 C# 호출로 생성되므로, 리플렉션
다리와 트리밍 보존 목록 문제가 사라진다. VB6 쪽 문법은 가장 작은
형태로 정한다:

- **기존 `DotNet.Call("System.IO.File", "ReadAllText", path)` 형태는
  그대로 받는다.** 코드 생성기가 문자열 리터럴 타입 이름을 컴파일
  시점에 풀어서 `System.IO.File.ReadAllText(path)` 같은 직접 호출로
  바꾼다. 이미 쓴 코드와 샘플이 그대로 컴파일된다.
- `DotNet.New`/`Invoke`/`CallGeneric`/`HttpGet`/`HttpPost`/JSON도 같은
  방식으로 직접 호출 또는 런타임 라이브러리 호출로 바꾼다.
- 타입 이름을 변수로 조립하는 경우(컴파일 시점에 모르는 경우)만
  런타임 라이브러리의 리플렉션 폴백을 쓴다. 이건 예외 경로다.
- 나중에 원하면 `Imports System.IO` 같은 선언을 추가해
  `File.ReadAllText(...)`처럼 짧게 쓰는 문법을 얹을 수 있다.
  단, VB6 문법에 없는 새 키워드는 최소로 유지한다.

이렇게 하면 M4~M7에서 만든 다리 작업이 버려지는 게 아니라,
"컴파일 시점 이름 풀이"라는 더 좋은 형태로 승격된다.

## 5. 폼/컨트롤 매핑 (VB6 → WinForms)

| VB6 | WinForms | 비고 |
|---|---|---|
| Form | `Form` | `Caption`→`Text`, `ClientWidth/Height` twips→픽셀 |
| Label | `Label` | `Caption`→`Text` |
| TextBox | `TextBox` | `MultiLine`, `MaxLength`, `PasswordChar`, `SelStart` 등 대응 |
| CommandButton | `Button` | `Caption`→`Text`, `Default`→`AcceptButton`, `Cancel`→`CancelButton` |
| CheckBox | `CheckBox` | `Value` 0/1/2 ↔ `CheckState` |
| OptionButton | `RadioButton` | 그룹은 Frame/컨테이너 단위 |
| ComboBox | `ComboBox` | `AddItem`→`Items.Add`, `ListIndex`, `Text` |
| ListBox | `ListBox` | `List(i)`→`Items[i]`, `ListCount` |
| Frame | `GroupBox` | `Caption`→`Text` |
| PictureBox | `PictureBox` + `Graphics` | `Line/Circle/PSet`은 런타임 라이브러리의 그리기 도우미로 |
| Timer | `Timer` | `Interval`, `Timer` 이벤트 |
| HScrollBar/VScrollBar | `HScrollBar`/`VScrollBar` | `Min/Max/SmallChange/LargeChange` |
| Menu | `MenuStrip`/`ToolStripMenuItem` | `Click`, `Checked`, `Enabled` |
| DataGrid | `DataGridView` | 배열 바인딩은 런타임 도우미 |
| Shape/Line (장식) | 런타임 라이브러리의 커스텀 컨트롤 | WinForms에 직접 대응 없음 |

- **좌표**: VB6 twips → 픽셀은 96 DPI 기준 ÷15. DPI 인식은 WinForms
  기본(`PerMonitorV2`)을 따른다. `ScaleMode`가 twips가 아닌 폼은
  단계 후반에 다룬다.
- **이벤트**: `<Control>_Click` → `control.Click += ...`,
  `Form_Load` → `Load`, `Form_Unload` → `FormClosing`,
  `Timer1_Timer` → `Tick` 등 이름 규칙으로 연결한다.
- **`.frm` 파싱**: 디자이너 부분(`Begin ... End`)은 기존 포크의 폼
  역직렬화 지식을 재사용한다. PoC는 단순 속성 목록 파서로 시작했다.
- **컨트롤 배열**: WinForms에 없으므로 배열 필드 + 인덱스 이벤트
  핸들러로 생성한다 (후반 단계).

## 6. 언어 의미 → 코드 생성 규칙 (요지)

인터프리터가 확정한 의미를 생성 규칙으로 옮긴다. 대표적인 것:

- 타입: `Integer`→`short`(16비트, 오버플로 검사), `Long`→`int`,
  `Single`→`float`, `Double`→`double`, `String`→`string`(기본값 `""`),
  `Boolean`→`bool`, `Date`→`DateTime`(0 = 1899-12-30), `Variant`→
  런타임 라이브러리의 `VbVariant` 구조체, `Currency`→`decimal` 기반.
- 대입/인자 전달 시 VB6 변환 규칙(반올림, 문자열↔숫자)을 의미
  분석이 판단해 명시적 변환 코드를 넣는다. PoC에서 `Len` 결과를
  `Integer` 변수에 넣을 때 `(short)(...)` 캐스트를 넣은 것이 그 예다.
- `ByRef`(기본값)는 C# `ref`로, `ByVal`은 값으로. `ParamArray`는
  `params object[]` 계열로.
- `On Error GoTo`/`Resume`/`Err`는 런타임 라이브러리의 오류 상태 +
  생성된 `try/catch`와 레이블 점프로 구현한다. (가장 까다로운 부분 중
  하나. 단계 계획에서 별도 단계로 잡는다.)
- 파일 입출력(`Open/Print #/Input #`)은 런타임 라이브러리 호출로.
- `Enum`→C# `enum`, `Type`(UDT)→`struct`, 클래스 모듈→C# `class`,
  `Implements`→C# 인터페이스, `Event/RaiseEvent/WithEvents`→C#
  이벤트. M6에서 만든 의미가 그대로 대응한다.
- 내장 함수 38개+는 런타임 라이브러리 `VB` 정적 클래스로. PoC에
  `Len/Trim/UCase/LCase/Val/CStr/MsgBox`가 이미 들어 있다.

**적합성 검증 방식**: 테스트 522개 중 언어 테스트는 "VB6 조각 →
기대 결과" 형태다. 같은 조각을 컴파일러로 컴파일해 실행한 결과와
대조하는 하네스를 만든다. 인터프리터가 기준이고, 컴파일러가 거기에
맞춰 가는 구조다. 단계마다 통과율을 숫자로 보고한다.

## 7. 단계 계획과 수용 기준

| 단계 | 내용 | 수용 기준 |
|---|---|---|
| **M8-0 PoC** (완료) | 폼 1개(Label/TextBox/Button) + 콘솔 변형, ANTLR 재사용, Roslyn 컴파일, WinForms win-x64 퍼블리시 | 콘솔 실행 출력 정확, WinForms exe 크기 측정 (§8) |
| M8-1 언어 코어 | 변수/타입/변환, 연산자, `If/Select/For/Do/While`, Sub/Function, `ByRef/ByVal/ParamArray`, 배열, 내장 함수 전체를 런타임 라이브러리로 | 언어 테스트 적합성 하네스 통과율 보고, 샘플 08(배열/정렬) 컴파일·실행 |
| M8-2 오류/파일 | `On Error/Err/Resume`, 파일 입출력, `Const/Enum/Type/Like/Option Compare` | 샘플 02(메모장), 09(오류 처리) 컴파일·실행 |
| M8-3 폼/컨트롤 | §5 매핑 전체, 이벤트, 메뉴, PictureBox 그리기, DataGrid | 샘플 01,03,04,10 컴파일, Windows에서 실행 확인 |
| M8-4 클래스/.NET | 클래스 모듈, `Implements`, 이벤트, `DotNet.*` 직접 호출 생성 | 샘플 05,06,07 컴파일·실행 |
| M8-5 IDE 통합 | IDE의 Make가 컴파일러를 호출. 디자이너는 일단 기존 것 유지 가능 | IDE에서 Make 한 번으로 작은 exe 생성, Standalone 런타임 개념 제거 |
| M8-6 배포 옵션 | 단일 파일/self-contained/AOT 선택지, 릴리스 패키지 | 옵션별 크기 측정표 |

솔직한 작업량/위험:

- M8-1~M8-4는 지금까지 M2~M6에 쓴 만큼의 작업이 다시 든다. 다만
  의미가 이미 확정돼 있고 테스트가 있어서, "무엇을 만들어야 하는지"
  모르는 위험은 없다. 남은 위험은 구현량이다.
- `On Error GoTo`+`Resume`과 `Variant` 연산, 컨트롤 배열이 가장
  까다롭다. 그래서 단계를 나눠 뒀다.
- WinForms 디자이너를 새로 만드는 건 M8-5 이후의 별도 결정이다.
  IDE 자체(Avalonia)를 유지한 채 Make만 바꾸면, 사용자는 지금 IDE에서
  작은 exe를 얻는다. 디자이너 교체는 그다음 문제다.
- 인터프리터는 패리티 전까지 유지한다. 컴파일러가 못 다루는 프로젝트는
  기존 방식으로 만들 수 있다.

## 8. PoC 결과 (2026-12-12, Linux VM)

`compiler-poc/` 참조. `./run-poc.sh`로 재현된다.

- 콘솔 변형 (`samples/HelloConsole.bas`): VB6 → C# 생성 → Roslyn
  컴파일 → 실행 출력 정확.
  ```
  안녕하세요, VB7님! 길이=3
  완료
  ```
  `HelloConsole.dll` **3,072 bytes** (프레임워크 종속).
- WinForms 변형 (`samples/HelloForm.frm`): Label/TextBox/CommandButton,
  `Form_Load`, `cmdGreet_Click`, `Dim/If/&/Len/Trim/UCase/MsgBox`.
  Linux에서는 실행 불가라 `EnableWindowsTargeting=true`로 win-x64
  프레임워크 종속 퍼블리시해 컴파일과 크기만 확인했다.
  - `HelloForm.exe` (apphost) **162,304 bytes**
  - `HelloForm.dll` **6,656 bytes**
  - 합쳐서 약 169 KB. 기존 인터프리터 AOT exe 약 35 MiB의
    **약 0.5%** 수준이다.
- 생성된 C#는 `compiler-poc/out/`에 남겨 뒀다. 사람이 읽을 수 있는
  코드가 나오는지 직접 확인할 수 있다.
- 기존 포크는 건드리지 않았다 (파서는 링크 참조만).

PoC의 의도적 제한: 문장/타입 부분집합만 지원하고, 범위 밖은 조용히
틀리게 생성하지 않고 오류를 낸다. 의미 분석 없이 토큰 수준 변환 +
선언 타입 추적만 한다. 실제 컴파일러는 AST + 의미 모델 위에서
생성한다.

## 9. 배포 기대치

- 기본(프레임워크 종속): exe+dll 수백 KB, .NET 10 Desktop Runtime
  필요. PascalABC.NET과 같은 방식이다.
- 단일 파일 프레임워크 종속: 파일 하나로 수백 KB~1 MB대.
- self-contained: 런타임 포함 수십 MB. 꼭 필요할 때만.
- AOT: 컴파일된 코드라 인터프리터 때보다 트리밍이 쉽지만, WinForms
  AOT 지원 범위는 그때 가서 측정한다. 기본값으로 삼지 않는다.
