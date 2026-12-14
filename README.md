# museVB7 — VB7

VB6 문법에 .NET을 지원하는 쉽고 가볍고 빠른 개발 도구.
VB.NET이 아니라, VB6 코드가 .NET을 쓸 수 있게 하는 것이 목표다.

현재 버전: **v0.2.0** (컴파일러 방식, 로드맵 5단계 완료)

## 프로젝트

본체는 **`compiler/`** 하나다. Visual Studio 2026에서
**`compiler/VB7.slnx`**를 열고 `VB7.IDE`를 시작 프로젝트로 실행한다.

```
compiler/                 VB7 컴파일러 + 디자이너 + 통합 IDE (본체)
  VB7.slnx                솔루션 (Visual Studio 2026)
  src/VB7.Runtime/        런타임 라이브러리 (내장 함수, Err, 파일 입출력)
  src/VB7.WinForms/       WinForms 래퍼 (VB6 컨트롤 이름/속성)
  src/VB7.Compiler.Core/  파서 → AST → 코드 생성 → Roslyn
  src/vb7c/               커맨드 라인 컴파일러 (.bas/.cls/.frm/.vbp)
  src/VB7.Designer/       폼 디자이너
  src/VB7.IDE/            통합 IDE (프로젝트 탐색기, 코드 편집기, Make)
  VB7-ROADMAP.md          로드맵 (1 컴파일러 → 2 완성 → 3 디자이너 → 4 IDE → 5 배포)
  VB7-COMPILER-DESIGN.md  컴파일러 설계 문서
  DEPLOYMENT.md           배포 옵션과 크기표
  WINDOWS-CHECKLIST.md    Windows 검증 체크리스트
examples/                 샘플 프로젝트 10개
```

자세한 사용법과 현재 상태는 `compiler/README.md` 참조.

## VB7이란

- VB6 호환: `.frm` / `.vbp` / `.bas` / `.cls` 프로젝트 형식과 VB6 언어
  의미(`On Error`/`Resume`, `ByRef` 기본, `Variant`, 컨트롤 속성 등)를
  그대로 지원한다.
- .NET 지원: VB6 코드에서 .NET을 직접 쓴다. `DotNet.Call("System.IO.File", ...)`
  같은 호출은 컴파일할 때 직접 C# 호출로 바뀐다(리플렉션 없음).
- 가벼움: VB6 → C# 코드 생성 → Roslyn 컴파일. 만든 프로그램은
  프레임워크 종속으로 약 264KB다.
- 현대적인 도구: 폼 디자이너와 IDE는 VB6 복제가 아니라 델파이식
  컴포넌트 팔레트와 Object Inspector를 갖춘 현대적인 형태다.
- 외부 컨트롤: 참조로 추가한 .NET 커스텀 컨트롤과 OCX(ActiveX)를
  원래 기능 그대로 쓴다. 32비트 OCX는 win-x86 IDE/exe로 동작한다.

## 시작하기 (Windows)

.NET 10 SDK와 Visual Studio 2026 Community가 필요하다.

```
git clone https://github.com/sigmak/museVB7.git
cd museVB7\compiler
dotnet publish src/VB7.IDE -c Release -r win-x64 --self-contained false
```

퍼블리시 폴더의 `VB7.IDE.exe`를 실행하면 새 프로젝트부터
디자인, 코드, Make, 실행까지 명령줄 없이 할 수 있다.
만든 프로그램 실행에는 .NET 10 Desktop Runtime이 필요하다
(self-contained 배포는 필요 없음).

## 배경

[AvaloniaVisualBasic6](https://github.com/BAndysc/AvaloniaVisualBasic6)에서
출발해 VB6 언어와 .NET 지원을 넓혔다(v0.1, 인터프리터 방식, 테스트 522개).
만든 exe가 무거운 문제를 해결하기 위해 컴파일러 방식으로 다시
설계했고(v0.2.0), 기존 파서와 테스트가 명세 역할을 한다.
v0.1 인터프리터 프로젝트는 2026-12-14에 저장소에서 정리했다
(Git 히스토리에 남아 있다).
Visual Basic 이름과 아이콘 등의 권리는 Microsoft에 있다.
