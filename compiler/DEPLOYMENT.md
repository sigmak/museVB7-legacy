# VB7 배포 옵션 (로드맵 5단계)

버전: **v0.2.0** (컴파일러 기반 도구. 인터프리터 방식이 v0.1이었다.)
측정일: 2026-12-13 재측정 (최초 2026-12-12), .NET SDK 10.0.405, win-x64, Release.
아래 숫자는 전부 실제로 publish해서 잰 값이다. 추정치는 없다.

## 만든 프로그램 (샘플 01-Calculator 기준)

IDE의 Make 또는 `vb7c Calculator.vbp <출력폴더> --deploy <모드>`로
고른다. 프로젝트 속성 대화상자에서 고르면 `.vbp`에
`VB7Deploy=<모드>` 키로 저장된다 (기본값은 키를 쓰지 않는다).

| 모드 (`--deploy`) | 전체 크기 | 파일 수 | 받는 PC 조건 | 비고 |
|---|---:|---:|---|---|
| `framework` (기본) | 295,431 bytes | 6 | .NET 10 Desktop Runtime | Make가 가장 빠르다. SDK 불필요 |
| `single-file` | 305,078 bytes | 1 | .NET 10 Desktop Runtime | exe 하나만 전달하면 된다 |
| `self-contained` | 114,167,334 bytes | 220 | 없음 | 런타임 전체를 폴더로 동봉 |
| `self-contained-single-file` | 107,194,068 bytes | 1 | 없음 | 첫 실행 시 임시 폴더에 푼다 |
| `self-contained-compressed` | 49,182,628 bytes | 1 | 없음 | 압축 해제 때문에 첫 실행이 더 느리다 |
| 트리밍 / NativeAOT | — | — | — | **불가능** (아래 참조) |

기본 모드 6개 파일 구성: `Calculator.exe` 161,792 (apphost +
버전 리소스) + `Calculator.dll` 8,192 + `VB7.Runtime.dll`
58,368 + `VB7.WinForms.dll` 66,048 + `Calculator.deps.json` 820 +
`Calculator.runtimeconfig.json` 211. 이 6개가 실행에 필요한
전부다. 중간 산출물(생성된 `Calculator.cs`, 배포 publish 임시
프로젝트)은 프로젝트 옆 `obj/` 폴더에 들어가고, 출력 폴더
(`bin/`)에는 실행 파일만 남는다. 생성 코드를 출력 폴더에서
보고 싶으면 프로젝트 속성의 "Keep generated C#" 옵션을 켜거나
`vb7c --keep-generated`를 쓴다 (`.vbp`에 `VB7KeepGenerated=1`).

### 트리밍과 NativeAOT가 안 되는 이유

WinForms는 트리밍을 지원하지 않는다. SDK가 publish 자체를 막는다.
샘플 앱과 IDE 양쪽에서 같은 오류를 확인했다.

```
error NETSDK1175: Windows Forms is not supported or recommended
with trimming enabled.
```

NativeAOT도 트리밍을 전제하므로 같은 오류로 막힌다. 인터프리터
시절 AOT exe가 35MB였던 것과 비교하면, 프레임워크 종속 295KB가
이미 그보다 두 자릿수 작다. AOT의 이점(런타임 설치 불필요)은
self-contained 압축 단일 파일 49MB가 대신한다.

### 모드별 성격

- **framework (기본)**: 델파이/파스칼ABC.NET식 공유 런타임 모델.
  받는 PC에 .NET 10 Desktop Runtime이 있어야 한다. 빌드하는
  쪽도 SDK가 필요 없다 (vb7c가 Roslyn으로 직접 컴파일하고
  apphost를 패치한다).
- **single-file**: 크기는 거의 같은데 파일이 하나다. 전달이
  간편하다. 단, 빌드할 때 .NET 10 SDK가 필요하다 (vb7c가 임시
  SDK 프로젝트를 만들어 `dotnet publish`를 돌린다).
- **self-contained 계열**: 받는 PC에 아무것도 없어도 된다.
  대신 49–114MB다. 빌드할 때 SDK가 필요하다.

## IDE 자체

릴리스 패키지(`package-release.sh` / `.ps1`)는 프레임워크 종속
형태로 만든다. IDE 폴더 구성과 옵션별 크기:

| 형태 | 폴더 전체 | 파일 수 | 비고 |
|---|---:|---:|---|
| 프레임워크 종속 (릴리스 기본) | 11,224,979 bytes | 16 | .NET 10 Desktop Runtime 필요 |
| 단일 파일 (프레임워크 종속) | 11,342,272 bytes | 6 | exe 11,217,123 + vb7c/런타임 dll |
| self-contained | 125,095,728 bytes | 230 | 런타임 동봉 |
| self-contained 단일 파일 | 118,231,262 bytes | 6 | exe 118,106,113 + vb7c/런타임 dll |
| self-contained 압축 단일 파일 | 53,117,907 bytes | 6 | exe 52,992,758 + vb7c/런타임 dll |
| 트리밍 / NativeAOT | — | — | NETSDK1175로 불가 |

IDE가 11MB인 이유의 대부분은 Roslyn이다:
`Microsoft.CodeAnalysis.CSharp.dll` 6,697,768 +
`Microsoft.CodeAnalysis.dll` 3,029,800 = 9,727,568 bytes (전체의
87%). vb7c가 VB6→C#→IL 컴파일에 Roslyn을 쓰기 때문이다. 위성
(다국어) 리소스 폴더는 이미 제외돼 있고, 5단계에서 Release PDB
386,292 bytes를 제거해 폴더가 11,600,519 bytes/23개 파일에서
현재 11,224,979 bytes/16개 파일이 됐다 (배포 옵션 코드가 늘어난
것까지 포함). Roslyn 자체는 줄일 방법이 없다.
단일 파일 형태로 만들어도 vb7c와 VB7 런타임 dll은 exe 옆에
남는다 (vb7c가 별도 프로세스라서).

## 기본 배포 형태 결정 (사용자 몫)

로드맵 결정 지점이다. 현재 기본값은 **framework**다.

- 추천: 기본값은 framework 유지. 가장 작고(295KB) Make가
  빠르고, .NET 10 Desktop Runtime은 Windows Update/설치 한 번으로
  끝난다. 남에게 줄 때 런타임이 걱정되면 프로젝트 속성에서
  single-file(런타임 필요, 파일 하나)이나
  self-contained-compressed(49MB, 아무것도 필요 없음)로 바꾸면
  된다.
- 기본값을 single-file로 바꾸는 것도 합리적이다. 크기가 거의
  같고 전달이 파일 하나다. 단점은 Make에 SDK가 필요해진다는 것.
  IDE를 쓰는 PC에는 보통 SDK가 있지만, 런타임만 있는 PC에서는
  Make가 실패한다.

최종 결정은 사용자가 한다. 어느 쪽이든 프로젝트마다 바꿀 수 있다.

## ADODB 사용 시 크기

ADODB를 쓰는 프로젝트만 Make가 생성 publish 프로젝트에
Microsoft.Data.SqlClient 6.1.0 NuGet 패키지를 추가한다
(프레임워크 모드도 publish 경유). 측정 (2026-12-13,
samples/11-Database, framework, win-x64): 전체 6,242,406 bytes /
30파일. DB를 안 쓰는 프로그램은 종전 그대로 (약 295KB/6파일)다.
대상 PC에는 .NET 10 Desktop Runtime + 도달 가능한 MS-SQL
Server가 필요하다 (SqlClient dll은 bin에 함께 들어간다).
