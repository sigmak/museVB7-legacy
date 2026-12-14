# OCX 컨테이너 계약 체크리스트 (2026-12-14)

VB6/VS/SharpDevelop가 OCX마다 따로 대응하지 않는 이유는 컨테이너
계약(ActiveX container contract)을 한 번 완성해 두기 때문이다.
이 문서는 그 계약 전체와 VB7의 상태를 기록한다. 개별 OCX 오류는
이 표의 어느 조각이 빠졌는가로 진단한다.

상태: ✅ 구현+헤드리스 검사 / 🟡 구현, Windows 실기 확인 필요 /
⚠️ 부분 구현·문서화된 한계

| # | 계약 항목 | 이전 | 이후 | 구현 위치 |
|---|---|---|---|---|
| 1 | 활성화/라이선스: AxHost, IClassFactory2 라이선스 키, CLSID 해석, 비트수, 레지스트리 뷰 | ✅ | ✅ | `VbAxHost`, `AxActivation`, `AxHosting` |
| 2 | 호출: AxImp 호환 조기 바인딩 인터롭 생성 (DispId, MarshalAs BStr/SafeArray/Currency/Date/Variant, ByRef, optional) | ❌ 늦은 바인딩+수동 마샬링만 | 🟡 인터롭 인터페이스 생성+컴파일 검사, facade는 늦은 바인딩 폴백 유지 | `InteropGenerator` (신규), `TypeLibModel.DefaultInterfaceId` |
| 3 | 영속성: 상태 블롭 우선 (IPersistStreamInit/Stream/PropertyBag → .frx OleObjectBlob), .frm 스칼라는 스냅샷 diff만 | 🟡 과잉 동기화 버그 수정됨 | ✅ 블롭 우선 + diff 스칼라, 대량 동기화 없음 | `OcxPropertySync`, `DesignCanvas.SyncOcxFromLive` |
| 4 | Extender 속성: Left/Top/Width/Height/Visible/Enabled/TabIndex/TabStop/Tag/Name/Index/Container/Parent/ToolTipText/HelpContextID/DragMode/DragIcon/Dock/Anchor | ✅ | ✅ | `AxExtender` 단일 라우팅 표 |
| 5 | Ambient 속성: UserMode/LocaleId/DisplayName/BackColor/ForeColor/Font/SupportsMnemonics/MessageReflect | 🟡 dispid 표 오류, UserMode 디자이너에서 True, Font/Mnemonics/MessageReflect 없음 | 🟡 표 정정(-701…-732), design site 설치로 UserMode=False, Font/부모 동기화, LocaleId 기본=현재 문화 | `VbAxHost.VbAxSiteContract`, `DesignCanvas` |
| 6 | 동사/속성 페이지: EnumVerbs/DoVerb(실제 client site), ISpecifyPropertyPages, 디자인 중 이벤트 freeze | 🟡 동사 사이트 null, -7 동사 누락 | 🟡 실제 사이트+rect, -7 자체 디자이너 우선, freeze ref-count 스코프 | `VbAxHost.ExecuteOcxVerb`, `OcxVerbs` |
| 7 | Site 인터페이스: IOleClientSite/IOleInPlaceSite/IOleControlSite/ISimpleFrameSite (AxHost 내부), IPropertyNotifySink, IAdviseSink | ❌ notify advise 없음, 이벤트 sink가 notify 포인트까지 advise | 🟡 전용 notify sink(OnChanged→dirty+인스펙터, OnRequestEdit 허용), IAdviseSink, 포인트 분리 | `VbAxHost`, `DesignerSession.ClassifyOcxNotify` |
| 8 | 이벤트: connection point, 전 source 인터페이스, ByRef Cancel | ✅ | ✅ notify 포인트 제외로 안전화 | `VbAxHost.AxEventSink` |
| 9 | 디자인 타임: 마우스+커서 소유(기하학적 영역, WM_SETCURSOR 포함), 선택/이동, 드래그/크기 조절, 우클릭 메뉴, 클립보드, 잠금. 내부 조작은 런타임 전용, 내부 디자이너는 동사/속성 페이지로만 진입 | 🟡 HWND 부모 관계만으로 소유자 판정, WM_SETCURSOR 미가로채기 → OCX마다 십자 커서/드래그 상이 | 🟡 영역 전체 디자이너 소유, 이동 십자 통일(선택 여부 무관), 헤드리스 행렬 검사 | `DesignCanvas`, `CanvasMouseRouting` |
| 10 | 오류 격리: OCX 실패가 IDE를 죽이거나 조용히 플레이스홀더로 교체하지 않음, 구체 진단 | ✅ | ✅ notify/ambient 실패도 진단만 | `OcxDiagnostic`, `AxHosting.Decide` |

## 호출 방식 (2번) 상세

- 생성 위치: `VB7.ActiveX.Generated.<Library>.Interop` 네임스페이스,
  facade와 같은 생성 파일에 함께 emit된다.
- 기본 인터페이스: `[ComImport, Guid(DefaultInterfaceId),
  InterfaceType(InterfaceIsIDispatch)]`, 멤버마다 `[DispId]`.
- 정확한 COM 너비: I2→short, R4→float, UI4→uint(OLE_COLOR),
  BSTR→string/BStr, CY→decimal/Currency, DATE→DateTime,
  VARIANT→object/Struct, SAFEARRAY→타입 배열+SafeArraySubType.
- 인덱스 속성은 get_/set_, putref는 set_<Name>Ref, 쓰기 전용은
  setter만. 이벤트 인터페이스도 같은 형태로 생성(ByRef Cancel 유지).
- optional: 타입 라이브러리 기본값이 상수면 C# 기본값, 아니면
  `[Optional] object` + `Type.Missing`으로 생략.
- IID를 모르면(옛 헬퍼 JSON) 해당 인터페이스를 건너뛰고 주석을
  남긴다. Guid.Empty를 emit하지 않는다.
- facade의 늦은 바인딩 경로는 폴백으로 유지한다. 조기 바인딩
  인터페이스로의 전면 전환은 Windows에서 실제 OCX 캐스트/이벤트
  sink가 확인된 뒤 단계적으로 한다.

## 남은 진짜 한계

- COM 실동작(활성화, advise, freeze, 조기 바인딩 캐스트)은
  Linux에서 실행 불가 — Windows + 실제 OCX 확인 필요.
- Ambient 답변 자체는 AxHost 소유라 override 불가.
  SupportsMnemonics는 QuickActivate 플래그로만 주장된다.
- unknown/hidden dispid 변경은 dirty 표시만 되고 모델로 읽어오지
  못한다(다음 dialog 블롭 동기화가 캡처).
- OCX 레코드(UDT) VT_RECORD 마샬링 미지원, open generic 컨트롤
  배치 불가, 비트수(32비트 OCX는 win-x86 IDE/exe).
- facade 속성이 같은 라이브러리 helper coclass 타입이면 코드가
  그 coclass도 참조해야 wrapper가 emit된다.
