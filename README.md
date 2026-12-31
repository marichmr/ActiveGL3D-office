# ActiveGL3D Office 추가 기능 (v44)

Office 문서 안에 살아 있는 3D 그래프를 넣는 ActiveX 대체 방안입니다.
1단계(문서 안 그래프 삽입·회전 확인)에 이어 축정보 표시와
프로퍼티 페이지를 추가했고, 3단계에서 9개 페이지 전부를 원본 항목대로 채웠습니다.

## v44 변경 (2026-12-31)

- **저장소 분리**: 이 패키지는 Office 추가 기능 전용이며
  GitHub 저장소 `marichmr/ActiveGL3D-office`에만 올립니다.
  게시 주소는 https://marichmr.github.io/ActiveGL3D-office/
  입니다. 웹 홍보 데모는 별도 저장소 `ActiveGL-WebDemo`
  (게시 주소 https://marichmr.github.io/ActiveGL-WebDemo/)로
  분리했으므로, 데모 zip을 이 저장소에 올리면 안 됩니다.
  데모가 덮어쓴 루트 `index.html`은 이 v44 내용물을 저장소
  루트에 다시 덮어쓰면 추가 기능 안내 페이지로 복원됩니다.
  (데모 파일 `demo.js`, `samples/`가 저장소에 남아 있어도
  추가 기능 동작에는 영향이 없지만, 지워 두는 편이 깨끗합니다.)
- 그래프 렌더러 `src/graph.js` 내용은 v43과 같습니다.
  매니페스트 1.0.44.0, graph.js?v=44.

## v43 변경 (2026-12-30)

- AxisConvert 오류 수정(DLL v39-fixed 1.0.38 동일 코어): wasm 코어 사본을 갱신했습니다. JS 렌더러 동작은 v42와 같습니다. 매니페스트 1.0.43.0, graph.js?v=43.

## v41 변경 (2026-12-30)

- XAxis NONE / Freq2Order / Order2Freq 동작 수정(DLL v36 동일): 변환 가능 여부를 페이로드 dataKind로 판단하고, 변환하면 Unit이 Hz/Order로 바뀌며 NONE으로 원래 범위와 단위가 복원됩니다. 매니페스트 1.0.41.0, graph.js?v=41.

## v40 변경 (2026-12-30)

XAxis 페이지 NONE / Freq2Order / Order2Freq가
실제로 동작합니다(DLL v35와 동일). Freq2Order는
Order = Hz x 60 / RPM, Order2Freq는
Hz = Order x RPM / 60으로 각 행(RPM)마다 정점
X를 변환하고, 전환 시 X축 범위는 Freq2Order는
Z 최소값, Order2Freq는 Z 최대값으로 변환되며
NONE으로 돌아가면 원래 범위가 복원됩니다.
NVHLab v93이 임베드 페이로드에 넣은
xAxisViewMode를 읽어 변환 상태로 열립니다.
매니페스트 1.0.40.0, graph.js?v=40.

## v39 변경 (2026-12-30)

2D/3D 속성창을 NVHLab과 같은 현대적 테마로 바꿨습니다.
흰색 페이지, 강조색(#0F6CBD) 탭·제목, 둥근 모서리와
그림자, 입력칸 포커스 강조를 적용했습니다. 헤더의
느낌표(!) 버튼을 누르면 도움말이 펼쳐져 현재 페이지
설명이 나오고, 컨트롤을 클릭하거나 포커스하면 그 항목
설명으로 바뀝니다. 다시 누르면 접힙니다.
매니페스트 1.0.39.0, graph.js?v=39.

## v38 변경 (2026-12-29)

2D/3D 화살표 키를 NVHLab과 통일했습니다. 좌우 = X축
커서(2D는 한 번에 화면 약 1픽셀 분량, 스펙트럼 1라인),
상하 = 3D에서는 Z축, 2D에서는 1샘플 정밀 이동
(위 +1, 아래 -1), Shift 또는 Ctrl = 10배.
매니페스트 1.0.38.0, graph.js?v=38.

## v37 변경 (2026-12-29)

임베드한 그래프의 커서 정보를 NVHLab처럼 그래프
오른쪽 스플릿 창에 표시합니다(이전에는 그래프 아래
한 줄 표시). 2D·3D 모두 Cursor 페이지의
Cursor Info. 체크와 정보 항목(Cursor Values /
Indices / Maximum / Minimum / Delta / Total),
ViewAllData(시리즈별 블록, 이름은 라인 색상),
CursorInfo Width를 따르며, 구분선을 드래그하면
폭이 바뀌고 저장됩니다. 아래 한 줄은 상태 안내만
남습니다. Excel·PowerPoint 개체와 Word 작업창
모두 적용됩니다.
매니페스트 1.0.37.0, graph.js?v=37.

## v36 변경 (2026-12-29)

워드/엑셀에 임베드한 2D 그래프의 속성창을 NVHLab
ActiveGL2D 속성창과 같은 7개 탭(Function|XAxis|
YAxis|Graph2D|Cursor|General|Color) 구성으로
교체했습니다. Function 페이지의 Coordinate /
Spectral Unit / Acoustic+jw Weighting /
DBReference와 Y축 Linear·Logarithmic·DB 변환이
실제로 동작합니다(NVHLab v71이 임베드한 원본 복소
샘플 기준; 기존 문서는 표시값을 크기로 변환).
시리즈별 라인 색상·스타일·그래프 타입·채우기,
축/그리드/커서/칼라테이블 설정도 반영됩니다.
매니페스트 1.0.36.0, graph.js?v=36.

## 업데이트하는 법

**`office-addin` 폴더를 통째로 덮어쓰면 됩니다.** 매니페스트와
서버 주소는 바뀌지 않았으므로 Excel에서 추가 기능을 다시
삽입하거나 카탈로그를 다시 등록할 필요가 없습니다. 덮어쓴 뒤
문서를 닫았다가 다시 열거나 추가 기능을 새로고침하면 반영됩니다.
축정보·속성창이 보이지 않으면 브라우저 캐시에 옛 `graph.js`가
남은 것이니, HTTPS 서버가 새 파일을 내주는지 확인하고
캐시를 지운 뒤 다시 열어 보세요.

## 구성

- `manifest-content.xml` — 콘텐츠 추가 기능. Excel·PowerPoint
  문서 안에 그래프 개체가 직접 들어갑니다. (Word는 콘텐츠
  추가 기능을 지원하지 않습니다.)
- `manifest-taskpane.xml` — 작업창 추가 기능. Word·Excel·
  PowerPoint에서 작업창에 그래프가 뜨고, 스냅샷 이미지를
  문서에 삽입할 수 있습니다.
- `src/content.html`, `src/taskpane.html` — 추가 기능 페이지.
- `src/graph.js` — WebGL2 렌더러 (v37). 아래 참조.
- `wasm/` — DLL 코어 복사본과 Emscripten 빌드 스크립트,
  코어 변환 작업 목록(`CORE-PORTING.md`).
- `assets/` — 아이콘.

## v34에서 고친 것

- 워드 임베드 2D 시간파형: bipolar 데이터는 0 중심
  대칭 Y범위로 표시합니다 (NVHLab v69가 부호를
  그대로 내보내며, 기존 문서는 다시 임베드해야 합니다).
- 속성창: 그래프를 바꾸면 이전 그래프의 Function
  목록이 남던 문제를 고쳐 현재 그래프 기준으로
  다시 만들고, 목록 이름 줄바꿈과
  OK/Cancel/Apply 버튼 자동번역 방지를 적용했습니다.
- 매니페스트 버전 1.0.34.0, graph.js ?v=34. GitHub 게시
  패키지 v34를 저장소 루트에 덮어써 게시한 뒤
  Install-ActiveGL3D.bat를 다시 실행하세요.

## v33에서 고친 것

- TopView 조명 강화(DLL v32와 동일): TopView에서는
  Light 체크와 무관하게 강한 사선 음영이 표시됩니다.
- 매니페스트 버전 1.0.33.0, graph.js ?v=33. GitHub 게시
  패키지 v33을 저장소 루트에 덮어써 게시한 뒤
  Install-ActiveGL3D.bat를 다시 실행하세요.

## v32에서 고친 것

- TopView 조명 복원(DLL v31과 동일): TopView에서도
  조명 음영이 표시됩니다. 화면 꽉 채움과 축 표시는
  v31 그대로입니다.
- 매니페스트 버전 1.0.32.0, graph.js ?v=32. GitHub 게시
  패키지 v32를 저장소 루트에 덮어써 게시한 뒤
  Install-ActiveGL3D.bat를 다시 실행하세요.

## v31에서 고친 것

- TopView 원본 맞춤(DLL v30과 동일): 체크하면 서피스가
  2D 그래프처럼 화면을 꽉 채우고, 주파수(Hz) 축은 왼쪽
  세로, 시간/RPM 축은 아래 가로로 원본 눈금과
  [Hz] / [s] 빨간 단위 제목을 표시합니다. 위치(m) 맵은
  X 가로, Z 세로입니다. 조명과 평면 벽은 TopView에서
  끕니다.
- 매니페스트 버전 1.0.31.0, graph.js ?v=31. GitHub 게시
  패키지 v31을 저장소 루트에 덮어써 게시한 뒤
  Install-ActiveGL3D.bat를 다시 실행하세요.

## v30에서 고친 것

- CPB 2D 그래프를 로그 축 바 그래프로 표시합니다. NVHLab이
  보내는 실제 밴드 중심(xValues)을 써서 저주파 밴드부터
  제자리에 그려지고, 바 폭은 밴드 경계 폭입니다.
- 매니페스트 버전 1.0.30.0, graph.js ?v=30. GitHub 게시
  패키지 v30을 저장소 루트에 덮어써 게시한 뒤
  Install-ActiveGL3D.bat를 다시 실행하세요.

## v29에서 고친 것

- Word 작업창 속성창 Apply/OK가 작업창 그래프뿐 아니라 문서
  안의 해당 그래프 그림도 그 자리에서 교체합니다(그림 크기와
  태그 유지, 그림 틀 종횡비로 재렌더링해 늘어나지 않음).
  Insert snapshot도 속성창에 입력만 하고 아직 반영 안 된
  값을 먼저 읽어 넣습니다. 속성창이 열려 있는 동안 그림 선택
  폴링이 그래프를 바꿔 편집을 되돌리지 않습니다.
- 문서에 그래프가 여러 개(Graph 1/2) 있어도 2D 설정(뷰,
  숨긴 시리즈, 제목)을 그래프별로 따로 저장해, 다른 그래프에
  Apply해도 이 그래프 편집이 사라지지 않습니다.
- 작업창 2D 그래프를 보고서 종횡비(Image Size, 기본
  640×480)로 레터박스해 작업창 크기에 따라 늘어나지
  않습니다. 뒤쪽 -200dB 패딩(NVHLab 0 크기 표시)은 빈
  구간으로 보고 자동 축 범위에서 빼며, 데이터보다 훨씬
  넓게 저장된 X축 뷰는 데이터 범위로 당겨 곡선이 왼쪽
  절반에 눌리지 않게 합니다.
- 속성창 버튼을 OK / Cancel / Apply 영어로 바꿨습니다
  (2D·3D 속성창 모두).
- 매니페스트 버전 1.0.29.0, graph.js ?v=29. GitHub 게시
  패키지 v29를 저장소 루트에 덮어써 게시한 뒤
  Install-ActiveGL3D.bat를 다시 실행하세요.

## v28에서 고친 것

- Word 작업창 2D 그래프 왜곡 수정: 페이지 레이아웃을 flex로
  바꿔 캔버스가 남은 공간을 정확히 차지하게 했고(고정
  `calc(100% - 160px)` 예약값이 선택기 추가·제목 줄바꿈으로
  어긋나 넘침/눌림이 생겼음), 2D 오버레이를 캔버스 bounding
  rect 기준으로 배치하며 DPR 배킹 스토어를 CSS 크기에 정확히
  매핑합니다. 범례와 축 눈금 글자는 실제 폭을 재서 플롯 안에
  넣고 긴 시리즈 이름은 줄임표로 자릅니다.
- Insert snapshot은 작업창 캔버스를 그림 틀에 늘려 넣지 않고
  Image Size(기본 640×480) 종횡비로 2배 해상도 재렌더링해
  PNG DPI 메타데이터(192dpi)와 함께 삽입합니다. 2D 모드에서
  Save/Copy image도 WebGL 캔버스가 아닌 2D 그래프를 냅니다.
- 2D Y축 자동 범위가 음수 데이터를 항상 포함합니다. 저장된
  뷰는 같은 데이터(지문 일치)일 때만 복원하고, 옛 저장 뷰가
  데이터를 자르면(예: ±파형에 0~15000) 자동 범위와 합쳐
  넓힙니다. 더블클릭/Home 리셋이 저장 뷰를 다시 불러오지
  않고 실제로 자동 범위로 돌아갑니다.
- 2D 속성창 Apply/확인: 모든 필드를 다시 읽어(축
  Minimum/Maximum 쌍 함께, 시리즈는 인덱스로) 즉시 다시
  그립니다. Minimum을 현재 Maximum보다 크게 잡아도 조용히
  무시되지 않습니다. Word 그림 선택 폴링(600ms)이 이미
  표시 중인 페이로드를 다시 불러와 속성 편집을 되돌리던
  것도 고쳤습니다.
- 매니페스트 버전 1.0.28.0, graph.js ?v=28.

## v26에서 고친 것

- Word에서 그래프 그림을 클릭하면 작업창이 그 그림에
  해당하는 라이브 그래프로 전환됩니다. 그림 대체 텍스트의
  NVHLabGraph:<id> 태그로 짝을 맞추고, 태그 없는 기존
  문서 그림은 그림 수와 그래프 수가 같으면 문서 순서로
  맞춰 선택한 뒤 태그를 붙입니다.
- Insert snapshot으로 넣은 그림에도 현재 그래프 태그가
  붙습니다.
- 매니페스트 버전 1.0.27.0, graph.js ?v=26. NVHLab v32와
  함께 씁니다.

## v25에서 고친 것

- Word 작업창 선택기: 한 문서에 NVHLab 그래프가 여러 개
  들어 있으면( NVHLab v31 Add to Existing Word Document)
  작업창 위쪽 `< >` 버튼으로 라이브 그래프를 바꿔 봅니다.
  Insert snapshot은 지금 보이는 그래프를 넣고, 2D 그래프는
  2D 오버레이 화면이 그대로 들어갑니다.
- PowerPoint 콘텐츠 개체(슬라이드당 1~2개, NVHLab v31)는
  Excel 개체와 같은 방식으로 웹확장 속성에서 페이로드를
  읽습니다. 그래프 코드의 로딩 경로는 바뀌지 않았습니다.
- 매니페스트 버전 1.0.25.0, graph.js ?v=25.
- NVHLab v31과 함께 씁니다. GitHub 게시 패키지 v25를
  저장소 루트에 덮어써 게시한 뒤 Install-ActiveGL3D.bat을
  다시 실행하면 매니페스트가 1.0.25.0으로 갱신됩니다
  (설치 파일이 게시된 매니페스트를 받아옵니다).

## v21에서 고친 것
- 매니페스트 버전 1.0.21.0, graph.js ?v=21.
- NVHLab v25, 설치 파일 v6와 함께 씁니다. 카탈로그
  주소는 \\localhost가 아니라 실제 컴퓨터 이름을 씁니다
  (Excel이 localhost 카탈로그를 거부합니다). 그래프
  코드 자체는 v19 페이로드 로딩 그대로입니다.

## v19에서 고친 것
- Excel 개체에 이전 그래프가 뜨던 문제 수정: 초기화 때
  NVHLab 페이로드(custom XML)를 실제로 읽습니다. 전에는
  속성창 취소 때만 읽어 데모/이전 설정이 표시됐습니다.
  custom XML 준비가 늦으면 몇 번 재시도합니다.
- Office 안에서는 웹뷰 localStorage를 읽거나 쓰지
  않습니다. 문서 간 공유 저장소라 이전 문서 설정이
  새 문서에 되살아났습니다.
- 매니페스트 버전 1.0.19.0, graph.js ?v=19.
- NVHLab v23, 설치 파일 v4와 함께 씁니다.

## v18에서 고친 것
- NVHLab 페이로드를 custom XML에서 먼저 읽습니다
  (웹확장 속성에는 작은 참조 표시만 남음).
- 매니페스트 버전 1.0.18.0, graph.js 참조에
  ?v=18을 붙여 옛 캐시를 피합니다.
- NVHLab v22가 만드는 AlternateContent 라이브
  개체와 함께 씁니다.

## v17에서 추가한 것 (NVHLab 라이브 그래프 개체)

- NVHLab Graph > Embed in Office (Excel)로 만든 통합문서를
  열면, 문서에 들어 있는 NVHLab 데이터(제목·축·표시값,
  custom XML `urn:aviss:nvhlab:graph` 페이로드)를 읽어
  데모 파동 대신 그 그래프를 회전·확대·피킹 가능한
  라이브 개체로 표시합니다.
- 개체 영역이 비어 보이면 Install-ActiveGL3D.bat을 한 번
  실행하고 다시 열거나, 홈 탭 맨 오른쪽(Excel 2611)
  추가 기능 > 공유 폴더 > ActiveGL3D Graph로 삽입하세요.
  삽입된 개체도 같은 페이로드를 읽습니다.
- 이 버전은 GitHub Pages에 게시되어야 적용됩니다
  (`ActiveGL3D-office-github-v17.zip` 내용물을 저장소
  루트에 덮어쓰기).

## v16에서 추가한 것 (Viridis·Inferno 칼라맵)

- Color 페이지 **Color Map** 콤보박스에 Viridis와
  Inferno를 추가했습니다 (DLL v20과 동일). 항목 순서는
  Default / Jet / Turbo / Gist Earth / Viridis / Inferno
  입니다.
- Colormap data derived from matplotlib (BSD-style license). Turbo colormap by Anton Mikhailov (Google), Apache License 2.0.

## v15에서 추가한 것 (칼라맵)

- Color 페이지 **Color Map** 콤보박스: Default / Jet /
  Turbo / Gist Earth (DLL v18과 동일).
- Default는 기존 램프 그대로이고, 나머지는 matplotlib
  칼라맵을 100단계로 추출한 값입니다. Flat 밴드와
  Smooth 연속 모두 선택한 칼라맵을 따릅니다.
- 선택은 문서 설정에 저장되어 다시 열어도 유지됩니다.

## v14에서 고친 것 (TopView 화면 채우기)

- General 페이지 **TopView Mode**를 체크하면 축에 정렬된
  탑뷰(X 오른쪽 증가, Z 위쪽 증가)로 전환되고, 타이틀
  아래 영역을 그래프와 축정보(X 아래쪽, Z 오른쪽)가
  채우는 크기로 맞춰집니다 (DLL v17과 같은 동작).
- 체크를 끄면 이전 방위각·고도각·줌·이동 위치로 정확히
  돌아갑니다. 문서를 저장하고 다시 열어도 유지됩니다.

## v13에서 고친 것 (DLL v16 화면 일치)

설정을 비슷하게 해도 DLL과 화면이 달랐던 원인을 고쳤습니다.

- **색상 번짐**: Antialiasing이 캔버스 전체에 CSS
  blur(0.4px)를 걸어 색상·사진·축정보가 모두 번져
  보였습니다. DLL처럼 MSAA(WebGL antialias 컨텍스트)로
  바꾸고 기본값을 켜짐으로 맞췄습니다.
- **색상 램프**: 순수 파랑-청록-초록-노랑-빨강 스톱을
  DLL jet 팔레트 공식(진한 파랑-진한 빨강)으로
  교체하고, Flat 밴드 색상을 밴드 중심값으로 맞췄습니다.
- **조명**: 밝기가 상수라 서피스가 밋밋하게 번져
  보였습니다. 정점 법선과 DLL 광원(20,20,-20)으로
  Ambient/255 + Diffuse/255 x dot 조명을 정점마다
  계산해 DLL Gouraud 쉐이딩과 같게 했습니다.
- **사진 오버레이**: Load Bitmap 시 평면을 반투명으로
  강제해 사진이 흐렸고 표면이 불투명해 사진이 거의
  보이지 않았습니다. 이제 평면은 0.92로 또렷하고,
  표면 Blending(Alpha 기본 125)이 자동으로 켜져
  등고선이 사진 위에 겹쳐 보입니다. v12 이하로 저장된
  사진 문서도 열 때 같은 상태로 마이그레이션됩니다.
- **평면 기본값**: 평면 색상을 DLL PlaneColor
  (앞/뒤 연분홍, 좌/우 연파랑, 위/아래 연초록)로,
  그리드를 4등분·알파 0.55로 맞췄습니다.

## v12에서 고친 것 (DLL v16 데모 데이터·알파 일치)

- **파동 데모 규격**: DLL 테스트 앱과 같게 맞췄습니다.
  최대 5개(처음 3개는 0.05초 간격으로 바로, 이후
  0.3~0.8초 간격으로 추가), 수명 3~5초, 중심은 표면
  좌표 -1.4~1.4에서 기존 파동과 겹치지 않게 선택,
  ±0.25/초 이하로 천천히 이동, 페이드인 0.35초·
  페이드아웃 0.7초(스무스스텝), 가우시안 폭
  sigma=0.85×크기배율(0.35~1.9), 파수
  rand(6.5,9.5)/sqrt(크기배율), 진폭 0.30~0.95,
  위상 속도 9~14 rad/s. 일시정지·Function 모드에서는
  파동 시계가 멈춥니다 (DLL demo_t와 동일).
- **표면 높이 정규화**: 매 프레임 그 프레임의 최소·최대
  값으로 정규화해 큐브 반높이 -0.25~0.25를 채웁니다
  (DLL build_surface_vertices). 큐브·평면·축 모서리도
  반높이 0.25 기준으로 맞췄습니다. Y축 눈금 구간은
  기존처럼 넓히는 방향으로만 갱신되고, 수동
  Maximum/Range도 눈금에만 적용됩니다. 기본 뷰처럼
  위에서 내려다보는 각도에서는 Y축 투영 길이가
  72px보다 짧아져 Y축 정보가 숨을 수 있습니다
  (DLL 규격). 창을 키우거나 회전하면 나타납니다.
- **알파값**: DLL 규칙대로 맞췄습니다. Graph3D
  Blending을 켜지 않으면 Alpha 슬라이더 값(기본 125)과
  무관하게 표면은 불투명하고, Blending을 켜면
  Alpha/255가 적용됩니다. 이전에는 평면 비트맵을
  불러오면 표면이 자동으로 반투명(125/255)해졌는데,
  DLL에는 없는 동작이라 제거했습니다. 사진 위에
  등고선이 겹쳐 보이게 하려면 Graph3D 페이지에서
  Blending을 켜세요 (Alpha 기본 125). 평면 채움
  알파는 Transparent일 때 Alpha/255, 아니면 0.08이고,
  평면 비트맵 알파는 Transparent일 때 Alpha/255,
  아니면 0.92입니다 (DLL 평면 패스와 동일).

## v11에서 고친 것

- **축정보 패널 사라짐**: v10에서 추가한 정점 정보 속성
  (location 2)이 삭제된 버퍼에 묶인 채 활성화되어 있어,
  텍스처 프로그램으로 그리는 X/Z/Y 축정보 패널이 일부
  WebGL 드라이버에서 그려지지 않았습니다. 텍스처 패스
  전에 해당 속성을 비활성화해 패널이 다시 표시됩니다.
  X 아래쪽, Z 오른쪽 면, Y 수직 배치와 Y 투영 길이가
  짧을 때만 Y 정보를 숨기는 규격은 그대로입니다.

## v10에서 고친 것 (DLL v11~v16 반영)

- **Y축 스케일 전환 변환**: Linear/Logarithmic/DB를 바꾸면
  Maximum/Range/눈금이 기준 선형 구간에서 변환됩니다.
  DB Range는 20×데케이드, Logarithmic Range는 데케이드,
  Linear Range는 구간 폭입니다. 단위 표기도 스케일을 따라
  Linear/Logarithmic에서는 물리 단위(Pa, m/s2 등),
  DB에서만 dB 표기, Logarithmic Range는 Decade로 표시됩니다.
  DBReference를 바꾸면 dB Maximum이 다시 기준화됩니다.
- **그래프 타입 통합**: Flat/Smooth 변형을 없애고 원본처럼
  타입 하나로 통합했습니다 (총 18종). Flat/Smooth는 칼라
  항목 라디오(Smooth, Flat 순서)로만 고르며, 타입과 칼라
  모드는 서로를 바꾸지 않습니다. 이전 버전 저장 설정의
  변형 이름은 불러올 때 통합 타입+칼라 모드로 바뀝니다.
- **칼라 Flat 밴드**: Flat은 이산 색상 구간을 픽셀 단위로
  양자화해 등고선 계단 형태로 구분됩니다. 등고선 라인
  오버레이는 그리지 않아 실시간 속도가 떨어지지 않습니다.
  Smooth는 연속 색상, 쉐이딩은 항상 스무스, Phong은
  기본 꺼짐입니다.
- **평면 데이터 Y 레벨**: 파동 같은 평면 데이터는 첫
  프레임에서 데이터 구간으로 레벨링하고 이후에는 구간을
  넓히는 방향으로만 갱신해, 축값이 데이터와 대응합니다.
  수동 Maximum/Range는 AutoScale 전까지 유지됩니다.

## v9에서 고친 것

- **좌표방향 화살표 밝기**: 조명 방향이 반대쪽이라 어둡게
  보이던 것을 DLL 조명 위치(보는 쪽) 기준으로 고쳐
  빨강 +X, 초록 +Y, 파랑 -Z가 밝게 보입니다.
- **Y축 dB 표시 일치**: dB에 체크되어 있는데 축값이
  linear로 보이던 문제를 고쳤습니다. 저장된 설정을 불러올 때
  스케일 표기를 정규화하고 Function 데이터는 즉시 다시
  변환·레벨링하며, 파동 데모에서도 Y 패널이 체크된
  스케일(dB면 Maximum/Range 기준 dB 눈금과 dB 제목)을
  따릅니다.
- **줌 위치 어긋남**: 줌 중심을 맞춘 그래프 중심으로 바꿔
  줌인해도 그래프·축정보 위치가 어긋나지 않습니다.
  축 패널이 캔버스 안에 억지로 붙던 처리도 줌인 시에는
  하지 않아 큐브 모서리에 붙은 채 확대됩니다.

## v8에서 고친 것

- **평면 텍스처 저장·복원**: Load Bitmap으로 불러온 이미지를
  긴 변 최대 1024px로 축소해 인코딩한 뒤(PNG가 들어가면
  PNG, 아니면 JPEG 품질·크기를 줄여 이미지당 약 192KB 이하)
  적용/확인 시 Office 문서 설정에 함께 저장합니다. 문서를
  저장하고 다시 열면 같은 평면에 텍스처가 복원됩니다.
  이전에는 평면 설정만 저장되고 이미지 자체는 저장되지
  않아 다시 열면 사라졌습니다.
- **Y축 Linear/Logarithmic/DB를 DLL과 동일하게**: DLL v10
  코드를 확인한 결과, 평면 데이터(파동 데모)에서는
  Function이 저장돼 있지 않아 스케일을 바꿔도 표면과
  Y 범위가 변하지 않습니다. v7처럼 Function 데모로
  전환하거나 다시 자동 조정하지 않도록 맞췄습니다.
  Function 데이터(F 키 데모)에서는 DLL처럼 DB일 때만
  DBReference 기준 부호 있는 dB로 변환하고
  Linear/Logarithmic에서는 선형 변환값을 표시하며,
  Y 최소/최대/Range가 변환값의 정확한 최소/최대로
  다시 맞춰집니다. 눈금은 DLL 패널대로 4개이며 DB는
  범위 비율 0/0.42/0.7325/1, Logarithmic은 기하 간격,
  표면 높이는 모든 스케일에서 선형 정규화입니다.
  Y축 기본값도 DLL대로 Maximum 21.36, Range 80입니다.

## v7에서 고친 것

- **축 화살표 크기**: 좌하단 좌표방향 화살표를 v6의 1/3로
  줄였습니다 (일반 크기에서 반경 약 54px → 약 18px).
  원뿔·샤프트 비율은 그대로이고 캔버스 밖으로 잘리지 않습니다.
- **Y축 Linear/Logarithmic/DB 전환**: 이전에는 Y축 스케일과
  무관하게 항상 dB 변환값을 표시해 Linear로 바꿔도 화면이
  그대로였고, DB 기준 수동 범위(Maximum/Range)가 남아
  표면이 큐브 경계에 잘려 멈춘 것처럼 보였습니다.
  DLL v10 규격대로 DB 스케일일 때만 DBReference 기준 dB로
  변환하고 Linear/Logarithmic에서는 선형 변환값을 표시하며,
  스케일을 바꾸면 Function 데모로 전환해 Y축을 새 스케일
  기준으로 다시 자동 조정합니다 (YAxis 페이지의
  Maximum/Minimum/Range도 함께 갱신). Logarithmic에서는
  눈금과 표면 높이가 로그 간격으로 배치됩니다.
- **디스플레이 멈춤 방지**: 한 프레임에서 오류가 나도
  렌더 루프가 죽지 않고 다음 프레임을 계속 그리도록 했고,
  비정상적인 Y 범위(같은 최소/최대, NaN 등)에서도 눈금
  계산이 멈추지 않도록 했습니다.

## v6에서 고친 것

- **축정보 위치·크기**: 투영 단계에서 축 패널과 좌하단 화살표가
  들어갈 여백을 확보해 큐브+패널 전체가 캔버스 안에 들어오도록
  맞췄습니다. X는 아래쪽, Z는 오른쪽 면, Y는 왼쪽 수직이며
  (폰트 10 기준 패널 너비 X/Z 56px, Y 76px), 눈금 라벨 중심이
  큐브 모서리의 눈금 위치와 맞고 제목은 바깥쪽에 옵니다.
  시트 크기를 패널 크기에 비례시켜 글자가 눌리지 않게 했고,
  스트립이 위쪽으로 뻗는 뷰에서 글자가 거울상이 되던 것도
  고쳤습니다. Y축 -2.00 같은 라벨이 왼쪽에서 잘리지 않습니다.
- **평면 텍스처 블렌딩**: 평면 비트맵을 불러오면 표면이
  자동으로 반투명(알파 125/255, Graph3D Blending 알파가 더
  낮으면 그 값)해져 사진 위에 등고선 표면이 겹쳐 보입니다.
  그리기 순서를 평면/비트맵 먼저, 표면 나중(깊이 쓰기 없음)
  으로 바꿔 바닥 사진이 표면에 가려 띠만 보이던 문제를
  고쳤고, 텍스처가 있는 평면의 옅은 채움색은 생략합니다.
- **축 화살표**: DLL처럼 화면공간 좌하단에 빨강 +X, 초록 +Y,
  파랑 -Z 원뿔+샤프트 화살표(약 5배 크기)를 그립니다.
  회전에 따라 함께 돌고 캔버스 밖으로 잘리지 않습니다.
- **Y축 스케일**: 파동 데모는 고정 범위(-2.5~2.5, 눈금
  -2~2)로 안정화해 파동이 생기고 사라질 때마다 표면이
  튀지 않습니다. Function 데모는 변환값 최소/최대를 감싸는
  1/2/2.5/5 간격 눈금(4~6개)으로 자동 조정되고, 수동
  범위에서는 눈금이 최소/최대 안에만 들어갑니다. 표면은
  Y 범위 안으로 정규화(범위 밖은 큐브 경계에서 클램프)됩니다.
- **속성 저장**: 프로퍼티 페이지에서 적용/확인을 누르면
  설정이 저장되어 다음 실행·새로고침에도 유지됩니다.
  Office 문서 설정(`Office.context.document.settings`)을
  우선 사용해 문서와 함께 저장되고, Office 밖이거나 저장에
  실패하면 localStorage로 폴백합니다. 취소(×, Esc 포함)는
  저장하지 않고 열 때 상태로 되돌립니다. 평면 비트맵 이미지
  자체는 크기 제한 때문에 저장되지 않고 평면 설정만
  저장되므로, 다시 열면 Load Bitmap으로 같은 평면에
  이미지를 다시 붙이면 됩니다.

## v5에서 고친 것

### 평면 비트맵 (Texture)

- 기본 선택 평면인 Front는 표시가 꺼져 있어 Load Bitmap을 해도
  아무것도 보이지 않던 문제를 고쳤습니다. 파일을 고르면 해당
  평면의 표시와 Texture가 자동으로 켜지고, 파일명이
  `Texture File:` 옆에 표시됩니다. 이미지 로드에 실패하면
  알림이 뜨고 기존 상태는 그대로 유지됩니다.
- 비트맵은 선택 평면과 무관하게 항상 바닥에 그려지던 것을,
  각 평면(Front/Back/Left/Right/Top/Bottom)의 실제 위치에
  깊이 테스트와 함께 그리도록 바꿨습니다. 평면마다 다른
  이미지를 입힐 수 있고, Transparent/Alpha, Flip
  horizontal/vertical, Rotate CW/CCW가 그 평면에 적용됩니다.
  가까운 벽(Front/Top)이 표면을 가리지 않도록 로드 시
  Transparent가 자동으로 켜져 Alpha 슬라이더(기본 125)가
  바로 적용됩니다. 불투명하게 보려면 Transparent를 끄세요.
- 이미지는 바뀔 때만 GPU에 다시 올립니다 (이전에는 매
  프레임 재업로드).

### 프로퍼티 페이지 배치

원본 페이지 이미지(page1~page9)와 DLL v10 다이얼로그 기준으로
다시 배치했습니다.

- 탭 두 줄: 윗줄 Plane/Cursor/Color, 아랫줄
  Function/General/XAxis/YAxis/ZAxis/Graph3D.
- 아래쪽에 확인/취소/적용(A) 버튼. 설정은 바꾸는 즉시
  반영되지만, 취소하면 창을 열 때 상태로 되돌아가고,
  적용을 누르면 그 시점이 새 기준이 됩니다. 적용 버튼은
  변경이 있을 때만 활성화됩니다. 오른쪽 위 ×와 Esc도
  취소와 같습니다.
- 각 페이지를 원본처럼 좌/우 두 열로 나눴습니다. 예를 들어
  Function은 왼쪽 Function List·CompareMode, 오른쪽
  Coordinate부터 Graph Type까지이고, Plane은 왼쪽 평면
  목록·Default, 오른쪽 Transparent·Texture·Load Bitmap·
  Adjust Plane·Gridline입니다. Color는 자기 색으로 채워진
  버튼 11개(왼쪽 6, 오른쪽 5)를 눌러 색을 고릅니다.
- 라벨을 원본/DLL 표기로 맞췄습니다 (jw Weighting의
  1/(jw)^2·1/(jw)·None·jw·(jw)^2, Precision 4/3/5 digits,
  Graph3D의 Phong, Plane의 Back Color, 축 Maximum/Minimum
  옆 단위 표시 등). Graph3D Color는 DLL처럼 색이 채워지지
  않은 일반 버튼이며, Light Position 버튼을 누르면
  Light X/Y/Z 입력이 펼쳐집니다. XAxis의
  NONE/Freq2Order/Order2Freq는 버튼으로 바꿨습니다.

### 그 밖의 수정

- 속성창을 다시 만들 때마다 Properties 버튼과 스타일이
  중복으로 쌓이던 문제, X/Y/Z축 Scale 라디오가 한 그룹으로
  묶여 서로 해제되던 문제를 고쳤습니다.
- TopView Mode를 끄면 이전 각도·줌으로 돌아갑니다.
- Bitmap DPI가 Save 이미지 크기에 반영되고(96 DPI = 1배),
  Copy가 불가능한 브라우저에서는 알림을 띄웁니다.
- Cursor의 DeltaMaximum/Minimum이 실제 값으로 표시되고,
  CursorInfo Width가 커서 정보 글자 크기에 반영됩니다.
  Graph Information Edit 버튼은 왼쪽 입력칸으로 이동합니다.
- Graph3D Delete는 항목이 하나뿐이면 비활성화됩니다.

## 2단계에서 추가된 것

### 축정보

원본 `DrawAxis()` 방식 그대로입니다. 한 축 정보는 오프스크린
캔버스에 눈금값과 축이름을 그린 텍스처 한 장으로 만들고,
그 축의 실루엣 모서리에 붙인 화면공간 쿼드에 입힙니다.
그래서 회전해도 항상 정면을 향하고, 배경이 투명해 표면을
가리지 않습니다.

- 배치: X축 아래쪽, Z축 오른쪽 면, Y축 수직(왼쪽).
  회전하면 보이는 쪽 면으로 이동하고, 글자가 뒤집히거나
  거울상이 되지 않도록 텍스처를 반대쪽 변형으로 다시 그립니다.
- 눈금: X 0~200Hz (`0.00, 50.0, 100, 150, 200`),
  Z 1000~4000RPM (`1.0k`~`4.0k`), Y는 현재 데이터의
  최소/최대를 1/2/5 간격으로 둥글린 범위.
- Y축 투영 길이가 72px(축 폰트 크기 비례)보다 짧아지는
  위/아래 뷰에서는 Y축 정보를 숨깁니다 (DLL 규격).
  기본 뷰(XAngle -70, YAngle 10)에서는 창이 작으면 Y가
  숨을 수 있습니다. 창을 키우거나 회전해 Y가 길어지면
  나타납니다.
- 기본 뷰의 azimuth 부호를 원본 SetDefaultView
  (azimuth=-10, elevation=70)에 맞게 바로잡았습니다.
  1단계는 +10이라 Z가 왼쪽에 붙는 방향이었습니다.

### 프로퍼티 페이지 (3단계: 9개 페이지 전부)

그래프를 **우클릭**하거나 오른쪽 위 **Properties** 버튼을
누르면 열립니다. 우클릭 위치가 축정보 위이면 해당 축
페이지(XAxis/YAxis/ZAxis)가, 그 외에는 Function 페이지가
열립니다 (DLL 규격). 설정은 바꾸는 즉시 그래프에 반영됩니다.

- **Function**: Function List(표시 체크), CompareMode,
  Coordinate, Spectral Unit, Acoustic Weighting, jw Weighting,
  DbReference, Graph Type(원본 18종). 변환 수식은 원본
  `AvissFunctionEx` 그대로이며 Y 레벨이 바로 따라갑니다.
- **General**: ChartTitle/ChartSubTitle 표시·텍스트·폰트 크기,
  Colortable 표시·너비, Color Number, Axis Info Font Size,
  Object Height, Image Size(너비/높이), Bitmapfile/Metafile,
  Bitmap File Resolution(DPI), Copy/Print/Save,
  Axis Arrow Visible, Memory save mode, AxisConvert,
  TopView Mode, Transform Mode(Rotation/Picking/Translation/
  Zoom/ZoomWindow — 드래그 동작이 바뀝니다).
- **XAxis/YAxis/ZAxis**: Maximum/Minimum, Scale
  (Linear/Logarithmic/CPB 또는 DB), Number Format, Precision,
  Unit, Axis Selection, Visible, AutoScale 버튼들
  (Y는 InputRange/Max/MinMax 포함), Y의 Range·DBReference,
  X의 Freq2Order/Order2Freq 선택. 축 범위·단위·눈금 표기가
  축정보에 바로 반영됩니다.
- **Graph3D**: 그래프 목록(Add/Delete, 항목별 표시 체크),
  Light와 Light Position, Blending, Antialiasing,
  Phong Shading, Mesh, GraphType(18종), Color Smooth/Flat,
  Color, Ambient/Diffuse/Alpha 슬라이더. 항목을 여러 개
  추가하면 겹쳐 그려집니다.
- **Plane**: Front/Back/Left/Right/Top/Bottom 표시 체크와
  선택, Default, Transparent·Alpha, Texture와 Load Bitmap
  (이미지를 선택한 평면에 입힘), Flip horizontal/vertical,
  Rotate CW/CCW, AutoYZ, Plane Color, Gridline Style/Width/Color.
- **Cursor**: X/Z/Add Cursor 표시·선 스타일, Cursor info.,
  ViewAllData, Cursor Indices/Values, DeltaMaximum/MinimumValue
  Class, Maximum/Minimum Value, ReverberationTime,
  View Graph Information과 Graph Information Edit,
  CursorInfo Width, Show Cursor Info. Automatically.
- **Color**: Control/Graph Back, Graph Line, X/Y/Add Cursor,
  Title/Title1/XAxis/YAxis/ZAxis Font 색상 전부.

반영이 제한적인 항목:

- Metafile 저장은 웹에서 EMF를 만들 수 없어 PNG로 저장됩니다.
  Bitmap DPI는 저장 이미지 크기에만 쓰입니다.
- Antialiasing은 WebGL MSAA 기본 프레임버퍼로 적용됩니다.
- Light Position·Phong은 밝기 근사로 반영됩니다.
- ReverberationTime은 데모 데이터에 잔향 정보가 없어
  표시만 됩니다. Memory save mode, AxisConvert,
  Freq2Order/Order2Freq, Axis Selection은 값만 유지되고
  데모 렌더에는 영향이 없습니다.
- GraphType 중 Vector/Bar/LandScape/Waterfall/Contour 계열은
  WebGL2 데모 렌더러의 근사 표현입니다. 코어 WASM 렌더러로
  교체하면 원본 표현으로 맞춰집니다.
- Gridline Width는 WebGL 선 굵기 제한으로 화면에 거의
  반영되지 않습니다.

기존 조작은 그대로입니다: 드래그 회전, 휠 줌, 스페이스
멈춤, Ctrl+클릭 피킹과 커서 프로파일 라인, 화살표
미세조정(Shift=10칸), F 키 Function 데모 전환.

## 로컬 테스트 (사이드로드)

Office 추가 기능은 HTTPS로 제공되어야 합니다.

1. 이 폴더에서 HTTPS 서버를 띄웁니다. 예:
   `npx office-addin-dev-certs install` 후
   `npx http-server -S -C ~/.office-addin-dev-certs/localhost.crt -K ~/.office-addin-dev-certs/localhost.key -p 3000`
   (또는 `npm run serve` — package.json 참고)
2. 매니페스트의 `https://localhost:3000`이 실제 서버 주소와
   같은지 확인합니다.
3. 사이드로드:
   - Excel/PowerPoint/Word 데스크톱: 파일 → 옵션 → 보안 센터 →
     보안 센터 설정 → 신뢰할 수 있는 추가 기능 카탈로그에
     매니페스트가 있는 공유 폴더를 등록한 뒤, 삽입 → 추가
     기능 → 공유 폴더에서 선택합니다.
   - 웹 Office: 삽입 → 추가 기능 → 내 추가 기능 업로드에서
     매니페스트 파일을 올립니다.
4. 콘텐츠 추가 기능은 문서 안에 그래프가 들어가고, 작업창
   추가 기능은 오른쪽 작업창에 뜹니다.

브라우저에서 `src/content.html`을 직접 열어도 데모는 동작합니다
(Office 없이 조작 확인용).

## 남은 단계

1. 코어 렌더러 고정 파이프라인 → 셰이더/VBO 변환 후 WASM 빌드로
   `graph.js` 교체 (`wasm/CORE-PORTING.md` 참고).
3. 그래프 설정·데이터를 문서에 저장해 재열람 시 복원.
4. 실제 호스팅 URL로 매니페스트 교체 후 배포.

## WASM 빌드 결과 (1단계)

Emscripten 7.0.5로 코어 빌드에 성공해 `wasm/dist/activegl3d.js`와
`activegl3d.wasm`(약 149KB)이 포함되어 있습니다. Node에서 로딩해
`ag3d_version`과 `ag3d_create`/`ag3d_destroy` 동작을 확인했습니다.
다만 고정 파이프라인 에뮬레이션(LEGACY_GL_EMULATION) 기반이라
조명·점선 등 일부 표현은 셰이더 변환 전까지 제한이 있습니다.
그래서 추가 기능 데모는 아직 `src/graph.js` WebGL2 렌더러를 쓰고,
WASM 코어는 다음 단계에서 교체합니다.

## v23
- 2D live graph object: an NVHLab 2D payload
  (graphType "2d", series lines) is drawn on a 2D canvas
  with axes, grid, legend, click cursor, wheel zoom,
  drag pan and double-click reset.
- Multi-object workbooks: several 2D/3D objects can
  share one Excel file. Each instance reads its own
  payload from its own document settings; the custom XML
  fallback matches the payload by object id
  (nvhlabObjectId), so objects never show each other's
  data.
- Manifest 1.0.24.0, graph.js?v=24. Use with NVHLab
  v27, GitHub package v23 and installer v8.

## v24
- 2D objects now open the ActiveGL2D property page on
  right-click (and from the Properties button), with
  Function / XAxis / YAxis / Graph2D / Cursor / General /
  Color tabs: series visibility, axis ranges, grid,
  legend, line width, cursor, title and colors. Apply/OK
  saves to the document settings; Cancel reverts.
  Before, the 2D overlay swallowed the right-click and
  the button opened the 3D sheet.
- Manifest 1.0.24.0, graph.js?v=24. Use with NVHLab
  v30, GitHub package v24 and installer v9.
