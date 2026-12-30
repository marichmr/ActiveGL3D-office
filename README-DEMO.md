# ActiveGL2D / ActiveGL3D 웹 홍보 데모 v5

Office 추가 기능 v39의 `src/graph.js`를 그대로 재사용한 웹 데모입니다.
웹 전용 그래프를 새로 만들지 않았습니다. Excel·PowerPoint·Word 안에서
돌아가는 그래프와 같은 렌더러가 브라우저에서 그대로 동작합니다.

## 구성

- `index.html` — 홍보 데모 페이지 (3D Contour Surface / 2D Autospectrum /
  Order Tracking / CPB 1/3 Octave 탭)
- `demo.js` — 데모 데이터 생성 (런업 시뮬레이션 데이터)
- `src/graph.js` — Office 추가 기능 v39 그래프 렌더러 (변경 없음)
- `assets/` — 아이콘
- `manifest-content.xml`, `manifest-taskpane.xml` — 기존 Office
  추가 기능 매니페스트 (변경 없음, 데모 페이지 링크용으로 포함)

## 게시 방법 (기존 저장소 그대로)

1. 이 zip 내용물을 GitHub 저장소
   `marichmr/ActiveGL3D-office` 루트에 덮어씁니다.
   - `index.html`만 기존 안내 페이지에서 데모 페이지로 바뀝니다.
   - 매니페스트와 `src/graph.js` 경로는 그대로라 Office 추가
     기능 동작에는 영향이 없습니다.
2. 게시 주소: https://marichmr.github.io/ActiveGL3D-office/
3. 홍보 링크로 위 주소를 그대로 공유하면 됩니다.

별도 저장소로 분리하고 싶으면 새 저장소(예: `ActiveGL3D-demo`)를
만들어 같은 내용물을 올리고 Settings > Pages를 켜면 됩니다.
이 경우 데모 페이지 안의 매니페스트 링크는 기존 저장소 주소로
바꾸는 것이 좋습니다.

## 확인 사항

- 데모 데이터는 홍보용 시뮬레이션 런업 데이터입니다.
- 우클릭 또는 Properties 버튼으로 2D·3D 속성창 전체가 열립니다.
- 칼라맵 출처 표기는 페이지 하단에 넣었습니다
  (matplotlib BSD 계열, Turbo는 Anton Mikhailov, Apache 2.0).


## v2 변경

- 그래프 선택 탭 4개를 굵은 테두리·큰 글자로 표시하고, 스크롤해도 화면 위에 고정(sticky)되게 했습니다.
- 탭 위에 'Select demo graph / 그래프 선택 (4)' 제목을 넣었습니다.


## v3 변경

- 그래프 선택 탭 4개를 그래프 카드 안 맨 위(짙은 파란 띠)로 옮겼습니다.
  페이지 위쪽에 있어 스크롤 위치에 따라 안 보이던 문제를 없앴습니다.
- 헤더를 줄여 탭과 그래프가 첫 화면에 함께 들어오게 했습니다.
- 게시 후에는 Ctrl+F5로 새로고침하고, 탭 띠에 'Demo v3'가 보이는지 확인하세요.
  보이지 않으면 옛 페이지가 캐시된 것이거나 업로드가 반영되지 않은 것입니다.


## v4 변경

- 데모 페이지 설명을 영어로만 표시합니다. 헤더와 그래프 선택
  탭에 있던 한국어 문구를 뺐습니다.
- 속성창 느낌표(!) 도움말도 데모 페이지에서는 영어로 나옵니다.
  Office 추가 기능에서는 종전처럼 한국어로 나옵니다
  (`index.html`이 `window.ActiveGLHelpLanguage = "en"`을
  설정하고, 추가 기능 페이지는 설정하지 않습니다).
- 그래프 샘플을 `samples/` 폴더의 JSON 파일로 교체할 수
  있게 했습니다. 아래 "그래프 샘플 교체 방법"을 보세요.
- 게시 후에는 Ctrl+F5로 새로고침하고, 탭 띠에 'Demo v4'가
  보이는지 확인하세요.


## 그래프 샘플 교체 방법

### 방법 1. 샘플 JSON 파일만 교체 (권장, 코드 수정 없음)

`samples/` 폴더에 탭별 샘플 파일이 들어 있습니다.

- `samples/waterfall.json` — 1. 3D Contour Surface
- `samples/autospectrum.json` — 2. 2D Autospectrum
- `samples/order.json` — 3. Order Tracking
- `samples/cpb.json` — 4. CPB 1/3 Octave

같은 이름의 파일 내용만 NVHLab 페이로드 JSON으로 바꾸고
GitHub 저장소에 다시 올리면 그 그래프가 교체됩니다.
파일을 지우면 내장 시뮬레이션 데이터가 다시 나옵니다.
업로드할 때 `samples` 폴더 구조가 유지되어야 합니다.
구조가 깨져 파일이 루트에 올라가면 내장 데이터가 나옵니다.

페이로드 형식은 NVHLab이 Office 문서에 임베드하는 것과
같은 JSON입니다.

3D 그래프 예:

```json
{
  "name": "Autospectrum Waterfall (Run-up)",
  "title": "Autospectrum Waterfall (Run-up)",
  "subtitle": "Working: Input: FFT Analyzer",
  "nx": 81, "nz": 61,
  "values": [34.1, 34.0],
  "xFirst": 0, "xDelta": 2.5, "xUnit": "Hz",
  "zFirst": 1000, "zDelta": 50, "zUnit": "RPM",
  "isDb": true, "dbReference": 0.00002, "amplitudeUnit": "Pa"
}
```

- `values`는 `nz`행 × `nx`열을 한 줄로 편 배열입니다
  (위 예의 두 숫자는 자리 표시이며 실제로는 `nx*nz`개).
  첫 행이 `zFirst`, 행 간격이 `zDelta`입니다.
- `isDb`가 true이면 값은 dB 표시값입니다.

2D 그래프 예:

```json
{
  "graphType": "2d",
  "name": "Autospectrum (Mic 1)",
  "title": "Autospectrum (Mic 1 / Mic 2)",
  "subtitle": "Working: Input: FFT Analyzer",
  "xFirst": 0, "xDelta": 2.5, "xUnit": "Hz",
  "isDb": true, "dbReference": 0.00002, "amplitudeUnit": "Pa",
  "series": [
    { "name": "Autospectrum (Mic 1)", "values": [48.2, 47.9] },
    { "name": "Autospectrum (Mic 2)", "values": [41.0, 40.5] }
  ]
}
```

- 시리즈를 더 넣으면 겹쳐 그려집니다. CPB는
  `"kind": "CPB"`와 밴드 중심 배열 `"xValues": [10, 12.6]`를
  함께 넣습니다. 지금 `samples/cpb.json`이 그 예입니다.
- 실측 그래프를 샘플로 쓰고 싶으면 NVHLab 프로젝트나
  임베드한 Office 문서를 주세요. 이 JSON 형식으로 변환해
  드립니다.

### 방법 2. 내장 시뮬레이션 데이터 수정

`demo.js`의 `waterfall3d()`, `autospectrum2d()`,
`order2d()`, `cpb2d()` 함수가 내장 데이터를 만듭니다.
피크 위치·크기 같은 수치를 바꾸면 시뮬레이션 모양이
바뀝니다. 단, `samples/`에 같은 탭의 JSON이 있으면
그 파일이 우선합니다.

### 탭 추가

1. `index.html` 탭 목록에 버튼을 하나 추가합니다.
   예: `<button type="button" data-demo="time">5. Time Waveform</button>`
   탭 제목의 `(4)` 숫자도 함께 바꿉니다.
2. `demo.js`의 `DEMOS`에 같은 이름으로 데이터 함수를,
   `SAMPLE_FILES`에 `samples/time.json` 경로를 등록합니다.
3. `samples/time.json`을 넣으면 그 파일이, 없으면
   데이터 함수 결과가 표시됩니다.


## v5 변경

- 첫 번째 탭 이름을 '3D Waterfall'에서 '3D Contour Surface'로
  바꿨습니다. 샘플 파일 이름(`samples/waterfall.json`)과 데이터는
  그대로입니다.
- 게시 후에는 Ctrl+F5로 새로고침하고, 탭 띠에 'Demo v5'가
  보이는지 확인하세요.
