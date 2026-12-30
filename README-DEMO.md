# ActiveGL2D / ActiveGL3D 웹 홍보 데모 v3

Office 추가 기능 v39의 `src/graph.js`를 그대로 재사용한 웹 데모입니다.
웹 전용 그래프를 새로 만들지 않았습니다. Excel·PowerPoint·Word 안에서
돌아가는 그래프와 같은 렌더러가 브라우저에서 그대로 동작합니다.

## 구성

- `index.html` — 홍보 데모 페이지 (3D Waterfall / 2D Autospectrum /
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
