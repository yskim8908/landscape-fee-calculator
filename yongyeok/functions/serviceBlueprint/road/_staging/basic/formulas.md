# 도로(기본설계, 1-2) — 환산계수·보정계수 정리

원본: 「건설엔지니어링 대가 등에 관한 기준」[별표1] "1-2 기본설계" 나. 적용수량 환산계수 및 보정계수
(`산출근거 라이브러리/10. 도로(기본설계)/환산계수_보정계수_이미지/1.png`, `투입인원수_산정기준.pdf` 3쪽)

road_detail(실시설계, 1-3)의 calc.js와 코드 개수·계수값이 **다르다** — 반드시 이 표의 값을 써야 하며
road_detail의 CORR_VALUES/factor 함수를 그대로 재사용하면 안 된다(공사성격·지역특성·차로수 계수가 다름).

## 1. 적용수량 환산계수 (①~⑦)

```js
// ①총연장(km) — 1km 미만: 그대로, 1km 이상: 1+α*(L-1)
// α는 "기본설계" 전용 phase별 고정값(road_detail 실시설계의 α와 다름: 0.5/0.6/0.4)
const PHASE_ALPHA_1 = { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 };
// 원문: "조사‧설계단계: α=0.5-(0.005*총연장)" — 즉 road_detail과 달리 이 단계는
// phase가 아니라 "조사/설계단계" vs "계획단계" vs "성과품작성단계" 3그룹으로 α값이 고정되어 있고,
// road_detail의 factor1처럼 길이에 따라 α 자체가 줄어드는 항은 없음(괄호 안 "-(0.005*총연장)" 표기는
// 원문 그대로이나 바로 아래 ⑤ 공식과 동일한 패턴이라 "표기 관성"으로 보임 — 실제 적용 전 원문 재확인 권장)
function factor1(총연장, phase) {
  const L = Number(총연장) || 0;
  const base = PHASE_ALPHA_1[phase] ?? 0.5;
  if (L < 1) return L;
  return 1 + base * (L - 1);
}

// ②총연장(식) — 5km 미만: 1, 5km 이상: 1+(L-5)*0.05  (road_detail과 동일 공식)
function factor2(총연장) {
  const L = Number(총연장) || 0;
  return L < 5 ? 1 : 1 + (L - 5) * 0.05;
}

// ③교량연장(100m) — road_detail의 factor3_bridgeLength와 동일 가중치(1.0/0.9/0.7)
function factor3_bridgeLength({ A50 = 0, B20to50 = 0, C20under = 0 }) {
  return 1.0 * A50 + 0.9 * B20to50 + 0.7 * C20under;
}

// ④터널연장(km) — 주의: road_detail(1.0/0.8/0.7)과 가중치가 다르다! 이 단계는 1.0/0.9/0.8
function factor4_tunnelLength({ G1 = 0, H2 = 0, I3 = 0 }) {
  return 1.0 * G1 + 0.9 * H2 + 0.8 * I3; // 방제1/2/3등급
}

// ⑤도로연장(km) — road_detail의 ⑤(연약지반연장)+⑥(도로연장) 2개 코드가 여기선 ⑤ 하나로 합쳐짐.
// 1km 미만: 그대로, 1km 이상: 1+α*(L-1), α = 조사·설계 0.5, 계획 0.6, 성과품작성 0.4
const PHASE_ALPHA_5 = { 조사: 0.5, 설계: 0.5, 계획: 0.6, 성과품작성: 0.4 };
function factor5_roadLength(도로연장, phase) {
  const L = Number(도로연장) || 0;
  const base = PHASE_ALPHA_5[phase] ?? 0.5;
  return L < 1 ? L : 1 + base * (L - 1);
}

// ⑥교량개소 — road_detail의 factor7_bridgeCount와 동일 패턴(유사구조물 할인 0.2+0.8×개소)
function similarStructureCount(count, discountRate) {
  const n = Number(count) || 0;
  return n >= 2 ? 0.2 + discountRate * n : n;
}
function factor6_bridgeCount({ D50 = 0, E20to50 = 0, F20under = 0 }) {
  const Dp = similarStructureCount(D50, 0.8);
  const Ep = similarStructureCount(E20to50, 0.8);
  const Fp = similarStructureCount(F20under, 0.8);
  return 1.0 * Dp + 0.9 * Ep + 0.7 * Fp; // 주의: 경간장 20~50m 가중치가 road_detail(0.8)과 다름(0.9)
}

// ⑦터널개소 — road_detail의 factor8_tunnelCount와 동일 패턴(유사구조물 할인 0.2+0.7×개소)
function factor7_tunnelCount({ J1 = 0, K2 = 0, L3 = 0 }) {
  const Jp = similarStructureCount(J1, 0.7);
  const Kp = similarStructureCount(K2, 0.7);
  const Lp = similarStructureCount(L3, 0.7);
  return 1.0 * Jp + 0.9 * Kp + 0.7 * Lp;
}
```

### ⚠ 코드 번호 불일치(원문 그대로 옮긴 것 — 수정하지 않음, 구현 시 재확인 필요)

- **criteria id 25** "10.구조물계획 3)기타구조물"(단위 `km(도로연장)`)이 원문 표에 **⑥(교량개소)** 코드로 표기되어
  있다. 단위상으로는 ⑤(도로연장) 공식이 맞아 보이지만, `투입인원수_산정기준_이미지/1.png` 원본 이미지와
  PyMuPDF 표 추출 둘 다 ⑥으로 일치해서 OCR 오류는 아니다. 원문 자체의 표기 관행(또는 오탈자)일 가능성이 있으니
  실제 calc.js 구현자가 발주기관 질의 또는 타 문헌 대조 후 결정할 것.
- **criteria id 44** "성과품작성 4.터널해석보고서"(단위 `개소`)가 **⑧** 코드로 표기되어 있으나, "나.적용수량
  환산계수" 표에는 ①~⑦까지만 정의되어 있어 ⑧의 공식이 없다. 의미상 ⑦(터널개소)과 동일할 것으로 추정.
- **criteria id 43** "성과품작성 3.구조및수리계산서"는 **"⑥⑦" 복합 코드**(교량개소+터널개소) —
  road_detail calc.js의 "⑦⑧" 복합코드 처리(교량·터널·지하차도 중 하나라도 있으면 1.0, 가중치 미세분) 패턴을
  그대로 참고해서 처리하면 될 것으로 보인다.

## 2. BIM 관련 특이사항

- 대부분의 업무구분은 "그대로(미적용)" 행과 "BIM설계 적용시" 행이 짝으로 존재 — criteria_draft.json에서
  `grades`/`grades_bim` 두 필드로 합쳐 저장함(road_detail과 동일 패턴).
- **criteria id 29**("계획 14. BIM기반 각종 사전평가 성과검토")와 **id 49**("성과품작성 9. BIM기반
  개방형포맷 작성 및 데이터검토")는 BIM 토글 쌍이 아니라, **BIM설계를 적용할 때만 추가로 발생하는 완전히
  새로운 업무구분**이다(원문에 항목 전체가 붉은색으로 표기됨, grades_bim 없이 grades만 있음). 계산엔진에서는
  "BIM적용=true일 때만 이 두 줄을 결과에 포함"하는 식으로 처리해야지, 기존 항목처럼 같은 줄의 숫자만
  바꿔치기하면 안 된다.

## 3. 보정계수

road_detail(실시설계)과 **값이 다르다**:

| 구분 | 이 표(기본설계) | road_detail(실시설계) |
|---|---|---|
| 도로등급 | 일반국도 1.0, 고속국도 1.3, 지방도이하 0.8 | 동일 |
| 공사성격 | 신설 1.0, **확장 1.1** | 신설 1.0, 확장 1.3, 단순확장 0.6, 시설개량 0.2 |
| 지역특성 | 지방 1.0, **도시 1.3** | 지방 1.0, 도시 1.4 |
| 차로수 | **2차로 0.7**, 4차로 1.0, 6차로 1.3, 8차로이상 1.5 | 2차로 0.6, 나머지 동일 |

```js
const CORR_VALUES = {
  도로등급: { 일반국도: 1.0, 고속국도: 1.3, 지방도이하: 0.8 },
  공사성격: { 신설: 1.0, 확장: 1.1 },
  지역특성: { 지방: 1.0, 도시: 1.3 },
  차로수: { "2차로": 0.7, "4차로": 1.0, "6차로": 1.3, "8차로이상": 1.5 },
};
```
(원문 비고: 공사성격·지역특성·차로수 혼재 구간은 "연장 기준 가중평균" 적용 — road_detail과 동일하게
MVP에서는 노선 전체 균일 조건 가정, 단일 선택값만 받는 것으로 충분.)

## 4. 감소기준인원수(차감표) — 있음

"[주] 교량이나 터널이 없는 경우에는 기준인원수에서 다음 기준인원수를 감하여야 한다." —
`reduction_table.json`에 18개 업무구분(조사 5개, 계획 4개, 설계 2개, 성과품작성 7개)에 대해
"교량없을때"/"터널없을때" 각 5등급 차감값을 정리했다. road_detail calc.js에는 이 차감 로직이
구현돼 있지 않으므로(주석상 "별도 데이터로 처리" 예정이라고만 되어 있음), 이 단계를 구현할 때
reduction_table.json을 기준인원수에서 빼는 로직을 새로 추가해야 한다.

## 5. 세부과업내용(과업지시서_템플릿.hwpx Ⅲ장) 누락 점검 결과

criteria_draft.json의 49개 업무구분(01~49)을 과업지시서_템플릿.hwpx Ⅲ장 "세부 과업지시서"
(조사 13개/계획 14개/설계 8개그룹/성과품작성 9개, 총 44개 서술 항목 — 교량·터널·평면/입체교차처럼
criteria에서는 단위별로 나뉜 항목이 Ⅲ장에서는 하나의 설명문으로 묶여 있음)와 대조한 결과,
**빠짐없음** — 전 항목이 설명문으로 존재한다.

다만 다음은 criteria_draft.json과 과업지시서의 업무구분 명칭이 살짝 다르니(동일 항목, 누락 아님)
나중에 index.js/chat.html 연동 시 매핑 주의:

- id 16 "3. 사전환경성검토" ↔ hwpx "전략환경영향평가성과검토"
- id 18 "5. 사전재해영향성평가성과검토" ↔ hwpx "재해영향평가검토"
- id 42 "2. 지반조사보고서" ↔ hwpx "지질 및 지반조사보고서"
