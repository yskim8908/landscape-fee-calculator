---
name: directive-template-handoff
description: 용역청사진(yongyeok) 프로젝트에서 사용자가 "산출근거 라이브러리"의 과업지시서(hwpx) 템플릿을 한글(HWP) 프로그램으로 직접 수정(글자크기·줄간격·글꼴·문구 등)한 뒤 "검토해줘", "반영해줘", "이거 앱에 탑재되나" 같은 말을 할 때 사용한다. 한글이 재저장하면서 조용히 깨뜨리는 특정 지점들을 점검하고, 깨졌으면 복구한 뒤 코드 폴더(serviceBlueprint/.../templates/)에 동기화한다.
---

# 과업지시서 템플릿 수동편집 인계 검토

## 배경

2026-12-28~29에 걸쳐 사용자가 라이브러리의 과업지시서 hwpx를 한글로 직접 고쳐서 넘기는 흐름이 생겼다("디테일이 부족하다"는 피드백에 따른 것 — 전체 바구니 서식통일 작업은 틀(header.xml)만 pipecleaning과 맞췄을 뿐 글 디테일은 원문 그대로였기 때문). 이 흐름에서 **같은 종류의 버그가 벌써 3번(교통영향평가, 상수도관망 세척, 도로 실시설계) 반복**됐다 — 전부 "한글이 저장하며 문서 안에서 실제로 안 쓰이는 것처럼 보이는 스타일 정의를 조용히 정리·재활용해버리는" 동일한 원인.

전체 바구니(2~70번, 69개 템플릿)는 이미 [[project_yongyeok_directive_format_unification_complete]] 작업으로 pipecleaning 서식 셸로 통일돼 있고, 문단 위치를 찾는 앵커도 전부 `findParagraphByText`/`insertAfterParagraphText`(글자 내용 기반)로 바뀌어 **스타일id가 바뀌는 것 자체는 더 이상 위험하지 않다.** 지금 남은 유일한 진짜 위험은 **borderFill(표 테두리·채움색) 자동 정리**다.

## 왜 생기는가 (반드시 이해하고 설명할 것)

예정공정표(Ⅳ)는 런타임에 `lib/scheduleTableLibrary.js`가 매번 새로 만들어 끼워넣는 영역이라, **정적 템플릿 본문에는 그 표 자체가 없다.** 템플릿이 참조할 준비만 해둔 borderFill(보통 id=4="빈칸", id=5="채움색")은 정적 본문 어디에서도 실제로 쓰이지 않는 것처럼 보인다 — 한글은 문서를 저장할 때 "본문에서 참조되지 않는 스타일"을 정리하거나 다른 용도로 재활용하는 동작을 한다. 그 결과 코드가 가리키는 id가 사라지거나 엉뚱한 내용(다른 서식)으로 바뀐다.

- id=5(채움색)만 사라진 경우: 표는 꽂히지만 막대(채움)가 안 보임(교통영향평가 사례).
- id=4(빈칸)까지 같이 사라진/바뀐 경우: 표 전체가 테두리·음영 없이 글자만 둥둥 뜬 모양으로 보임(상수도관망 세척·도로 실시설계 사례).

## 절차 (사용자가 수정한 파일을 넘겨받으면 반드시 전부 수행)

1. **대상 확정**: 어느 라이브러리 폴더·어느 variant인지 확인(mtime으로 최근 수정 파일 찾거나 사용자가 지목한 파일).
2. **zip/XML 무결성**: 파이썬 `zipfile.testzip()` + `xml.dom.minidom.parseString()`으로 header.xml/section0.xml 둘 다 well-formed인지 확인.
3. **토큰 확인**: 그 바구니의 `build<X>Directive` 함수(index.js)가 정의하는 `valueByToken` 목록을 보고, `{{토큰}}` 문자열이 전부 몇 개씩 남아있는지 셀 것 — 하나도 안 줄어들었어야 정상(글자가 지워지면 치환이 안 되고 `{{...}}`가 그대로 출력된다).
4. **앵커 문구 확인**: "Ⅳ. 예정공정표"와 "과업기간"(또는 "용역기간"/"사업기간"/"수행기간") 문구 자체가 여전히 존재하는지(텍스트매칭 방식이라 서식은 안전하지만, 글자 자체를 지우면 당연히 못 찾는다).
5. **secPr/페이지크기**: `<hp:secPr>` 정확히 1개, `<hp:pagePr>`의 width/height/margin이 수정 전과 같은지 — 그 바구니의 `<NAME>_USABLE_WIDTH` 상수(index.js)와 `width - margin.left - margin.right`가 여전히 일치하는지 반드시 계산해서 확인한다.
6. **borderFill 확인(이번 스킬의 핵심)**: 그 `build<X>Directive` 함수가 호출하는 `scheduleTableLib.buildScheduleTableXml({..., emptyBorderFillIDRef, filledBorderFillIDRef, tblBorderFillIDRef})`의 번호가 header.xml의 `<hh:borderFill id="...">` 목록에 실제로 존재하는지 확인한다. 가장 빠른 방법: **코드 폴더에 있는 그 바구니의 "편집 전" 버전**(아직 사용자가 안 건드린 복사본, 혹은 pipecleaning 자신의 코드 사본)과 header.xml의 borderFill id=1,2,3,4(,5)를 하나씩 문자열 비교 — id=1~3은 보통 그대로 남아있고(본문에서 실제로 쓰이는 서식이라 안전), id=4·5가 "다름" 또는 "없음"으로 나오면 이 버그다.
   - **복구 방법**: pipecleaning의 "편집 전" 코드 사본에서 해당 id(보통 4, 5)의 `<hh:borderFill>...</hh:borderFill>` 블록을 그대로 복사해, 그 바구니 header.xml의 **새 id**(기존에 없는 번호, 보통 5·6)로 추가하고 `<hh:borderFills itemCnt="N">`를 그만큼 올린다. 기존에 이미 쓰이고 있는 id=4 등을 덮어쓰지 않는다(다른 용도로 재활용됐을 수 있어 위험).
   - index.js에서 그 바구니(혹은 그 variant만)의 `emptyBorderFillIDRef`/`filledBorderFillIDRef`/`tblBorderFillIDRef`를 새 번호로 바꾼다. **variant가 여러 개인 바구니(road 등)는 수정 안 된 다른 variant까지 건드리지 않도록 반드시 분기**(`variant === "detail" ? 새번호 : 기존번호` 식)한다 — 공용 상수를 통째로 바꾸면 안 건드린 형제 variant가 깨진다.
7. **코드 폴더 동기화**: 검증·복구 끝난 라이브러리 파일을 `serviceBlueprint/<바구니>/templates/<파일>.hwpx`에 복사(바이트 동일 확인).
8. **실제 생성 테스트(필수, 구조만 보고 끝내지 않는다)**: index.js에 `exports.__tempTest_build<X>Directive = build<X>Directive;`를 임시로 추가 → node로 실제 호출(가짜 입력) → 생성된 hwpx에서 `<hp:tbl` 1개, 사용된 `borderFillIDRef`가 header.xml에 실재하는지, 미해결 `{{...}}` 0개 확인 → **임시 export는 테스트 끝나자마자 바로 제거**하고 `git diff`/`grep`으로 깨끗이 원복됐는지 재확인.
9. **(선택) HWP COM 1회 시도**: 열리기만 하면 구조적으로는 안전하다는 신호. 단 `GetTextFile("TEXT","")`는 **표 안의 셀 텍스트를 보여주지 않는 경우가 있다**(이 export 방식 자체의 한계로 추정) — 표 서식이 맞는지는 8번의 XML 레벨 검증이 주력 수단이고, COM은 "문서 자체가 안 깨졌다" 정도의 보조 확인으로 취급한다. 25~30초 타임아웃, 멈추면 `Get-Process Hwp | Stop-Process -Force`로 정리하고 포기.
10. **보고**: 무엇이 깨져있었는지, 어떻게 고쳤는지, 검증 결과를 사용자에게 구체적으로 알린다. git 커밋/`firebase deploy`는 사용자가 명시적으로 요청하기 전까지 하지 않는다([[feedback_batch_deploys]]).

## 하지 말 것
- 라이브러리 원본을 영구삭제하지 않는다(이미 사용자가 수정해서 넘긴 파일이므로 이 단계에선 보통 해당 없음 — 원본 백업/휴지통 이슈는 신규 바구니 전환 때 얘기).
- 공용 상수(`<NAME>_SCHEDULE_ANCHOR` 등 여러 variant가 같이 쓰는 값)를 특정 variant 하나만을 위해 통째로 바꾸지 않는다 — 반드시 분기.
- 구조 검증만 하고 "문제없음"이라고 보고하지 않는다 — 8번(실제 생성 테스트)은 항상 수행한다.
