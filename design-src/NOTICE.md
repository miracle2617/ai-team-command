# 디자인 팩 출처 · 라이선스

이 폴더(`design-src/`)의 `manifest.json`·`packs/*/tokens.json`·`packs/*/meta.yaml` 는
다음 저장소에서 가져온 **디자인 명세와 토큰**입니다.

- 원본: https://github.com/epoko77-ai/design-diversity
- 기준: `catalog.json` v2 · updated 2026-11-29 · `track=ppt` **60팩 전체**
- 라이선스: MIT License (Copyright (c) 2026 Design Diversity contributors) — 전체 문구는 `LICENSE`
- 원본 고지(발췌): "This MIT License applies to the materials this repository distributes:
  the design specifications (prompt.md), design tokens (tokens.json), and documentation.
  It does NOT extend to original visual assets, trademarks, or proprietary design systems
  referenced by individual packs."

## 이 앱이 쓰는 범위

- 사용: 팩별 `tokens.json`(색·타이포·여백·도형 규칙)과 `meta.yaml`(이름·요약·축·출처)
- 변환: `tools/build-design-packs.py` 가 위 토큰을 이 앱의 테마(바탕·서피스·강조색·글꼴 계층·
  표지/머리말/표 스타일)로 정규화해 `js/design-packs.js` 를 만듭니다.
- 썸네일: 원본 저장소의 `preview.webp`(팩 표지 예시 이미지)를 640px 로 줄여 `assets/packs/` 에
  넣었습니다. 화면에서 "이런 표지"를 고르는 용도로만 쓰입니다.
- 사용하지 않음: 팩의 `template.pptx`, `build.py`, 사진·로고·상표 등 원자산.
  생성되는 `.pptx` 는 이 앱이 직접 만든 네이티브 텍스트·표이며 원본 템플릿을 복제하지 않습니다.

## 팩 목록

`manifest.json` 에 60개 항목(slug · 이름 · family · axes · slide_count · preview)이 있습니다.
원본 저장소에는 아직 `catalog.json` 에 등록되지 않은 최신 팩 폴더 5개
(`ppt-hdhyundai-green-facet-industrial`, `ppt-krafton-dark-yellow-ir`,
`ppt-posco-warmgray-swiss-report`, `ppt-samsungbio-navy-lavender-gradient`,
`ppt-shinhan-dense-finance-blue`)가 더 있습니다. 요청 범위(카탈로그의 PPT 60팩)에 맞춰
이 앱에는 넣지 않았습니다.

## 원본 팩의 출처 표기

각 팩의 `meta.yaml` 에는 그 팩이 참고한 공개 디자인 시스템(예: IBM Carbon, BCG, Samsung IR 등)의
출처와 라이선스가 적혀 있습니다. 원자산의 권리는 각 출처에 있습니다.
