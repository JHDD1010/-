# 격주 덱용 이미지 생성 가이드 (ChatGPT / Gemini)

MB 다크 템플릿("Pioneering Next")과 톤을 맞추기 위한 규격과 프롬프트. 프롬프트는 영어로 넣는다 (결과가 더 안정적).

## 공통 규격

| 항목 | 값 |
|---|---|
| 비율 | 16:9 가로 (슬라이드 33.87 × 19.05 cm) |
| 해상도 | 3840 × 2160 권장, 최소 1920 × 1080. 16:9가 안 되는 도구는 가장 넓은 가로 비율로 만든 뒤 16:9로 자름 |
| 배경 | 거의 검정 `#0A0E12` ~ 짙은 청회색 `#121A20`, `#16212A` |
| 강조색 | 시안 `#00D1E0` (주 강조), 틸 `#00A6B8` (보조). 화면의 5~10%만 |
| 중간톤 | 차가운 회색 `#B8C2C8`, 밝은 회백 `#E7EDF0` (하이라이트) |
| 빈 공간 | 왼쪽 아래 약 절반을 어둡고 비워 둠 (제목·부제가 들어갈 자리). 주 피사체는 오른쪽 위 1/3 |
| 분위기 | 시네마틱, 미니멀, 고급스러움, 낮은 채도, 부드러운 조명, 얕은 피사계 심도 |
| 금지 | 글자·숫자·로고·워드마크·워터마크, 메르세데스 별 엠블럼 등 실제 브랜드, 사람 얼굴 클로즈업, 보라·분홍·주황 네온, 과한 HDR, 만화·3D 클립아트 느낌 |

파일 이름: `title_hero.png`, `section_bg.png`, `creative_network.png` → `templates/assets/` 에 저장.

## 공통 문장 (모든 프롬프트 끝에 붙임)

```
Style constraints: 16:9 landscape, ultra high resolution (3840x2160). Very dark background in near-black #0A0E12 and deep blue-grey #121A20. Use cyan #00D1E0 and teal #00A6B8 only as small accent light (about 5-10% of the image). Cool grey #B8C2C8 mid-tones. Low saturation, soft cinematic lighting, premium and minimal, lots of negative space. Keep the left half and the lower third dark and empty for slide text; place the main subject in the upper right. No text, no numbers, no logos, no emblems, no brand marks, no watermarks, no recognizable faces, no purple, pink or orange neon, no cartoon or clip-art look.
```

## 이미지 1 — 표지(타이틀) 메인

```
A sleek, unbadged premium electric sedan seen from a low three-quarter rear angle, parked on wet dark asphalt at night. Thin cyan light reflections run along the body line and across the wet road. In the far background, a softly blurred city skyline of Seoul at night with faint cool lights. Calm, quiet, high-end automotive photography, shallow depth of field, mist in the air.
```
→ 끝에 공통 문장을 붙인다.

## 이미지 2 — 아젠다/구분 장 배경 (은은하게)

```
An abstract dark background made of very fine, thin flowing lines like a topographic map or data streams, rendered in dark teal and cool grey on near-black. A few lines glow faintly in cyan in the upper right corner and fade out toward the left. Extremely subtle, low contrast, smooth gradients, no focal object, suitable as a background behind text and tables.
```
→ 끝에 공통 문장을 붙인다. 이 이미지는 위에 글자가 올라가므로 대비를 더 낮게 요청해도 된다 ("even darker and lower contrast").

## 이미지 3 — 창의형 (오픈이노베이션 네트워크)

```
A conceptual, cinematic visualization of an open innovation network between Korea and Germany: a dark glass-like tabletop seen from above at a slight angle, with a minimal glowing map outline of the Korean peninsula on the right and a faint outline of Europe far on the left, connected by a single elegant cyan light arc. Small glowing nodes around Korea represent startups, universities and research labs, linked by thin teal lines. Floating soft particles, depth of field, refined and calm rather than futuristic sci-fi.
```
→ 끝에 공통 문장을 붙인다. 지도 윤곽이 부정확하게 나오면 "abstract, not geographically exact"를 추가.

## 도구별 팁

- **ChatGPT (이미지 생성):** 첫 줄에 "Create a 16:9 landscape image" 라고 명시한다. 결과가 16:9가 아니면 "Same image, extend to 16:9 landscape, keep the subject in the upper right" 로 다시 요청한다. 글자가 섞여 나오면 "remove all text" 로 수정 요청.
- **Gemini:** 첫 줄에 "Generate an image, aspect ratio 16:9" 라고 명시한다. 색이 밝게 나오면 "darker overall, background closer to #0A0E12" 로 수정 요청.
- 두 도구 모두 3장을 한 번에 시키기보다 1장씩 요청하는 편이 규격을 더 잘 지킨다.
- 받은 이미지는 PowerPoint에서 위에 `#0A0E12` 60~80% 불투명도 덮개를 얹으면 템플릿 실사용 장표(Background Scrim)와 같은 톤이 된다.
