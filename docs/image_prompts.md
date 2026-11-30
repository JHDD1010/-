# 격주 덱용 이미지 생성 프롬프트 (ChatGPT 3개 / Gemini 3개)

MB 다크 템플릿("Pioneering Next")과 톤을 맞추기 위한 복사용 프롬프트. 각 블록을 그대로 붙여 넣는다.
한 번에 1장씩 요청한다. 결과 파일은 `templates/assets/` 에 저장한다.

| 항목 | 값 |
|---|---|
| 비율 / 해상도 | 16:9, 3840×2160 권장 (최소 1920×1080) |
| 배경 | `#0A0E12`, `#121A20` |
| 강조색 | 시안 `#00D1E0`, 틸 `#00A6B8` (화면의 5~10%) |
| 중간톤 | `#B8C2C8`, 하이라이트 `#E7EDF0` |
| 구도 | 왼쪽 절반과 아래 1/3은 어둡게 비움 (제목 자리), 주 피사체는 오른쪽 위 |

---

## ChatGPT

### ChatGPT 1 — 표지 메인 (`title_hero.png`)
```
Create a 16:9 landscape image (if 16:9 is not available, make the widest landscape format and keep the subject in the upper right so it can be cropped to 16:9). Make only this one image.

Subject: a sleek, unbadged premium electric sedan seen from a low three-quarter rear angle, parked on wet dark asphalt at night. Thin cyan light reflections run along the body line and across the wet road. In the far background, a softly blurred Seoul city skyline at night with faint cool lights. Calm, quiet, high-end automotive photography, shallow depth of field, light mist.

Style: ultra high resolution (target 3840x2160). Very dark background in near-black #0A0E12 and deep blue-grey #121A20. Use cyan #00D1E0 and teal #00A6B8 only as small accent light, about 5-10% of the image. Cool grey #B8C2C8 mid-tones. Low saturation, soft cinematic lighting, premium and minimal, lots of negative space. Keep the left half and the lower third dark and empty for slide text; place the car in the upper right.

Do not include: any text, numbers, logos, emblems, badges, brand marks, license plates, watermarks, recognizable faces, purple/pink/orange neon, cartoon or clip-art look.
```

### ChatGPT 2 — 아젠다·구분 장 배경 (`section_bg.png`)
```
Create a 16:9 landscape image (if 16:9 is not available, make the widest landscape format). Make only this one image.

Subject: an abstract dark background made of very fine, thin flowing lines like a topographic map or data streams, in dark teal and cool grey on near-black. A few lines glow faintly in cyan in the upper right corner and fade out toward the left. Extremely subtle, very low contrast, smooth gradients, no focal object. It will sit behind text and tables, so it must stay calm and dark everywhere.

Style: ultra high resolution (target 3840x2160). Background near-black #0A0E12 and deep blue-grey #121A20. Cyan #00D1E0 and teal #00A6B8 only as faint accent, under 5% of the image. Cool grey #B8C2C8 for the faint lines. Low saturation, minimal, premium.

Do not include: any text, numbers, logos, shapes that look like icons, watermarks, purple/pink/orange colors, bright spots in the left or center area.
```

### ChatGPT 3 — 창의형: 한국·독일 오픈이노베이션 네트워크 (`creative_network.png`)
```
Create a 16:9 landscape image (if 16:9 is not available, make the widest landscape format and keep the main elements on the right side). Make only this one image. You may be creative with the composition, but keep the color palette and mood below.

Subject: a conceptual, cinematic visualization of an open innovation network between Korea and Germany. A dark glass-like tabletop seen from above at a slight angle. On the right, a minimal glowing outline of the Korean peninsula (abstract, not geographically exact); far on the left, a faint outline of Europe. They are connected by one elegant cyan light arc. Small glowing nodes around Korea represent startups, universities and research labs, linked by thin teal lines. Floating soft particles, depth of field. Refined and calm, not sci-fi.

Style: ultra high resolution (target 3840x2160). Very dark background #0A0E12 and #121A20. Cyan #00D1E0 and teal #00A6B8 as accent light only, about 5-10% of the image. Cool grey #B8C2C8 mid-tones, highlights #E7EDF0. Low saturation, soft lighting, premium and minimal. Keep the lower third dark and quiet for slide text.

Do not include: any text, labels, numbers, flags, logos, brand marks, watermarks, faces, purple/pink/orange neon, cartoon or clip-art look.
```

**ChatGPT 수정 요청 예시**
- 비율이 다를 때: `Same image, extend the canvas to 16:9 landscape, keep the subject in the upper right.`
- 글자가 섞였을 때: `Same image, remove all text, letters and logos.`
- 너무 밝을 때: `Make it darker overall; the background should be close to #0A0E12.`

---

## Gemini

### Gemini 1 — 표지 메인 (`title_hero.png`)
```
Generate an image, aspect ratio 16:9, highest available resolution (target 3840x2160). Generate only one image.

A sleek, unbadged premium electric sedan seen from a low three-quarter rear angle, parked on wet dark asphalt at night. Thin cyan light reflections run along the body line and across the wet road. In the far background, a softly blurred Seoul city skyline at night with faint cool lights. Calm, quiet, high-end automotive photography, shallow depth of field, light mist.

Color and composition: overall very dark; background near-black #0A0E12 and deep blue-grey #121A20. Cyan #00D1E0 and teal #00A6B8 only as small accent light (about 5-10% of the image). Cool grey #B8C2C8 mid-tones. Low saturation, soft cinematic lighting, minimal and premium. The left half and the lower third must stay dark and empty for slide text; the car sits in the upper right.

Exclude: text, numbers, logos, emblems, badges, license plates, brand marks, watermarks, faces, purple/pink/orange neon, cartoon style.
```

### Gemini 2 — 아젠다·구분 장 배경 (`section_bg.png`)
```
Generate an image, aspect ratio 16:9, highest available resolution (target 3840x2160). Generate only one image.

An abstract dark background of very fine, thin flowing lines like a topographic map or data streams, in dark teal and cool grey on near-black. A few lines glow faintly in cyan in the upper right corner and fade out toward the left. Extremely subtle, very low contrast, smooth gradients, no focal object, designed to sit behind text and tables.

Color: near-black #0A0E12 and deep blue-grey #121A20; faint lines in cool grey #B8C2C8; cyan #00D1E0 and teal #00A6B8 under 5% of the image. Low saturation, minimal, premium.

Exclude: text, numbers, logos, icon-like shapes, watermarks, purple/pink/orange colors, bright areas in the left or center.
```

### Gemini 3 — 창의형: 모빌리티 혁신의 흐름 (`creative_flow.png`)
```
Generate an image, aspect ratio 16:9, highest available resolution (target 3840x2160). Generate only one image. Be creative with the composition while keeping the palette and mood below.

A cinematic, abstract scene about mobility innovation: a long, dark tunnel-like space made of smooth curved panels, with ribbons of cyan and teal light flowing from the far distance toward the upper right, as if ideas are moving forward. Along the light ribbons, small translucent glass cubes and spheres float, suggesting startups, research and new technology. Subtle reflections on a dark glossy floor, soft volumetric light, depth of field. Elegant and calm, not sci-fi or game-like.

Color and composition: very dark overall, near-black #0A0E12 and deep blue-grey #121A20; cyan #00D1E0 and teal #00A6B8 as accent light only (about 5-10%); cool grey #B8C2C8 mid-tones, highlights #E7EDF0. Low saturation, premium, minimal. Keep the left half and lower third darker and quieter for slide text.

Exclude: text, numbers, logos, brand marks, cars with badges, watermarks, faces, purple/pink/orange neon, cartoon style.
```

**Gemini 수정 요청 예시**
- 너무 밝을 때: `Darker overall, background closer to #0A0E12, keep the same composition.`
- 비율이 다를 때: `Same image, aspect ratio 16:9.`
- 글자가 섞였을 때: `Same image without any text or logos.`

---

## 공통 팁

- 3장을 한 번에 시키지 말고 1장씩 요청한다. 규격을 더 잘 지킨다.
- 지도·국가 윤곽이 어색하면 "abstract, not geographically exact"를 넣는다.
- PowerPoint에서 이미지 위에 `#0A0E12` 60~80% 불투명도 사각형을 얹으면 템플릿 실사용 장표(Background Scrim)와 같은 톤이 된다.
