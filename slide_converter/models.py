"""파이프라인 전반에서 쓰는 데이터 모델.

- Source*  : 원본 .pptx 에서 추출한 내용
- Planned* : 템플릿에 배치할 슬라이드 계획 (Claude 또는 단순 변환기가 생성)
"""

from __future__ import annotations

from dataclasses import dataclass, field

from pydantic import BaseModel, Field


# ---------------------------------------------------------------------------
# 원본 추출 결과
# ---------------------------------------------------------------------------


@dataclass
class SourceParagraph:
    text: str
    level: int = 0
    block: int = 0  # 같은 도형(텍스트 상자)에서 나온 단락은 같은 번호


@dataclass
class SourceTable:
    rows: list[list[str]]


@dataclass
class SourceImage:
    id: str
    blob: bytes
    ext: str
    width: int  # EMU
    height: int  # EMU
    description: str = ""


@dataclass
class SourceSlide:
    number: int
    title: str = ""
    subtitle: str = ""
    layout_name: str = ""
    is_title_slide: bool = False  # 원본에서 표지용 제목(CENTER_TITLE)을 쓴 슬라이드
    paragraphs: list[SourceParagraph] = field(default_factory=list)
    tables: list[SourceTable] = field(default_factory=list)
    images: list[SourceImage] = field(default_factory=list)
    notes: str = ""
    other: list[str] = field(default_factory=list)  # 차트 등 옮기지 못한 요소 메모

    def to_prompt_dict(self) -> dict:
        """Claude 에 넘길 텍스트 표현 (이미지 바이너리 제외)."""
        blocks: dict[int, list[str]] = {}
        for p in self.paragraphs:
            blocks.setdefault(p.block, []).append(("  " * p.level) + p.text)
        return {
            "number": self.number,
            "source_layout": self.layout_name,
            "is_cover": self.is_title_slide,
            "title": self.title,
            "subtitle": self.subtitle,
            # 텍스트 상자 단위로 묶은 단락 (도형 하나 = 블록 하나, 들여쓰기 = 수준)
            "text_blocks": list(blocks.values()),
            "tables": [t.rows for t in self.tables],
            "images": [
                {
                    "id": im.id,
                    "description": im.description,
                    "aspect_ratio": round(im.width / im.height, 2) if im.height else None,
                }
                for im in self.images
            ],
            "notes": self.notes,
            "other_elements": self.other,
        }


# ---------------------------------------------------------------------------
# 변환 계획 (Claude structured output 스키마)
# ---------------------------------------------------------------------------


class Bullet(BaseModel):
    text: str = Field(description="글머리 한 줄. 템플릿 문체 규칙을 따른다.")
    level: int = Field(description="들여쓰기 수준. 0이 최상위, 최대 4.")


class Table(BaseModel):
    header: list[str]
    rows: list[list[str]]
    font_size: int | None = Field(default=None, description="표 글자 크기(pt). 비우면 설정값. 행이 많을 때만 줄인다")
    links: list[list[str]] | None = Field(default=None, description="rows 와 같은 모양의 URL 목록 (링크 없는 칸은 빈 문자열). 해당 칸 텍스트에 하이퍼링크를 건다")


class Column(BaseModel):
    """나란히 놓는 설명 칸 (예: 문제 / 기술 / 결과). 위에서부터 그림 → 소제목 → 글머리."""

    heading: str
    bullets: list[str] = Field(default_factory=list)
    image_path: str | None = Field(default=None, description="넣을 그림 파일 경로")
    image_note: str | None = Field(default=None, description="그림이 아직 없을 때 빈 칸에 적을 안내 (예: 'Insert: p.5 dashboard screenshot')")


class Stat(BaseModel):
    """큰 숫자 + 짧은 설명 (인포그래픽 줄)."""

    value: str
    label: str


class Phase(BaseModel):
    """가로 타임라인의 한 구간."""

    dates: str
    label: str
    items: list[str] = Field(default_factory=list)
    muted: bool = Field(default=False, description="휴가처럼 작업이 없는 구간 (흐리게 표시)")


class PlannedSlide(BaseModel):
    layout: str = Field(description="템플릿 레이아웃 카탈로그에 있는 레이아웃 이름 그대로")
    section: str | None = Field(default=None, description="이 슬라이드부터 시작하는 섹션 이름. 섹션이 필요할 때만 쓴다 (기본: 섹션 없음)")
    title: str
    subtitle: str | None = Field(default=None, description="부제/핵심 메시지(헤드라인). 레이아웃에 부제 영역이 있거나 스타일 가이드가 요구할 때 사용")
    bullets: list[Bullet] = Field(default_factory=list)
    table: Table | None = None
    image_ids: list[str] = Field(default_factory=list, description="원본에서 가져올 이미지 id 목록")
    columns: list[Column] = Field(default_factory=list, description="나란히 놓는 설명 칸. 쓰면 글머리·표·이미지 대신 본문 영역을 칸으로 나눈다")
    stat_cards: bool = Field(default=False, description="큰 숫자를 테두리 있는 카드로 그림")
    timeline: list[Phase] = Field(default_factory=list, description="가로 타임라인 도식 (본문 영역 전체 사용)")
    stats: list[Stat] = Field(default_factory=list, description="본문 맨 위에 한 줄로 놓는 큰 숫자 (예: 포스트 수, 분야별 건수)")
    footnote: str = Field(default="", description="각주/출처 (레이아웃에 각주 칸이 있을 때 슬라이드 하단에 작게 표시)")
    notes: str = Field(default="", description="발표자 노트")
    source_slides: list[int] = Field(default_factory=list, description="이 슬라이드의 근거가 된 원본 슬라이드 번호")


class DeckPlan(BaseModel):
    slides: list[PlannedSlide]
