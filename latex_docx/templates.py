"""Page setups for programmatic documents.

`tdj` is the optional bilingual journal layout. The others are everyday documents.
`plain` is the same setup as `note`, kept so older commands still work.

Journal submission layouts (bilingual Times, justified body):
`bre` — Biomedical Radioelectronics (RCSI): 12 pt, single spacing, anonymous.
`leti` — Izvestiya Vuzov Rossii. Radioelectronics: 11 pt, 1.1 spacing, LETI margins.
`dspa` — Digital Signal Processing: 12 pt, 1.5 spacing.
`yuzgu` — Izvestiya SWSU Medical Instrumentation: 14 pt, single spacing, L/T/B 2.5 cm, R 2 cm.
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Optional


@dataclass(frozen=True)
class TemplateProfile:
    key: str
    one_block: bool
    checklist: bool
    show_udc: bool
    labeled_front: bool
    font: str
    body_pt: float
    margin_in: float  # left; also right/top/bottom when the others are None
    line_spacing: float
    first_indent_in: float
    body_align: str
    title_align: str
    margin_right_in: Optional[float] = None
    margin_tb_in: Optional[float] = None
    # Blind-review manuscript: drop authors, affiliations, authors_info.
    anonymous: bool = False


def _profile(
    key: str,
    *,
    one_block: bool = True,
    checklist: bool = False,
    show_udc: bool = False,
    labeled_front: bool = True,
    font: str = "Calibri",
    body_pt: float = 11,
    margin_in: float = 1.0,
    line_spacing: float = 1.15,
    first_indent_in: float = 0,
    body_align: str = "left",
    title_align: str = "left",
    margin_right_in: Optional[float] = None,
    margin_tb_in: Optional[float] = None,
    anonymous: bool = False,
) -> TemplateProfile:
    return TemplateProfile(
        key=key,
        one_block=one_block,
        checklist=checklist,
        show_udc=show_udc,
        labeled_front=labeled_front,
        font=font,
        body_pt=body_pt,
        margin_in=margin_in,
        line_spacing=line_spacing,
        first_indent_in=first_indent_in,
        body_align=body_align,
        title_align=title_align,
        margin_right_in=margin_right_in,
        margin_tb_in=margin_tb_in,
        anonymous=anonymous,
    )


_ARTICLE = _profile(
    "article",
    show_udc=True,
    font="Times New Roman",
    body_pt=14,
    margin_in=0.79,
    line_spacing=1.5,
    first_indent_in=0.49,
    body_align="justify",
    title_align="center",
)

_JOURNAL = dict(
    one_block=False,
    show_udc=True,
    font="Times New Roman",
    body_align="justify",
    title_align="center",
)

PROFILES = {
    "note": _profile("note", show_udc=True),
    "letter": _profile(
        "letter",
        labeled_front=False,
        body_pt=12,
        margin_in=1.15,
        line_spacing=1.08,
    ),
    "memo": _profile(
        "memo",
        labeled_front=False,
        margin_in=0.85,
        line_spacing=1.08,
    ),
    "report": _profile(
        "report",
        show_udc=True,
        font="Times New Roman",
        body_pt=12,
        margin_in=0.9,
        line_spacing=1.15,
        first_indent_in=0.3,
        body_align="justify",
        title_align="center",
    ),
    "article": _ARTICLE,
    "plain": _profile("plain", show_udc=True),
    "tdj": _profile(
        "tdj",
        checklist=True,
        body_pt=14,
        margin_in=0.79,
        line_spacing=1.5,
        first_indent_in=0.49,
        **_JOURNAL,
    ),
    # Биомедицинская радиоэлектроника (RCSI): 12 pt, одинарный интервал, слепая версия.
    "bre": _profile(
        "bre",
        body_pt=12,
        margin_in=0.79,
        line_spacing=1.0,
        first_indent_in=0.49,
        anonymous=True,
        **_JOURNAL,
    ),
    # Известия вузов России. Радиоэлектроника (ЛЭТИ): 11 pt, 1.1, поля 2.25/2.5 см.
    "leti": _profile(
        "leti",
        body_pt=11,
        margin_in=0.886,  # 2.25 cm L/R
        margin_tb_in=0.984,  # 2.5 cm T/B
        line_spacing=1.1,
        first_indent_in=0.236,  # 0.6 cm
        **_JOURNAL,
    ),
    # Цифровая обработка сигналов: 12 pt, 1.5.
    "dspa": _profile(
        "dspa",
        body_pt=12,
        margin_in=0.79,
        line_spacing=1.5,
        first_indent_in=0.49,
        **_JOURNAL,
    ),
    # Известия ЮЗГУ … Медицинское приборостроение: 14 pt, одинарный;
    # поля слева/сверху/снизу 2.5 см, справа 2 см; абзац 1.5 см.
    "yuzgu": _profile(
        "yuzgu",
        body_pt=14,
        margin_in=0.984,  # 2.5 cm left
        margin_right_in=0.787,  # 2 cm right
        margin_tb_in=0.984,  # 2.5 cm top/bottom
        line_spacing=1.0,
        first_indent_in=0.591,  # 1.5 cm
        **_JOURNAL,
    ),
}

TEMPLATES = tuple(PROFILES)


def profile_for(name: str | None) -> TemplateProfile:
    key = (name or "note").strip().lower()
    if key not in PROFILES:
        known = ", ".join(TEMPLATES)
        raise ValueError(f"Unknown template {name!r}. Use one of: {known}.")
    return PROFILES[key]
