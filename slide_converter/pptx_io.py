""".pptx / .potx 열기와 템플릿 슬라이드 정리 유틸리티."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import uuid

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

_TEMPLATE_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
_PRES_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


def open_presentation(path: str | Path):
    """.pptx 는 그대로, .potx 는 content-type 을 바꿔 python-pptx 로 연다."""
    path = Path(path)
    if path.suffix.lower() != ".potx":
        return Presentation(str(path))

    src = zipfile.ZipFile(path)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = data.replace(_TEMPLATE_CT.encode(), _PRES_CT.encode())
            dst.writestr(item, data)
    buf.seek(0)
    return Presentation(buf)


_SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def remove_all_slides(prs) -> None:
    """템플릿 파일에 들어 있는 예시 슬라이드와 섹션을 모두 삭제한다 (레이아웃/마스터는 유지)."""
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)
    clear_sections(prs)


def _section_ext(prs):
    root = prs.part._element
    for ext in root.iter(qn("p:ext")):
        if ext.get("uri") == _SECTION_EXT_URI:
            return ext
    return None


def clear_sections(prs) -> None:
    """섹션 목록을 지운다 (템플릿 덱에서 딸려 온 섹션 제거)."""
    ext = _section_ext(prs)
    if ext is not None:
        parent = ext.getparent()
        parent.remove(ext)
        if len(parent) == 0:
            parent.getparent().remove(parent)


def set_sections(prs, sections: list[tuple[str, list[int]]]) -> None:
    """섹션을 새로 만든다. sections = [(섹션 이름, [슬라이드 번호(0부터)]), ...]"""
    clear_sections(prs)
    if not sections:
        return
    ids = [sid.get("id") for sid in prs.slides._sldIdLst]
    root = prs.part._element
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(root, qn("p:extLst"))
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", _SECTION_EXT_URI)
    lst = etree.SubElement(ext, f"{{{_P14}}}sectionLst", nsmap={"p14": _P14})
    for name, idxs in sections:
        sec = etree.SubElement(lst, f"{{{_P14}}}section")
        sec.set("name", name)
        sec.set("id", "{" + str(uuid.uuid4()).upper() + "}")
        sl = etree.SubElement(sec, f"{{{_P14}}}sldIdLst")
        for i in idxs:
            etree.SubElement(sl, f"{{{_P14}}}sldId").set("id", ids[i])


def get_sections(prs) -> list[tuple[str, list[int]]]:
    """현재 섹션 구성을 (이름, [슬라이드 번호]) 로 돌려준다. 섹션이 없으면 빈 목록."""
    ext = _section_ext(prs)
    if ext is None:
        return []
    pos = {sid.get("id"): i for i, sid in enumerate(prs.slides._sldIdLst)}
    out = []
    for sec in ext.iter(f"{{{_P14}}}section"):
        idxs = [pos[x.get("id")] for x in sec.iter(f"{{{_P14}}}sldId") if x.get("id") in pos]
        out.append((sec.get("name"), idxs))
    return out
