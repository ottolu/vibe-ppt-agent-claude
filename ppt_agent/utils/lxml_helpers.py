"""lxml helpers for python-pptx operations not supported by the public API."""

from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from pptx.presentation import Presentation

from pptx.oxml.ns import qn
from copy import deepcopy


def delete_slide(prs: Presentation, slide_idx: int):
    """Delete a slide by index using lxml manipulation."""
    slides = list(prs.slides)
    if slide_idx < 0 or slide_idx >= len(slides):
        raise IndexError(f"Slide index {slide_idx} out of range")

    slide = slides[slide_idx]
    rId = None

    # Find the relationship ID for this slide
    for rel in prs.part.rels.values():
        if rel.target_part == slide.part:
            rId = rel.rId
            break

    if rId is None:
        raise ValueError("Could not find relationship ID for slide")

    # Remove from sldIdLst
    sldIdLst = prs.presentation.find(qn("p:sldIdLst"))
    if sldIdLst is not None:
        for sldId in sldIdLst.findall(qn("p:sldId")):
            if sldId.get(qn("r:id")) == rId:
                sldIdLst.remove(sldId)
                break

    # Remove the relationship
    del prs.part.rels[rId]


def move_slide(prs: Presentation, from_idx: int, to_idx: int):
    """Move a slide from one position to another."""
    sldIdLst = prs.presentation.find(qn("p:sldIdLst"))
    if sldIdLst is None:
        return

    sldIds = list(sldIdLst.findall(qn("p:sldId")))
    if from_idx < 0 or from_idx >= len(sldIds):
        return
    if to_idx < 0 or to_idx >= len(sldIds):
        return

    el = sldIds[from_idx]
    sldIdLst.remove(el)

    remaining = list(sldIdLst.findall(qn("p:sldId")))
    if to_idx >= len(remaining):
        sldIdLst.append(el)
    else:
        remaining[to_idx].addprevious(el)


def reorder_slides(prs: Presentation, new_order: list[int]):
    """Reorder slides according to new_order (list of 0-based indices)."""
    sldIdLst = prs.presentation.find(qn("p:sldIdLst"))
    if sldIdLst is None:
        return

    sldIds = list(sldIdLst.findall(qn("p:sldId")))

    # Remove all
    for el in sldIds:
        sldIdLst.remove(el)

    # Re-add in new order
    for idx in new_order:
        sldIdLst.append(sldIds[idx])


def duplicate_slide(prs: Presentation, slide_idx: int):
    """Duplicate a slide (deep copy)."""
    slides = list(prs.slides)
    if slide_idx < 0 or slide_idx >= len(slides):
        raise IndexError(f"Slide index {slide_idx} out of range")

    template = slides[slide_idx]
    slide_layout = template.slide_layout

    # Add a new slide with the same layout
    new_slide = prs.slides.add_slide(slide_layout)

    # Copy all shapes from template to new slide
    for shape in template.shapes:
        el = deepcopy(shape._element)
        new_slide.shapes._spTree.append(el)

    return new_slide
