"""Animation and transition tools via lxml XML manipulation."""

from __future__ import annotations

from ppt_agent.tools.base import Tool, ToolResult


class SetTransitionTool(Tool):
    name = "set_transition"
    description = "Set a slide transition effect. Supported types: fade, push, wipe, split, cover, uncover, dissolve, cut, random."
    input_schema = {
        "type": "object",
        "properties": {
            "slide_number": {"type": "integer", "description": "1-based slide number"},
            "transition_type": {
                "type": "string",
                "enum": ["fade", "push", "wipe", "split", "cover", "uncover", "dissolve", "cut", "random"],
                "description": "Transition effect type",
            },
            "duration": {
                "type": "number",
                "description": "Transition duration in seconds (default 0.7)",
            },
            "direction": {
                "type": "string",
                "enum": ["left", "right", "up", "down"],
                "description": "Direction for directional transitions (push, wipe, cover, uncover)",
            },
            "advance_after": {
                "type": "number",
                "description": "Auto-advance after N seconds (optional, omit for click-only)",
            },
        },
        "required": ["slide_number", "transition_type"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        from lxml import etree
        from pptx.oxml.ns import qn

        handle = session.get_active_ppt()
        slide = handle.get_slide(input_data["slide_number"] - 1)
        if slide is None:
            return ToolResult.error(f"Invalid slide number {input_data['slide_number']}")

        transition_type = input_data["transition_type"]
        duration_ms = int(input_data.get("duration", 0.7) * 1000)
        direction = input_data.get("direction")

        # Remove existing transition
        slide_el = slide._element
        for old in slide_el.findall(qn("p:transition")):
            slide_el.remove(old)

        # Build transition XML
        trans_el = etree.SubElement(slide_el, qn("p:transition"))
        trans_el.set("spd", _speed_from_ms(duration_ms))
        # Use raw namespace for p14:dur (not in python-pptx nsmap)
        p14_ns = "http://schemas.microsoft.com/office/powerpoint/2010/main"
        trans_el.set("{%s}dur" % p14_ns, str(duration_ms))

        # Add transition type element
        type_map = {
            "fade": ("p:fade", {}),
            "push": ("p:push", {"dir": _dir_map(direction, "l")}),
            "wipe": ("p:wipe", {"dir": _dir_map(direction, "d")}),
            "split": ("p:split", {"orient": "horz", "dir": "out"}),
            "cover": ("p:cover", {"dir": _dir_map(direction, "l")}),
            "uncover": ("p:uncover", {"dir": _dir_map(direction, "l")}),
            "dissolve": ("p:dissolve", {}),
            "cut": ("p:cut", {}),
            "random": ("p:random", {}),
        }

        tag, attrs = type_map.get(transition_type, ("p:fade", {}))
        type_el = etree.SubElement(trans_el, qn(tag))
        for k, v in attrs.items():
            type_el.set(k, v)

        # Auto-advance
        if "advance_after" in input_data:
            trans_el.set("advTm", str(int(input_data["advance_after"] * 1000)))
            trans_el.set("advClick", "0")

        handle.dirty = True
        return ToolResult.ok(
            f"Set {transition_type} transition on slide {input_data['slide_number']} ({duration_ms}ms)",
            summary=f"Set {transition_type} transition on slide {input_data['slide_number']}",
        )


class SetAllTransitionsTool(Tool):
    name = "set_all_transitions"
    description = "Set the same transition effect on all slides at once."
    input_schema = {
        "type": "object",
        "properties": {
            "transition_type": {
                "type": "string",
                "enum": ["fade", "push", "wipe", "split", "cover", "uncover", "dissolve", "cut", "random"],
                "description": "Transition effect type",
            },
            "duration": {
                "type": "number",
                "description": "Transition duration in seconds (default 0.7)",
            },
        },
        "required": ["transition_type"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        count = handle.slide_count

        # Use SetTransitionTool for each slide
        tool = SetTransitionTool()
        for i in range(count):
            params = {
                "slide_number": i + 1,
                "transition_type": input_data["transition_type"],
            }
            if "duration" in input_data:
                params["duration"] = input_data["duration"]
            await tool.execute(params, session)

        handle.dirty = True
        return ToolResult.ok(
            f"Set {input_data['transition_type']} transition on all {count} slides",
            summary=f"Set {input_data['transition_type']} on all {count} slides",
        )


class AddEntranceAnimationTool(Tool):
    name = "add_entrance_animation"
    description = "Add an entrance animation to a shape. The shape will animate when the slide is shown. Supported effects: appear, fade_in, fly_in, wipe, zoom_in, bounce."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {"type": "integer", "description": "Shape ID to animate"},
            "effect": {
                "type": "string",
                "enum": ["appear", "fade_in", "fly_in", "wipe", "zoom_in", "bounce"],
                "description": "Animation effect type",
            },
            "duration": {
                "type": "number",
                "description": "Animation duration in seconds (default 0.5)",
            },
            "delay": {
                "type": "number",
                "description": "Delay before animation starts in seconds (default 0)",
            },
            "trigger": {
                "type": "string",
                "enum": ["on_click", "with_previous", "after_previous"],
                "description": "When to trigger the animation (default with_previous)",
            },
            "direction": {
                "type": "string",
                "enum": ["left", "right", "top", "bottom"],
                "description": "Direction for fly_in and wipe effects",
            },
        },
        "required": ["shape_id", "effect"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        shape_result = handle.get_shape(input_data["shape_id"])
        if shape_result is None:
            return ToolResult.error(f"Shape {input_data['shape_id']} not found")

        slide_idx, shape = shape_result
        slide = handle.get_slide(slide_idx)

        effect = input_data["effect"]
        preset_id = _entrance_preset_id(effect)
        direction = input_data.get("direction", "bottom")
        preset_subtype = _preset_subtype(effect, direction)

        result = _build_animation_xml(
            slide=slide,
            shape=shape,
            preset_class="entr",
            preset_id=preset_id,
            preset_subtype=preset_subtype,
            duration=input_data.get("duration", 0.5),
            delay=input_data.get("delay", 0),
            trigger=input_data.get("trigger", "with_previous"),
            effect=effect,
            direction=direction,
        )
        if result is not None:
            return ToolResult.error(result)

        handle.dirty = True
        return ToolResult.ok(
            f"Added {effect} animation to shape [{input_data['shape_id']}] on slide {slide_idx + 1}",
            summary=f"Added {effect} animation to shape [{input_data['shape_id']}]",
        )


class AddExitAnimationTool(Tool):
    name = "add_exit_animation"
    description = "Add an exit animation to a shape. The shape will animate out during the slide show. Supported effects: disappear, fade_out, fly_out, wipe_out, zoom_out, shrink."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {"type": "integer", "description": "Shape ID to animate"},
            "effect": {
                "type": "string",
                "enum": ["disappear", "fade_out", "fly_out", "wipe_out", "zoom_out", "shrink"],
                "description": "Exit animation effect type",
            },
            "duration": {
                "type": "number",
                "description": "Animation duration in seconds (default 0.5)",
            },
            "delay": {
                "type": "number",
                "description": "Delay before animation starts in seconds (default 0)",
            },
            "trigger": {
                "type": "string",
                "enum": ["on_click", "with_previous", "after_previous"],
                "description": "When to trigger the animation (default with_previous)",
            },
            "direction": {
                "type": "string",
                "enum": ["left", "right", "top", "bottom"],
                "description": "Direction for fly_out and wipe_out effects",
            },
        },
        "required": ["shape_id", "effect"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        shape_result = handle.get_shape(input_data["shape_id"])
        if shape_result is None:
            return ToolResult.error(f"Shape {input_data['shape_id']} not found")

        slide_idx, shape = shape_result
        slide = handle.get_slide(slide_idx)

        effect = input_data["effect"]
        preset_id = _exit_preset_id(effect)
        direction = input_data.get("direction", "bottom")
        preset_subtype = _preset_subtype(effect, direction)

        result = _build_animation_xml(
            slide=slide,
            shape=shape,
            preset_class="exit",
            preset_id=preset_id,
            preset_subtype=preset_subtype,
            duration=input_data.get("duration", 0.5),
            delay=input_data.get("delay", 0),
            trigger=input_data.get("trigger", "with_previous"),
            effect=effect,
            direction=direction,
        )
        if result is not None:
            return ToolResult.error(result)

        handle.dirty = True
        return ToolResult.ok(
            f"Added {effect} exit animation to shape [{input_data['shape_id']}] on slide {slide_idx + 1}",
            summary=f"Added {effect} exit animation to shape [{input_data['shape_id']}]",
        )


class AddEmphasisAnimationTool(Tool):
    name = "add_emphasis_animation"
    description = "Add an emphasis animation to a shape. The shape will be highlighted/animated in place. Supported effects: pulse, spin, grow_shrink, color_change, teeter."
    input_schema = {
        "type": "object",
        "properties": {
            "shape_id": {"type": "integer", "description": "Shape ID to animate"},
            "effect": {
                "type": "string",
                "enum": ["pulse", "spin", "grow_shrink", "color_change", "teeter"],
                "description": "Emphasis animation effect type",
            },
            "duration": {
                "type": "number",
                "description": "Animation duration in seconds (default 0.5)",
            },
            "delay": {
                "type": "number",
                "description": "Delay before animation starts in seconds (default 0)",
            },
            "trigger": {
                "type": "string",
                "enum": ["on_click", "with_previous", "after_previous"],
                "description": "When to trigger the animation (default with_previous)",
            },
        },
        "required": ["shape_id", "effect"],
    }
    mutates_ppt = True

    async def execute(self, input_data, session) -> ToolResult:
        if not session.has_active_ppt():
            return ToolResult.error("No presentation is currently open")

        handle = session.get_active_ppt()
        shape_result = handle.get_shape(input_data["shape_id"])
        if shape_result is None:
            return ToolResult.error(f"Shape {input_data['shape_id']} not found")

        slide_idx, shape = shape_result
        slide = handle.get_slide(slide_idx)

        effect = input_data["effect"]
        preset_id = _emphasis_preset_id(effect)

        result = _build_animation_xml(
            slide=slide,
            shape=shape,
            preset_class="emph",
            preset_id=preset_id,
            preset_subtype=0,
            duration=input_data.get("duration", 0.5),
            delay=input_data.get("delay", 0),
            trigger=input_data.get("trigger", "with_previous"),
            effect=effect,
        )
        if result is not None:
            return ToolResult.error(result)

        handle.dirty = True
        return ToolResult.ok(
            f"Added {effect} emphasis animation to shape [{input_data['shape_id']}] on slide {slide_idx + 1}",
            summary=f"Added {effect} emphasis on shape [{input_data['shape_id']}]",
        )


def _speed_from_ms(ms: int) -> str:
    if ms <= 500:
        return "fast"
    elif ms <= 1000:
        return "med"
    return "slow"


def _dir_map(direction: str | None, default: str) -> str:
    mapping = {"left": "l", "right": "r", "up": "u", "down": "d"}
    if direction:
        return mapping.get(direction, default)
    return default


def _entrance_preset_id(effect: str) -> int:
    ids = {
        "appear": 1,
        "fade_in": 10,
        "fly_in": 2,
        "wipe": 22,
        "zoom_in": 53,
        "bounce": 26,
    }
    return ids.get(effect, 1)


def _exit_preset_id(effect: str) -> int:
    ids = {
        "disappear": 1,
        "fade_out": 10,
        "fly_out": 2,
        "wipe_out": 22,
        "zoom_out": 53,
        "shrink": 55,
    }
    return ids.get(effect, 1)


def _emphasis_preset_id(effect: str) -> int:
    ids = {
        "pulse": 10,
        "spin": 8,
        "grow_shrink": 6,
        "color_change": 2,
        "teeter": 15,
    }
    return ids.get(effect, 10)


def _preset_subtype(effect: str, direction: str) -> int:
    if effect in ("fly_in", "fly_out"):
        subtypes = {"bottom": 4, "left": 8, "right": 2, "top": 1}
        return subtypes.get(direction, 4)
    if effect in ("wipe", "wipe_out"):
        subtypes = {"bottom": 4, "left": 8, "right": 2, "top": 1}
        return subtypes.get(direction, 4)
    return 0


def _shape_target(shape) -> str:
    """Get the spTgt value for a shape."""
    return str(shape.shape_id)


def _build_animation_xml(
    slide, shape, preset_class: str, preset_id: int, preset_subtype: int,
    duration: float, delay: float, trigger: str,
    effect: str, direction: str = "bottom",
) -> str | None:
    """Build animation XML for entrance/exit/emphasis.

    Returns None on success, or an error message string on failure.
    """
    from lxml import etree
    from pptx.oxml.ns import qn

    slide_el = slide._element
    duration_ms = int(duration * 1000)
    delay_ms = int(delay * 1000)

    # Get or create timing element
    timing = slide_el.find(qn("p:timing"))
    if timing is None:
        timing = etree.SubElement(slide_el, qn("p:timing"))

    tnLst = timing.find(qn("p:tnLst"))
    if tnLst is None:
        tnLst = etree.SubElement(timing, qn("p:tnLst"))

    # Get or create the main parallel sequence
    par = tnLst.find(qn("p:par"))
    if par is None:
        par = etree.SubElement(tnLst, qn("p:par"))
        cTn_main = etree.SubElement(par, qn("p:cTn"))
        cTn_main.set("id", "1")
        cTn_main.set("dur", "indefinite")
        cTn_main.set("restart", "never")
        cTn_main.set("nodeType", "tmRoot")
        childTnLst = etree.SubElement(cTn_main, qn("p:childTnLst"))
    else:
        cTn_main = par.find(qn("p:cTn"))
        childTnLst = cTn_main.find(qn("p:childTnLst"))
        if childTnLst is None:
            childTnLst = etree.SubElement(cTn_main, qn("p:childTnLst"))

    # Find next available ID
    all_ids = [int(el.get("id", "0")) for el in slide_el.iter() if el.get("id", "").isdigit()]
    next_id = max(all_ids) + 1 if all_ids else 2

    # Build the animation sequence
    seq_par = etree.SubElement(childTnLst, qn("p:par"))
    seq_cTn = etree.SubElement(seq_par, qn("p:cTn"))
    seq_cTn.set("id", str(next_id))
    seq_cTn.set("fill", "hold")
    next_id += 1

    # Trigger
    stCondLst = etree.SubElement(seq_cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    if trigger == "on_click":
        cond.set("delay", "0")
        cond.set("evt", "onClick")
        tn_ref = etree.SubElement(cond, qn("p:tgtEl"))
        etree.SubElement(tn_ref, qn("p:sldTgt"))
    elif trigger == "after_previous":
        cond.set("delay", str(delay_ms))
        cond.set("evt", "onEnd")
        tn_ref = etree.SubElement(cond, qn("p:tn"))
        tn_ref.set("val", str(next_id - 2) if next_id > 3 else "2")
    else:  # with_previous
        cond.set("delay", str(delay_ms))

    seq_childTnLst = etree.SubElement(seq_cTn, qn("p:childTnLst"))

    # Inner par for the actual animation
    inner_par = etree.SubElement(seq_childTnLst, qn("p:par"))
    inner_cTn = etree.SubElement(inner_par, qn("p:cTn"))
    inner_cTn.set("id", str(next_id))
    inner_cTn.set("presetID", str(preset_id))
    inner_cTn.set("presetClass", preset_class)
    inner_cTn.set("presetSubtype", str(preset_subtype))
    inner_cTn.set("fill", "hold")
    inner_cTn.set("nodeType", "afterEffect" if trigger == "after_previous" else "clickEffect")
    next_id += 1

    inner_stCondLst = etree.SubElement(inner_cTn, qn("p:stCondLst"))
    inner_cond = etree.SubElement(inner_stCondLst, qn("p:cond"))
    inner_cond.set("delay", "0")

    inner_childTnLst = etree.SubElement(inner_cTn, qn("p:childTnLst"))

    # Add the animation effect element based on preset class
    if preset_class == "entr":
        _add_entrance_effect(inner_childTnLst, shape, next_id, duration_ms, effect, direction)
    elif preset_class == "exit":
        _add_exit_effect(inner_childTnLst, shape, next_id, duration_ms, effect, direction)
    elif preset_class == "emph":
        _add_emphasis_effect(inner_childTnLst, shape, next_id, duration_ms, effect)

    # Validate the timing tree
    return _validate_timing_tree(slide_el)


def _add_entrance_effect(parent, shape, next_id, duration_ms, effect, direction):
    if effect == "appear":
        _add_appear_anim(parent, shape, next_id, duration_ms)
    elif effect in ("fade_in", "dissolve"):
        _add_fade_anim(parent, shape, next_id, duration_ms, "in")
    elif effect == "fly_in":
        _add_fly_anim(parent, shape, next_id, duration_ms, direction, "in")
    else:
        _add_fade_anim(parent, shape, next_id, duration_ms, "in")


def _add_exit_effect(parent, shape, next_id, duration_ms, effect, direction):
    if effect == "disappear":
        _add_disappear_anim(parent, shape, next_id, duration_ms)
    elif effect == "fly_out":
        _add_fly_anim(parent, shape, next_id, duration_ms, direction, "out")
    else:
        _add_fade_anim(parent, shape, next_id, duration_ms, "out")


def _add_emphasis_effect(parent, shape, next_id, duration_ms, effect):
    if effect == "spin":
        _add_spin_anim(parent, shape, next_id, duration_ms)
    elif effect == "grow_shrink":
        _add_grow_shrink_anim(parent, shape, next_id, duration_ms)
    else:
        # pulse, color_change, teeter — use animEffect with fade as fallback
        _add_emphasis_generic(parent, shape, next_id, duration_ms)


def _add_appear_anim(parent, shape, next_id, duration_ms):
    from lxml import etree
    from pptx.oxml.ns import qn

    set_el = etree.SubElement(parent, qn("p:set"))
    cBhvr = etree.SubElement(set_el, qn("p:cBhvr"))
    cTn = etree.SubElement(cBhvr, qn("p:cTn"))
    cTn.set("id", str(next_id))
    cTn.set("dur", str(max(duration_ms, 1)))
    cTn.set("fill", "hold")
    stCondLst = etree.SubElement(cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    cond.set("delay", "0")
    tgtEl = etree.SubElement(cBhvr, qn("p:tgtEl"))
    spTgt = etree.SubElement(tgtEl, qn("p:spTgt"))
    spTgt.set("spid", _shape_target(shape))
    to = etree.SubElement(set_el, qn("p:to"))
    strVal = etree.SubElement(to, qn("p:strVal"))
    strVal.set("val", "visible")


def _add_disappear_anim(parent, shape, next_id, duration_ms):
    from lxml import etree
    from pptx.oxml.ns import qn

    set_el = etree.SubElement(parent, qn("p:set"))
    cBhvr = etree.SubElement(set_el, qn("p:cBhvr"))
    cTn = etree.SubElement(cBhvr, qn("p:cTn"))
    cTn.set("id", str(next_id))
    cTn.set("dur", str(max(duration_ms, 1)))
    cTn.set("fill", "hold")
    stCondLst = etree.SubElement(cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    cond.set("delay", "0")
    tgtEl = etree.SubElement(cBhvr, qn("p:tgtEl"))
    spTgt = etree.SubElement(tgtEl, qn("p:spTgt"))
    spTgt.set("spid", _shape_target(shape))
    to = etree.SubElement(set_el, qn("p:to"))
    strVal = etree.SubElement(to, qn("p:strVal"))
    strVal.set("val", "hidden")


def _add_fade_anim(parent, shape, next_id, duration_ms, transition_dir="in"):
    from lxml import etree
    from pptx.oxml.ns import qn

    animEffect = etree.SubElement(parent, qn("p:animEffect"))
    animEffect.set("transition", transition_dir)
    animEffect.set("filter", "fade")
    cBhvr = etree.SubElement(animEffect, qn("p:cBhvr"))
    cTn = etree.SubElement(cBhvr, qn("p:cTn"))
    cTn.set("id", str(next_id))
    cTn.set("dur", str(duration_ms))
    stCondLst = etree.SubElement(cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    cond.set("delay", "0")
    tgtEl = etree.SubElement(cBhvr, qn("p:tgtEl"))
    spTgt = etree.SubElement(tgtEl, qn("p:spTgt"))
    spTgt.set("spid", _shape_target(shape))


def _add_fly_anim(parent, shape, next_id, duration_ms, direction, transition_dir="in"):
    from lxml import etree
    from pptx.oxml.ns import qn

    animEffect = etree.SubElement(parent, qn("p:animEffect"))
    animEffect.set("transition", transition_dir)
    wipe_dir = {"left": "r", "right": "l", "top": "d", "bottom": "u"}.get(direction, "u")
    animEffect.set("filter", f"wipe({wipe_dir})")
    cBhvr = etree.SubElement(animEffect, qn("p:cBhvr"))
    cTn = etree.SubElement(cBhvr, qn("p:cTn"))
    cTn.set("id", str(next_id))
    cTn.set("dur", str(duration_ms))
    stCondLst = etree.SubElement(cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    cond.set("delay", "0")
    tgtEl = etree.SubElement(cBhvr, qn("p:tgtEl"))
    spTgt = etree.SubElement(tgtEl, qn("p:spTgt"))
    spTgt.set("spid", _shape_target(shape))


def _add_spin_anim(parent, shape, next_id, duration_ms):
    """Spin emphasis: animate rotation property."""
    from lxml import etree
    from pptx.oxml.ns import qn

    animRot = etree.SubElement(parent, qn("p:animRot"))
    animRot.set("by", "21600000")  # 360 degrees in 60000ths
    cBhvr = etree.SubElement(animRot, qn("p:cBhvr"))
    cTn = etree.SubElement(cBhvr, qn("p:cTn"))
    cTn.set("id", str(next_id))
    cTn.set("dur", str(duration_ms))
    cTn.set("fill", "hold")
    stCondLst = etree.SubElement(cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    cond.set("delay", "0")
    tgtEl = etree.SubElement(cBhvr, qn("p:tgtEl"))
    spTgt = etree.SubElement(tgtEl, qn("p:spTgt"))
    spTgt.set("spid", _shape_target(shape))


def _add_grow_shrink_anim(parent, shape, next_id, duration_ms):
    """Grow/shrink emphasis: animate scale property."""
    from lxml import etree
    from pptx.oxml.ns import qn

    animScale = etree.SubElement(parent, qn("p:animScale"))
    cBhvr = etree.SubElement(animScale, qn("p:cBhvr"))
    cTn = etree.SubElement(cBhvr, qn("p:cTn"))
    cTn.set("id", str(next_id))
    cTn.set("dur", str(duration_ms))
    cTn.set("fill", "hold")
    stCondLst = etree.SubElement(cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    cond.set("delay", "0")
    tgtEl = etree.SubElement(cBhvr, qn("p:tgtEl"))
    spTgt = etree.SubElement(tgtEl, qn("p:spTgt"))
    spTgt.set("spid", _shape_target(shape))
    by = etree.SubElement(animScale, qn("p:by"))
    by.set("x", "150000")  # 150%
    by.set("y", "150000")


def _add_emphasis_generic(parent, shape, next_id, duration_ms):
    """Generic emphasis: uses animEffect with fade in/out cycle."""
    from lxml import etree
    from pptx.oxml.ns import qn

    animEffect = etree.SubElement(parent, qn("p:animEffect"))
    animEffect.set("transition", "in")
    animEffect.set("filter", "fade")
    cBhvr = etree.SubElement(animEffect, qn("p:cBhvr"))
    cTn = etree.SubElement(cBhvr, qn("p:cTn"))
    cTn.set("id", str(next_id))
    cTn.set("dur", str(duration_ms))
    cTn.set("fill", "hold")
    stCondLst = etree.SubElement(cTn, qn("p:stCondLst"))
    cond = etree.SubElement(stCondLst, qn("p:cond"))
    cond.set("delay", "0")
    tgtEl = etree.SubElement(cBhvr, qn("p:tgtEl"))
    spTgt = etree.SubElement(tgtEl, qn("p:spTgt"))
    spTgt.set("spid", _shape_target(shape))


def _validate_timing_tree(slide_el) -> str | None:
    """Validate the timing tree structure after animation build.

    Returns an error message if invalid, None if OK.
    """
    from pptx.oxml.ns import qn

    timing = slide_el.find(qn("p:timing"))
    if timing is None:
        return "Missing p:timing element"

    tnLst = timing.find(qn("p:tnLst"))
    if tnLst is None:
        return "Missing p:tnLst element inside p:timing"

    par = tnLst.find(qn("p:par"))
    if par is None:
        return "Missing root p:par element inside p:tnLst"

    cTn = par.find(qn("p:cTn"))
    if cTn is None:
        return "Missing p:cTn element inside root p:par"

    if cTn.get("nodeType") != "tmRoot":
        return "Root p:cTn missing nodeType='tmRoot'"

    childTnLst = cTn.find(qn("p:childTnLst"))
    if childTnLst is None:
        return "Missing p:childTnLst inside root p:cTn"

    # Check that all cTn elements have an id attribute
    for el in slide_el.iter(qn("p:cTn")):
        if el.get("id") is None:
            return "Found p:cTn element without id attribute"

    return None
