"""v0.7：图片编辑引擎——裁剪 / 圆角 / 边框 / 重置。

只接收 python-pptx 的 Picture（含占位图片 PlaceholderPicture），永远不动图片框
（a:xfrm）的位置和尺寸：裁剪只改 p:blipFill/a:srcRect，圆角只改 p:spPr/a:prstGeom，
边框只改 p:spPr/a:ln。线条与圆角的校验/落盘复用 shape_style，两处规则保持一致。

公开 API：
    edit_picture(shape, *, crop, rounded, border, reset)
    get_picture_info(shape)
非法输入抛 ValueError（中文、以函数名开头），返回值均为可 JSON 序列化的 dict。
"""
from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple

from pptx.shapes.picture import Picture

from services import shape_style as _style

MAX_CROP_SIDE = 0.95        # 单边最多裁掉原图的 95%
MIN_VISIBLE = 0.98          # 左右/上下裁剪合计须小于该值，至少留 2% 原图
_CROP_KEYS = ("left", "top", "right", "bottom")
_EDIT_LABELS = {"crop": "裁剪", "rounded": "圆角", "border": "边框"}


def _picture_element(shape: Any, fn: str) -> Any:
    el = getattr(shape, "_element", None)
    if not isinstance(shape, Picture) or el is None:
        _style._fail(fn, "目标不是图片")
    return el


def _current_crop(shape: Picture) -> Dict[str, float]:
    return {key: float(getattr(shape, "crop_" + key)) for key in _CROP_KEYS}


def _merged_crop(shape: Picture, crop: Any, fn: str) -> Dict[str, float]:
    if not isinstance(crop, dict):
        _style._fail(fn, "crop 格式无效，须为对象，键为 left / top / right / bottom（0..0.95）")
    _style._check_keys(crop, frozenset(_CROP_KEYS), "crop", fn)
    if not crop:
        _style._fail(fn, "crop 不能为空")
    merged = _current_crop(shape)
    for key, value in crop.items():
        merged[key] = _style._number(value, f"crop.{key}", 0.0, MAX_CROP_SIDE, fn)
    for first, second, label in (("left", "right", "左右"), ("top", "bottom", "上下")):
        if merged[first] + merged[second] >= MIN_VISIBLE:
            _style._fail(fn, f"{label}裁剪合计须小于 {MIN_VISIBLE}（当前 {merged[first]:g} + {merged[second]:g}）")
    return merged


def _apply_crop(shape: Picture, values: Dict[str, float]) -> None:
    for key in _CROP_KEYS:
        setattr(shape, "crop_" + key, values[key])
    blipFill = shape._element.blipFill
    srcRect = blipFill.srcRect
    if srcRect is not None and not srcRect.attrib:
        blipFill.remove(srcRect)   # 四边全 0 时留一个空元素没有意义，恢复成插入时的样子


def _geometry_signature(spPr) -> Tuple[Optional[str], Optional[str]]:
    """(prst 或 custGeom 标记, adj 公式)，用来判断几何是否真的变了（如椭圆蒙版 → rect）。"""
    if spPr.custGeom is not None:
        return "custGeom", None
    prstGeom = spPr.prstGeom
    if prstGeom is None:
        return None, None
    avLst = prstGeom.avLst
    adj = None
    for gd in avLst if avLst is not None else []:
        if gd.get("name") == "adj":
            adj = gd.get("fmla")
    return prstGeom.get("prst"), adj


def _rounded_value(spPr) -> Optional[float]:
    if spPr.custGeom is None:
        value = _style._read_corner_radius(spPr)
        return 0.0 if value is None else value   # rect / 其他蒙版 / 无几何都算「没圆角」
    return None   # 自由曲线蒙版无法用一个数概括


def _image_px(shape: Picture) -> Optional[List[int]]:
    try:
        width, height = shape.image.size
    except Exception:   # 外链图 / EMF 等拿不到像素尺寸时 python-pptx 抛异常
        return None
    return [int(width), int(height)]


def _changed_keys(
    plan: Dict[str, Any],
    before: Dict[str, Any],
    after: Dict[str, Any],
    geometry_before: Tuple[Optional[str], Optional[str]],
    geometry_after: Tuple[Optional[str], Optional[str]],
) -> List[str]:
    reset = bool(plan.get("reset"))
    changed: List[str] = []
    if (reset or "crop" in plan) and before["crop"] != after["crop"]:
        changed.append("crop")
    if reset or "rounded" in plan:
        if before["rounded"] != after["rounded"] or geometry_before != geometry_after:
            changed.append("rounded")
    if reset:
        # 本来就没有可见边框时，写入 noFill 只是显式化，不算用户可见的变化
        had_border = bool(before["border"]) and not before["border"].get("none")
        if had_border:
            changed.append("border")
    elif "border" in plan and before["border"] != after["border"]:
        changed.append("border")
    return changed


def _summarize(reset: bool, changed: List[str], given: List[str]) -> str:
    names = "、".join(_EDIT_LABELS[name] for name in changed)
    if reset:
        return f"已重置图片：{names}恢复默认" if changed else "图片已是默认状态，未发生变化"
    if not changed:
        return "图片已是目标状态，未发生变化"
    text = "已更新" + names
    unchanged = [name for name in given if name not in changed]
    if unchanged:
        text += "；" + "、".join(_EDIT_LABELS[name] for name in unchanged) + "无变化"
    return text


def get_picture_info(shape) -> Dict[str, Any]:
    """读取图片当前状态：{"crop", "rounded", "border", "width_emu", "height_emu", "image_size_px"}。

    - crop 四边为原图占比；border 为显式写在 a:ln 上的值，没写（继承主题）时为 None；
    - rounded 对自由曲线蒙版为 None；
    - width/height 取生效值（占位图片沿版式继承）；image_size_px 为嵌入位图的像素尺寸，
      外链图 / EMF 等拿不到时为 None。
    """
    fn = "get_picture_info"
    spPr = _picture_element(shape, fn).spPr
    return {
        "crop": _current_crop(shape),
        "rounded": _rounded_value(spPr) if spPr is not None else None,
        "border": _style._read_line(spPr.ln) if spPr is not None else None,
        "width_emu": int(shape.width) if shape.width is not None else None,
        "height_emu": int(shape.height) if shape.height is not None else None,
        "image_size_px": _image_px(shape),
    }


def edit_picture(
    shape,
    *,
    crop: Optional[Any] = None,
    rounded: Optional[float] = None,
    border: Optional[Any] = None,
    reset: bool = False,
) -> Dict[str, Any]:
    """编辑图片；参数为 None 表示该项不动，至少给一项（或 reset=True）。

    crop    {"left","top","right","bottom"} 中任意几项，0..0.95，为原图被裁掉的比例；
            只替换给出的键，其余保持；左右 / 上下合计须 < 0.98
    rounded 0..0.5（短边占比）的圆角；0 还原为直角。自由曲线蒙版不能设圆角
    border  同 shape_style 的 line：{"color"[, "alpha"][, "width_pt"][, "dash"]} 或 {"none": true}
    reset   True 时裁剪清零、几何回 rect（丢弃自定义蒙版）、边框移除，其它参数忽略

    永远不改图片框的位置和尺寸。返回 {"before", "after", "changed", "summary"}，
    before/after 即 get_picture_info 的结果；参数全部校验通过后才开始改 XML。
    """
    fn = "edit_picture"
    spPr = _picture_element(shape, fn).spPr
    if spPr is None:
        _style._fail(fn, "图片缺少 spPr，无法编辑")

    plan: Dict[str, Any] = {}
    if reset:
        plan["reset"] = True
    else:
        if crop is not None:
            plan["crop"] = _merged_crop(shape, crop, fn)
        if rounded is not None:
            _style._check_rect_like(spPr, fn)
            plan["rounded"] = _style._number(rounded, "rounded", 0.0, 0.5, fn)
        if border is not None:
            plan["border"] = _style._parse_line(border, "border", fn)
        if not plan:
            _style._fail(fn, "至少提供一个修改参数（crop / rounded / border），或 reset=true")

    before = get_picture_info(shape)
    geometry_before = _geometry_signature(spPr)
    if plan.get("reset"):
        _apply_crop(shape, {key: 0.0 for key in _CROP_KEYS})
        _style._write_rect(spPr)
        _style._write_line(spPr, {"none": True})
    else:
        if "crop" in plan:
            _apply_crop(shape, plan["crop"])
        if "rounded" in plan:
            _style._write_corner_radius(spPr, plan["rounded"])
        if "border" in plan:
            _style._write_line(spPr, plan["border"])
    after = get_picture_info(shape)
    changed = _changed_keys(plan, before, after, geometry_before, _geometry_signature(spPr))
    given = list(_EDIT_LABELS) if plan.get("reset") else [key for key in _EDIT_LABELS if key in plan]
    summary = _summarize(bool(plan.get("reset")), changed, given)
    return {"before": before, "after": after, "changed": changed, "summary": summary}
