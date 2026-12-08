"""Geometry shared by PowerPoint template analysis, layout audit, and source extraction."""

import math

from pptx.shapes.group import GroupShape


def intersection_ratio(first: tuple[int, int, int, int], second: tuple[int, int, int, int]) -> float:
    """Return intersection area divided by the smaller box area (0.0 to 1.0)."""
    x, y, w, h = first
    a, b, c, d = second
    area = min(w * h, c * d)
    if area <= 0:
        return 0.0
    intersection = max(0, min(x + w, a + c) - max(x, a)) * max(0, min(y + h, b + d) - max(y, b))
    return intersection / area


def material_overlap(first: tuple[int, int, int, int], second: tuple[int, int, int, int]) -> bool:
    """Identify an overlap large enough to obscure a meaningful portion of a slot."""
    x, y, w, h = first
    a, b, c, d = second
    intersection = max(0, min(x + w, a + c) - max(x, a)) * max(0, min(y + h, b + d) - max(y, b))
    area = min(w * h, c * d)
    return area > 0 and intersection * 5 >= area


def rotated_bounds(bounds: tuple[float, float, float, float], rotation_deg: float) -> tuple[int, int, int, int]:
    """Compute the axis-aligned bounding box of a rectangle rotated around its center."""
    left, top, width, height = bounds
    angle = rotation_deg % 360.0
    if angle == 0.0 or width <= 0 or height <= 0:
        return (round(left), round(top), round(width), round(height))
    cx = left + width / 2.0
    cy = top + height / 2.0
    rad = math.radians(angle)
    cos_a = abs(math.cos(rad))
    sin_a = abs(math.sin(rad))
    new_w = width * cos_a + height * sin_a
    new_h = width * sin_a + height * cos_a
    return (
        round(cx - new_w / 2.0),
        round(cy - new_h / 2.0),
        round(new_w),
        round(new_h),
    )


def _rotate_point(px: float, py: float, cx: float, cy: float, rotation_deg: float) -> tuple[float, float]:
    angle = rotation_deg % 360.0
    if angle == 0.0:
        return px, py
    rad = math.radians(angle)
    cos_a = math.cos(rad)
    sin_a = math.sin(rad)
    dx, dy = px - cx, py - cy
    return (cx + dx * cos_a - dy * sin_a, cy + dx * sin_a + dy * cos_a)


def _shape_rotation(shape) -> float:
    try:
        return float(shape.rotation or 0.0)
    except (AttributeError, TypeError, ValueError):
        return 0.0


def walk_slide_shapes(shapes, path=(), transform=(1.0, 1.0, 0.0, 0.0, 0.0, 0.0, 0.0)):
    """Yield leaf shapes with their group path and axis-aligned bounds in slide coordinates.

    Handles nested GroupShape scaling (chOff/chExt) as well as shape and group rotation.
    """
    if len(transform) == 4:
        scale_x, scale_y, origin_x, origin_y = transform
        parent_rot, pivot_x, pivot_y = 0.0, 0.0, 0.0
    else:
        scale_x, scale_y, origin_x, origin_y, parent_rot, pivot_x, pivot_y = transform

    for shape in shapes:
        left, top, width, height = (shape.left or 0, shape.top or 0, shape.width or 0, shape.height or 0)
        unrotated_left = origin_x + scale_x * left
        unrotated_top = origin_y + scale_y * top
        scaled_w = scale_x * width
        scaled_h = scale_y * height
        if parent_rot % 360.0 != 0.0:
            cx, cy = _rotate_point(
                unrotated_left + scaled_w / 2.0,
                unrotated_top + scaled_h / 2.0,
                pivot_x,
                pivot_y,
                parent_rot,
            )
            unrotated_left = cx - scaled_w / 2.0
            unrotated_top = cy - scaled_h / 2.0

        own_rot = _shape_rotation(shape)
        total_rot = (parent_rot + own_rot) % 360.0

        if isinstance(shape, GroupShape):
            xfrm = shape._element.xfrm
            child_offset = xfrm.chOff if xfrm is not None else None
            child_extent = xfrm.chExt if xfrm is not None else None
            child_x = width / child_extent.cx if child_extent is not None and child_extent.cx else 1.0
            child_y = height / child_extent.cy if child_extent is not None and child_extent.cy else 1.0
            child_left = child_offset.x if child_offset is not None else 0
            child_top = child_offset.y if child_offset is not None else 0
            group_cx = unrotated_left + scaled_w / 2.0
            group_cy = unrotated_top + scaled_h / 2.0
            child_transform = (
                scale_x * child_x,
                scale_y * child_y,
                unrotated_left - scale_x * child_x * child_left,
                unrotated_top - scale_y * child_y * child_top,
                total_rot,
                group_cx,
                group_cy,
            )
            yield from walk_slide_shapes(shape.shapes, (*path, shape.shape_id), child_transform)
        else:
            bounds = rotated_bounds((unrotated_left, unrotated_top, scaled_w, scaled_h), total_rot)
            yield shape, path, bounds
