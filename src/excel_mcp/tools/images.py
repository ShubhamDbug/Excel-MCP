"""Image tools: insert, list, and delete pictures embedded in sheets."""

from openpyxl.drawing.image import Image as XLImage

from ..app import mcp
from ..errors import ExcelMCPError
from ..ranges import parse_single_cell, resolve_sheet
from ..session import manager, validate_file_path
from .charts import _anchor_cell

IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".bmp"}


@mcp.tool()
def insert_image(
    session_id: str,
    image_path: str,
    cell: str,
    width_px: float | None = None,
    height_px: float | None = None,
) -> dict:
    """Insert a picture with its top-left corner at the given cell.

    Supports png, jpg, gif, bmp. Give width_px and/or height_px to resize;
    a single dimension scales proportionally. The image file is embedded in
    the workbook, so the source file is not needed afterwards.
    """
    path = validate_file_path(image_path, IMAGE_SUFFIXES, must_exist=True)
    session = manager.get(session_id)
    rng = parse_single_cell(session.workbook, cell)

    img = XLImage(str(path))
    if width_px and height_px:
        img.width, img.height = width_px, height_px
    elif width_px:
        img.height = img.height * width_px / img.width
        img.width = width_px
    elif height_px:
        img.width = img.width * height_px / img.height
        img.height = height_px

    rng.sheet.add_image(img, rng.local_a1)
    session.dirty = True
    return {
        "image_index": len(rng.sheet._images) - 1,
        "anchor": rng.a1,
        "width_px": round(img.width, 1),
        "height_px": round(img.height, 1),
    }


@mcp.tool()
def list_images(session_id: str, sheet: str | None = None) -> dict:
    """List the pictures embedded in a sheet, with the index used by delete_image."""
    wb = manager.get(session_id).workbook
    ws = resolve_sheet(wb, sheet)
    images = [
        {
            "index": i,
            "anchor": _anchor_cell(img),
            "width_px": round(img.width, 1) if img.width else None,
            "height_px": round(img.height, 1) if img.height else None,
        }
        for i, img in enumerate(ws._images)
    ]
    return {"sheet": ws.title, "images": images, "count": len(images)}


@mcp.tool()
def delete_image(session_id: str, image_index: int, sheet: str | None = None) -> dict:
    """Delete an embedded picture by its index (see list_images)."""
    session = manager.get(session_id)
    ws = resolve_sheet(session.workbook, sheet)
    if not 0 <= image_index < len(ws._images):
        valid = f"0-{len(ws._images) - 1}" if ws._images else "none (sheet has no images)"
        raise ExcelMCPError(
            f"No image at index {image_index} on '{ws.title}'. Valid indices: {valid}"
        )
    ws._images.pop(image_index)
    session.dirty = True
    return {"deleted_index": image_index, "remaining": len(ws._images)}
