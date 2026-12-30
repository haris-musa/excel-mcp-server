"""Pictures placed on a sheet."""

import re
from io import BytesIO

from openpyxl.worksheet.worksheet import Worksheet
from PIL import Image as PillowImage
from PIL import UnidentifiedImageError
from pydantic import BaseModel

from excel_mcp.errors import InvalidArgumentError
from excel_mcp.operations import drawings
from excel_mcp.operations.chart_index import name_shapes, shape_names
from excel_mcp.operations.chartex import free_link_id
from excel_mcp.operations.slicer_place import next_shape_id
from excel_mcp.package import Link, Part
from excel_mcp.package.opc import REL_BASE
from excel_mcp.package.scan import relationship_ids
from excel_mcp.package.shape_names import anchored_name
from excel_mcp.refs import parse_cell
from excel_mcp.xml_text import attribute

PIXELS_PER_CM = 96 / 2.54
EMU_PER_CM = drawings.EMU_PER_CM
MAX_IMAGE_PIXELS = 50_000_000
IMAGE_FORMATS = ("PNG", "JPEG")
_ANCHOR = (
    '<xdr:oneCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/'
    'spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    "<xdr:from><xdr:col>{column}</xdr:col><xdr:colOff>0</xdr:colOff>"
    "<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
    '<xdr:ext cx="{width}" cy="{height}"/><xdr:pic><xdr:nvPicPr>'
    '<xdr:cNvPr id="{id}" name={name} descr="Picture"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill>'
    '<a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'r:embed="{link}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/>'
    "</xdr:oneCellAnchor>"
)
# The size of a one-cell anchor, which follows its corner.
_SIZE = re.compile(r'</(?:\w+:)?from>\s*<(?:\w+:)?ext\b(?=[^>]*\bcx="(\d+)")(?=[^>]*\bcy="(\d+)")')


class ImageInfo(BaseModel):
    name: str
    range: str | None = None
    width_cm: float | None = None
    height_cm: float | None = None


def insert_image(
    sheet: Worksheet,
    data: bytes,
    at: str,
    width_cm: float | None,
    height_cm: float | None,
    name: str | None,
) -> ImageInfo:
    row, column = parse_cell(at)
    image_format, pixel_width, pixel_height = _check_image(data)
    if width_cm is not None and height_cm is not None:
        width, height = width_cm * PIXELS_PER_CM, height_cm * PIXELS_PER_CM
    elif width_cm is not None:
        width = width_cm * PIXELS_PER_CM
        height = width * pixel_height / pixel_width
    elif height_cm is not None:
        height = height_cm * PIXELS_PER_CM
        width = height * pixel_width / pixel_height
    else:
        width, height = pixel_width, pixel_height
    taken = shape_names(sheet)
    name = (
        drawings.check_name(name, taken)
        if name is not None
        else drawings.free_name("Picture", taken)
    )
    package = drawings.package_of(sheet)
    kind = image_format.lower()
    part = Part(f"xl/media/image1.{kind}", f"image/{kind}", data, by_default=True)
    link = Link(free_link_id(package), REL_BASE + "image", part)
    anchor = _ANCHOR.format(
        column=column - 1,
        row=row - 1,
        width=round(width) * drawings.EMU_PER_PIXEL,
        height=round(height) * drawings.EMU_PER_PIXEL,
        id=next_shape_id(package),
        name=attribute(name),
        link=link.id,
    )
    package.drawing_links.append(link)
    package.anchors.append(anchor)
    return _describe(sheet, anchor)


def list_images(sheet: Worksheet) -> list[ImageInfo]:
    name_shapes(sheet)
    return [_describe(sheet, anchor) for anchor in drawings.pictures(sheet)]


def delete_image(sheet: Worksheet, name: str) -> ImageInfo:
    images = list_images(sheet)
    index = drawings.find([image.name for image in images], name, "image", sheet)
    package = drawings.package_of(sheet)
    package.anchors.remove(drawings.pictures(sheet)[index])
    used = {i for a in package.anchors for i in relationship_ids(a, package.drawing_namespaces)}
    package.drawing_links = [link for link in package.drawing_links if link.id in used]
    return images[index]


def _check_image(data: bytes) -> tuple[str, int, int]:
    try:
        with PillowImage.open(BytesIO(data)) as picture:
            image_format, size = picture.format, picture.size
            if image_format not in IMAGE_FORMATS:
                raise InvalidArgumentError(
                    f"The image is {image_format}; only PNG and JPEG images can be inserted."
                )
            if size[0] * size[1] > MAX_IMAGE_PIXELS:
                raise InvalidArgumentError(
                    f"The image is {size[0]}x{size[1]} pixels; the limit is "
                    f"{MAX_IMAGE_PIXELS:,} pixels in total."
                )
            picture.verify()
    except (UnidentifiedImageError, PillowImage.DecompressionBombError, OSError, SyntaxError):
        raise InvalidArgumentError("The file is not a valid PNG or JPEG image.") from None
    return image_format, *size


def _describe(sheet: Worksheet, anchor: str) -> ImageInfo:
    name = anchored_name(anchor) or ""
    size = _SIZE.search(anchor)
    if size is None:
        return ImageInfo(name=name, range=drawings.anchored_range(anchor))
    width, height = int(size[1]), int(size[2])
    return ImageInfo(
        name=name,
        range=drawings.sized_range(sheet, anchor, width, height),
        width_cm=round(width / EMU_PER_CM, 2),
        height_cm=round(height / EMU_PER_CM, 2),
    )
