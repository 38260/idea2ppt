from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable, Sequence

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Pt


EMU_PER_POINT = 12700
DEFAULT_CANVAS_WIDTH = 1280
DEFAULT_CANVAS_HEIGHT = 720
DEFAULT_FONT = "Microsoft YaHei"
DEFAULT_ACCENT = "003690"
DEFAULT_INK = "162232"


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value.replace("#", "").upper())


def _new_presentation(template_path: Path | None) -> Presentation:
    presentation = Presentation(str(template_path)) if template_path is not None else Presentation()
    for slide_id in list(presentation.slides._sldIdLst):
        relationship_id = slide_id.rId
        presentation.part.drop_rel(relationship_id)
        presentation.slides._sldIdLst.remove(slide_id)
    return presentation


class Deck:
    """Create editable slides on an inherited PowerPoint template.

    All authored geometry uses the supplied logical canvas coordinates. The
    conversion to EMU and points is derived from the template's real size.
    """

    def __init__(
        self,
        template_path: str | Path | None = None,
        canvas_width: float = DEFAULT_CANVAS_WIDTH,
        canvas_height: float = DEFAULT_CANVAS_HEIGHT,
        blank_layout_index: int | None = None,
        font: str = DEFAULT_FONT,
        accent: str = DEFAULT_ACCENT,
        ink: str = DEFAULT_INK,
    ) -> None:
        self.template_path = Path(template_path) if template_path is not None else None
        self.presentation = _new_presentation(self.template_path)
        self.slide_width = int(self.presentation.slide_width)
        self.slide_height = int(self.presentation.slide_height)
        self.canvas_width = float(canvas_width)
        self.canvas_height = float(canvas_height)
        self.emu_per_x = self.slide_width / self.canvas_width
        self.emu_per_y = self.slide_height / self.canvas_height
        self.pt_per_x = (self.slide_width / EMU_PER_POINT) / self.canvas_width
        self.pt_per_y = (self.slide_height / EMU_PER_POINT) / self.canvas_height
        self.font = font
        self.accent = accent
        self.ink = ink
        self.slide = None
        if abs(self.emu_per_x / self.emu_per_y - 1) > 0.01:
            raise ValueError(
                "Canvas aspect ratio must match the template. "
                f"Template ratio is {self.slide_width / self.slide_height:.4f}, "
                f"canvas ratio is {self.canvas_width / self.canvas_height:.4f}."
            )
        self.layout = self._choose_layout(blank_layout_index)

    def _choose_layout(self, requested_index: int | None):
        layouts = self.presentation.slide_layouts
        if requested_index is not None:
            return layouts[requested_index]
        for layout in layouts:
            if len(layout.placeholders) == 0:
                return layout
        return layouts[0]

    def x(self, value: float) -> Emu:
        return Emu(round(value * self.emu_per_x))

    def y(self, value: float) -> Emu:
        return Emu(round(value * self.emu_per_y))

    def points(self, value: float) -> Pt:
        return Pt(value * self.pt_per_x)

    def add_slide(self):
        self.slide = self.presentation.slides.add_slide(self.layout)
        background = self.slide.background.fill
        background.solid()
        background.fore_color.rgb = rgb("FFFFFF")
        return self.slide

    def save(self, output_path: str | Path) -> None:
        output = Path(output_path)
        output.parent.mkdir(parents=True, exist_ok=True)
        self.presentation.save(str(output))

    def _style_shape(
        self,
        shape,
        fill: str | None,
        line: str | None,
        line_width_px: float,
        dash: MSO_LINE_DASH_STYLE | None,
    ):
        shape.shadow.inherit = False
        if fill is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb(fill)
        if line is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = rgb(line)
            shape.line.width = self.points(line_width_px)
            if dash is not None:
                shape.line.dash_style = dash
        return shape

    def rect(
        self,
        x: float,
        y: float,
        width: float,
        height: float,
        fill: str | None = None,
        line: str | None = None,
        line_width_px: float = 1,
        radius_px: float | None = None,
        dash: MSO_LINE_DASH_STYLE | None = None,
    ):
        shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius_px is not None else MSO_SHAPE.RECTANGLE
        shape = self.slide.shapes.add_shape(shape_type, self.x(x), self.y(y), self.x(width), self.y(height))
        if radius_px is not None:
            shape.adjustments[0] = min(0.5, radius_px / min(width, height))
        return self._style_shape(shape, fill, line, line_width_px, dash)

    def oval(
        self,
        x: float,
        y: float,
        width: float,
        height: float,
        fill: str | None = None,
        line: str | None = None,
        line_width_px: float = 1,
    ):
        shape = self.slide.shapes.add_shape(MSO_SHAPE.OVAL, self.x(x), self.y(y), self.x(width), self.y(height))
        return self._style_shape(shape, fill, line, line_width_px, None)

    def chevron(
        self,
        x: float,
        y: float,
        width: float,
        height: float,
        fill: str = DEFAULT_ACCENT,
        adjustment: float = 0.26,
    ):
        shape = self.slide.shapes.add_shape(
            MSO_SHAPE.CHEVRON, self.x(x), self.y(y), self.x(width), self.y(height)
        )
        shape.adjustments[0] = adjustment
        return self._style_shape(shape, fill, None, 0, None)

    def gradient(
        self,
        x: float,
        y: float,
        width: float,
        height: float,
        stops: Sequence[tuple[float, str]],
        angle_deg: float = 0,
        line: str | None = None,
        line_width_px: float = 1,
        radius_px: float | None = None,
        dash: MSO_LINE_DASH_STYLE | None = None,
    ):
        shape = self.rect(
            x,
            y,
            width,
            height,
            fill="FFFFFF",
            line=line,
            line_width_px=line_width_px,
            radius_px=radius_px,
            dash=dash,
        )
        shape.fill.gradient()
        shape.fill.gradient_angle = angle_deg
        gradient_fill = shape.fill._xPr.find(qn("a:gradFill"))
        stop_list = gradient_fill.find(qn("a:gsLst"))
        for existing in list(stop_list):
            stop_list.remove(existing)
        for position, color in stops:
            stop_xml = (
                f'<a:gs {nsdecls("a")} pos="{int(round(position * 100000))}">'
                f'<a:srgbClr val="{color.replace("#", "").upper()}"/></a:gs>'
            )
            stop_list.append(parse_xml(stop_xml))
        return shape

    def line(
        self,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        color: str,
        width_px: float = 1,
        dash: MSO_LINE_DASH_STYLE | None = None,
    ):
        connector = self.slide.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT, self.x(x1), self.y(y1), self.x(x2), self.y(y2)
        )
        connector.line.color.rgb = rgb(color)
        connector.line.width = self.points(width_px)
        if dash is not None:
            connector.line.dash_style = dash
        return connector

    def hline(
        self,
        x: float,
        y: float,
        width: float,
        color: str,
        thickness_px: float = 1,
        dash: MSO_LINE_DASH_STYLE | None = None,
    ):
        return self.line(x, y, x + width, y, color, thickness_px, dash)

    def vline(
        self,
        x: float,
        y: float,
        height: float,
        color: str,
        thickness_px: float = 1,
        dash: MSO_LINE_DASH_STYLE | None = None,
    ):
        return self.line(x, y, x, y + height, color, thickness_px, dash)

    def _set_run_font(self, run, name: str | None = None) -> None:
        font_name = name or self.font
        run.font.name = font_name
        run_properties = run._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            element = run_properties.find(qn(tag))
            if element is None:
                element = parse_xml(f'<{tag} {nsdecls("a")}/>')
                run_properties.append(element)
            element.set("typeface", font_name)

    @staticmethod
    def _segments(line: str) -> Iterable[tuple[str, bool]]:
        for token in re.split(r"(<em>.*?</em>)", line):
            if not token:
                continue
            if token.startswith("<em>") and token.endswith("</em>"):
                yield token[4:-5], True
            else:
                yield token, False

    def text(
        self,
        x: float,
        y: float,
        width: float,
        height: float,
        lines: str | Sequence[str],
        size_px: float = 22,
        color: str | None = None,
        bold: bool = False,
        align: str = "left",
        valign: str = "top",
        line_height_px: float | None = None,
        name: str | None = None,
        italic: bool = False,
    ):
        if isinstance(lines, str):
            lines = lines.split("\n")
        shape = self.slide.shapes.add_textbox(self.x(x), self.y(y), self.x(width), self.y(height))
        frame = shape.text_frame
        frame.clear()
        frame.margin_left = 0
        frame.margin_right = 0
        frame.margin_top = 0
        frame.margin_bottom = 0
        frame.word_wrap = False
        frame.auto_size = MSO_AUTO_SIZE.NONE
        frame.vertical_anchor = {
            "top": MSO_ANCHOR.TOP,
            "middle": MSO_ANCHOR.MIDDLE,
            "bottom": MSO_ANCHOR.BOTTOM,
        }[valign]
        alignment = {
            "left": PP_ALIGN.LEFT,
            "center": PP_ALIGN.CENTER,
            "right": PP_ALIGN.RIGHT,
        }[align]
        base_color = color or self.ink
        for index, line in enumerate(lines):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.alignment = alignment
            paragraph.level = 0
            paragraph.space_before = Pt(0)
            paragraph.space_after = Pt(0)
            if line_height_px is not None:
                paragraph.line_spacing = self.points(line_height_px)
            for segment, emphasized in self._segments(line):
                run = paragraph.add_run()
                run.text = segment
                self._set_run_font(run, name)
                run.font.size = self.points(size_px)
                run.font.bold = bold or emphasized
                run.font.italic = italic
                run.font.color.rgb = rgb(self.accent if emphasized else base_color)
        return shape

    def picture_fit(
        self,
        asset: str | Path,
        x: float,
        y: float,
        width: float,
        height: float,
        align_x: str = "center",
        align_y: str = "center",
    ):
        asset_path = Path(asset)
        with Image.open(asset_path) as image:
            image_width, image_height = image.size
        scale = min(width / image_width, height / image_height)
        draw_width = image_width * scale
        draw_height = image_height * scale
        if align_x == "left":
            left = x
        elif align_x == "right":
            left = x + width - draw_width
        else:
            left = x + (width - draw_width) / 2
        if align_y == "top":
            top = y
        elif align_y == "bottom":
            top = y + height - draw_height
        else:
            top = y + (height - draw_height) / 2
        return self.slide.shapes.add_picture(
            str(asset_path), self.x(left), self.y(top), self.x(draw_width), self.y(draw_height)
        )

    def notes(self, text: str) -> None:
        self.slide.notes_slide.notes_text_frame.text = text.strip()

    def table(
        self,
        x: float,
        y: float,
        width: float,
        height: float,
        data: Sequence[Sequence[str]],
        column_widths: Sequence[float] | None = None,
        highlights: set[tuple[int, int]] | None = None,
        header_fill: str = "E6EEF6",
        band_fill: str = "F5F8FB",
        border_color: str = "C6D2E1",
        accent: str | None = None,
        header_font_px: float = 23,
        body_font_px: float = 25,
        bold_first_column: bool = True,
    ):
        row_count = len(data)
        column_count = len(data[0])
        if any(len(row) != column_count for row in data):
            raise ValueError("All table rows must have the same number of cells.")
        highlights = highlights or set()
        table_accent = accent or self.accent
        shape = self.slide.shapes.add_table(
            row_count, column_count, self.x(x), self.y(y), self.x(width), self.y(height)
        )
        table = shape.table
        table.first_row = False
        table.first_col = False
        table.last_row = False
        table.last_col = False
        table.horz_banding = False
        table.vert_banding = False
        table_properties = table._tbl.tblPr
        style_id = table_properties.find(qn("a:tableStyleId"))
        if style_id is None:
            style_id = parse_xml(f'<a:tableStyleId {nsdecls("a")}/>')
            table_properties.append(style_id)
        style_id.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
        widths = list(column_widths) if column_widths is not None else [width / column_count] * column_count
        if len(widths) != column_count:
            raise ValueError("column_widths length must match the number of columns.")
        for index, column_width in enumerate(widths):
            table.columns[index].width = self.x(column_width)
        for index in range(row_count):
            table.rows[index].height = self.y(height / row_count)
        for row_index, row in enumerate(data):
            for column_index, value in enumerate(row):
                cell = table.cell(row_index, column_index)
                cell.margin_left = 0
                cell.margin_right = 0
                cell.margin_top = 0
                cell.margin_bottom = 0
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                border_xml = (
                    f'<a:lnB {nsdecls("a")} w="{int(round(0.75 * EMU_PER_POINT))}" cap="flat" cmpd="sng" algn="ctr">'
                    f'<a:solidFill><a:srgbClr val="{border_color}"/></a:solidFill>'
                    '<a:prstDash val="solid"/><a:round/></a:lnB>'
                )
                cell_properties = cell._tc.get_or_add_tcPr()
                existing_border = cell_properties.find(qn("a:lnB"))
                if existing_border is not None:
                    cell_properties.remove(existing_border)
                cell_properties.insert(0, parse_xml(border_xml))
                if (row_index, column_index) in highlights:
                    fill_color = table_accent
                elif row_index == 0:
                    fill_color = header_fill
                elif row_index % 2 == 0:
                    fill_color = band_fill
                else:
                    fill_color = "FFFFFF"
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(fill_color)
                frame = cell.text_frame
                frame.clear()
                frame.margin_left = 0
                frame.margin_right = 0
                frame.margin_top = 0
                frame.margin_bottom = 0
                frame.word_wrap = False
                paragraph = frame.paragraphs[0]
                paragraph.alignment = PP_ALIGN.CENTER
                paragraph.space_before = Pt(0)
                paragraph.space_after = Pt(0)
                run = paragraph.add_run()
                run.text = value
                self._set_run_font(run)
                is_highlight = (row_index, column_index) in highlights
                if row_index == 0:
                    size_px = header_font_px
                    text_color = table_accent
                    is_bold = True
                else:
                    size_px = body_font_px
                    text_color = "FFFFFF" if is_highlight else self.ink
                    is_bold = (column_index == 0 and bold_first_column) or is_highlight
                run.font.size = self.points(size_px)
                run.font.bold = is_bold
                run.font.color.rgb = rgb(text_color)
        return table
