from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("text")
class TextRenderer(BaseRenderer):


    def render(
        self,
        slide,
        element
    ):

        textbox = slide.shapes.add_textbox(

            Inches(element["x"]),
            Inches(element["y"]),

            Inches(element["w"]),
            Inches(element["h"])

        )

        text_frame = textbox.text_frame

        paragraph = text_frame.paragraphs[0]

        run = paragraph.add_run()

        run.text = element["text"]

        style_name = element.get(
            "style",
            "body"
        )

        self.apply_font_style(
            run.font,
            style_name
        )