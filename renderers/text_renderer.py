from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("text")
class TextRenderer(BaseRenderer):


    SUPPORTED_KEYS = {

        "text",

        "x",
        "y",

        "w",
        "h",

        "style"
    }


    def render(
        self,
        slide,
        element
    ):

        try:

            element = self.filter_element(
                element
            )


            text = self.safe_get(
                element,
                "text",
                ""
            )


            x = self.safe_get(
                element,
                "x",
                1
            )

            y = self.safe_get(
                element,
                "y",
                1
            )

            w = self.safe_get(
                element,
                "w",
                5
            )

            h = self.safe_get(
                element,
                "h",
                1
            )


            textbox = slide.shapes.add_textbox(

                Inches(x),
                Inches(y),

                Inches(w),
                Inches(h)

            )


            tf = textbox.text_frame

            p = tf.paragraphs[0]

            run = p.add_run()

            run.text = text


            style_name = self.safe_get(
                element,
                "style",
                "body"
            )


            self.apply_font_style(
                run.font,
                style_name
            )


        except Exception as e:

            print(
                f"[TEXT ERROR] {e}"
            )