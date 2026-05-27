from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("bullet")
class BulletRenderer(BaseRenderer):


    SUPPORTED_KEYS = {

        "items",

        "x",
        "y",

        "w",
        "h"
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


            items = self.safe_get(
                element,
                "items",
                []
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
                3
            )


            textbox = slide.shapes.add_textbox(

                Inches(x),
                Inches(y),

                Inches(w),
                Inches(h)

            )


            tf = textbox.text_frame


            for i, item in enumerate(items):

                if i == 0:

                    p = tf.paragraphs[0]

                else:

                    p = tf.add_paragraph()

                p.text = str(item)


        except Exception as e:

            print(
                f"[BULLET ERROR] {e}"
            )