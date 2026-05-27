from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("line")
class LineRenderer(BaseRenderer):


    SUPPORTED_KEYS = {

        "x1",
        "y1",

        "x2",
        "y2",

        "color"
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


            x1 = self.safe_get(
                element,
                "x1",
                1
            )

            y1 = self.safe_get(
                element,
                "y1",
                1
            )

            x2 = self.safe_get(
                element,
                "x2",
                5
            )

            y2 = self.safe_get(
                element,
                "y2",
                1
            )


            line = slide.shapes.add_connector(

                1,

                Inches(x1),
                Inches(y1),

                Inches(x2),
                Inches(y2)

            )


            color = self.safe_get(
                element,
                "color",
                "000000"
            )


            line.line.color.rgb = \
                self.hex_to_rgb(
                    color
                )


        except Exception as e:

            print(
                f"[LINE ERROR] {e}"
            )