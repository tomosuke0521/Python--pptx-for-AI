from pptx.util import Inches
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("shape")
class ShapeRenderer(BaseRenderer):


    SUPPORTED_KEYS = {

        "shape",

        "x",
        "y",

        "w",
        "h",

        "fill_color",

        "line_color"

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


            shape_name = self.safe_get(
                element,
                "shape",
                "rectangle"
            )


            shape_map = {

                "rectangle":
                    MSO_AUTO_SHAPE_TYPE.RECTANGLE,

                "oval":
                    MSO_AUTO_SHAPE_TYPE.OVAL,

                "round":
                    MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE

            }


            shape_type = shape_map.get(
                shape_name,
                MSO_AUTO_SHAPE_TYPE.RECTANGLE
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
                2
            )

            h = self.safe_get(
                element,
                "h",
                1
            )


            shape = slide.shapes.add_shape(

                shape_type,

                Inches(x),
                Inches(y),

                Inches(w),
                Inches(h)

            )


            fill_color = self.safe_get(
                element,
                "fill_color",
                "CCCCCC"
            )

            line_color = self.safe_get(
                element,
                "line_color",
                "000000"
            )


            shape.fill.solid()

            shape.fill.fore_color.rgb = \
                self.hex_to_rgb(
                    fill_color
                )


            shape.line.color.rgb = \
                self.hex_to_rgb(
                    line_color
                )


        except Exception as e:

            print(
                f"[SHAPE ERROR] {e}"
            )