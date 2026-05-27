from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("icon")
class IconRenderer(BaseRenderer):


    SUPPORTED_KEYS = {

        "path",

        "x",
        "y",

        "size"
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


            path = self.safe_get(
                element,
                "path"
            )


            if not path:

                return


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

            size = self.safe_get(
                element,
                "size",
                1
            )


            slide.shapes.add_picture(

                path,

                Inches(x),
                Inches(y),

                Inches(size),
                Inches(size)

            )


        except Exception as e:

            print(
                f"[ICON ERROR] {e}"
            )