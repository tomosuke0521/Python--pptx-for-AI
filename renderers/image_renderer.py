from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("image")
class ImageRenderer(BaseRenderer):


    SUPPORTED_KEYS = {

        "path",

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

            w = self.safe_get(
                element,
                "w",
                3
            )

            h = self.safe_get(
                element,
                "h",
                3
            )


            slide.shapes.add_picture(

                path,

                Inches(x),
                Inches(y),

                Inches(w),
                Inches(h)

            )


        except Exception as e:

            print(
                f"[IMAGE ERROR] {e}"
            )