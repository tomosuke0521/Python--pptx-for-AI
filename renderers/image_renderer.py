from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("image")
class ImageRenderer(BaseRenderer):


    def render(
        self,
        slide,
        element
    ):

        slide.shapes.add_picture(

            element["path"],

            Inches(element["x"]),
            Inches(element["y"]),

            Inches(element["w"]),
            Inches(element["h"])

        )