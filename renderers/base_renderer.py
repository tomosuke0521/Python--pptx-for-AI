from pptx.util import Pt
from pptx.dml.color import RGBColor


class BaseRenderer:


    def __init__(self, styles):

        self.styles = styles


    # -----------------------------------
    # HEXカラー → RGBColor変換
    # -----------------------------------
    def hex_to_rgb(self, hex_color):

        return RGBColor(
            int(hex_color[0:2], 16),
            int(hex_color[2:4], 16),
            int(hex_color[4:6], 16)
        )


    # -----------------------------------
    # フォントスタイル適用
    # -----------------------------------
    def apply_font_style(
        self,
        font,
        style_name
    ):

        style = self.styles.get(
            style_name,
            {}
        )

        font.name = style.get(
            "font_name",
            "Yu Gothic"
        )

        font.size = Pt(
            style.get(
                "font_size",
                18
            )
        )

        font.bold = style.get(
            "bold",
            False
        )

        color = style.get(
            "color",
            "000000"
        )

        font.color.rgb = self.hex_to_rgb(
            color
        )