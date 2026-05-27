from pptx.util import Pt
from pptx.dml.color import RGBColor


class BaseRenderer:


    SUPPORTED_KEYS = set()


    # -----------------------------------
    # init
    # -----------------------------------
    def __init__(
        self,
        styles
    ):

        self.styles = styles


    # -----------------------------------
    # 未知key除去
    # -----------------------------------
    def filter_element(
        self,
        element
    ):

        filtered = {}

        for key in self.SUPPORTED_KEYS:

            if key in element:

                filtered[key] = element[key]

        return filtered


    # -----------------------------------
    # 安全取得
    # -----------------------------------
    def safe_get(
        self,
        data,
        key,
        default=None
    ):

        return data.get(
            key,
            default
        )


    # -----------------------------------
    # HEX -> RGB
    # -----------------------------------
    def hex_to_rgb(
        self,
        hex_color
    ):

        try:

            return RGBColor(

                int(hex_color[0:2], 16),

                int(hex_color[2:4], 16),

                int(hex_color[4:6], 16)

            )

        except Exception:

            return RGBColor(
                0,
                0,
                0
            )


    # -----------------------------------
    # font style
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


        try:

            font.name = style.get(
                "font_name",
                "Arial"
            )

        except Exception:

            pass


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