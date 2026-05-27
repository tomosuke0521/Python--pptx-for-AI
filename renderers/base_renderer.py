from pptx.util import Pt
from pptx.dml.color import RGBColor


class BaseRenderer:


    # -----------------------------------
    # 初期化
    # -----------------------------------
    def __init__(self, styles):

        self.styles = styles


    # -----------------------------------
    # 安全取得
    # keyが無くても落ちない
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
    # HEXカラー → RGB変換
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
    # フォント適用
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


        # -----------------------------
        # フォント名
        # -----------------------------
        try:

            font.name = style.get(
                "font_name",
                "Arial"
            )

        except Exception as e:

            print(
                f"[FONT ERROR] {e}"
            )


        # -----------------------------
        # サイズ
        # -----------------------------
        font.size = Pt(

            style.get(
                "font_size",
                18
            )

        )


        # -----------------------------
        # 太字
        # -----------------------------
        font.bold = style.get(
            "bold",
            False
        )


        # -----------------------------
        # 色
        # -----------------------------
        color = style.get(
            "color",
            "000000"
        )

        font.color.rgb = self.hex_to_rgb(
            color
        )