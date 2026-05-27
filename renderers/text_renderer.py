from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("text")
class TextRenderer(BaseRenderer):


    def render(
        self,
        slide,
        element
    ):

        try:

            # -----------------------------
            # テキスト取得
            # -----------------------------
            text = self.safe_get(
                element,
                "text",
                ""
            )


            # -----------------------------
            # 座標
            # -----------------------------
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


            # -----------------------------
            # テキストボックス作成
            # -----------------------------
            textbox = slide.shapes.add_textbox(

                Inches(x),
                Inches(y),

                Inches(w),
                Inches(h)

            )


            # -----------------------------
            # text_frame
            # -----------------------------
            text_frame = textbox.text_frame

            paragraph = text_frame.paragraphs[0]

            run = paragraph.add_run()

            run.text = text


            # -----------------------------
            # style
            # -----------------------------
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
                f"[TEXT RENDER ERROR] {e}"
            )