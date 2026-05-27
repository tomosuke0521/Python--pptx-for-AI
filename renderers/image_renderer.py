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

        try:

            # -----------------------------
            # path取得
            # -----------------------------
            path = self.safe_get(
                element,
                "path"
            )


            # path無ければ無視
            if not path:

                print(
                    "[INFO] image path not found."
                )

                return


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
                3
            )

            h = self.safe_get(
                element,
                "h",
                3
            )


            # -----------------------------
            # 画像追加
            # -----------------------------
            slide.shapes.add_picture(

                path,

                Inches(x),
                Inches(y),

                Inches(w),
                Inches(h)

            )


        except Exception as e:

            print(
                f"[IMAGE RENDER ERROR] {e}"
            )