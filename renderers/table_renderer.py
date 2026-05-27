from pptx.util import Inches

from .base_renderer import BaseRenderer
from .registry import register_renderer


@register_renderer("table")
class TableRenderer(BaseRenderer):


    SUPPORTED_KEYS = {

        "rows",
        "cols",

        "data",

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


            rows = self.safe_get(
                element,
                "rows",
                2
            )

            cols = self.safe_get(
                element,
                "cols",
                2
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
                5
            )

            h = self.safe_get(
                element,
                "h",
                2
            )


            table = slide.shapes.add_table(

                rows,
                cols,

                Inches(x),
                Inches(y),

                Inches(w),
                Inches(h)

            ).table


            data = self.safe_get(
                element,
                "data",
                []
            )


            for r in range(rows):

                for c in range(cols):

                    try:

                        table.cell(r, c).text = \
                            str(data[r][c])

                    except Exception:

                        pass


        except Exception as e:

            print(
                f"[TABLE ERROR] {e}"
            )