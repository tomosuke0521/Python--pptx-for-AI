import json
import os
import importlib

from pptx import Presentation

from renderers.registry import RENDERERS


# -----------------------------------
# Renderer自動ロード
# -----------------------------------

renderer_dir = "renderers"

for filename in os.listdir(renderer_dir):

    if not filename.endswith(".py"):
        continue

    if filename.startswith("__"):
        continue

    module_name = filename[:-3]

    if module_name in [
        "base_renderer",
        "registry"
    ]:
        continue

    importlib.import_module(
        f"renderers.{module_name}"
    )


# -----------------------------------
# JSON読み込み
# -----------------------------------

with open(
    "slides.json",
    "r",
    encoding="utf-8"
) as f:

    slides_data = json.load(f)


with open(
    "theme.json",
    "r",
    encoding="utf-8"
) as f:

    theme_data = json.load(f)


# -----------------------------------
# style
# -----------------------------------

styles = theme_data.get(
    "styles",
    {}
)


# -----------------------------------
# PowerPoint
# -----------------------------------

prs = Presentation()


slides = slides_data.get(
    "slides",
    []
)


for slide_data in slides:

    slide_layout = prs.slide_layouts[6]

    slide = prs.slides.add_slide(
        slide_layout
    )


    elements = slide_data.get(
        "elements",
        []
    )


    for element in elements:


        element_type = element.get(
            "type"
        )


        if not element_type:

            continue


        renderer_class = RENDERERS.get(
            element_type
        )


        if not renderer_class:

            print(
                f"[WARNING] Unknown Renderer: {element_type}"
            )

            continue


        try:

            renderer = renderer_class(
                styles
            )

            renderer.render(
                slide,
                element
            )

        except Exception as e:

            print(
                f"[RENDER ERROR] {e}"
            )


# -----------------------------------
# 保存
# -----------------------------------

prs.save("output.pptx")

print("PowerPoint generated.")