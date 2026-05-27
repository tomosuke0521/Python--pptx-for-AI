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

    # .pyのみ対象
    if not filename.endswith(".py"):
        continue

    # __init__.py除外
    if filename.startswith("__"):
        continue

    module_name = filename[:-3]

    # 共通ファイル除外
    if module_name in [
        "base_renderer",
        "registry"
    ]:
        continue

    # 動的import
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
# style取得
# -----------------------------------

styles = theme_data.get(
    "styles",
    {}
)


# -----------------------------------
# PowerPoint生成
# -----------------------------------

prs = Presentation()


# -----------------------------------
# スライド作成
# -----------------------------------

for slide_data in slides_data["slides"]:


    # 空白レイアウト
    slide_layout = prs.slide_layouts[6]

    slide = prs.slides.add_slide(
        slide_layout
    )


    # -----------------------------------
    # element描画
    # -----------------------------------
    for element in slide_data["elements"]:


        element_type = element.get(
            "type"
        )


        renderer_class = RENDERERS.get(
            element_type
        )


        if renderer_class:


            renderer = renderer_class(
                styles
            )


            renderer.render(
                slide,
                element
            )

        else:

            print(
                f"[WARNING] Unknown renderer: {element_type}"
            )


# -----------------------------------
# 保存
# -----------------------------------

prs.save("output.pptx")

print("PowerPoint generated.")