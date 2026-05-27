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

    # .pyのみ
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
# PowerPoint作成
# -----------------------------------

prs = Presentation()


# -----------------------------------
# slide生成
# -----------------------------------

slides = slides_data.get(
    "slides",
    []
)


for slide_data in slides:


    # -----------------------------
    # 空白スライド
    # -----------------------------
    slide_layout = prs.slide_layouts[6]

    slide = prs.slides.add_slide(
        slide_layout
    )


    # -----------------------------
    # elements取得
    # -----------------------------
    elements = slide_data.get(
        "elements",
        []
    )


    for element in elements:


        # -----------------------------
        # type取得
        # -----------------------------
        element_type = element.get(
            "type"
        )


        # type無ければ無視
        if not element_type:

            print(
                "[INFO] element type not found."
            )

            continue


        # -----------------------------
        # Renderer取得
        # -----------------------------
        renderer_class = RENDERERS.get(
            element_type
        )


        # 未知Renderer
        if not renderer_class:

            print(
                f"[WARNING] Unknown renderer: {element_type}"
            )

            continue


        try:

            # -------------------------
            # Renderer生成
            # -------------------------
            renderer = renderer_class(
                styles
            )


            # -------------------------
            # 描画
            # -------------------------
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

prs.save(
    "output.pptx"
)

print(
    "PowerPoint generated."
)