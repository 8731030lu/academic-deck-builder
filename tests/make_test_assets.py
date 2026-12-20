# -*- coding: utf-8 -*-
"""Local test assets for validating academic-deck-builder (NOT part of the submission)."""
import json
import os

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "assets")
os.makedirs(ASSETS, exist_ok=True)


def make_template():
    from pptx import Presentation
    from pptx.util import Inches
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from lxml import etree

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    master = prs.slide_masters[0]
    theme = master.part.part_related_by(RT.THEME)
    root = etree.fromstring(theme.blob)
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    for role, tf in (("major", "Georgia"), ("minor", "Calibri")):
        for script in ("latin", "ea"):
            el = root.find(".//{%s}%sFont/{%s}%s" % (A, role, A, script))
            if el is not None:
                el.set("typeface", tf)
    for name, val in (("accent1", "8B1A1A"), ("accent2", "1F3864")):
        el = root.find(".//{%s}clrScheme/{%s}%s" % (A, A, name))
        if el is not None:
            c = el.find("{%s}srgbClr" % A)
            if c is not None:
                c.set("val", val)
    theme._blob = etree.tostring(root)
    names = {0: "标题幻灯片", 1: "标题和内容", 2: "节标题", 3: "两栏内容",
             6: "空白", 8: "图片与标题", 10: "结束"}
    for idx, name in names.items():
        lay = prs.slide_layouts[idx]
        lay.name = name
    # add one sample slide so the template has visible usage hints
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "模板示例页"
    s.placeholders[1].text = "示例正文"
    prs.save(os.path.join(ASSETS, "template.pptx"))
    print("template.pptx ok, layouts:", [l.name for l in prs.slide_layouts])


def make_figs():
    plt.figure(figsize=(5, 3.2))
    plt.plot([0, 1, 2, 3], [0.2, 0.5, 0.4, 0.9], "o-", color="#4472C4")
    plt.xlabel("Step"); plt.ylabel("Score")
    plt.savefig(os.path.join(ASSETS, "fig1.png"), dpi=110)
    plt.close()
    plt.figure(figsize=(5, 3.2))
    plt.bar(["A", "B", "C"], [0.6, 0.8, 0.7], color="#ED7D31")
    plt.ylabel("F1")
    plt.savefig(os.path.join(ASSETS, "fig2.png"), dpi=110)
    plt.close()
    print("figs ok")


def make_paper():
    import matplotlib.image as mpimg
    from matplotlib.backends.backend_pdf import PdfPages

    pages = [
        "Example Method for Signal Denoising\n\nAbstract\nWe propose a two-stage denoising method "
        "that improves F1 from 89.5 to 92.7 (a 3.2 point gain).\n\n1 Introduction\nNoise removal is "
        "central to signal processing.",
        "2 Related Work\nBaseline A reports F1 = 89.5. Baseline B reports 90.1 with larger cost. "
        "Our approach differs by gate g(x) = sigmoid(w x + b).",
        "3 Method\n3.1 Architecture\nTwo stages: filter bank F, then residual gate G. "
        "Training uses 200 epochs, batch size 64, learning rate 1e-3.\n\nFig. 1. Score by step.",
        "4 Results\n4.1 Main result\nF1 = 92.7 vs baseline 89.5 (Table 2). Precision 93.1, recall 92.3.\n\n"
        "Fig. 2. Ablation bars A/B/C.\n\n4.2 Ablation\nRemoving G drops F1 to 90.2; removing F drops to 88.4.",
        "5 Discussion\nThe gate mainly helps low SNR inputs (< 5 dB). Gains shrink above 10 dB. "
        "Training cost grows by 18%.",
        "6 Conclusion\nWe present a two-stage denoiser with residual gate, improving F1 from 89.5 to 92.7. "
        "Limitations: only evaluated on one benchmark; gate adds 18% cost.\nReferences\n[1] Baseline A 2024.",
    ]
    fig1 = mpimg.imread(os.path.join(ASSETS, "fig1.png"))
    fig2 = mpimg.imread(os.path.join(ASSETS, "fig2.png"))
    with PdfPages(os.path.join(ASSETS, "paper.pdf")) as pdf:
        for i, text in enumerate(pages, start=1):
            fig = plt.figure(figsize=(8.5, 11))
            fig.text(0.08, 0.90, text, fontsize=10.5, va="top", family="DejaVu Sans")
            if i == 3:
                ax = fig.add_axes([0.22, 0.35, 0.56, 0.38])
                ax.imshow(fig1); ax.axis("off")
            if i == 4:
                ax = fig.add_axes([0.22, 0.20, 0.56, 0.38])
                ax.imshow(fig2); ax.axis("off")
            pdf.savefig(fig)
            plt.close(fig)
    print("paper.pdf ok")


def make_existing_deck():
    from pptx import Presentation
    from pptx.util import Inches

    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = "Old deck: Denoising talk"
    s1.placeholders[1].text = "by Alice, 2025"
    s2 = prs.slides.add_slide(prs.slide_layouts[1])
    s2.shapes.title.text = "Main result"
    s2.placeholders[1].text = "F1 = 92.7 vs baseline 89.5\nPrecision 93.1, recall 92.3"
    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "Ablation"
    s3.shapes.add_picture(os.path.join(ASSETS, "fig2.png"), Inches(4), Inches(2), Inches(5))
    s3.notes_slide.notes_text_frame.text = "Explain ablation bars"
    prs.save(os.path.join(ASSETS, "existing_deck.pptx"))
    print("existing_deck.pptx ok")


def make_case():
    case = {
        "case_id": "local-demo-1",
        "title": "学术 PPT 模板与格式适配（本地验证案例）",
        "paper": os.path.join(ASSETS, "paper.pdf"),
        "template": os.path.join(ASSETS, "template.pptx"),
        "figures_dir": ASSETS,
        "slide_count": 8,
        "audience": "组会",
        "duration_min": 15,
        "output_contract": {
            "report_url": None,
            "slide_count": 8,
        },
    }
    with open(os.path.join(ASSETS, "case.json"), "w", encoding="utf-8") as f:
        json.dump(case, f, ensure_ascii=False, indent=2)
    print("case.json ok")


if __name__ == "__main__":
    make_figs()
    make_template()
    make_paper()
    make_existing_deck()
    make_case()
    print("ALL_ASSETS_OK")
