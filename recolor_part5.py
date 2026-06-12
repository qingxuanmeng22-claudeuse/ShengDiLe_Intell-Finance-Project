"""
把第五部分BI PPT（用户已修订版）的背景配色改成与新模板（att2）一致。
只改结构性填充颜色，不动文字、字体、字号、文字颜色、布局。

颜色映射:
  页面背景 FAF3E3 → F5F8F5  (淡灰绿底)
  顶部标题条 1E2E2B → 1B6CA8 (蓝色横条)
  底部来源条 1E2E2B → 1B6CA8
  亮色提示框填充 FFF4D6 → EBF3FB
  亮色提示框边框 F2A541 → 1B6CA8
  白卡片描边 D9D0B8 → FFFFFF (与卡面同色 = 视觉无边)
  分隔细线 D9D0B8 → DCE5DC (淡灰绿,与背景调性一致)
  对比卡片 (转型前 FAE8E0 / 转型后 E3F1E7) 保留 — 它们是业务对比逻辑
"""
from pptx import Presentation
from pptx.dml.color import RGBColor

SRC = "/root/.claude/uploads/15d929a3-4655-5703-ad07-f6199e07a0ac/b5238dcf-_____BI_____.pptx"
DST = "/home/user/ShengDiLe_Intell-Finance-Project/第五部分_BI与决策支持.pptx"

# (旧色, 新色) — None 表示该处需要根据位置区分
SWAP = {
    "FAF3E3": "F5F8F5",  # page bg
    "1E2E2B": "1B6CA8",  # top/bottom bars (only shapes that are bars)
    "FFF4D6": "EBF3FB",  # highlight box fill
    "F2A541": "1B6CA8",  # highlight box border
    "D9D0B8": None,      # context-sensitive: card border → FFFFFF; thin divider → DCE5DC
}

def hex_of(rgb):
    if rgb is None: return None
    return str(rgb).upper()

def set_fill(shape, hex6):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(hex6)

def set_line(shape, hex6):
    shape.line.color.rgb = RGBColor.from_string(hex6)

prs = Presentation(SRC)
for si, slide in enumerate(prs.slides):
    for i, shape in enumerate(slide.shapes):
        # 读 fill
        try:
            fill_type = shape.fill.type
            fill_rgb = hex_of(shape.fill.fore_color.rgb) if fill_type == 1 else None
        except Exception:
            fill_rgb = None
        # 读 line
        try:
            line_rgb = hex_of(shape.line.color.rgb)
        except Exception:
            line_rgb = None

        # 1. 页面背景大矩形
        if fill_rgb == "FAF3E3":
            set_fill(shape, "F5F8F5")

        # 2. 顶部标题条 / 底部来源条 (1E2E2B 填充的矩形)
        elif fill_rgb == "1E2E2B":
            set_fill(shape, "1B6CA8")
            # 同时把 line 也改成同色,避免边框露出旧色
            try: set_line(shape, "1B6CA8")
            except Exception: pass

        # 3. 黄色提示框 (FFF4D6 + 橙边)
        elif fill_rgb == "FFF4D6":
            set_fill(shape, "EBF3FB")
            try: set_line(shape, "1B6CA8")
            except Exception: pass

        # 4. 白卡片 (FFFFFF) — 描边可能是 D9D0B8,改为白色(隐形)
        elif fill_rgb == "FFFFFF":
            if line_rgb == "D9D0B8":
                set_line(shape, "FFFFFF")

        # 4b. 转型前(粉)/转型后(绿)对比卡 — 描边 D9D0B8 → 与卡面同色(隐形)
        elif fill_rgb == "FAE8E0" and line_rgb == "D9D0B8":
            set_line(shape, "FAE8E0")
        elif fill_rgb == "E3F1E7" and line_rgb == "D9D0B8":
            set_line(shape, "E3F1E7")

        # 5. 纯 D9D0B8 填充的细分隔条 → 改成淡灰绿
        elif fill_rgb == "D9D0B8":
            set_fill(shape, "DCE5DC")
            try: set_line(shape, "DCE5DC")
            except Exception: pass

        # 6. 边框为 F2A541(橙)、但填充不在上面命中的 → 也改蓝(防遗漏)
        if line_rgb == "F2A541" and fill_rgb not in ("FFF4D6",):
            try: set_line(shape, "1B6CA8")
            except Exception: pass

prs.save(DST)
print(f"OK -> {DST}")
