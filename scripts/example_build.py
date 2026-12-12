#!/usr/bin/env python3
"""Minimal template showing the house style with pptx_helpers.

  python3 example_build.py out.pptx

Builds six slides from a well-known paper (vLLM / PagedAttention, SOSP'23), to show the patterns,
not to be copied: cover; a background page (native diagram + feature points); a problem page
(mechanism diagram + one same-scale data comparison + conclusion line, no system name); a solution
page (the same picture before / after, the new term defined above its first use, effect numbers);
an experiment-setup table; a backup page. Replace the content with your own paper.
Every build script should end the same way: notes on every slide, sync_minutes, save,
export_script, then verify_pptx.py.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx_helpers import *  # noqa: F401,F403

out = sys.argv[1] if len(sys.argv) > 1 else "example_组会汇报_v1.pptx"
prs, L = new_deck()
TOTAL = 5
TOK, TOK_LIGHT = ENT_BLUE            # one entity = one colour: stored tokens dark, reserved light
PARAM = RGBColor(0x94, 0xA3, 0xB8)


def token_row(slide, x, y, stored, reserved, cells=16, cell=0.25, gap=0.04):
    """One request's KV cache region: stored tokens, reserved slots, never-used slots (dashed)."""
    return add_grid(slide, x, y, 1, cells, cell, gap=gap,
                    fill_of=lambda r, c: TOK if c < stored else TOK_LIGHT,
                    dashed_of=lambda r, c: c >= stored + reserved)


# 1. cover -------------------------------------------------------------------------------------
s = add_cover(prs, L,
              title="Efficient Memory Management for Large Language Model\nServing with PagedAttention",
              subtitle="基于分页注意力的大模型推理服务显存管理",
              venue="SOSP 2023",
              authors="Woosuk Kwon, Zhuohan Li, Siyuan Zhuang, Ying Sheng, Lianmin Zheng, Cody Hao Yu, "
                      "Joseph E. Gonzalez, Hao Zhang, Ion Stoica",
              affiliation="UC Berkeley · Stanford University · UC San Diego",
              byline="汇报人：[姓名]　　[日期]")
add_notes(s, "大家好，今天给大家带来一篇 SOSP 2023 的论文，讲的是大模型推理服务里的显存管理，"
             "标题是 Efficient Memory Management for Large Language Model Serving with PagedAttention。"
             "作者来自 UC Berkeley 等单位。\n\n"
             "（备查：作者与单位取自论文首页；第一、二作者为共同一作。汇报人和日期请替换。）")

# 2. background: native diagram + feature points ---------------------------------------------------
s = new_slide(prs, L, "推理服务的显存占用", f"2 / {TOTAL}")
add_label(s, X0, 1.40, 5.8, 0.45, "A100 40 GB 上服务一个 13B 模型", size=HEAD_PT, bold=True, color=INK,
          align=PP_ALIGN.LEFT)
bx, by, bw, per_gb = 1.0, 2.05, 1.3, 0.1                     # one scale: 0.1 in per GB
for name, gb, fill, note in [("参数 26 GB（65%）", 26, PARAM, "整个服务期间常驻"),
                             ("KV cache 约 12 GB", 12, TOK_LIGHT, "按请求分配、释放"),
                             ("其他约 2 GB", 2, EMPTY, "")]:
    add_rect(s, bx, by, bw, gb * per_gb, fill=fill, line=WHITE, line_pt=1.0, diagram=True)
    mid = by + gb * per_gb / 2
    lines = [{"runs": [(name, BODY_PT, True, INK)]}]
    if note:
        lines.append({"runs": [(note, BODY_PT, False, BODY)]})
    add_textbox(s, bx + bw + 0.25, mid - (0.55 if note else 0.25), 3.6, 1.1 if note else 0.5, lines,
                anchor=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    by += gb * per_gb
add_line(s, 6.62, 1.50, 6.62, 6.30, color=BORDER, width_pt=0.75)
add_points(s, 7.0, 1.50, 5.73, 4.80, [
    ("每个 token 都要存 KV cache", ["OPT-13B：每个 token 约 800 KB", "一个请求最长 2048 个 token，约 1.6 GB"]),
    ("输出长度事先未知", ["生成到结束符才知道总长度"]),
    ("显存决定并发请求数", ["同时处理的请求越多，吞吐越高"]),
], anchor=MSO_ANCHOR.MIDDLE)
add_notes(s, "先讲背景：推理服务的显存都花在哪里。左边是论文给的例子，在一张 40 GB 的 A100 上服务一个 13B 的模型。"
             "最上面灰色是模型参数，26 GB，占了 65%，整个服务期间都常驻在显存里。中间浅蓝色是 KV cache，约 12 GB，"
             "它跟着请求走，请求来了分配，请求结束释放。\n"
             "KV cache 有三个特点，看右边。第一，生成过程中每个 token 的 K 和 V 都要存下来，"
             "13B 的 OPT 模型每个 token 就要约 800 KB，一个请求最长 2048 个 token，就是 1.6 GB。"
             "第二，输出有多长，事先不知道，要生成到结束符才知道。第三，显存里能放下多少请求的 KV cache，"
             "就决定了能同时处理多少请求，也就决定了吞吐。\n"
             "所以问题就落在：这 12 GB 的 KV cache 显存用得好不好。看下一页。\n\n"
             "（备查：左图数字来自论文 Fig 1 和 Table 1：参数 26 GB，KV cache 可用 12 GB。800 KB 的算法见备用 1："
             "2（K 和 V）× 5120（隐藏维度）× 40（层数）× 2 字节。“吞吐受显存限制”是论文 §3 的论点。）")

# 3. problem page: mechanism + one comparison + conclusion (no system name here) ------------------
s = new_slide(prs, L, "按最大长度预留显存造成浪费", f"3 / {TOTAL}")
add_label(s, X0, 1.40, 5.9, 0.45, "每个请求按最大长度预留一整段", size=HEAD_PT, bold=True, color=INK,
          align=PP_ALIGN.LEFT)
for k, (who, stored, reserved) in enumerate([("请求 A", 5, 2), ("请求 B", 3, 1)]):
    y = 2.20 + k * 0.75
    add_label(s, X0, y - 0.07, 0.95, 0.40, who, size=BODY_PT, align=PP_ALIGN.LEFT)
    token_row(s, 1.65, y, stored, reserved)
add_label(s, X0, 3.65, 5.9, 0.40, "示意：最大长度画成 16 格，实际为 2048 个 token", size=BODY_PT, align=PP_ALIGN.LEFT)
add_legend(s, X0, 4.35, [("已存的 token", TOK), ("预留给之后的 token", TOK_LIGHT), ("永远用不到", None)],
           size=BODY_PT, direction="column")
add_line(s, 6.62, 1.50, 6.62, 6.05, color=BORDER, width_pt=0.75)

add_label(s, 7.0, 1.40, 5.73, 0.45, "KV cache 显存中真正存了 token 的比例", size=HEAD_PT, bold=True, color=INK,
          align=PP_ALIGN.LEFT)
x_bar, full = 9.35, 2.9                                 # one scale for every bar: 2.9 in = 100%
for i, (name, pct) in enumerate([("预留到最大长度", 20.4), ("预留到 2 的幂", 26.8), ("已知输出长度", 38.2)]):
    y = 2.20 + i * 0.85
    add_label(s, 7.0, y, 2.25, 0.50, name, size=BODY_PT, align=PP_ALIGN.LEFT)
    add_rect(s, x_bar, y + 0.05, full * pct / 100, 0.40, fill=TOK, diagram=True)
    add_label(s, x_bar + full * pct / 100 + 0.10, y, 1.0, 0.50, f"{pct}%", size=BODY_PT, bold=True,
              align=PP_ALIGN.LEFT)
add_line(s, x_bar + full, 2.10, x_bar + full, 4.75, color=MUTED, width_pt=1.0, dashed=True)
add_label(s, 10.4, 4.80, 2.33, 0.40, "全部 KV cache 显存", size=LABEL_PT, align=PP_ALIGN.RIGHT)
add_textbox(s, 7.0, 5.35, 5.73, 0.50, [("即使预先知道输出长度，也只用上 38.2%", BODY_PT, True, ORANGE)],
            margin=(0, 0, 0, 0))
add_conclusion(s, "服务阶段，按最大长度预留 KV cache 造成碎片，限制了同时处理的请求数")
add_notes(s, "上一页说，吞吐取决于 KV cache 显存用得好不好。现有的服务系统是怎么分配的？看左边。"
             "每个请求一进来，就按模型的最大长度预留一整段连续显存。请求 A 已经存了 5 个 token，"
             "接下来马上要用的 2 格是预留的；后面虚线的这些格子，这个请求到结束都用不到，但别人也用不了。"
             "请求 B 更短，浪费得更多。\n"
             "右边是论文实测的结果，三种预留方式下，KV cache 显存里真正存了 token 的比例。按最大长度预留只有 20.4%；"
             "按 2 的幂预留是 26.8%；就算假设系统事先知道每个请求会生成多长，也只有 38.2%。"
             "也就是说，一大半显存被预留和碎片占掉了。\n"
             "所以底下这句结论：服务阶段，按最大长度预留 KV cache 造成碎片，限制了同时处理的请求数。"
             "那能不能不预留一整段？看下一页。\n\n"
             "（备查：数据来自论文 Fig 2，三种方式是论文自己实现的 Orca 的三个版本，用 buddy 分配器。"
             "浪费分三类：预留给之后 token 的位置、永远用不到的内部碎片、分配器在请求之间留下的外部碎片。"
             "“已知输出长度”是理想情况，实际做不到；它仍有预留和外部碎片。"
             "被问到“为什么要连续”：现有注意力计算的实现要求一个请求的 KV cache 存在连续显存里。）")

# 4. solution page: the same picture, before / after; define the new term above its first use ------
s = new_slide(prs, L, "按块分配 KV cache", f"4 / {TOTAL}")
add_label(s, X0, 1.40, 5.9, 0.45, "原来：预留一整段连续显存", size=HEAD_PT, bold=True, color=INK, align=PP_ALIGN.LEFT)
add_label(s, X0, 2.75, 0.95, 0.40, "请求 A", size=BODY_PT, align=PP_ALIGN.LEFT)       # same row as A0 / A1
token_row(s, 1.65, 2.82, 5, 2)
add_label(s, X0, 3.62, 5.9, 0.40, "预留和永远用不到的格子，别的请求都用不了", size=BODY_PT, align=PP_ALIGN.LEFT)
add_line(s, 6.62, 1.50, 6.62, 4.75, color=BORDER, width_pt=0.75)

add_label(s, 7.0, 1.40, 5.73, 0.45, "改后：按块分配，用到才分配", size=HEAD_PT, bold=True, color=INK, align=PP_ALIGN.LEFT)
add_textbox(s, 7.0, 1.90, 5.73, 0.45, [{"runs": [("块表：", BODY_PT, True, BLUE_DARK),
                                                 ("记录每个逻辑块存放在哪个物理块", BODY_PT, False, BODY)]}],
            margin=(0, 0, 0, 0))
for j, (lab, stored) in enumerate([("A0", 4), ("A1", 1)]):     # logical blocks of request A, 4 tokens each
    gx = 7.0 + j * 1.35
    add_label(s, gx, 2.45, 1.16, 0.35, lab, size=LABEL_PT, bold=True)
    add_grid(s, gx, 2.82, 1, 4, 0.25, gap=0.05, fill_of=lambda r, c, n=stored: TOK if c < n else TOK_LIGHT)
add_label(s, 9.75, 2.80, 2.98, 0.35, "请求 A 的逻辑块", size=BODY_PT, align=PP_ALIGN.LEFT)
phys = {(0, 0): "B0", (0, 2): "A0", (1, 0): "A1", (1, 3): "B1"}
for r in range(2):
    for c in range(4):
        lab = phys.get((r, c), "空闲")
        px, py = 7.0 + c * 1.0, 3.45 + r * 0.55
        add_rect(s, px, py, 0.90, 0.45, fill=TOK_LIGHT if lab != "空闲" else EMPTY, line=WHITE, diagram=True)
        add_label(s, px, py, 0.90, 0.45, lab, size=LABEL_PT, bold=lab != "空闲")
add_label(s, 11.05, 3.72, 1.68, 0.35, "物理块", size=BODY_PT, align=PP_ALIGN.LEFT)
for k, (scene, nums, vs) in enumerate([("KV cache 中真正存了 token 的比例", "20.4% → 96.3%", "对比按最大长度预留"),
                                       ("OPT-13B、ShareGPT 负载，同时处理的请求数", "多 4.3×", "对比按最大长度预留")]):
    x = X0 + k * 6.4
    add_textbox(s, x, 5.00, 5.9, 1.50, [
        {"runs": [(scene, BODY_PT, False, BODY)]},
        {"runs": [(nums, 28, True, ORANGE)], "space_before": 4},
        {"runs": [(vs, BODY_PT, False, BODY)], "space_before": 4},
    ], margin=(0, 0, 0, 0))
add_notes(s, "论文提出的系统叫 vLLM，核心是 PagedAttention，思路来自操作系统的分页。左边是原来的做法，和上一页同一张图："
             "一整段连续显存，预留的和用不到的格子别人都用不了。\n"
             "右边是改后的做法。KV cache 按块存，一块放固定个数的 token，图里画成 4 个。请求 A 现在有 5 个 token，"
             "就只占两个块：A0 存满，A1 只存了 1 个，剩下 3 格留给接下来的 token。这两个块在物理显存里不必挨着，"
             "块表记下每个逻辑块放在哪个物理块，计算注意力时按块表去取。块用完了再分配下一块，请求结束整块归还。"
             "这样，每个请求最多只浪费最后一块里没填满的几格。\n"
             "效果看下面。KV cache 显存里真正存了 token 的比例，从按最大长度预留的 20.4% 提高到 96.3%；"
             "在 OPT-13B 和 ShareGPT 负载下，同时处理的请求数是按最大长度预留的 4.3 倍。\n\n"
             "（备查：块大小默认 16 个 token，图里画 4 个只为看得清（论文 §7.2 讨论了块大小）。96.3% 来自 Fig 2；"
             "4.3× 来自 §6.2 对 Fig 13a 的描述，同一处对比“已知输出长度”时是 2.2×。"
             "块表也支持多个请求共享前缀的块（写时复制），本次没有展开。）")

# 5. experiment setup table ----------------------------------------------------------------------
s = new_slide(prs, L, "实验平台与对比基线", f"5 / {TOTAL}")
add_table(s, X0, 1.50, [2.0, 10.13], [
    ["项目", "设置"],
    ["硬件", "Google Cloud A2 实例，NVIDIA A100（175B 模型用 8 张 80 GB）"],
    ["模型", "OPT-13B、66B、175B，LLaMA-13B"],
    ["负载", "按 ShareGPT、Alpaca 的输入输出长度生成请求，到达时间服从泊松分布"],
    ["基线", "FasterTransformer；Orca 的三种预留方式：最大长度、2 的幂、已知输出长度"],
    ["指标", "归一化延迟：请求的端到端延迟除以输出长度，看它随请求速率的变化"],
], row_h=0.78, highlight_rows=(4,))
add_notes(s, "看实验设置。硬件是谷歌云上的 A100，最大的 175B 模型用 8 张 80 GB 的卡。模型是 OPT 的三个尺寸，外加 LLaMA-13B。"
             "负载用两个真实数据集的长度分布来生成请求：ShareGPT 是用户分享的 ChatGPT 对话，比较长；Alpaca 是指令数据，比较短。\n"
             "基线有两类。FasterTransformer 是一个延迟优化得很好的推理引擎；Orca 是当时吞吐最好的服务系统，"
             "论文按三种预留方式各实现了一版，就是上一页的三根柱子。指标是归一化延迟，"
             "也就是每个请求的端到端延迟除以它的输出长度；请求速率越高，延迟越早开始陡升，说明系统撑不住了。"
             "下面看结果。\n\n"
             "（备查：配置见论文 §6.1 和 Table 1。Orca 没有开源，三版都是论文作者自己实现的。"
             "ShareGPT 的输入平均比 Alpaca 长 8.4×，输出长 5.8×。）")

# 6. backup page ---------------------------------------------------------------------------------
s = new_slide(prs, L, "一个请求的 KV cache 有多大", "备用 1")
add_table(s, X0, 1.50, [3.6, 2.2], [
    ["项目", "数值"],
    ["K 和 V 两份", "2"],
    ["隐藏维度", "5120"],
    ["层数", "40"],
    ["FP16 每个数", "2 字节"],
    ["每个 token 合计", "800 KB"],
    ["一个请求最长 2048 个 token", "约 1.6 GB"],
], row_h=0.62, highlight_rows=(5, 6))
add_points(s, 7.0, 1.50, 5.73, 4.40, [
    ("A100 40 GB 上的 13B 模型", ["参数占 26 GB", "留给 KV cache 约 12 GB"]),
    ("最多约 1.57 万个 token", ["按每个请求 2048 个 token 算，不到 8 个请求"]),
], anchor=MSO_ANCHOR.MIDDLE)
add_notes(s, "（备用页，被问到“KV cache 到底多大”时用）\n"
             "以 OPT-13B 为例，每个 token 在每一层要存一份 K 和一份 V，每份是 5120 维，一共 40 层，FP16 每个数 2 字节，"
             "乘起来是 800 KB。一个请求最长 2048 个 token，就是 1.6 GB。一张 40 GB 的 A100 放下 26 GB 参数后，"
             "留给 KV cache 的约 12 GB，最多存约 1.57 万个 token。\n\n"
             "（备查：前两组数字来自论文 §3，后两组来自 Table 1。“不到 8 个请求”是自己的推算：15.7K ÷ 2048 ≈ 7.7。）")

sync_minutes(prs)
prs.save(out)
total = export_script(prs, os.path.splitext(out)[0] + "_讲稿.md")
print(f"saved {out}; spoken script about {total:.0f} min")
