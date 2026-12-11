# -*- coding: utf-8 -*-
"""交付验证：直接读取交付 PPTX 本体逐条核对验收标准。运行：python verify.py"""
import re, sys, io, os
from pptx import Presentation
from content import GLOSSARY_UI, GLOSSARY_CERT, WF

if __name__ == "__main__":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
PPTX = "member-space-supervisor-training.pptx"

prs = Presentation(PPTX)
results = []

def check(name, ok, detail):
    results.append((name, ok, detail))

def slide_texts(slide):
    out = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            out.append(sh.text_frame.text)
        if sh.has_table:
            for row in sh.table.rows:
                out.append(" | ".join(c.text for c in row.cells))
    return "\n".join(out)

texts = [slide_texts(s) for s in prs.slides]
all_text = "\n".join(texts) + "\n" + "\n".join(
    s.notes_slide.notes_text_frame.text if s.has_notes_slide else "" for s in prs.slides)
notes = [s.notes_slide.notes_text_frame.text if s.has_notes_slide else "" for s in prs.slides]

# S1 页数 25–30 且每页有讲师备注
n = len(prs.slides)
check("S1a 页数在 25–30 之间", 25 <= n <= 30, f"实际页数={n}")
missing = [i + 1 for i, t in enumerate(notes) if not t.strip()]
check("S1b 每页有讲师备注", not missing, f"缺备注页={missing or '无'}")

# S2 5 类审批各有处理标准与时限
APPR = ["报价折扣", "合同特殊条款", "L1 新人对外发送", "活动预算", "数据导出"]
appr_pages = {}
for i, t in enumerate(texts):
    for a in APPR:
        if a in t and "处理标准" in t and re.search(r"时限[:：]", t):
            appr_pages.setdefault(a, i + 1)
ok2, detail2 = True, []
for a in APPR:
    pg = appr_pages.get(a)
    t = texts[pg - 1] if pg else ""
    has_std = "处理标准" in t
    has_limit = bool(re.search(r"时限[:：]", t))
    ok2 &= pg is not None and has_std and has_limit
    detail2.append(f"{a}=P{pg} 标准={has_std} 时限={has_limit}")
check("S2 五类审批各有处理标准与时限", ok2, "; ".join(detail2))

# S3 L1/L2/L3 认证标准表
tbl = None
for sh in prs.slides[19].shapes:  # P20
    if sh.has_table:
        tbl = sh.table
if tbl:
    hdr = [c.text for c in tbl.rows[0].cells]
    need = ["等级", "证据", "门槛", "评估人", "否决项", "复认周期"]
    hdr_ok = all(any(k in h for h in hdr) for k in need)
    lv = [tbl.rows[i].cells[0].text.strip() for i in range(1, len(tbl.rows))]
    body_ok = lv == ["L1", "L2", "L3"]
    eval_ok = all(tbl.rows[i].cells[3].text.strip() for i in range(1, 4))
    veto_ok = all(tbl.rows[i].cells[4].text.strip() for i in range(1, 4))
    check("S3 认证标准表（表头六列 + L1/L2/L3 三行 + 评估人/否决项非空）",
          hdr_ok and body_ok and eval_ok and veto_ok,
          f"表头={hdr} 等级行={lv} 评估人非空={eval_ok} 否决项非空={veto_ok}")
else:
    check("S3 认证标准表", False, "P20 未找到表格")

# S4 离职交接三步（访谈 → 转交 → 继承）
steps = [("步骤一", "知识萃取访谈"), ("步骤二", "一键转交会员商机与待办"), ("步骤三", "企业微信离职继承")]
d4 = []
ok4 = True
for kw, name in steps:
    pg = next((i + 1 for i, t in enumerate(texts) if kw in t and name in t), None)
    ok4 &= pg is not None
    d4.append(f"{kw}{name}=P{pg}")
order = [next((i + 1 for i, t in enumerate(texts) if k in t and dict(steps)[k] in t), 99) for k, _ in steps]
ok4 &= order == sorted(order) and len(set(order)) == 3
check("S4 离职交接三步且顺序正确", ok4, "; ".join(d4) + f" 页序={order}")

# S5 脱敏扫描：真实 IP / 客户与平台名 / 境外 SDK 名
ip_pat = re.compile(r"\b(?!(?:0\.|127\.0\.0\.1))(?:\d{1,3}\.){3}\d{1,3}\b")
forbidden = ["claw"+"hunt", "bo"+"bo", "dao"+"ye", "google-analytics", "firebase", "mixpanel", "segment.com", "sentry.io"]
hits_ip = [t[:60] for t in texts if ip_pat.search(t)]
hits_fw = [w for w in forbidden if w in all_text.lower()]
check("S5a 无真实 IP", not hits_ip, f"命中={hits_ip or '无'}")
check("S5b 无客户/平台名与境外 SDK 名", not hits_fw, f"命中={hits_fw or '无'}")

# S6 术语一致性：术语表全部出现在课件正文
miss = [t for t, _ in GLOSSARY_UI + GLOSSARY_CERT if t not in all_text]
check("S6 术语表全部术语出现在课件", not miss, f"缺失={miss or '无'}")

# S7 线框图四张均嵌页
wf_files = [m["file"] for m in WF.values()]
import os
png_ok = all(os.path.exists(f"slides/{f}.png") for f in wf_files)
svg_ok = all(os.path.exists(f"wireframes/{f.replace('wf_', 'wf_')}.svg") or os.path.exists(
    f"wireframes/{ {'wf_approval_list':'wf_approval_list','wf_mentoring_dashboard':'wf_mentoring_dashboard','wf_risk_alerts':'wf_risk_alerts','wf_offboarding_transfer':'wf_offboarding_transfer'}[f] }.svg") for f in wf_files)
emb = sum(1 for s in prs.slides for sh in s.shapes if sh.shape_type == 13)  # PICTURE
check("S7 四张线框图源文件存在且嵌页", png_ok and svg_ok and emb >= 4, f"png={png_ok} svg={svg_ok} 嵌图数={emb}")

# 汇总
def run_checks():
    return results

if __name__ == "__main__":
    print(f"# {PPTX} 交付验证  页数={n}")
    npass = sum(1 for _, ok, _ in results if ok)
    for name, ok, detail in results:
        print(f"[{'PASS' if ok else 'FAIL'}] {name}  | {detail}")
    print(f"RESULT: {npass}/{len(results)} passed")
    sys.exit(0 if npass == len(results) else 1)
