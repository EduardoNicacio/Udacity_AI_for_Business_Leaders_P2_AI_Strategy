"""Verify deliverables/Eduardo_Nicacio_GAIBL_Project.pptx against src/content.json and docs.

Exit 0 = all checks passed; 1 = violations (listed); 2 = missing input file.
"""
import hashlib
import json
import math
import os
import re
import sys
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PPTX = os.path.join(ROOT, "deliverables", "Eduardo_Nicacio_GAIBL_Project.pptx")
ZIP = os.path.join(ROOT, "deliverables", "Eduardo_Nicacio_GAIBL_Project.zip")
TEMPLATE = os.path.join(ROOT, "aibl-c2-project-presentation-template.pptx")
CONTENT = os.path.join(HERE, "content.json")
SOURCES_MD = os.path.join(ROOT, "docs", "sources.md")

TEMPLATE_SHA256 = "ff4994f10f2fb94c736f1cca2184e9d612a53c2d5b9d3fad2ba20c210e1552a7"
SLIDE_W_IN, SLIDE_H_IN = 10.0, 5.625
EMU_IN = 914400.0
TOL = 0.01
PAD = 0.02

CHECKS = []


def check(name, cond, msg=""):
    CHECKS.append(name)
    if not cond:
        FAILURES.append("[%s] %s" % (name, msg) if msg else "[%s]" % name)
    return cond


FAILURES = []


def inches(v):
    return v / EMU_IN


def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type is not None and hasattr(sh, "shapes"):
            try:
                for child in iter_shapes(sh.shapes):
                    yield child
            except Exception:
                pass


def top_shapes(slide):
    return list(slide.shapes)


def by_id(slide, sid):
    for sh in slide.shapes:
        if sh.shape_id == sid:
            return sh
    return None


def shape_text(sh):
    if getattr(sh, "has_text_frame", False):
        return sh.text_frame.text
    if getattr(sh, "has_table", False):
        return "\n".join(c.text for r in sh.table.rows for c in r.cells)
    return ""


def slide_text(slide):
    return "\n".join(shape_text(sh) for sh in slide.shapes)


def notes_text(slide):
    if not slide.has_notes_slide:
        return ""
    return slide.notes_slide.notes_text_frame.text


def paras(sh):
    return [p.text for p in sh.text_frame.paragraphs]


def norm(s):
    return re.sub(r"\s+", " ", s).strip().lower()


def main():
    for path in (PPTX, CONTENT, SOURCES_MD, TEMPLATE):
        if not os.path.exists(path):
            print("MISSING:", path)
            return 2
    with open(CONTENT, encoding="utf-8") as fh:
        c = json.load(fh)
    with open(SOURCES_MD, encoding="utf-8") as fh:
        sources_md = fh.read()
    prs = Presentation(PPTX)
    slides = list(prs.slides)
    meta = c["meta"]
    specs = c["slides"]
    opps = {o["id"]: o for o in c["opportunities"]}
    PIDS = ["P1", "P2", "P3", "P4"]

    # ---------------------------------------------------------------- 0 template / deliverable
    with open(TEMPLATE, "rb") as fh:
        h = hashlib.sha256(fh.read()).hexdigest()
    check("template-pristine", h == TEMPLATE_SHA256, "template hash changed: " + h)
    if os.path.exists(ZIP):
        with zipfile.ZipFile(ZIP) as zf:
            names = zf.namelist()
            same = False
            if names:
                with open(PPTX, "rb") as fh:
                    same = zf.read(names[0]) == fh.read()
            check("zip-matches-pptx", same, "zip content differs from pptx")
    else:
        check("zip-exists", False, "missing " + ZIP)

    # ---------------------------------------------------------------- 1 deck shape / titles
    check("slide-count-17", len(slides) == 17, "got %d slides" % len(slides))
    if len(slides) != 17:
        report()
        return 1

    def title_id(spec):
        idx = spec["index"]
        if idx == 1:
            return 66
        if spec["kind"] == "new":
            return 190
        if spec.get("derived") == "detail":
            return opps[spec["opp"]]["title_id"]
        return spec.get("title_shape")

    for spec, slide in zip(specs, slides):
        idx = spec["index"]
        tsid = title_id(spec)
        sh = by_id(slide, tsid)
        if not check("title-shape-%d" % idx, sh is not None, "missing title shape %s" % tsid):
            continue
        if idx == 1:
            exp = spec["shapes"]["66"][0]
        else:
            exp = spec["title"]
        check("title-text-%d" % idx, shape_text(sh).strip() == exp.strip(),
              "slide %d title is %r, expected %r" % (idx, shape_text(sh), exp))
        check("no-video-slide-%d" % idx, "Video Presentation" not in slide_text(slide),
              "video slide content survived")
    check("slide1-company-line", shape_text(by_id(slides[0], 65)).strip() == meta["company"] + " - " + meta["fictitious_label"],
          "shape 65 = %r" % shape_text(by_id(slides[0], 65)))

    # ---------------------------------------------------------------- 2 leftover placeholders
    tokens = ["tbd", "[insert", "[1-sentence", "xyz", "activity a", "activity b", "activity …",
              "opportunity a", "opportunity b", "opportunity c", "metric a", "metric b",
              "project title", "project 6", "[insert justification]", "[insert project name]",
              "[insert rating]", "hint: copy and edit", "…"]
    for i, slide in enumerate(slides, 1):
        blob = (slide_text(slide) + "\n" + notes_text(slide)).lower()
        for tok in tokens:
            check("placeholder-%d-%s" % (i, tok), tok not in blob, "token %r found on slide %d" % (tok, i))
        for sh in slide.shapes:
            if getattr(sh, "has_text_frame", False):
                for p in sh.text_frame.paragraphs:
                    if p.text.strip() == "…":
                        check("ellipsis-para-%d-%s" % (i, sh.shape_id), False, "lone ellipsis paragraph")

    # ---------------------------------------------------------------- 3 bounds
    for i, slide in enumerate(slides, 1):
        for sh in top_shapes(slide):
            l, t = inches(sh.left), inches(sh.top)
            r, b = l + inches(sh.width), t + inches(sh.height)
            ok = l >= -TOL and t >= -TOL and r <= SLIDE_W_IN + TOL and b <= SLIDE_H_IN + TOL
            check("bounds-%d-%s" % (i, sh.shape_id), ok,
                  "shape %s at (%.2f,%.2f)-(%.2f,%.2f) outside slide" % (sh.shape_id, l, t, r, b))
    check("matrix-hint-152-deleted", by_id(slides[10], 152) is None, "hint box 152 still on slide 11")

    # ---------------------------------------------------------------- 4 fonts
    def check_runs(slide_idx, sid, tf, min_pt, what):
        for p in tf.paragraphs:
            for r in p.runs:
                if r.font.size is not None:
                    pt = r.font.size.pt
                    if pt < min_pt - 0.001:
                        check("font-%d-%s-%s" % (slide_idx, sid, what), False,
                              "slide %d shape %s run %r at %.1f pt (< %.1f)" % (slide_idx, sid, r.text[:30], pt, min_pt))

    legend = by_id(slides[10], 141)
    legend_ids = set()
    if legend is not None:
        legend_ids = {el.get("id") for el in legend._element.xpath(".//p:cNvPr")}

    for i, slide in enumerate(slides, 1):
        for sh in iter_shapes(slide.shapes):
            if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                # footnote may be 9 pt; untouched template legend may keep its own 9 pt label
                min_pt = 9 if (i == 11 and (sh.shape_id == 157 or str(sh.shape_id) in legend_ids)) else 11
                check_runs(i, sh.shape_id, sh.text_frame, min_pt, "text")
            if getattr(sh, "has_table", False):
                for ri, row in enumerate(sh.table.rows):
                    for ci, cell in enumerate(row.cells):
                        check_runs(i, "%s.r%dc%d" % (sh.shape_id, ri, ci), cell.text_frame, 9, "table")

    # ---------------------------------------------------------------- 5 text budgets & line estimates
    mc = meta["max_chars"]
    for sid in (73,):  # exec summary
        for t in paras(by_id(slides[1], sid)):
            if t:
                check("budget-exec-%s" % sid, len(t) <= mc["exec_line"], "exec line too long (%d): %r" % (len(t), t))
    for v in c["value_chain"]:
        check("budget-purpose-%d" % v["step"], len(v["purpose"]) <= mc["step_purpose"],
              "purpose %d too long (%d)" % (v["step"], len(v["purpose"])))
    for sid, spec in c["captions_s4"].items():
        s = spec["text"][1]
        check("budget-caption-%s" % sid, len(s) <= mc["caption_sentence"], "caption too long (%d): %r" % (len(s), s))
    for pid, t in c["roadmap_justifications"].items():
        check("budget-just-%s" % pid, len(t) <= mc["roadmap_justification"], "%s justification %d chars" % (pid, len(t)))

    for spec, slide in zip(specs, slides):
        idx = spec["index"]
        if spec.get("derived") == "detail":
            o = opps[spec["opp"]]
            for key in ("what", "chain", "risks", "metrics"):
                for b in o[key]:
                    check("budget-detail-%s-%s" % (o["id"], key), len(b) <= mc["detail_bullet"],
                          "%s %s bullet %d chars: %r" % (o["id"], key, len(b), b))
            body = by_id(slide, o["body_id"])
            cpl = int(inches(body.width) / 0.076)
            lines = sum(max(1, math.ceil(len(t) / cpl)) for t in paras(body) if t)
            check("lines-detail-%s" % o["id"], lines <= meta["max_lines"]["detail_body"],
                  "%s estimated %d lines > %d" % (o["id"], lines, meta["max_lines"]["detail_body"]))
        if spec["kind"] == "new":
            secs = spec.get("sections") or c[spec["sections_ref"]]
            for sec in secs:
                for b in sec["bullets"]:
                    check("budget-new-%d" % idx, len(b) <= mc["new_slide_bullet"],
                          "slide %d bullet %d chars: %r" % (idx, len(b), b))
            body = by_id(slide, 191)
            cpl = int(inches(body.width) / 0.076)
            lines = sum(max(1, math.ceil(len(t) / cpl)) for t in paras(body) if t)
            check("lines-new-%d" % idx, lines <= meta["max_lines"]["new_slide_body"],
                  "slide %d estimated %d lines > %d" % (idx, lines, meta["max_lines"]["new_slide_body"]))

    # ---------------------------------------------------------------- 6 detail slides
    headings = meta["section_headings_detail"]
    for spec, slide in zip(specs, slides):
        if spec.get("derived") != "detail":
            continue
        o = opps[spec["opp"]]
        check("detail-title-%s" % o["id"], shape_text(by_id(slide, o["title_id"])).strip() == o["title"],
              "%s title mismatch" % o["id"])
        sb = by_id(slide, o["step_box_id"])
        check("detail-stepbox-%s" % o["id"], paras(sb) == o["step_box"], "%s step box = %r" % (o["id"], paras(sb)))
        body = by_id(slide, o["body_id"])
        ps = paras(body)
        if not check("detail-19paras-%s" % o["id"], len(ps) == 19, "%s body has %d paragraphs" % (o["id"], len(ps))):
            continue
        expected = []
        for k, key in enumerate(("what", "chain", "risks", "metrics")):
            expected.append(headings[k])
            expected.extend(o[key])
            if k < 3:
                expected.append("")
        check("detail-structure-%s" % o["id"], ps == expected, "%s body paragraphs differ from content.json" % o["id"])
        for b in o["risks"]:
            check("detail-risk-arrow-%s" % o["id"], "→" in b, "%s risk bullet missing →: %r" % (o["id"], b))
        for b in o["metrics"]:
            check("detail-metric-parts-%s" % o["id"], all(x in b for x in ("baseline", "→", "target", "kill")),
                  "%s metric bullet incomplete: %r" % (o["id"], b))

    # ---------------------------------------------------------------- 7 rack table
    rack_sh = by_id(slides[9], 127)
    check("rack-shape-127", rack_sh is not None and rack_sh.has_table, "table 127 missing")
    if rack_sh is not None and rack_sh.has_table:
        t = rack_sh.table
        check("rack-6x8", len(t.rows) == 6 and len(t.columns) == 8,
              "table is %dx%d" % (len(t.rows), len(t.columns)))
        if len(t.rows) == 6 and len(t.columns) == 8:
            row0 = [c.text for c in t.rows[0].cells]
            check("rack-scale-notes", row0 == c["rack"]["scale_note_row0"], "row0 = %r" % row0)
            hdr = [norm(c.text) for c in t.rows[1].cells]
            exp_hdr = ["order", "", "strategic alignment", "cost", "implementation complexity",
                       "data adequacy", "value capture certainty", "magnitude of benefit"]
            check("rack-header-untouched", hdr == exp_hdr, "header row = %r" % hdr)
            for i, pid in enumerate(c["rack"]["order"]):
                got = [c.text.strip() for c in t.rows[2 + i].cells]
                exp = [str(i + 1), opps[pid]["name"]] + [str(x) for x in c["rack"]["scores"][pid]]
                check("rack-row-%s" % pid, got == exp, "row %d = %r, expected %r" % (2 + i, got, exp))
        check("rack-title", shape_text(by_id(slides[9], 128)).strip().startswith("Our Highest-Priority"),
              "rack title mismatch")

    # ---------------------------------------------------------------- 8 matrix
    m = c["matrix"]
    plot = m["plot"]
    s11 = slides[10]
    psh = by_id(s11, 133)
    check("matrix-plot-shape", psh is not None, "plot shape 133 missing")
    if psh is not None:
        for attr, key in (("left", "left"), ("top", "top"), ("width", "width"), ("height", "height")):
            v = inches(getattr(psh, attr))
            check("matrix-plot-%s" % attr, abs(v - plot[key]) <= TOL, "plot %s %.3f != %.3f" % (attr, v, plot[key]))
    bubble_ids = {"P1": 149, "P2": m["new_ids"]["bubble_P2"], "P3": 150, "P4": 151}
    label_ids = {"P1": 154, "P2": 155, "P3": 156, "P4": m["new_ids"]["label_P4"]}
    legend = by_id(s11, 141)
    check("matrix-legend-141", legend is not None and legend.shape_type == 6, "legend group 141 missing")
    if legend is not None and legend.shape_type == 6:
        lg = m["legend"]
        gl, gt = inches(legend.left), inches(legend.top)
        gw, gh = inches(legend.width), inches(legend.height)
        gb = lg["group_box_in"]
        check("matrix-legend-box", abs(gl - gb[0]) <= 0.02 and abs(gt - gb[1]) <= 0.02
              and abs(gw - gb[2]) <= 0.02 and abs(gh - gb[3]) <= 0.02,
              "legend box at (%.2f,%.2f,%.2fx%.2f), expected %r" % (gl, gt, gw, gh, gb))
        kids = {sh.shape_id: sh for sh in legend.shapes}
        hd = kids.get(lg["heading_id"])
        check("matrix-legend-heading", hd is not None and shape_text(hd).strip() == lg["heading_text"],
              "legend heading %r" % (shape_text(hd) if hd is not None else None))
        seen_c = []
        for row in lg["rows"]:
            key = row["score"]
            ew, eh = m["bubble_size_in"][key]
            circ = kids.get(row["circle_id"])
            lab = kids.get(row["label_id"])
            if not check("matrix-legend-circle-%s" % key, circ is not None, "legend circle %s missing" % key):
                continue
            cw, ch = inches(circ.width), inches(circ.height)
            ccx, ccy = inches(circ.left) + cw / 2.0, inches(circ.top) + ch / 2.0
            check("matrix-legend-circle-size-%s" % key, abs(cw - ew) <= 0.01 and abs(ch - eh) <= 0.01,
                  "legend circle score %s is %.3fx%.3f, expected %.3fx%.3f" % (key, cw, ch, ew, eh))
            check("matrix-legend-circle-pos-%s" % key,
                  abs(ccx - lg["center_x_in"]) <= 0.02 and abs(ccy - row["y_in"]) <= 0.02,
                  "legend circle score %s centre (%.3f,%.3f)" % (key, ccx, ccy))
            seen_c.append((key, round(cw, 3)))
            check("matrix-legend-label-%s" % key, lab is not None and shape_text(lab).strip() == key,
                  "legend label %s = %r" % (key, shape_text(lab) if lab is not None else None))
            if lab is not None:
                for p in lab.text_frame.paragraphs:
                    for r in p.runs:
                        check("matrix-legend-label-pt-%s" % key,
                              r.font.size is not None and r.font.size.pt >= 9.0,
                              "legend label run below 9 pt: %r" % r.text[:30])
        check("matrix-legend-sizes-distinct", len({w for _, w in seen_c}) == len(lg["rows"]),
              "legend circle sizes not distinct: %r" % (seen_c,))
    check("matrix-152-gone", by_id(s11, 152) is None, "hint 152 still present")

    axis_v = by_id(s11, 134)
    axis_h = by_id(s11, 135)
    ax_x = inches(axis_v.left + axis_v.width / 2.0) if axis_v is not None else 4.633
    ax_y = inches(axis_h.top + axis_h.height / 2.0) if axis_h is not None else 2.94

    ink_rects = {}
    bubble_rects = {}
    bubble_widths = {}
    for pid in PIDS:
        sc = c["rack"]["scores"][pid]
        f = (sc[1] + sc[2] + sc[3]) / 3.0
        b = (sc[5] + sc[0]) / 2.0
        cx = plot["left"] + (f - plot["xmin"]) / (plot["xmax"] - plot["xmin"]) * plot["width"]
        cy = plot["top"] + (plot["ymax"] - b) / (plot["ymax"] - plot["ymin"]) * plot["height"]
        cert = str(sc[4])   # bubble size reflects the project's own value capture certainty score
        ew, eh = m["bubble_size_in"][cert]
        bub = by_id(s11, bubble_ids[pid])
        if not check("matrix-bubble-%s" % pid, bub is not None, "bubble shape for %s missing" % pid):
            continue
        bl, bt = inches(bub.left), inches(bub.top)
        bw, bh = inches(bub.width), inches(bub.height)
        check("matrix-bubble-pos-%s" % pid,
              abs(bl + bw / 2.0 - cx) <= 0.02 and abs(bt + bh / 2.0 - cy) <= 0.02,
              "%s bubble centre (%.3f,%.3f) != computed (%.3f,%.3f)" % (pid, bl + bw / 2, bt + bh / 2, cx, cy))
        check("matrix-bubble-size-%s" % pid, abs(bw - ew) <= 0.01 and abs(bh - eh) <= 0.01,
              "%s bubble size %.3fx%.3f != score %s %.3fx%.3f" % (pid, bw, bh, cert, ew, eh))
        bubble_widths[pid] = (sc[4], round(bw, 3))
        bubble_rects[pid] = (bl, bt, bl + bw, bt + bh)

        lbl = by_id(s11, label_ids[pid])
        if not check("matrix-label-%s" % pid, lbl is not None, "label shape for %s missing" % pid):
            continue
        ll, lt = inches(lbl.left), inches(lbl.top)
        lw = inches(lbl.width)
        lx, ly = m["label_pos_in"][pid]
        check("matrix-label-pos-%s" % pid, abs(ll - lx) <= 0.02 and abs(lt - ly) <= 0.02,
              "%s label at (%.3f,%.3f), expected (%.3f,%.3f)" % (pid, ll, lt, lx, ly))
        txt = shape_text(lbl).strip()
        check("matrix-label-text-%s" % pid, txt == m["label_text"][pid], "%s label text %r" % (pid, txt))
        algn = lbl.text_frame.paragraphs[0].alignment
        want = PP_ALIGN.RIGHT if m["label_align"][pid] == "r" else PP_ALIGN.LEFT
        check("matrix-label-align-%s" % pid, algn == want, "%s label alignment %r" % (pid, algn))
        tw = len(txt) * 0.0725
        if m["label_align"][pid] == "r":
            x1 = ll + lw - 0.111
            x0 = x1 - tw
        else:
            x0 = ll + 0.111
            x1 = x0 + tw
        y0, y1 = lt + 0.141, lt + 0.141 + 0.10
        ink_rects[pid] = (x0, y0, x1, y1)
        check("matrix-label-in-plot-%s" % pid,
              x0 >= plot["left"] - 0.005 and x1 <= plot["left"] + plot["width"] + 0.005
              and y0 >= plot["top"] - 0.005 and y1 <= plot["top"] + plot["height"] + 0.005,
              "%s label ink (%.2f,%.2f)-(%.2f,%.2f) leaves the plot" % (pid, x0, y0, x1, y1))
        check("matrix-label-vs-va-%s" % pid, not (x0 - PAD <= ax_x <= x1 + PAD),
              "%s label ink crosses vertical axis at x=%.3f" % (pid, ax_x))
        check("matrix-label-vs-ha-%s" % pid, not (y0 - PAD <= ax_y <= y1 + PAD),
              "%s label ink crosses horizontal axis at y=%.3f" % (pid, ax_y))

    # collisions: label-label, label-bubble
    def overlaps(a, b, pad=0.0):
        return a[0] < b[2] + pad and b[0] < a[2] + pad and a[1] < b[3] + pad and b[1] < a[3] + pad

    for i, a in enumerate(PIDS):
        if a not in ink_rects:
            continue
        for pid, brect in bubble_rects.items():
            check("matrix-label-vs-bubble-%s-%s" % (a, pid), not overlaps(ink_rects[a], brect, PAD),
                  "%s label ink overlaps %s bubble" % (a, pid))
        for b in PIDS[i + 1:]:
            if b in ink_rects:
                check("matrix-label-vs-label-%s-%s" % (a, b), not overlaps(ink_rects[a], ink_rects[b], PAD),
                      "labels %s and %s ink overlap" % (a, b))

    check("matrix-bubble-sizes-distinct", len({w for _, w in bubble_widths.values()}) == len(PIDS),
          "bubble widths not distinct across scores: %r" % bubble_widths)
    check("matrix-bubble-size-order",
          all(bubble_widths[a][1] > bubble_widths[b][1]
              for a in PIDS for b in PIDS if bubble_widths[a][0] > bubble_widths[b][0]),
          "larger certainty score must give larger bubble: %r" % bubble_widths)

    fn = by_id(s11, m["new_ids"]["footnote"])
    if check("matrix-footnote-exists", fn is not None and getattr(fn, "has_text_frame", False), "footnote 157 missing"):
        check("matrix-footnote-text", fn.text_frame.text.strip() == m["footnote_text"], "footnote text differs")
        for p in fn.text_frame.paragraphs:
            for r in p.runs:
                check("matrix-footnote-9pt", r.font.size is not None and r.font.size.pt >= 9.0,
                      "footnote run below 9 pt: %r" % r.text[:30])
        fl, ft = inches(fn.left), inches(fn.top)
        check("matrix-footnote-pos", abs(fl - m["footnote_box"]["left"]) <= 0.02 and abs(ft - m["footnote_box"]["top"]) <= 0.02,
              "footnote at (%.2f,%.2f)" % (fl, ft))

    # ---------------------------------------------------------------- 9 sequencing / roadmap
    s12 = slides[11]
    for sid, val in zip((166, 170, 171, 172), ("1", "2", "3", "4")):
        check("roadmap-order-%s" % sid, shape_text(by_id(s12, sid)).strip() == val,
              "order box %s = %r" % (sid, shape_text(by_id(s12, sid))))
    for sid, pid in zip((162, 163, 164, 165), PIDS):
        got = paras(by_id(s12, sid))
        check("roadmap-project-%s" % pid, got == c["roadmap_projects"][pid],
              "project box %s = %r" % (sid, got))
    tops = []
    for sid, pid in zip((161, 174, 173, 175), PIDS):
        sh = by_id(s12, sid)
        got = shape_text(sh).strip()
        check("roadmap-justification-%s" % pid, got == c["roadmap_justifications"][pid],
              "justification box %s differs" % sid)
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                check("roadmap-justification-11pt-%s" % pid, r.font.size is not None and r.font.size.pt >= 11.0,
                      "justification %s run at %s" % (pid, r.font.size))
        tops.append(inches(sh.top))
    check("roadmap-justification-order", all(tops[i] < tops[i + 1] for i in range(3)) and len(set(tops)) == 4,
          "justification boxes not top-to-bottom: %r" % tops)
    eg = specs[11].get("entry_gates")
    if check("roadmap-entry-gates-spec", bool(eg), "slide 12 spec has no entry_gates"):
        egb = by_id(s12, eg["id"])
        if check("roadmap-entry-gates-exists", egb is not None and getattr(egb, "has_text_frame", False),
                 "entry gates textbox %s missing" % eg["id"]):
            check("roadmap-entry-gates-text", egb.text_frame.text.strip() == eg["text"],
                  "entry gates text = %r" % egb.text_frame.text)
            for p in egb.text_frame.paragraphs:
                for r in p.runs:
                    check("roadmap-entry-gates-11pt", r.font.size is not None and r.font.size.pt >= 11.0,
                          "entry gates run at %s" % r.font.size)
            el, et = inches(egb.left), inches(egb.top)
            eb = inches(egb.top + egb.height)
            check("roadmap-entry-gates-pos", abs(el - eg["box_in"][0]) <= 0.02 and abs(et - eg["box_in"][1]) <= 0.02,
                  "entry gates at (%.2f,%.2f)" % (el, et))
            boxes_bottom = max(inches(by_id(s12, sid).top + by_id(s12, sid).height) for sid in (161, 174, 173, 175))
            check("roadmap-entry-gates-below-boxes", et >= boxes_bottom + 0.10,
                  "entry gates top %.2f too close to justification boxes (bottom %.2f)" % (et, boxes_bottom))
            check("roadmap-entry-gates-in-slide", eb <= SLIDE_H_IN - 0.05,
                  "entry gates bottom %.2f too close to slide edge" % eb)

    # ---------------------------------------------------------------- 10 value-chain + opportunity diagram
    s4, s5 = slides[3], slides[4]
    vc = c["value_chain"]
    for v in vc:
        box, act = by_id(s4, v["box_id"]), by_id(s4, v["act_id"])
        check("vc-step-%d" % v["step"], paras(box) == [v["name"], v["purpose"]], "step %d text = %r" % (v["step"], paras(box)))
        check("vc-act-%d" % v["step"], paras(act) == v["activities"], "activities %d = %r" % (v["step"], paras(act)))
        check("vc-act-count-%d" % v["step"], len(paras(act)) == 3, "activity box must keep 3 paragraphs")
    step_ids = [98, 97, 96, 95, 94]  # steps 1..5 on the opportunity diagram
    for sid, v in zip(step_ids, vc):
        sh = by_id(s5, sid)
        check("oppdiag-step-%d" % v["step"], paras(sh) == [v["name"], v["purpose"]], "diagram step box %d = %r" % (sid, paras(sh)))
        ln = sh._element.spPr.find(qn("a:ln"))
        want = "9525" if sid == 98 else "76200"
        check("oppdiag-border-%d" % sid, ln is not None and ln.get("w") == want,
              "shape %d border w=%s, expected %s" % (sid, None if ln is None else ln.get("w"), want))
    for sid, spec in c["captions_s4"].items():
        sh = by_id(s5, int(sid))
        if not check("oppdiag-caption-%s" % sid, sh is not None, "caption %s missing" % sid):
            continue
        check("oppdiag-caption-text-%s" % sid, paras(sh) == spec["text"], "caption %s text = %r" % (sid, paras(sh)))
        check("oppdiag-caption-x-%s" % sid, abs(sh.left - spec["x_emu"]) <= 1000,
              "caption %s left %d != %d" % (sid, sh.left, spec["x_emu"]))
    check("oppdiag-caption-count", len([s for s in s5.shapes if s.shape_id in (99, 100, 101, 102)]) == 4,
          "expected exactly 4 captions")

    # ---------------------------------------------------------------- 11 statistics vs sources.md
    s17_text = slide_text(slides[16])
    others = [slide_text(s) for s in slides[:16]]
    for src in c["sources"]:
        ph = src["figure_phrase"]
        check("source-on-17-%s" % src["id"], ph in s17_text, "slide 17 missing %r" % ph)
        check("source-in-md-%s" % src["id"], ph in sources_md, "docs/sources.md missing %r" % ph)
        for j, txt in enumerate(others, 1):
            check("source-only-on-17-%s-%d" % (src["id"], j), ph not in txt,
                  "%r leaked onto slide %d" % (ph, j))
        check("source-url-md-%s" % src["id"], src["url"] in sources_md, "sources.md missing URL %s" % src["url"])
        check("source-date-md-%s" % src["id"], src["date"] in sources_md, "sources.md missing date %r" % src["date"])
        if src.get("pdf"):
            check("source-pdf-md-%s" % src["id"], src["pdf"] in sources_md, "sources.md missing PDF URL")
    num_re = re.compile(r"(\$[\d]|\d+\s*FTE|\d+%)")
    for j, txt in enumerate(others, 1):
        if num_re.search(txt):
            check("illustrative-label-%d" % j, "illustrative" in txt.lower(),
                  "slide %d has quantified company numbers without the word 'illustrative'" % j)

    # ---------------------------------------------------------------- 12 fictitious label
    t1 = slide_text(slides[0]).lower()
    t3 = slide_text(slides[2]).lower()
    check("fictitious-label", "fictitious" in t1 or "fictitious" in t3, "no 'fictitious' label on slide 1 or 3")

    # ---------------------------------------------------------------- 13 notes
    banned_notes = ["diagram a high-level", "what specifically generative ai", 'complete a "rack and stack"',
                    "sequence your generative ai projects", "identify the organizational model",
                    "plot each opportunity", "bonus (optional)", "hint: copy and edit"]
    for i, slide in enumerate(slides, 1):
        nt = notes_text(slide)
        check("notes-present-%d" % i, slide.has_notes_slide and len(nt.strip()) >= 40,
              "slide %d notes missing or too short (%d chars)" % (i, len(nt.strip())))
        low = nt.lower()
        for b in banned_notes:
            check("notes-clean-%d-%s" % (i, b[:14]), b not in low, "template instruction %r left in slide %d notes" % (b, i))

    # ---------------------------------------------------------------- 14 structure / consistency
    for i, slide in enumerate(slides, 1):
        ids = [el.get("id") for el in slide._element.xpath(".//p:cNvPr")]
        check("unique-shape-ids-%d" % i, len(ids) == len(set(ids)), "duplicate shape ids on slide %d: %r" % (i, ids))
    check("exec-11paras", len(paras(by_id(slides[1], 73))) == 11, "exec summary shape 73 paragraph count changed")
    check("org-14paras", len(paras(by_id(slides[13], 181))) == 14, "org body shape 181 paragraph count != 14")
    for spec, slide in zip(specs, slides):
        if spec["kind"] == "new":
            secs = spec.get("sections") or c[spec["sections_ref"]]
            n = sum(1 + len(sec["bullets"]) for sec in secs) + (len(secs) - 1)
            check("new-paras-%d" % spec["index"], len(paras(by_id(slide, 191))) == n,
                  "slide %d body has %d paragraphs, expected %d" % (spec["index"], len(paras(by_id(slide, 191))), n))

    return report()


def report():
    if FAILURES:
        print("CHECKS FAILED (%d violations out of %d checks):" % (len(FAILURES), len(CHECKS)))
        for f in FAILURES:
            print(" -", f)
        return 1
    print("CHECKS PASSED (%d)" % len(CHECKS))
    return 0


if __name__ == "__main__":
    sys.exit(main())
