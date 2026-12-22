"""Build deliverables/Eduardo_Nicacio_GAIBL_Project.pptx from the pristine template.

Idempotent: always starts from aibl-c2-project-presentation-template.pptx (never modified).
All slide text and scores come from src/content.json.
"""
import copy
import json
import os
import shutil
import sys

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TEMPLATE = os.path.join(ROOT, "aibl-c2-project-presentation-template.pptx")
OUT = os.path.join(ROOT, "deliverables", "Eduardo_Nicacio_GAIBL_Project.pptx")
CONTENT = os.path.join(HERE, "content.json")

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
EMU_IN = 914400


def load_content():
    with open(CONTENT, encoding="utf-8") as fh:
        return json.load(fh)


# --------------------------------------------------------------------------- helpers
def set_p_text(p_el, text):
    """Set paragraph text keeping pPr and the first run's rPr. Works on a:p elements."""
    runs = p_el.findall(qn("a:r"))
    if runs:
        t = runs[0].find(qn("a:t"))
        t.text = text
        t.set(XML_SPACE, "preserve")
        for r in runs[1:]:
            p_el.remove(r)
        return
    end = p_el.find(qn("a:endParaRPr"))
    r = etree.Element(qn("a:r"))
    if end is not None:
        rpr = copy.deepcopy(end)
        rpr.tag = qn("a:rPr")
        r.append(rpr)
    t = etree.SubElement(r, qn("a:t"))
    t.text = text
    t.set(XML_SPACE, "preserve")
    if end is not None:
        end.addprevious(r)
    else:
        p_el.append(r)


def set_shape_paras(shape, texts):
    paras = shape.text_frame.paragraphs
    if len(paras) != len(texts):
        raise ValueError("shape %s has %d paragraphs, got %d texts" % (shape.shape_id, len(paras), len(texts)))
    for p, t in zip(paras, texts):
        set_p_text(p._p, t)


def build_body(shape, sections, src_heading, src_bullet, src_blank):
    """Rebuild a body text frame: heading, bullets..., blank (only between sections)."""
    txBody = shape.text_frame._txBody
    for p in list(txBody.findall(qn("a:p"))):
        txBody.remove(p)
    for i, sec in enumerate(sections):
        if i:
            txBody.append(copy.deepcopy(src_blank))
        hp = copy.deepcopy(src_heading)
        set_p_text(hp, sec["head"])
        txBody.append(hp)
        for b in sec["bullets"]:
            bp = copy.deepcopy(src_bullet)
            set_p_text(bp, b)
            txBody.append(bp)


def find_shape(slide, shape_id):
    for sh in slide.shapes:
        if sh.shape_id == shape_id:
            return sh
    raise KeyError("shape id %s not found on slide" % shape_id)


def delete_slide_at(prs, index):
    sldIdLst = prs.slides._sldIdLst
    sldId = list(sldIdLst)[index]
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)


def add_slide_with_layout(prs, layout, name):
    """Add a slide with the layout, drop the layout-cloned placeholders (we add our own)."""
    slide = prs.slides.add_slide(layout)
    spTree = slide.shapes._spTree
    for sp in list(spTree.findall(qn("p:sp"))):
        spTree.remove(sp)
    if name:
        slide._element.cSld.set("name", name)
    return slide


def set_shape_id_name(sp_el, sid, name):
    cNvPr = sp_el.xpath("./p:nvSpPr/p:cNvPr")[0]
    cNvPr.set("id", str(sid))
    cNvPr.set("name", name)


# --------------------------------------------------------------------------- build
def build():
    c = load_content()
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    shutil.copyfile(TEMPLATE, OUT)
    prs = Presentation(OUT)
    assert len(prs.slides) == 12, "template slide count changed"

    t11 = prs.slides[10]
    # capture formatted paragraph / shape XML from the pristine template BEFORE edits
    body181 = find_shape(t11, 181).text_frame
    src_heading = copy.deepcopy(body181.paragraphs[0]._p)
    src_bullet = copy.deepcopy(body181.paragraphs[1]._p)
    src_blank = copy.deepcopy(body181.paragraphs[4]._p)
    src_title_el = copy.deepcopy(find_shape(t11, 182)._element)
    src_body_el = copy.deepcopy(find_shape(t11, 181)._element)
    src_t7 = prs.slides[6]

    # --- structural ops -----------------------------------------------------
    # A. delete template slide 12 (video placeholder)
    delete_slide_at(prs, 11)

    # B. duplicate template slide 7 (index 6) for the P4 detail
    dup = add_slide_with_layout(prs, src_t7.slide_layout, "P4 detail")
    for sp in src_t7.shapes:
        dup.shapes._spTree.append(copy.deepcopy(sp._element))

    # C. add 5 new slides (title + body cloned from template slide 11)
    layout_title = prs.slide_layouts[0]  # TITLE (white title band + grey body, matches the deck)
    new_names = ["Context", "First 100 Days", "Talent and Culture", "The Ask", "Sources"]
    for nm in new_names:
        s = add_slide_with_layout(prs, layout_title, nm)
        tel = copy.deepcopy(src_title_el)
        bel = copy.deepcopy(src_body_el)
        set_shape_id_name(tel, 190, "Title")
        set_shape_id_name(bel, 191, "Body")
        s.shapes._spTree.append(tel)
        s.shapes._spTree.append(bel)

    # D. reorder sldIdLst to final order
    perm = [0, 1, 12, 2, 3, 4, 5, 6, 11, 7, 8, 9, 13, 10, 14, 15, 16]
    sldIdLst = prs.slides._sldIdLst
    ids = list(sldIdLst)
    assert len(ids) == 17, "expected 17 slides after structural ops, got %d" % len(ids)
    for e in ids:
        sldIdLst.remove(e)
    for i in perm:
        sldIdLst.append(ids[i])

    slides = list(prs.slides)
    assert len(slides) == 17

    # ------------------------------------------------------------------ content
    vc = c["value_chain"]
    opps = {o["id"]: o for o in c["opportunities"]}
    headings = c["meta"]["section_headings_detail"]

    for s in c["slides"]:
        pos = s["index"] - 1
        slide = slides[pos]
        derived = s.get("derived")
        kind = s["kind"]

        if kind == "template" and "shapes" in s:
            for sid, texts in s["shapes"].items():
                set_shape_paras(find_shape(slide, int(sid)), texts)

        elif kind == "new":
            tshape = find_shape(slide, 190)
            set_shape_paras(tshape, [s["title"]])
            sections = s.get("sections")
            if not sections:
                sections = c[s["sections_ref"]]
            build_body(find_shape(slide, 191), sections, src_heading, src_bullet, src_blank)

        elif derived == "value_chain":
            set_shape_paras(find_shape(slide, s["title_shape"]), [s["title"]])
            for v in vc:
                set_shape_paras(find_shape(slide, v["box_id"]), [v["name"], v["purpose"]])
                set_shape_paras(find_shape(slide, v["act_id"]), v["activities"])

        elif derived == "opportunities_diagram":
            set_shape_paras(find_shape(slide, s["title_shape"]), [s["title"]])
            box_ids = [98, 97, 96, 95, 94]  # step 1..5
            for bid, v in zip(box_ids, vc):
                sh = find_shape(slide, bid)
                set_shape_paras(sh, [v["name"], v["purpose"]])
                ln = sh._element.spPr.find(qn("a:ln"))
                ln.set("w", "9525" if bid == 98 else "76200")
            # captions: move 99 to step 2, keep 100/101, clone 99 -> 102 under step 5
            caps = c["captions_s4"]
            for sid, spec in caps.items():
                if "clone_of" in spec:
                    src = find_shape(slide, spec["clone_of"])
                    el = copy.deepcopy(src._element)
                    set_shape_id_name(el, int(sid), "Caption P3")
                    slide.shapes._spTree.append(el)
                sh = find_shape(slide, int(sid))
                sh.left = Emu(spec["x_emu"])
                set_shape_paras(sh, spec["text"])

        elif derived == "detail":
            o = opps[s["opp"]]
            set_shape_paras(find_shape(slide, o["title_id"]), [o["title"]])
            set_shape_paras(find_shape(slide, o["step_box_id"]), o["step_box"])
            sections = [
                {"head": headings[0], "bullets": o["what"]},
                {"head": headings[1], "bullets": o["chain"]},
                {"head": headings[2], "bullets": o["risks"]},
                {"head": headings[3], "bullets": o["metrics"]},
            ]
            build_body(find_shape(slide, o["body_id"]), sections, src_heading, src_bullet, src_blank)

        elif derived == "rack":
            set_shape_paras(find_shape(slide, s["title_shape"]), [s["title"], ""])
            tbl_shape = find_shape(slide, s["table_shape"])
            table = tbl_shape.table
            assert len(table.rows) == 5 and len(table.columns) == 8
            # append a deep copy of the last data row
            tbl = table._tbl
            tbl.append(copy.deepcopy(table.rows[len(table.rows) - 1]._tr))
            table = tbl_shape.table
            assert len(table.rows) == 6
            for i, pid in enumerate(c["rack"]["order"]):
                row = table.rows[2 + i]
                vals = [str(i + 1), opps[pid]["name"]] + [str(x) for x in c["rack"]["scores"][pid]]
                for col, val in enumerate(vals):
                    cell = row.cells[col]
                    set_p_text(cell.text_frame.paragraphs[0]._p, val)

        elif derived == "matrix":
            m = c["matrix"]
            plot = m["plot"]
            set_shape_paras(find_shape(slide, s["title_shape"]), [s["title"], ""])
            # delete the off-slide hint box
            hint = find_shape(slide, 152)
            hint._element.getparent().remove(hint._element)
            # clone a second High bubble (P2) and a 4th label (P4)
            src_high = find_shape(slide, 149)
            el = copy.deepcopy(src_high._element)
            set_shape_id_name(el, m["new_ids"]["bubble_P2"], "Bubble P2")
            slide.shapes._spTree.append(el)
            src_lbl = find_shape(slide, 154)
            el = copy.deepcopy(src_lbl._element)
            set_shape_id_name(el, m["new_ids"]["label_P4"], "Label P4")
            slide.shapes._spTree.append(el)

            bubble_ids = {"P1": 149, "P2": m["new_ids"]["bubble_P2"], "P3": 150, "P4": 151}
            label_ids = {"P1": 154, "P2": 155, "P3": 156, "P4": m["new_ids"]["label_P4"]}
            for pid in ["P1", "P2", "P3", "P4"]:
                sc = c["rack"]["scores"][pid]
                f = (sc[1] + sc[2] + sc[3]) / 3.0            # Cost, Complexity, Data adequacy
                b = (sc[5] + sc[0]) / 2.0                    # Magnitude, Strategic alignment
                cx = plot["left"] + (f - plot["xmin"]) / (plot["xmax"] - plot["xmin"]) * plot["width"]
                cy = plot["top"] + (plot["ymax"] - b) / (plot["ymax"] - plot["ymin"]) * plot["height"]
                w, h = m["bubble_size_in"][str(sc[4])]   # one distinct size per score 1-5
                bub = find_shape(slide, bubble_ids[pid])
                bub.left, bub.top = Inches(cx - w / 2.0), Inches(cy - h / 2.0)
                bub.width, bub.height = Inches(w), Inches(h)
                lbl = find_shape(slide, label_ids[pid])
                lx, ly = m["label_pos_in"][pid]
                lbl.left, lbl.top = Inches(lx), Inches(ly)
                lbl.width, lbl.height = Inches(m["label_box"]["width"]), Inches(m["label_box"]["height"])
                set_shape_paras(lbl, [m["label_text"][pid]])
                for p_el in lbl.text_frame._txBody.findall(qn("a:p")):
                    pPr = p_el.find(qn("a:pPr"))
                    if pPr is None:
                        pPr = etree.SubElement(p_el, qn("a:pPr"))
                        p_el.insert(0, pPr)
                    pPr.set("algn", m["label_align"][pid])
            # legend: one distinct bubble size per value-capture-certainty score (1-5)
            lg = m["legend"]
            grp = find_shape(slide, lg["group_id"])
            grp_el = grp._element
            gx = grp_el.find(qn("p:grpSpPr")).find(qn("a:xfrm"))

            def put(xfrm_el, off_tag, ext_tag, x, y, w, h):
                off, ext = xfrm_el.find(qn(off_tag)), xfrm_el.find(qn(ext_tag))
                off.set("x", str(int(round(x * EMU_IN))))
                off.set("y", str(int(round(y * EMU_IN))))
                ext.set("cx", str(int(round(w * EMU_IN))))
                ext.set("cy", str(int(round(h * EMU_IN))))

            # make child coordinates equal slide inches (identity mapping) and reposition group
            put(gx, "a:off", "a:ext", *lg["group_box_in"])
            put(gx, "a:chOff", "a:chExt", *lg["group_box_in"])

            def legend_child(sp_el, sid):
                for sp in sp_el.findall(qn("p:sp")):
                    if sp.xpath("./p:nvSpPr/p:cNvPr")[0].get("id") == str(sid):
                        return sp
                raise KeyError("legend child %s not found" % sid)

            src_c = legend_child(grp_el, lg["clone_source_circle"])
            src_l = legend_child(grp_el, lg["clone_source_label"])
            for cid in lg["clone_circle_ids"]:
                el = copy.deepcopy(src_c)
                set_shape_id_name(el, cid, "Legend circle %s" % cid)
                grp_el.append(el)
            for lid in lg["clone_label_ids"]:
                el = copy.deepcopy(src_l)
                set_shape_id_name(el, lid, "Legend label %s" % lid)
                grp_el.append(el)

            kids = {sh.shape_id: sh for sh in grp.shapes}
            hd = kids[lg["heading_id"]]
            hd.left, hd.top, hd.width, hd.height = [Inches(v) for v in lg["heading_box_in"]]
            set_shape_paras(hd, [lg["heading_text"]])
            for row in lg["rows"]:
                key = row["score"]
                w, h = m["bubble_size_in"][key]
                circ = kids[row["circle_id"]]
                circ.left, circ.top = Inches(lg["center_x_in"] - w / 2.0), Inches(row["y_in"] - h / 2.0)
                circ.width, circ.height = Inches(w), Inches(h)
                lb = kids[row["label_id"]]
                lb.left = Inches(lg["label_x_in"])
                lb.top = Inches(row["y_in"] - lg["label_h_in"] / 2.0)
                lb.width, lb.height = Inches(lg["label_w_in"]), Inches(lg["label_h_in"])
                set_shape_paras(lb, [key])
                for p in lb.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(lg["label_pt"])
                lb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            # formula footnote
            fb = m["footnote_box"]
            tb = slide.shapes.add_textbox(Inches(fb["left"]), Inches(fb["top"]),
                                          Inches(fb["width"]), Inches(fb["height"]))
            tb.name = "Matrix footnote"
            tb._element.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(m["new_ids"]["footnote"]))
            tf = tb.text_frame
            tf.word_wrap = True
            set_p_text(tf.paragraphs[0]._p, m["footnote_text"])
            for r in tf.paragraphs[0].runs:
                r.font.size = Pt(fb["pt"])
                r.font.name = "Open Sans"

        elif derived == "roadmap":
            set_shape_paras(find_shape(slide, s["title_shape"]), [s["title"]])
            for sid, val in zip([166, 170, 171, 172], ["1", "2", "3", "4"]):
                set_shape_paras(find_shape(slide, sid), [val])
            proj = c["roadmap_projects"]
            for sid, pid in zip([162, 163, 164, 165], ["P1", "P2", "P3", "P4"]):
                set_shape_paras(find_shape(slide, sid), proj[pid])
            just = c["roadmap_justifications"]
            for sid, pid in zip([161, 174, 173, 175], ["P1", "P2", "P3", "P4"]):
                sh = find_shape(slide, sid)
                set_shape_paras(sh, [just[pid]])
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(11)   # brief: body text >= 11 pt
            eg = s.get("entry_gates")
            if eg:
                ex, ey, ew_, eh_ = eg["box_in"]
                tb = slide.shapes.add_textbox(Inches(ex), Inches(ey), Inches(ew_), Inches(eh_))
                tb.name = "Entry gates"
                tb._element.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(eg["id"]))
                tf = tb.text_frame
                tf.word_wrap = True
                set_p_text(tf.paragraphs[0]._p, eg["text"])
                for r in tf.paragraphs[0].runs:
                    r.font.size = Pt(eg["pt"])
                    r.font.name = "Open Sans"
                    r.font.color.rgb = RGBColor(0x40, 0x40, 0x40)

        elif derived == "org":
            set_shape_paras(find_shape(slide, s["title_shape"]), [s["title"]])
            build_body(find_shape(slide, 181), c["org"], src_heading, src_bullet, src_blank)

        else:
            raise ValueError("unhandled slide spec: %r" % (s.get("index"),))

        # speaker notes: replace template instructions on every slide
        notes = s["notes"]
        if notes == "RACK_AND_STACK_NOTES_PLACEHOLDER":
            notes = ("Rack and stack, scores 1-5 with 5 favorable (Cost and Complexity: 5 = low). "
                     "Justification per score:\n" + "\n".join(c["rack_notes"][1:]))
        elif notes == "SEQUENCING_NOTES_PLACEHOLDER":
            notes = c["sequencing_notes"]
        slide.notes_slide.notes_text_frame.text = notes

    prs.save(OUT)
    print("wrote", OUT, "slides:", len(prs.slides))


if __name__ == "__main__":
    build()
