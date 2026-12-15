# -*- coding: utf-8 -*-
"""Build an editable deck from a content plan, reusing the template's real
masters / layouts / placeholders.

    python build_deck.py --template template.pptx --plan content_plan.json --out out_dir

Writes <out>/deck.pptx, build_report.json, changelog.json. A slide that fails
is recorded and skipped; the deck is still saved (status partial).
"""
import argparse
import copy
import re
import sys
import traceback
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import common as C  # noqa: E402

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.util import Emu, Pt
except ImportError:  # pragma: no cover
    print("DEPENDENCY_MISSING: python-pptx is not installed. "
          "Run: python -m pip install python-pptx   (see SKILL.md step 0)")
    sys.exit(3)

FOOTER_TYPES = ("DATE", "FOOTER", "SLIDE_NUMBER")


def ptype(ph):
    """Placeholder type name ('TITLE', 'BODY', ...) or ''."""
    t = ph.placeholder_format.type
    return getattr(t, "name", str(t).split()[0]) if t is not None else ""


ROLE_LAYOUTS = {
    "cover": ["cover"], "agenda": ["agenda", "two", "content"],
    "section": ["section", "cover", "blank"], "figure": ["content", "figure", "blank"],
    "two": ["two", "content", "blank"], "table": ["content", "blank"],
    "ending": ["ending", "cover", "blank"], "content": ["content", "two", "blank"],
}
LAYOUT_KEYWORDS = {
    "cover": ["title slide", "标题幻灯片", "封面"],
    "agenda": ["agenda", "toc", "目录"],
    "section": ["section", "header", "节标题", "章节"],
    "figure": ["picture with caption", "picture", "caption", "image", "图片"],
    "two": ["two content", "comparison", "compare", "两栏", "比较", "对照"],
    "content": ["content", "body", "text", "内容", "文本", "正文", "title only", "仅标题"],
    "blank": ["blank", "空白"],
    "ending": ["thank", "closing", "questions", "致谢", "结束", "谢谢"],
}
for role in ("question", "method", "result", "discussion", "limitations", "conclusion", "chart"):
    ROLE_LAYOUTS[role] = ["content"]
ROLES = set(ROLE_LAYOUTS)
FIT = {"contain", "fill"}


class BuildError(Exception):
    pass


def validate_plan(plan):
    errs = []
    if not isinstance(plan, dict):
        return ["content_plan.json must be a JSON object"]
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        return ["content_plan.json needs a non-empty 'slides' array"]
    for i, s in enumerate(slides):
        if not isinstance(s, dict):
            errs.append("slides[%d] must be an object" % i)
            continue
        if not s.get("title"):
            errs.append("slides[%d]: 'title' is required (one-sentence claim)" % i)
        role = s.get("role", "content")
        if role not in ROLES:
            errs.append("slides[%d]: unknown role '%s' (use %s)" % (i, role, sorted(ROLES)))
        fig = s.get("figure")
        if isinstance(fig, dict) and fig.get("fit", "contain") not in FIT:
            errs.append("slides[%d]: invalid fit" % i)
        if sum(bool(s.get(k)) for k in ("figure","figures","chart","table","columns")) > 1:
            errs.append("slides[%d]: competing exhibits" % i)
        if any(s.get(k) for k in ("table","columns","figures")) and (s.get("bullets") or s.get("body_para")):
            errs.append("slides[%d]: move bullets into takeaway or notes" % i)
        if fig is not None and not isinstance(fig, dict):
            errs.append("slides[%d]: 'figure' must be an object {path, fig_id, caption, source}" % i)
    if plan.get("keep_original_slides"):
        errs.append("use clone_from for each retained slide to keep page evidence aligned")
    return errs


def clone_slide(prs, src):
    """Deep-copy a template slide (shapes, rels, background) onto a new slide bound
to the same layout, so master/layout inheritance stays real."""
    dst = prs.slides.add_slide(src.slide_layout)
    tree = dst.shapes._spTree
    for shp in list(dst.shapes):
        tree.remove(shp._element)
    rid_map = {}
    for rel in list(src.part.rels.values()):
        if rel.reltype in (RT.NOTES_SLIDE, RT.SLIDE_LAYOUT):
            continue
        if rel.is_external:
            new = dst.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            new = dst.part.relate_to(rel.target_part, rel.reltype)
        if new != rel.rId:
            rid_map[rel.rId] = new
    for shp in src.shapes:
        el = copy.deepcopy(shp._element)
        if rid_map:
            rns = "{" + C.NS["r"] + "}"
            for node in el.iter():
                for k, v in list(node.attrib.items()):
                    if k.startswith(rns) and v in rid_map:
                        node.set(k, rid_map[v])
        tree.append(el)
    bg = src._element.find(C.qn("p:cSld"))
    bg = bg.find(C.qn("p:bg")) if bg is not None else None
    if bg is not None:
        dst._element.find(C.qn("p:cSld")).insert(0, copy.deepcopy(bg))
    return dst


def delete_slide(prs, index):
    lst = prs.slides._sldIdLst
    sldId = lst[index]
    prs.part.drop_rel(sldId.rId)
    lst.remove(sldId)


def proto_run_style(shape):
    """(rPr copy, size) of the first styled run in a shape."""
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            rPr = r._r.find(C.qn("a:rPr"))
            size = r.font.size.pt if r.font.size is not None else None
            return (copy.deepcopy(rPr) if rPr is not None else None), size
    return None, None


def set_text_keep_style(shape, lines):
    """Replace text paragraph by paragraph, reusing the template's own run/paragraph
    formatting (so cloned slides keep the template typography)."""
    tf = shape.text_frame
    body = tf._txBody
    ps = body.findall(C.qn("a:p"))
    if not ps:
        tf.text = "\n".join(lines)
        return
    rPr, size = proto_run_style(shape)
    for p in ps:
        body.remove(p)
    for i, line in enumerate(lines):
        # same paragraph count -> keep each paragraph's own style (heading + bullets);
        # otherwise reuse the last (bullet) paragraph style for every line
        src_i = i if len(lines) == len(ps) else len(ps) - 1
        new = copy.deepcopy(ps[src_i])
        for tag in ("a:r", "a:br", "a:fld"):
            for el in new.findall(C.qn(tag)):
                new.remove(el)
        end = new.find(C.qn("a:endParaRPr"))
        run = new.makeelement(C.qn("a:r"), {})
        rPr_el = copy.deepcopy(rPr) if rPr is not None else new.makeelement(C.qn("a:rPr"), {})
        run.append(rPr_el)
        t = run.makeelement(C.qn("a:t"), {})
        t.text = line
        run.append(t)
        if end is not None:
            end.addprevious(run)
        else:
            new.append(run)
        body.append(new)


def set_fonts(run, latin, ea):
    if latin:
        run.font.name = latin
    if ea:
        rPr = run._r.get_or_add_rPr()
        for el in rPr.findall(C.qn("a:ea")):
            rPr.remove(el)
        e = rPr.makeelement(C.qn("a:ea"), {"typeface": ea})
        lat = rPr.find(C.qn("a:latin"))
        if lat is not None:
            lat.addnext(e)
        else:
            rPr.append(e)


def text_of(shape):
    try:
        return shape.text_frame.text if shape.has_text_frame else ""
    except Exception:
        return ""


class Builder(object):
    def __init__(self, args):
        self.args = args
        self.out = Path(args.out)
        self.out.mkdir(parents=True, exist_ok=True)
        self.log = C.ChangeLog(self.out / "changelog.json")
        self.plan = C.load_json(args.plan)
        errs = validate_plan(self.plan)
        if errs:
            print("PLAN_INVALID:")
            for e in errs:
                print("  - " + e)
            self.log.save()
            sys.exit(2)
        self.prs = Presentation(args.template)
        self.orig = list(self.prs.slides)
        self.layouts = []
        for m in self.prs.slide_masters:
            for l in m.slide_layouts:
                self.layouts.append(l)
        self.report = {"template": str(args.template), "slides": [], "errors": []}
        self.title_sizes, self.body_sizes = [], []
        self.prepare_theme()

    # ------------------------------------------------------------ theme / fonts
    def prepare_theme(self):
        prs, log = self.prs, self.log
        master = prs.slide_masters[0]
        self.bg = "FFFFFF"
        self.theme_latin, self.theme_ea = None, None
        try:
            from lxml import etree
            root = etree.fromstring(master.part.part_related_by(RT.THEME).blob)
            cs = root.find(".//" + C.qn("a:clrScheme"))
            self.clr = {}
            for child in cs:
                tag = etree.QName(child).localname
                v = child.find(C.qn("a:srgbClr"))
                if v is None:
                    v = child.find(C.qn("a:sysClr"))
                    val = v.get("lastClr") if v is not None else None
                else:
                    val = v.get("val")
                if val:
                    self.clr[tag] = val
            bg = self.clr.get("lt1") or self.clr.get("bg1")
            if bg:
                self.bg = bg
            fs = root.find(".//" + C.qn("a:fontScheme"))
            mn, mj = fs.find(C.qn("a:minorFont")), fs.find(C.qn("a:majorFont"))
            latin = (mn.find(C.qn("a:latin")).get("typeface") or "").strip()
            ea = (mn.find(C.qn("a:ea")).get("typeface") or "").strip()
            if not ea:  # theme without an East-Asian face: take the Hans script entry
                for f in mn.findall(C.qn("a:font")):
                    if f.get("script") in ("Hans", "Hant"):
                        ea = (f.get("typeface") or "").strip()
                        break
            self.theme_latin, self.theme_ea = latin, ea
            self.theme_root, self.theme_part = root, master.part.part_related_by(RT.THEME)
        except Exception as e:  # keep going with neutral defaults
            self.clr, self.theme_root = {}, None
            log.add("theme", None, "theme_unreadable", str(e), "warning")
        self.accent = self.clr.get("accent1", "1F4E79")
        self.text = self.clr.get("dk1", "000000")
        self.muted = C.darken_until(self.clr.get("dk2", "595959"), self.bg, 4.5)
        # type ladder caps (upper bounds; the template may inherit smaller sizes)
        wide = prs.slide_width >= int(12 * C.IN)
        self.cap_title, self.cap_body = (32, 20) if wide else (26, 16)
        self.substitutions = {}
        self.installed = C.installed_font_families()
        self.discovery = bool(self.installed)

    def resolve_font(self, name):
        """Installed typeface for `name` (follows --font-policy)."""
        if not name or self.args.font_policy == "keep" or not self.discovery:
            return name
        if C.font_installed(name):
            return name
        key = C.norm_font(name)
        if key not in self.substitutions:
            fb = C.pick_fallback(name, self.installed)
            self.substitutions[key] = fb
            if fb:
                self.log.add("fonts", None, "font_fallback",
                             "typeface '%s' is not installed -> '%s'" % (name, fb), "warning")
        return self.substitutions.get(key) or name

    def new_text_font(self):
        return self.resolve_font(self.theme_latin), self.resolve_font(self.theme_ea) or \
            C.pick_fallback("Noto Sans CJK SC", self.installed)

    def patch_theme(self):
        """Substitute missing theme fonts at theme level (keeps +mn-lt/+mn-ea inheritance)."""
        if self.theme_root is None or self.args.font_policy == "keep" or not self.discovery:
            return
        changed = False
        from lxml import etree
        for tag, kind in (("a:minorFont", "minor"), ("a:majorFont", "major")):
            node = self.theme_root.find(".//" + C.qn(tag))
            if node is None:
                continue
            for sub, attr in (("a:latin", "latin"), ("a:ea", "ea")):
                el = node.find(C.qn(sub))
                cur = (el.get("typeface") or "").strip() if el is not None else ""
                if cur and not C.font_installed(cur):
                    fb = C.pick_fallback(cur, self.installed)
                    if fb:
                        el.set("typeface", fb)
                        changed = True
                        self.log.add("fonts", None, "theme_font_fallback",
                                     "%s %s: '%s' -> '%s'" % (kind, attr, cur, fb), "warning")
            for f in node.findall(C.qn("a:font")):
                if f.get("script") in ("Hans", "Hant") and f.get("typeface"):
                    cur = f.get("typeface")
                    if not C.font_installed(cur):
                        fb = C.pick_fallback(cur, self.installed)
                        if fb:
                            f.set("typeface", fb)
                            changed = True
        if changed:
            self.theme_part._blob = etree.tostring(
                self.theme_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    def fix_run_fonts(self, slide, idx):
        """Replace explicitly set typefaces that are missing on this machine."""
        if self.args.font_policy == "keep" or not self.discovery:
            return
        n = 0
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    name = r.font.name
                    if name and not C.font_installed(name):
                        fb = self.resolve_font(name)
                        if fb != name:
                            r.font.name = fb
                            n += 1
                    rPr = r._r.find(C.qn("a:rPr"))
                    ea = rPr.find(C.qn("a:ea")) if rPr is not None else None
                    if ea is not None and ea.get("typeface") and not C.font_installed(ea.get("typeface")):
                        fb = self.resolve_font(ea.get("typeface"))
                        if fb != ea.get("typeface"):
                            ea.set("typeface", fb)
                            n += 1
        if n:
            self.log.add("fonts", idx, "run_font_fallback", "%d runs restyled" % n, "warning")

    # ------------------------------------------------------------ geometry
    def layout_placeholder(self, layout, types):
        for ph in layout.placeholders:
            if ptype(ph) in types:
                return ph
        return None

    def inherited_size(self, slide, shape, style):
        """Start size for a placeholder: layout/master placeholder -> master txStyles."""
        idx = shape.placeholder_format.idx
        chain = []
        try:
            chain.append((slide.slide_layout.placeholders[idx], "layout"))
        except (KeyError, ValueError):
            pass
        for holder in (slide.slide_layout.slide_master, ):
            try:
                chain.append((holder.placeholders[idx], "master"))
            except (KeyError, ValueError):
                pass
        for ph, _ in chain:
            if ph.has_text_frame:
                for p in ph.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size is not None:
                            return r.font.size.pt
                    end = p._p.find(C.qn("a:endParaRPr"))
                    if end is not None and end.get("sz"):
                        return int(end.get("sz")) / 100.0
            el = ph._element.find(".//" + C.qn("a:lstStyle") + "/" + C.qn("a:lvl1pPr") + "/" + C.qn("a:defRPr"))
            if el is not None and el.get("sz"):
                return int(el.get("sz")) / 100.0
        el = slide.slide_layout.slide_master._element.find(
            "%s/%s/%s/%s" % (C.qn("p:txStyles"), C.qn("p:" + style), C.qn("a:lvl1pPr"), C.qn("a:defRPr")))
        if el is not None and el.get("sz"):
            return int(el.get("sz")) / 100.0
        return None

    def geometry(self, layout):
        """Title band + content area (EMU) for slides without body placeholders."""
        sw, sh = self.prs.slide_width, self.prs.slide_height
        bodies = [ph for ph in layout.placeholders if ptype(ph) in ("BODY", "OBJECT")]
        titles = [ph for ph in layout.placeholders if ptype(ph) in ("TITLE", "CENTER_TITLE")]
        if titles and titles[0].width and titles[0].height:
            t = titles[0]
            title = (t.left, t.top, t.width, t.height)
        else:
            title = (int(sw * 0.05), int(sh * 0.04), int(sw * 0.9), int(sh * 0.12))
        if bodies and bodies[0].width and bodies[0].height:
            b = bodies[0]
            body = (b.left, b.top, b.width, b.height)
        else:
            left, width = int(sw * 0.05), int(sw * 0.9)
            top = title[1] + title[3] + int(0.12 * C.IN)
            body = (left, top, width, sh - int(0.75 * C.IN) - top)
        return title, body

    def choose_layout(self, spec, idx):
        want = spec.get("layout")
        if want is not None:
            if isinstance(want, int) or str(want).isdigit():
                i = int(want)
                if 0 <= i < len(self.layouts):
                    return i, "plan"
            key = str(want).lower()
            for i, l in enumerate(self.layouts):
                if key == l.name.lower():
                    return i, "plan"
            for i, l in enumerate(self.layouts):
                if key in l.name.lower():
                    return i, "plan"
            self.log.add("layout", idx, "layout_not_found",
                         "plan asked for '%s'; falling back to role match" % want, "warning")
        for key in ROLE_LAYOUTS.get(spec.get("role", "content"), ["content"]):
            for kw in LAYOUT_KEYWORDS[key]:
                for i, l in enumerate(self.layouts):
                    name = l.name.lower()
                    if key != "cover" and ("title slide" in name or "标题幻灯片" in name):
                        continue
                    if kw in name:
                        return i, "role"
        for i, l in enumerate(self.layouts):
            if self.layout_placeholder(l, ("TITLE", "CENTER_TITLE")) and \
                    self.layout_placeholder(l, ("BODY", "OBJECT")):
                return i, "fallback"
        return min(1, len(self.layouts) - 1), "fallback"

    def clone_source(self, spec):
        want = spec.get("clone_from")
        if want is None:
            return None
        if isinstance(want, int) or str(want).isdigit():
            i = int(want)
            if 0 <= i < len(self.orig):
                return self.orig[i]
            self.log.add("layout", None, "clone_not_found", "clone_from=%s out of range" % want, "warning")
            return None
        key = str(want).replace("layout:", "").lower()
        for s in self.orig:
            if key == s.slide_layout.name.lower() or key in s.slide_layout.name.lower():
                return s
        return None

    # ------------------------------------------------------------ slide build
    def add_textbox(self, slide, box, lines, size, color=None, bold_first=False,
                    align=None, bullets=False, role="text", idx=None, italic=False,
                    shrink_after_first=0, bullets_from=0):
        l, t, w, h = [Emu(int(v)) for v in box]
        tb = slide.shapes.add_textbox(l, t, w, h)
        tb.name = "adapt:%s" % role
        tf = tb.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = Emu(int(0.05 * C.IN))
        tf.margin_top = tf.margin_bottom = Emu(int(0.03 * C.IN))
        latin, ea = self.new_text_font()
        lines = [str(x) for x in lines]
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            if bullets and i >= bullets_from:
                C.enable_bullet(p, color_hex=color)
            if align is not None:
                p.alignment = align
            r = p.add_run()
            r.text = line
            r.font.size = Pt(size if i == 0 or not shrink_after_first else max(size - shrink_after_first, 8))
            r.font.bold = bool(bold_first and i == 0)
            r.font.italic = italic
            r.font.color.rgb = RGBColor.from_string(color or self.text)
            set_fonts(r, latin, ea)
        fit = C.fit_shape(tb, C.ladder(size, max(9, int(size * 0.6))), self.log, "build", idx, role)
        return tb, fit

    def drop_placeholder(self, shape, rep):
        self.drop_shape(shape)
        rep["flags"].append("empty placeholder removed (%s)" % shape.name)

    def drop_shape(self, shape):
        shape._element.getparent().remove(shape._element)

    def build(self, idx, spec):
        rep = {"index": idx, "id": spec.get("id", "slide-%d" % (idx + 1)),
               "role": spec.get("role", "content"), "title": spec.get("title"), "flags": [],
               "fonts": {}, "images": [], "layout": None, "source": None}
        self.report["slides"].append(rep)
        src = self.clone_source(spec)
        if src is not None:
            slide = clone_slide(self.prs, src)
            rep["source"] = "clone of template slide %d" % self.orig.index(src)
            rep["layout"] = slide.slide_layout.name
        else:
            li, how = self.choose_layout(spec, idx)
            layout = self.layouts[li]
            slide = self.prs.slides.add_slide(layout)
            rep["layout"] = layout.name
            rep["source"] = "layout (%s)" % how
            for ph in list(slide.placeholders):
                if ptype(ph) in FOOTER_TYPES:
                    self.drop_shape(ph)
        for old in list(slide.shapes):
            if old.name in spec.get("remove_shapes", []):
                self.drop_shape(old)
                rep["flags"].append("removed: " + old.name)
        used = set()
        title_ph = None
        if src is None:
            for ph in slide.placeholders:
                if ptype(ph) in ("TITLE", "CENTER_TITLE"):
                    title_ph = ph
        else:
            # cloned slide: a title placeholder, else the largest top text shape
            for ph in slide.placeholders:
                if ptype(ph) in ("TITLE", "CENTER_TITLE"):
                    title_ph = ph
            if title_ph is None:
                cands = [s for s in slide.shapes if s.has_text_frame and text_of(s).strip()]
                if cands:
                    title_ph = min(cands, key=lambda s: (s.top or 0, -(s.width or 0)))
        if title_ph is not None and (not title_ph.width or not title_ph.height):
            self.drop_shape(title_ph)
            title_ph = None
        if spec.get('text_color'):
            self.text=self.muted=spec['text_color'].lstrip('#')
        self.fill_title(slide, spec, title_ph, rep, idx)
        if title_ph is not None:
            used.add(title_ph._element)
        sub_bottom = self.fill_subtitle(slide, spec, rep, idx, used)
        self.fill_body(slide, spec, rep, idx, used, sub_bottom)
        # explicit text replacements by shape name (template-specific shapes)
        for name, text in (spec.get("replace") or {}).items():
            hit = False
            for s in slide.shapes:
                if s.name == name and s.has_text_frame:
                    set_text_keep_style(s, str(text).split("\n"))
                    used.add(s._element)
                    hit = True
            if not hit:
                rep["flags"].append("replace target not found: %s" % name)
        # extra placeholders by idx ("1": "text")
        for key, text in (spec.get("extra") or {}).items():
            for s in slide.placeholders:
                if str(s.placeholder_format.idx) == str(key) and s._element not in used:
                    s.text_frame.text = str(text)
                    used.add(s._element)
        # remove empty leftover placeholders (never ship "click to add text" boxes)
        for s in list(slide.placeholders):
            if s._element in used:
                continue
            if not text_of(s).strip() and s.shape_type != 13:
                self.drop_shape(s)
                rep["flags"].append("empty placeholder removed (%s)" % s.name)
        notes = spec.get("notes") or ""
        if spec.get("overflow_notes"):
            notes += ("\n\n" if notes else "") + spec["overflow_notes"]
        refs = list(dict.fromkeys(str(e["source"]) for e in spec.get("evidence",[]) if e.get("source")))
        if refs:
            notes += "\n\nSources\n" + "\n".join(refs)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        rep["notes_words"] = len(notes.split())
        rep["has_evidence"] = bool(spec.get("evidence"))
        if not rep["has_evidence"] and rep["role"] not in ("cover", "ending"):
            rep["flags"].append("no evidence locator")
        if spec.get('text_color'):
            self.text=self.clr.get('dk1','000000')
            self.muted=C.darken_until(self.clr.get('dk2','595959'),self.bg,4.5)
        self.fix_run_fonts(slide, idx)
        return slide

    def fill_title(self, slide, spec, title_ph, rep, idx):
        title = str(spec["title"])
        sub = spec.get("subtitle")
        if title_ph is None:
            layout = slide.slide_layout
            tbox, _ = self.geometry(layout)
            tb, fit = self.add_textbox(slide, tbox, [title], 28, color=self.text, role="title", idx=idx)
            self.title_bottom = tbox[1] + tbox[3]
            rep["flags"].append("layout has no title placeholder -> textbox fallback")
            rep["fonts"]["title"] = fit["size"]
            if not fit["fits"]:
                rep["flags"].append("title overflow")
            self.title_sizes.append(fit["size"])
            return
        if title_ph.is_placeholder:
            start = self.inherited_size(slide, title_ph, "titleStyle")
        else:
            _, start = proto_run_style(title_ph)
        start = min(start or self.cap_title, self.cap_title)
        # long title: split into claim + subtitle once, instead of shrinking to unreadable
        test = C.count_lines(title, C.in_(title_ph.width) * 72 / start)
        if test > 2 and not sub:
            parts = re.split(r"\s*[—–]\s*|[：:]\s*", title, maxsplit=1)
            if len(parts) == 2 and min(len(parts[0]), len(parts[1])) >= 6:
                title, sub = parts[0].strip(), parts[1].strip()
                spec["subtitle"] = sub
                rep["flags"].append("title split into title + subtitle")
                self.log.add("build", idx, "title_split", "%s | %s" % (title, sub))
        tf = title_ph.text_frame
        tf.auto_size = MSO_AUTO_SIZE.NONE
        for el in tf._txBody.iter(C.qn("a:normAutofit")):
            for k in ("fontScale", "lnSpcReduction"):
                if k in el.attrib:
                    del el.attrib[k]
        set_text_keep_style(title_ph, [title])
        lad = C.ladder(start, max(16, int(start * 0.55)))
        fit = C.fit_shape(title_ph, lad, self.log, "build", idx, "title")
        rep["fonts"]["title"] = fit["size"]
        if not fit["fits"]:
            rep["flags"].append("title overflow at %dpt" % fit["size"])
        self.title_sizes.append(fit["size"])
        self.title_shape = title_ph
        self.title_bottom = (title_ph.top or 0) + (title_ph.height or 0)

    def fill_subtitle(self, slide, spec, rep, idx, used):
        lines = []
        if spec.get("subtitle"):
            lines.append(str(spec["subtitle"]))
        meta = [str(spec.get(k)) for k in ("presenter", "affiliation", "date") if spec.get(k)]
        if meta and spec.get("role") == "cover":
            lines.append("   ".join(meta))
        if not lines:
            return None
        sub_ph = None
        for s in slide.placeholders:
            if ptype(s) == "SUBTITLE" and s._element not in used:
                sub_ph = s
                break
        if sub_ph is not None:
            start = min(self.inherited_size(slide, sub_ph, "bodyStyle") or 20, self.cap_body)
            tf = sub_ph.text_frame
            tf.auto_size = MSO_AUTO_SIZE.NONE
            set_text_keep_style(sub_ph, lines)
            fit = C.fit_shape(sub_ph, C.ladder(start, 12), self.log, "build", idx, "subtitle")
            used.add(sub_ph._element)
            rep["fonts"]["subtitle"] = fit["size"]
            return sub_ph.top + sub_ph.height
        else:
            sw, sh = self.prs.slide_width, self.prs.slide_height
            box = (int(sw * 0.05), sh - int(1.25 * C.IN), int(sw * 0.9), int(0.7 * C.IN))
            if spec.get("role") != "cover":
                t = getattr(self, "title_bottom", int(sh * 0.15)) + int(0.05 * C.IN)
                box = (int(sw * 0.05), t, int(sw * 0.9), int(0.5 * C.IN))
            self.add_textbox(slide, box, lines, 16, color=self.muted, role="subtitle", idx=idx)
            rep["flags"].append("subtitle placed by textbox")
            rep["fonts"]["subtitle"] = 16
            return box[1] + box[3]

    def content_box(self, slide, used):
        for s in slide.placeholders:
            if ptype(s) in ("BODY", "OBJECT") and s.width and s.height and s._element not in used:
                return s, (s.left, s.top, s.width, s.height)
        _, box = self.geometry(slide.slide_layout)
        return None, box

    def fill_body(self, slide, spec, rep, idx, used, sub_bottom=None):
        bullets = [str(b) for b in (spec.get("bullets") or [])]
        body_para = spec.get("body_para")
        cols = spec.get("columns")
        fig = spec.get("figure")
        table = spec.get("table")
        chart, figs = spec.get("chart"), spec.get("figures")
        if body_para and not bullets:
            bullets = [str(body_para)]
        take = spec.get("takeaway")
        if not (bullets or body_para or cols or fig or table or figs or chart or take):
            return
        body_ph, box = self.content_box(slide, used)
        l, t, w, h = box
        # In a multi-slot layout, use the union of adjacent content slots once.
        slots = [z for z in slide.placeholders if ptype(z) in ("BODY","OBJECT")
                 and z.width and z.height and z.top is not None and z.left is not None]
        if len(slots)>1 and (cols or fig or chart or figs):
            l, t = min(x.left for x in slots), min(x.top for x in slots)
            w = max(x.left+x.width for x in slots)-l
            h = max(x.top+x.height for x in slots)-t
        if spec.get("body_box"):
            l,t,w,h = [round(v*C.IN) for v in spec["body_box"]]
        if self.plan.get("page_numbers") or self.plan.get("deck",{}).get("short_title"):
            h = min(h, self.prs.slide_height - int(.55*C.IN)-t)
        if spec.get('role')!='cover':
            sub_bottom=max(sub_bottom or 0,getattr(self,'title_bottom',0))
        if sub_bottom and sub_bottom + int(0.06 * C.IN) > t:  # a text-box subtitle sits between title and body
            shift = sub_bottom + int(0.06 * C.IN) - t
            t, h = t + shift, max(h - shift, int(0.8 * C.IN))
            box = (l, t, w, h)
        if body_ph is not None:
            used.add(body_ph._element)
        if take:
            take_h = int(0.55 * C.IN)
            h = h - take_h - int(0.08 * C.IN)
        if bullets and len(bullets) > self.args.max_bullets:
            extra = bullets[self.args.max_bullets:]
            spec["overflow_notes"] = "\n".join([spec.get("overflow_notes", "")] + extra).strip()
            self.log.add("build", idx, "bullets_moved_to_notes",
                         "%d bullets exceed the %d-bullet budget -> moved to speaker notes"
                         % (len(extra), self.args.max_bullets), "warning")
            rep["flags"].append("%d bullets moved to notes" % len(extra))
            bullets = bullets[:self.args.max_bullets]
        if h < C.IN*.5 or w < C.IN:
            raise BuildError("no safe body area; specify body_box or another layout")
        if body_ph is not None and (figs or table or (chart and not bullets)):
            self.drop_placeholder(body_ph,rep)
            body_ph=None
        if chart:
            from pptx.chart.data import CategoryChartData
            from pptx.enum.chart import XL_CHART_TYPE
            from pptx.enum.chart import XL_LEGEND_POSITION
            data = CategoryChartData()
            data.categories = chart["categories"]
            for name, values in chart["series"].items():
                if len(values)!=len(chart["categories"]):
                    raise BuildError("series length mismatch")
                data.add_series(name, values, number_format=chart.get("format","General"))
            if bullets:
                a = int(.34*w)
                self.add_bullets(slide,body_ph,bullets,(l,t,a,h),rep,idx)
                l,w = l+a+int(C.IN*.18),w-a-int(C.IN*.18)
            kind={"column":XL_CHART_TYPE.COLUMN_CLUSTERED,"bar":XL_CHART_TYPE.BAR_CLUSTERED,
                  "line":XL_CHART_TYPE.LINE_MARKERS}[chart.get("kind","column")]
            ch = slide.shapes.add_chart(kind,l,t,w,h-int(.55*C.IN),data).chart
            ch.has_title=False
            if chart.get("kind") != "line":
                vals=[v for vs in chart["series"].values() for v in vs if v is not None]
                if vals and min(vals)>=0:
                    ch.value_axis.minimum_scale=0
                if vals and max(vals)<=0:
                    ch.value_axis.maximum_scale=0
                ch.plots[0].has_data_labels=True
                ch.plots[0].data_labels.font.size=Pt(14)
                ch.plots[0].vary_by_categories=False
            ch.has_legend = len(chart["series"])>1
            if ch.has_legend:
                ch.legend.position=XL_LEGEND_POSITION.BOTTOM
                ch.legend.include_in_layout=False
            ch.font.size=Pt(14)
            if chart.get("unit"):
                ch.value_axis.has_title=True
                ch.value_axis.axis_title.text_frame.text=chart["unit"]
            self.add_textbox(slide,(l,t+h-int(.5*C.IN),w,int(.5*C.IN)),
                [" ".join([chart["fig_id"],chart["caption"],chart["source"]])],12,role="caption",idx=idx)
            rep["chart"]=chart
        elif figs:
            if not 1<=len(figs)<=3:
                raise BuildError("use one to three panels")
            gap=int(.18*C.IN)
            fw=(w-gap*(len(figs)-1))//len(figs)
            for j,panel in enumerate(figs):
                self.add_figure(slide,panel,(l+j*(fw+gap),t,fw,h),rep,idx)
        elif table is not None:
            if len(table["rows"])<=4 and len(table["header"])<=3 and not spec.get("body_box") and max(
                    len(str(c)) for row in [table["header"]]+table["rows"] for c in row)<=16:
                pad=int(w*.11)
                l,w=l+pad,w-2*pad
                topgap=max(0,(h-int((1.2+len(table["rows"])*.6)*C.IN))//2)
                t,h=t+topgap,h-topgap*2
                rep["flags"].append("compact table centred")
            if table.get("fig_id"):
                self.add_textbox(slide,(l,t,w,int(.42*C.IN)),[table['fig_id']+' '+table.get('caption','')+' '+table.get('source','')],14,role='caption',idx=idx)
                t+=int(.48*C.IN)
                h-=int(.48*C.IN)
            self.add_table(slide, table, (l, t, w, h), rep, idx)
        elif cols:
            self.add_columns(slide, cols, (l, t, w, h), rep, idx, body_ph)
        elif fig and bullets:
            gap = int(0.25 * C.IN)
            lw = int(w * max(.24,min(.60,float(spec.get("text_fraction",.37)))))
            self.add_bullets(slide, body_ph, bullets, (l, t, lw, h), rep, idx)
            self.add_figure(slide, fig, (l + lw + gap, t, w - lw - gap, h), rep, idx)
        elif fig:
            if body_ph is not None:
                self.drop_placeholder(body_ph, rep)   # figure-only slide: no empty text box
            self.add_figure(slide, fig, (l, t, w, h), rep, idx)
        elif bullets:
            self.add_bullets(slide, body_ph, bullets or [body_para], (l, t, w, h), rep, idx)
        if take:
            self.add_takeaway(slide, str(take), (l, t + h + int(0.08 * C.IN), w, int(0.55 * C.IN)),
                              rep, idx)

    def title_size(self, idx):
        """Fitted title size of slide `idx` (body must stay clearly smaller)."""
        return self.report["slides"][idx]["fonts"].get("title", self.cap_title)

    def add_bullets(self, slide, body_ph, items, box, rep, idx, heading=None):
        l, t, w, h = box
        plain = not any("\n" in x for x in items)
        if body_ph is not None and (l, t, w, h) == (body_ph.left, body_ph.top, body_ph.width, body_ph.height):
            start = min(self.inherited_size(slide, body_ph, "bodyStyle") or 20,
                        self.cap_body, self.title_size(idx) - 8)
            tf = body_ph.text_frame
            tf.auto_size = MSO_AUTO_SIZE.NONE
            for el in tf._txBody.iter(C.qn("a:normAutofit")):
                for k in ("fontScale", "lnSpcReduction"):
                    if k in el.attrib:
                        del el.attrib[k]
            set_text_keep_style(body_ph, items)
            lad = C.ladder(start, 12)
            fit = C.fit_shape(body_ph, lad, self.log, "build", idx, "body")
            rep["fonts"]["body"] = fit["size"]
            self.body_sizes.append(fit["size"])
        else:
            if body_ph is not None:  # keep the placeholder (inherited list style), re-size it
                body_ph.left, body_ph.top, body_ph.width, body_ph.height = [Emu(v) for v in box]
                start = min(self.inherited_size(slide, body_ph, "bodyStyle") or 20,
                            self.cap_body, self.title_size(idx) - 8)
                set_text_keep_style(body_ph, items)
                tf = body_ph.text_frame
                tf.auto_size = MSO_AUTO_SIZE.NONE
                fit = C.fit_shape(body_ph, C.ladder(start, 12), self.log, "build", idx, "body")
                rep["fonts"]["body"] = fit["size"]
                self.body_sizes.append(fit["size"])
            else:
                _, fit = self.add_textbox(slide, box, items, min(18, self.cap_body), bullets=plain,
                                         role="body", idx=idx)
                rep["fonts"]["body"] = fit["size"]
                self.body_sizes.append(fit["size"])
                rep["flags"].append("body placed by textbox (no body placeholder)")
        if not fit["fits"]:
            rep["flags"].append("body overflow at %dpt" % fit["size"])
        for b in items:
            budget = 70 if any(C.is_cjk(c) for c in b) else 150
            if len(b) > budget:
                rep["flags"].append("long bullet (%d chars, budget %d)" % (len(b), budget))

    def add_columns(self, slide, cols, box, rep, idx, body_ph=None):
        l, t, w, h = box
        cols = cols[:3]
        gap = int(0.25 * C.IN)
        cw = (w - gap * (len(cols) - 1)) // len(cols)
        acc = C.darken_until(self.accent, self.bg)
        if body_ph is not None:
            self.drop_placeholder(body_ph, rep)
        for i, col in enumerate(cols):
            x = l + i * (cw + gap)
            lines = [str(col.get("heading", ""))]
            lines += [str(b) for b in col.get("bullets", [])]
            tb, fit = self.add_textbox(slide, (x, t, cw, h), lines, 16, bullets=True, bullets_from=1,
                                       bold_first=True, role="body", idx=idx)
            for r in tb.text_frame.paragraphs[0].runs:
                r.font.color.rgb = RGBColor.from_string(acc)
                r.font.size = Pt(max(fit["size"] + 2, 16))
            rep["fonts"]["body"] = fit["size"]
            self.body_sizes.append(fit["size"])

    def add_takeaway(self, slide, text, box, rep, idx):
        l, t, w, h = box
        acc = C.darken_until(self.accent, self.bg)
        bar = slide.shapes.add_shape(1, Emu(l), Emu(t), Emu(int(0.07 * C.IN)), Emu(h))
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor.from_string(acc)
        bar.line.fill.background()
        bar.name = "adapt:takeaway-bar"
        tb, fit = self.add_textbox(slide, (l + int(0.14 * C.IN), t, w - int(0.14 * C.IN), h),
                                   [str(text)], 16, color=acc, bold_first=True, role="takeaway", idx=idx)
        tb.text_frame.vertical_anchor = 3  # middle
        rep["takeaway_size"] = fit["size"]

    def add_table(self, slide, spec, box, rep, idx):
        l, t, w, h = box
        for s in list(slide.placeholders):
            if ptype(s) in ("BODY", "OBJECT") and not text_of(s).strip():
                self.drop_placeholder(s, rep)
        header = [str(x) for x in spec["header"]]
        rows = [[str(c) for c in r] for r in spec["rows"]]
        n_r, n_c = len(rows) + 1, len(header)
        gf = slide.shapes.add_table(n_r, n_c, Emu(l), Emu(t), Emu(w), Emu(int(n_r * 0.4 * C.IN)))
        gf.name = "adapt:table"
        tbl = gf.table
        tbl.first_row = True
        tbl.horz_banding = False
        # column widths follow the longest cell, with a minimum
        weights = []
        for c in range(n_c):
            longest = max([len(header[c])] + [len(r[c]) for r in rows])
            weights.append(min(max(longest, 6), 60))
        tot = float(sum(weights))
        for c in range(n_c):
            tbl.columns[c].width = Emu(int(w * weights[c] / tot))
        size = 18 if n_r<=5 and n_c<=3 else 14
        while True:
            need = 0.0
            for r in range(n_r):
                cells = header if r == 0 else rows[r - 1]
                lines = max(C.count_lines(cells[c], max(tbl.columns[c].width / C.IN * 72 - 14, 20) / size)
                            for c in range(n_c))
                need += lines * size * 1.3 + 6
            if need <= h / C.IN * 72 or size <= 12:
                break
            size -= 1
        for r in range(n_r):          # natural row height (never stretched to fill the page)
            cells = header if r == 0 else rows[r - 1]
            lines = max(C.count_lines(cells[c], max(tbl.columns[c].width / C.IN * 72 - 14, 20) / size)
                        for c in range(n_c))
            tbl.rows[r].height = Emu(int(max(lines * size * 1.3 + 10, 0.36 * 72) / 72 * C.IN))
            for c in range(n_c):
                cell = tbl.cell(r, c)
                cell.margin_left = cell.margin_right = Emu(int(0.07 * C.IN))
                cell.margin_top = cell.margin_bottom = Emu(int(0.03 * C.IN))
                cell.vertical_anchor = 3
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = cells[c]
                run.font.size = Pt(size)
                run.font.bold = r == 0
                latin, ea = self.new_text_font()
                set_fonts(run, latin, ea)
                try:
                    float(cells[c].replace("%", "").replace(",", ""))
                    if r > 0:
                        p.alignment = PP_ALIGN.RIGHT
                except ValueError:
                    p.alignment = PP_ALIGN.LEFT
        if gf.height > h:
            rep["flags"].append("table overflow")
        rep["fonts"]["table"] = size
        rep["table"] = {"rows": n_r, "cols": n_c}
        self.log.add("build", idx, "table", "%dx%d at %dpt" % (n_r, n_c, size))

    def ensure_png(self, path):
        """Rasterise vector sources (svg/pdf/eps) so the picture is embeddable; log it."""
        p = Path(path)
        ext = p.suffix.lower()
        if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".wmf", ".emf"):
            return p, None
        from sources import digest
        target = self.out / "assets" / (p.stem + "-" + digest(p)[:12] + ".png")
        target.parent.mkdir(parents=True, exist_ok=True)
        fitz = C._fitz()
        try:
            if ext == ".svg" and fitz:
                with fitz.open(str(p)) as d:
                    d[0].get_pixmap(dpi=300).save(str(target))
                return target, "svg->png@300dpi"
            if ext == ".pdf" and fitz:
                with fitz.open(str(p)) as d:
                    d[0].get_pixmap(dpi=300).save(str(target))
                return target, "pdf->png@300dpi"
            if ext in (".eps", ".ps", ".pdf"):
                import subprocess
                tool = "pdftops" if ext == ".pdf" else "gs"
                cmd = [tool] + (["-q", "-dNOPAUSE", "-dBATCH", "-dEPSCrop", "-sDEVICE=png16m",
                                 "-r300", "-sOutputFile=" + str(target), str(p)]
                                if tool == "gs" else ["-r", "300", "-png", str(p), str(target)])
                subprocess.run(cmd, check=True, capture_output=True, timeout=120)
                return target, "eps->png@300dpi"
        except Exception as e:
            raise BuildError("cannot rasterise %s (%s)" % (p.name, e))
        raise BuildError("unsupported image type: %s (svg/pdf need PyMuPDF)" % ext)

    def add_figure(self, slide, fig, box, rep, idx):
        l, t, w, h = box
        path = Path(fig.get("path", ""))
        caption = str(fig.get("caption") or "")
        source = str(fig.get("source") or "")
        fig_id = str(fig.get("fig_id") or "")
        if not path.is_file():
            rep["flags"].append("figure file missing: %s" % path)
            self.log.add("build", idx, "figure_missing", str(path), "error")
            self.add_textbox(slide, (l, t, w, h), ["[Figure unavailable: %s]" % path.name], 14,
                             color=self.muted, role="figure-missing", idx=idx)
            return
        try:
            png, conv = self.ensure_png(path)
        except BuildError as e:
            rep["flags"].append(str(e))
            self.log.add("build", idx, "figure_unsupported", str(e), "error")
            return
        if conv:
            self.log.add("build", idx, "figure_rasterised", "%s: %s" % (path.name, conv), "warning")
            rep["flags"].append("figure rasterised (%s)" % conv)
        cap_lines = []
        if caption or fig_id:
            cap_lines.append((fig_id + " | " if fig_id else "") + caption)
        if source:
            cap_lines.append("Source: " + source)
        cap_h = int((0.26 + 0.2 * len(cap_lines)) * C.IN) if cap_lines else 0
        ibox = (l, t, w, h - cap_h)
        pic = slide.shapes.add_picture(str(png), Emu(l), Emu(t), Emu(ibox[2]), Emu(ibox[3]))
        iw, ih = pic.image.size
        ratio = iw / float(ih)
        mode = fig.get("fit", "contain")
        if mode == "contain":  # never distort: fit inside the box, centred
            bw, bh = ibox[2], ibox[3]
            if bw / float(bh) > ratio:
                nh, nw = bh, int(bh * ratio)
            else:
                nw, nh = bw, int(bw / ratio)
            pic.left, pic.top = Emu(l + (bw - nw) // 2), Emu(t + (bh - nh) // 2)
            pic.width, pic.height = Emu(nw), Emu(nh)
        elif mode == "fill":   # cover the box, crop symmetrically
            pic.width, pic.height = Emu(ibox[2]), Emu(ibox[3])
            box_ratio = ibox[2] / float(ibox[3])
            if box_ratio > ratio:
                c = (1 - ratio / box_ratio) / 2
                pic.crop_top = pic.crop_bottom = c
            else:
                c = (1 - box_ratio / ratio) / 2
                pic.crop_left = pic.crop_right = c
        pic._element.nvPicPr.cNvPr.set("descr",str(fig.get("alt") or caption or fig_id))
        pic.name = "Figure: %s" % (fig_id or png.stem)
        dpi = iw / (pic.width / float(C.IN))
        rep["images"].append({"figure": fig_id, "file": str(png.name), "mode": mode,
                              "native_px": [iw, ih], "shown_in": [round(pic.width / float(C.IN), 2),
                                                                    round(pic.height / float(C.IN), 2)],
                              "effective_dpi": round(dpi)})
        if dpi < 96:
            rep["flags"].append("low figure resolution (%.0f dpi)" % dpi)
        if cap_lines:
            self.add_textbox(slide, (l, t + ibox[3], w, cap_h), cap_lines, 12,
                             color=self.muted, role="caption", idx=idx, shrink_after_first=3)

    # ------------------------------------------------------------ finalise
    def finalise(self):
        prs, log = self.prs, self.log
        keep = [int(k) for k in (self.plan.get("keep_original_slides") or [])]
        for i in range(len(self.orig) - 1, -1, -1):
            if i not in keep:
                delete_slide(prs, i)
            else:
                log.add("finalise", i, "original_slide_kept", "template slide %d kept" % i)
        if keep:
            log.add("finalise", None, "kept_slides_first",
                    "kept template slides stay first: %s" % keep)
        sw, sh = prs.slide_width, prs.slide_height
        mode = self.args.page_numbers
        want = (self.plan.get("page_numbers") in (True, "true")) if mode == "auto" else (mode == "on")
        new_slides = [s for s in prs.slides if all(s._element is not o._element for o in self.orig)]
        for slide, rep in zip(new_slides, self.report["slides"]):
            if slide._element.xpath(".//a:fld[@type='slidenum']"):
                continue
            if rep["role"] in ("cover",) or not want:
                continue
            box = (sw - int(1.5 * C.IN), sh - int(0.48 * C.IN), int(0.9 * C.IN), int(0.3 * C.IN))
            latin, ea = self.new_text_font()
            tb = slide.shapes.add_textbox(*[Emu(v) for v in box])
            tb.name = "adapt:page-number"
            p = tb.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT
            fld = p._p.makeelement(C.qn("a:fld"), {
                "id": "{%s}" % str(uuid.uuid4()).upper(), "type": "slidenum"})
            rPr = fld.makeelement(C.qn("a:rPr"), {"lang": "en-US", "sz": "1100"})
            fill = rPr.makeelement(C.qn("a:solidFill"), {})
            clr = fill.makeelement(C.qn("a:srgbClr"), {"val": self.muted})
            fill.append(clr)
            rPr.append(fill)
            rPr.append(rPr.makeelement(C.qn("a:latin"), {"typeface": latin or "Arial"}))
            rPr.append(rPr.makeelement(C.qn("a:ea"), {"typeface": ea or ""}))
            fld.append(rPr)
            t = fld.makeelement(C.qn("a:t"), {})
            t.text = str(rep["index"]+1)
            fld.append(t)
            p._p.append(fld)
        short = self.plan.get("deck", {}).get("short_title")
        if short:
            for slide, rep in zip(new_slides, self.report["slides"]):
                if rep["role"] in ("cover",):
                    continue
                box = (int(0.6 * C.IN), sh - int(0.48 * C.IN), int(6 * C.IN), int(0.3 * C.IN))
                self.add_textbox(slide, box, [str(short)], 10, color=self.muted, role="footer", idx=None)
        self.patch_theme()
        prs.save(str(self.out / "deck.pptx"))
        self.report["slide_count"] = len(prs.slides)
        self.report["font_fallbacks"] = getattr(self, "substitutions", {})
        self.report["theme"] = {"fonts": {"latin": self.theme_latin, "ea": self.theme_ea},
                                "colors": getattr(self, "clr", {}), "background": getattr(self, "bg", None)}
        self.report["font_discovery"] = "ok" if getattr(self, "discovery", False) else "unavailable"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--template", required=True, help="template or starting deck (.pptx)")
    ap.add_argument("--plan", required=True, help="content_plan.json")
    ap.add_argument("--out", required=True, help="output directory")
    ap.add_argument("--font-policy", default="keep", choices=["substitute-missing", "keep"])
    ap.add_argument("--page-numbers", default="auto", choices=["auto", "on", "off"])
    ap.add_argument("--max-bullets", type=int, default=6, help="bullets per slide before overflow moves to notes")
    a = ap.parse_args()
    b = Builder(a)
    for i, spec in enumerate(b.plan["slides"]):
        try:
            b.build(i, spec)
        except Exception as e:  # keep the rest of the deck; report honestly
            b.report["errors"].append({"index": i, "id": spec.get("id"), "error": str(e),
                                       "trace": traceback.format_exc()[-600:]})
            b.log.add("build", i, "slide_failed", str(e), "error")
    b.finalise()
    status = "partial" if (b.report["errors"] or any(
        f.endswith("overflow") or "overflow at" in f for s in b.report["slides"] for f in s["flags"])) else "built"
    b.report["status"] = status
    b.log.save()
    C.save_json(b.report, b.out / "build_report.json")
    print("BUILD %s: %d slides -> %s" % (status.upper(), b.report.get("slide_count", 0), b.out / "deck.pptx"))
    for s in b.report["slides"]:
        if s["flags"]:
            print("  slide %d (%s): %s" % (s["index"] + 1, s["role"], "; ".join(s["flags"])))
    for e in b.report["errors"]:
        print("  FAILED slide %d: %s" % (e["index"] + 1, e["error"]))


if __name__ == "__main__":
    main()
