#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Stdlib-only .pptx writer used when python-pptx is not installed.

It creates slides that *genuinely inherit* the template: each new slide is
a part whose only relationship is to a real slideLayout of the template;
placeholder shapes carry no geometry of their own, so position/size/fonts
and colours come from layout -> master -> theme exactly as in PowerPoint.

Existing template parts are edited with careful string surgery (rels,
[Content_Types].xml, presentation.xml) so their original serialisation —
including extension namespaces — is preserved byte-for-byte. New parts
(slides, notesSlides, optionally a notesMaster) are built with
ElementTree.

Only features the skill needs are implemented: text placeholders, plain
text boxes, pictures (aspect set by caller), slide-number field, notes.
"""
import copy
import os
import re
import shutil
import struct
import zipfile
import xml.etree.ElementTree as ET

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
RT = "http://schemas.openxmlformats.org/package/2006/relationships"

ET.register_namespace("a", A)
ET.register_namespace("p", P)
ET.register_namespace("r", R)
ET.register_namespace("", CT)

REL_SLIDE = R + "/slide"
REL_LAYOUT = R + "/slideLayout"
REL_NOTES = R + "/notesSlide"
REL_NOTES_MASTER = R + "/notesMaster"
REL_IMAGE = R + "/image"
REL_THEME = R + "/theme"

CT_SLIDE = ("application/vnd.openxmlformats-officedocument."
            "presentationml.slide+xml")
CT_NOTES = ("application/vnd.openxmlformats-officedocument."
            "presentationml.notesSlide+xml")
CT_NOTES_MASTER = ("application/vnd.openxmlformats-officedocument."
                   "presentationml.notesMaster+xml")


def q(ns, tag):
    return "{%s}%s" % (ns, tag)


def img_size_bytes(data):
    """(width_px, height_px) for png/jpeg/gif/bmp from raw bytes."""
    head = data[:32]
    if head[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", head[16:24])
        return w, h
    if head[:6] in (b"GIF87a", b"GIF89a"):
        w, h = struct.unpack("<HH", head[6:10])
        return w, h
    if head[:2] == b"BM":
        w, h = struct.unpack("<ii", head[18:26])
        return w, abs(h)
    if head[:2] == b"\xff\xd8":  # jpeg: scan for SOF marker
        pos = 2
        while pos + 9 < len(data):
            if data[pos] != 0xFF:
                pos += 1
                continue
            marker = data[pos + 1]
            if marker in (0xC0, 0xC1, 0xC2):
                h, w = struct.unpack(">HH", data[pos + 5:pos + 9])
                return w, h
            if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7:
                pos += 2
                continue
            seg = struct.unpack(">H", data[pos + 2:pos + 4])[0]
            pos += 2 + seg
    raise ValueError("unsupported or corrupt image data")


def img_size(path):
    with open(path, "rb") as fh:
        return img_size_bytes(fh.read())


def _esc(text):
    return (text.replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def _rels_xml(rels):
    """rels: list of (Id, type, target)."""
    rows = "".join(
        '<Relationship Id="%s" Type="%s" Target="%s"/>' % (i, t, g)
        for i, t, g in rels)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            '<Relationships xmlns="%s">%s</Relationships>' % (RT, rows))


def _sp_xml(sid, name, ph, paras, xfrm=None):
    """A text shape. paras: list of dicts {text, level, size_pt, bold}.
    ph: dict {type, idx} or None for a free text box."""
    ph_xml = ""
    if ph:
        idx = (' idx="%s"' % ph["idx"]) if ph.get("idx") not in (None, "") \
            else ""
        ph_xml = '<p:ph type="%s"%s/>' % (ph.get("type", "body"), idx)
    xfrm_xml = ""
    if xfrm:
        xfrm_xml = ('<p:spPr><a:xfrm><a:off x="%d" y="%d"/>'
                    '<a:ext cx="%d" cy="%d"/></a:xfrm>'
                    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                    % (xfrm[0], xfrm[1], xfrm[2], xfrm[3]))
    p_xml = ""
    for para in paras:
        lvl = para.get("level", 1)
        lvl_xml = '<a:pPr lvl="%d"/>' % (lvl - 1) if lvl > 1 else ""
        rpr = '<a:rPr lang="zh-CN" altLang="en-US"%s%s dirty="0"/>' % (
            ' sz="%d"' % int(round(para["size_pt"] * 100))
            if para.get("size_pt") else "",
            ' b="1"' if para.get("bold") else "")
        p_xml += ("<a:p>%s<a:r>%s<a:t>%s</a:t></a:r></a:p>"
                  % (lvl_xml, rpr, _esc(para.get("text", ""))))
    if not p_xml:
        p_xml = '<a:p><a:endParaRPr lang="zh-CN"/></a:p>'
    return (
        '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr>'
        "<a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr>%s</p:nvPr></p:nvSpPr>"
        "%s"
        '<p:txBody><a:bodyPr wrap="square" rtlCol="0"/><a:lstStyle/>%s'
        "</p:txBody></p:sp>"
        % (sid, _esc(name), ph_xml, xfrm_xml, p_xml))


def _pic_xml(sid, name, rid, xfrm, ph=None, alt=None):
    ph_xml = ""
    if ph:
        idx = (' idx="%s"' % ph["idx"]) if ph.get("idx") not in (None, "") \
            else ""
        ph_xml = '<p:ph type="pic"%s/>' % idx
    # semantic alt text (cNvPr@descr): a content figure must carry its
    # caption/label so a screen reader — and a reviewer opening the
    # shape's Alt Text pane — learns what it shows, not "Picture 3"
    alt_xml = ' descr="%s"' % _esc(str(alt)[:900]) if alt else ""
    return (
        '<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"%s/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
        "<p:nvPr>%s</p:nvPr></p:nvPicPr>"
        '<p:blipFill><a:blip r:embed="%s"/>'
        "<a:stretch><a:fillRect/></a:stretch></p:blipFill>"
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>'
        "</a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>"
        "</p:pic>"
        % (sid, _esc(name), alt_xml, ph_xml, rid, xfrm[0], xfrm[1],
           xfrm[2], xfrm[3]))


def _pagenum_xml(sid, xfrm):
    return (
        '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="PageNumber"/>'
        "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr><p:nvPr/></p:nvSpPr>"
        '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>'
        "</a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>"
        '<p:txBody><a:bodyPr wrap="none" rtlCol="0"/><a:lstStyle/>'
        "<a:p><a:pPr algn=\"r\"/>"
        '<a:fld id="{B6F15528-21D3-4F3E-8A01-9A3F6B3B2%04X}" type="slidenum">'
        '<a:rPr lang="en-US" sz="1200" dirty="0"/><a:t>1</a:t></a:fld>'
        "</a:p></p:txBody></p:sp>" % (sid, xfrm[0], xfrm[1], xfrm[2],
                                     xfrm[3], sid))

SLIDE_TMPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<p:sld xmlns:a="%s" xmlns:p="%s" xmlns:r="%s"><p:cSld><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
    "</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
    '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
    "</a:xfrm></p:grpSpPr>%s</p:spTree></p:cSld>"
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
    % (A, P, R, "%s"))

NOTES_TMPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<p:notes xmlns:a="%s" xmlns:p="%s" xmlns:r="%s"><p:cSld><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
    "</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
    '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
    "</a:xfrm></p:grpSpPr>"
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
    '<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/>'
    "</p:cNvSpPr><p:nvPr><p:ph type=\"sldImg\" idx=\"1\"/></p:nvPr></p:nvSpPr>"
    "<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
    '<a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>'
    "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
    '<p:nvPr><p:ph type="body" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/>'
    '<p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>'
    "</p:spTree></p:cSld>"
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
    % (A, P, R, "%s"))

NOTES_MASTER_TMPL = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<p:notesMaster xmlns:a="%s" xmlns:p="%s" xmlns:r="%s"><p:cSld>'
    "<p:spTree>"
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
    "</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
    '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
    "</a:xfrm></p:grpSpPr>"
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
    '<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/>'
    "</p:cNvSpPr><p:nvPr><p:ph type=\"sldImg\" idx=\"1\"/></p:nvPr></p:nvSpPr>"
    '<p:spPr><a:xfrm><a:off x="1524000" y="685800"/>'
    '<a:ext cx="6096000" cy="3429000"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
    "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
    '<a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>'
    "<p:cNvSpPr><a:spLocks noGrp=\"1\"/></p:cNvSpPr>"
    '<p:nvPr><p:ph type="body" idx="2"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="838200" y="4114800"/>'
    '<a:ext cx="7467600" cy="4114800"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
    "<p:txBody><a:bodyPr vert=\"horz\" lIns=\"91440\" tIns=\"45720\" "
    'rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p>'
    '<a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
    "</p:spTree></p:cSld>"
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" '
    'accent2="accent2" accent3="accent3" accent4="accent4" '
    'accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    "<p:notesStyle><a:lvl1pPr><a:defRPr sz=\"1200\"/></a:lvl1pPr>"
    "</p:notesStyle></p:notesMaster>" % (A, P, R))


class StdDeck:
    """Build a .pptx from a template using only the standard library."""

    def __init__(self, template_path):
        self.template_path = template_path
        zf = zipfile.ZipFile(template_path)
        self.parts = {n: zf.read(n) for n in zf.namelist()}
        zf.close()
        if "ppt/presentation.xml" not in self.parts:
            raise ValueError("not a presentation package: %s" % template_path)
        self.pres = self.parts["ppt/presentation.xml"].decode("utf-8")
        self.pres_rels = self.parts.get(
            "ppt/_rels/presentation.xml.rels", b"").decode("utf-8")
        self.ctypes = self.parts["[Content_Types].xml"].decode("utf-8")
        self.slide_no = 0
        self.notes_no = 0
        self.media_no = 0
        for n in self.parts:
            m = re.match(r"ppt/slides/slide(\d+)\.xml$", n)
            if m:
                self.slide_no = max(self.slide_no, int(m.group(1)))
            m = re.match(r"ppt/notesSlides/notesSlide(\d+)\.xml$", n)
            if m:
                self.notes_no = max(self.notes_no, int(m.group(1)))
            m = re.match(r"ppt/media/image(\d+)\.", n)
            if m:
                self.media_no = max(self.media_no, int(m.group(1)))
        nums = [int(x) for x in re.findall(r'Id="rId(\d+)"', self.pres_rels)]
        self.rid_no = max(nums) if nums else 0
        ids = [int(x) for x in re.findall(r'<p:sldId id="(\d+)"', self.pres)]
        self.sldid_no = max(ids) if ids else 255
        self.has_notes_master = "ppt/notesMasters/" in "".join(self.parts)
        self._notes_master_added = False
        # layout placeholder cache: {layout_part: [(ph_type, idx)]}
        self._layout_ph = {}

    # -- internal helpers ------------------------------------------------
    def _next_rid(self):
        self.rid_no += 1
        return "rId%d" % self.rid_no

    def _add_pres_rel(self, rtype, target):
        rid = self._next_rid()
        row = '<Relationship Id="%s" Type="%s" Target="%s"/>' % (
            rid, rtype, target)
        self.pres_rels = self.pres_rels.replace(
            "</Relationships>", row + "</Relationships>")
        return rid

    def _add_ctype_override(self, part, ctype):
        row = '<Override PartName="/%s" ContentType="%s"/>' % (part, ctype)
        if row not in self.ctypes:
            self.ctypes = self.ctypes.replace("</Types>",
                                              row + "</Types>")

    def _add_ctype_default(self, ext, ctype):
        if ('Extension="%s"' % ext) not in self.ctypes:
            row = '<Default Extension="%s" ContentType="%s"/>' % (ext, ctype)
            self.ctypes = self.ctypes.replace(
                "<Types xmlns", "<Types xmlns", 1)
            self.ctypes = re.sub(r"(<Types[^>]*>)", r"\1" + row,
                                 self.ctypes, count=1)

    def _layout_placeholders(self, layout_part):
        if layout_part in self._layout_ph:
            return self._layout_ph[layout_part]
        root = ET.fromstring(self.parts[layout_part])
        phs = []
        for sp in root.iter(q(P, "sp")):
            ph = sp.find(q(P, "nvSpPr") + "/" + q(P, "nvPr") + "/" +
                         q(P, "ph"))
            if ph is not None:
                phs.append({"type": ph.get("type", "body"),
                            "idx": ph.get("idx")})
        self._layout_ph[layout_part] = phs
        return phs

    def _ensure_notes_master(self):
        if self.has_notes_master or self._notes_master_added:
            return
        theme = None
        for n in self.parts:
            if re.match(r"ppt/theme/theme\d+\.xml$", n):
                theme = n
                break
        nm = "ppt/notesMasters/notesMaster1.xml"
        self.parts[nm] = NOTES_MASTER_TMPL.encode("utf-8")
        rels = []
        if theme:
            rels.append(("rId1", REL_THEME, "../" +
                         os.path.basename(os.path.dirname(theme)) + "/" +
                         os.path.basename(theme)))
        self.parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = \
            _rels_xml(rels).encode("utf-8")
        self._add_ctype_override(nm, CT_NOTES_MASTER)
        rid = self._add_pres_rel(REL_NOTES_MASTER,
                                 "notesMasters/notesMaster1.xml")
        lst = '<p:notesMasterIdLst><p:notesMasterId r:id="%s"/>' \
              '</p:notesMasterIdLst>' % rid
        if "<p:notesMasterIdLst" not in self.pres:
            if "<p:sldIdLst" in self.pres:
                self.pres = self.pres.replace("<p:sldIdLst", lst +
                                              "<p:sldIdLst", 1)
            else:
                self.pres = self.pres.replace("</p:presentation>",
                                              lst + "</p:presentation>")
        self._notes_master_added = True

    # -- public API ------------------------------------------------------
    def remove_all_slides(self):
        self.pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>",
                           "<p:sldIdLst/>", self.pres, flags=re.S)
        self.pres_rels = re.sub(
            r'<Relationship Id="[^"]+" Type="%s" Target="[^"]+"/>' %
            re.escape(REL_SLIDE), "", self.pres_rels)

    def add_slide(self, layout_part, shapes, notes_text=None,
                  media_files=None):
        """shapes: list of dicts
          {kind: "ph", ph:{type,idx}, paras:[...]}        placeholder text
          {kind: "box", rect:(x,y,cx,cy), paras:[...]}    free text box
          {kind: "pic", rect:(...), image:path, ph:{idx}?, alt:str?}
          {kind: "pagenum", rect:(...)}
        media_files: dict path -> raw bytes cache (optional)
        Returns the new slide part name.
        """
        media_files = media_files if media_files is not None else {}
        self.slide_no += 1
        part = "ppt/slides/slide%d.xml" % self.slide_no
        rels = [("rId1", REL_LAYOUT,
                 "../slideLayouts/" + os.path.basename(layout_part))]
        rid_seq = [1]
        body = []
        sid = 2

        def _rid():
            rid_seq[0] += 1
            return "rId%d" % rid_seq[0]

        for sh in shapes:
            kind = sh["kind"]
            if kind == "ph":
                body.append(_sp_xml(sid, "Placeholder %d" % sid,
                                    sh.get("ph"), sh.get("paras", [])))
                sid += 1
            elif kind == "box":
                body.append(_sp_xml(sid, sh.get("name", "TextBox %d" % sid),
                                    None, sh.get("paras", []),
                                    xfrm=sh["rect"]))
                sid += 1
            elif kind == "pic":
                img = sh["image"]
                ext = os.path.splitext(img)[1].lower().lstrip(".")
                ext = {"jpg": "jpeg"}.get(ext, ext)
                self._add_ctype_default(ext, "image/" + ext)
                self.media_no += 1
                media_part = "ppt/media/image%d.%s" % (self.media_no, ext)
                if img not in media_files:
                    with open(img, "rb") as fh:
                        media_files[img] = fh.read()
                self.parts[media_part] = media_files[img]
                rid = _rid()
                rels.append((rid, REL_IMAGE,
                             "../media/" + os.path.basename(media_part)))
                body.append(_pic_xml(sid, "Picture %d" % sid, rid,
                                     sh["rect"], ph=sh.get("ph"),
                                     alt=sh.get("alt")))
                sid += 1
            elif kind == "pagenum":
                body.append(_pagenum_xml(sid, sh["rect"]))
                sid += 1

        # notes
        if notes_text:
            self._ensure_notes_master()
            self.notes_no += 1
            npart = "ppt/notesSlides/notesSlide%d.xml" % self.notes_no
            paras = "".join(
                '<a:p><a:r><a:rPr lang="zh-CN" dirty="0"/><a:t>%s</a:t>'
                "</a:r></a:p>" % _esc(seg)
                for seg in notes_text.split("\n")) or "<a:p/>"
            self.parts[npart] = (NOTES_TMPL % paras).encode("utf-8")
            nm_target = "../notesMasters/notesMaster1.xml"
            if self.has_notes_master and not self._notes_master_added:
                for n in self.parts:
                    m = re.match(r"ppt/notesMasters/(notesMaster\d+\.xml)$",
                                 n)
                    if m:
                        nm_target = "../notesMasters/" + m.group(1)
                        break
            self.parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels"
                       % self.notes_no] = _rels_xml(
                [("rId1", REL_NOTES_MASTER, nm_target)]).encode("utf-8")
            self._add_ctype_override(npart, CT_NOTES)
            rid = _rid()
            rels.append((rid, REL_NOTES,
                         "../notesSlides/notesSlide%d.xml" % self.notes_no))

        self.parts[part] = (SLIDE_TMPL % "".join(body)).encode("utf-8")
        self.parts["ppt/slides/_rels/slide%d.xml.rels" % self.slide_no] = \
            _rels_xml(rels).encode("utf-8")
        self._add_ctype_override(part, CT_SLIDE)
        rid = self._add_pres_rel(REL_SLIDE, "slides/slide%d.xml"
                                 % self.slide_no)
        self.sldid_no += 1
        sldid = '<p:sldId id="%d" r:id="%s"/>' % (self.sldid_no, rid)
        if "<p:sldIdLst/>" in self.pres:
            self.pres = self.pres.replace("<p:sldIdLst/>",
                                          "<p:sldIdLst>" + sldid +
                                          "</p:sldIdLst>")
        elif "<p:sldIdLst>" in self.pres:
            self.pres = self.pres.replace("</p:sldIdLst>",
                                          sldid + "</p:sldIdLst>")
        else:
            self.pres = self.pres.replace("</p:presentation>",
                                          "<p:sldIdLst>" + sldid +
                                          "</p:sldIdLst></p:presentation>")
        return part

    def save(self, out_path):
        self.parts["ppt/presentation.xml"] = self.pres.encode("utf-8")
        self.parts["ppt/_rels/presentation.xml.rels"] = \
            self.pres_rels.encode("utf-8")
        self.parts["[Content_Types].xml"] = self.ctypes.encode("utf-8")
        d = os.path.dirname(os.path.abspath(out_path))
        if d:
            os.makedirs(d, exist_ok=True)
        tmp = out_path + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, data in self.parts.items():
                zf.writestr(name, data)
        shutil.move(tmp, out_path)
        return out_path
