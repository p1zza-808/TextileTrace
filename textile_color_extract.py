"""
近代蓝色系服饰 —— 色彩提取 / 纹样线稿 / 配色比例 自动填表

用法:
    python textile_color_extract.py                 # 只处理"主体色"为空的行
    python textile_color_extract.py --force         # 全部重新计算并覆盖
    python textile_color_extract.py --rows 6-10     # 只处理指定行

图片来源: 表格"图像"列中 WPS 嵌入图片（=DISPIMG），无需另外准备图片。
输出: 新表格 *_自动填写.xlsx（原表不改动），线稿与色卡保存在 输出/ 目录。
"""
import argparse, io, os, re, shutil, sys, tempfile, zipfile
import xml.etree.ElementTree as ET

import cv2
import numpy as np
from PIL import Image
from sklearn.cluster import KMeans
from skimage.color import rgb2lab, deltaE_ciede2000
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment

SRC = "33副本近代蓝色系服饰数据库(3).xlsx"
OUT_DIR = "输出"
FIRST_ROW = 6
COL = dict(img="D", name="E", main="F", pat_part="G", pat_val="H",
           acc_part="I", acc_val="J", hex="L", line="N", ratio="O")

K = 10                 # 初始聚类数
MERGE_DE = 10.0        # CIEDE2000 小于该值的颜色视为同一色
PATTERN_MIN = 0.03     # ≥3% 为纹样色
ACCENT_MIN = 0.005     # 0.5%~3% 为点缀色

NS = {"etc": "http://www.wps.cn/officeDocument/2017/etCustomData",
      "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
      "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


# ---------------- 读取 WPS 嵌入图片 ----------------
EMPTY_PARTS = {
    "xl/_rels/cellimages.xml.rels":
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>',
    "xl/cellimages.xml":
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<etc:cellImages xmlns:xdr="{NS["xdr"]}" xmlns:r="{NS["r"]}" xmlns:a="{NS["a"]}" '
        f'xmlns:etc="{NS["etc"]}"></etc:cellImages>',
}


def read_part(z, name):
    if name in z.namelist():
        return z.read(name)
    return EMPTY_PARTS[name].encode("utf-8")


def load_cell_images(xlsx):
    z = zipfile.ZipFile(xlsx)
    rels = {r.get("Id"): r.get("Target") for r in
            ET.fromstring(read_part(z, "xl/_rels/cellimages.xml.rels")).iter(REL_NS + "Relationship")}
    out = {}
    for ci in ET.fromstring(read_part(z, "xl/cellimages.xml")).findall("etc:cellImage", NS):
        name = ci.find(".//xdr:cNvPr", NS).get("name")
        rid = ci.find(".//a:blip", NS).get("{%s}embed" % NS["r"])
        out[name] = z.read("xl/" + rels[rid])
    return out


# ---------------- 系统色名（基于 CIE LCh 的色相/明度/彩度命名） ----------------
HUES = [(10, "紫红"), (40, "红"), (65, "橙"), (100, "黄"), (130, "黄绿"), (165, "绿"),
        (190, "青绿"), (220, "青"), (255, "青蓝"), (295, "蓝"), (315, "蓝紫"),
        (340, "紫"), (361, "紫红")]


def color_name(rgb):
    L, a, b = rgb2lab(np.array([[rgb]], np.uint8) / 255.0)[0, 0]
    C = np.hypot(a, b)
    h = np.degrees(np.arctan2(b, a)) % 360
    if C < 6:
        return "白" if L > 90 else "浅灰" if L > 70 else "灰" if L > 45 else "深灰" if L > 22 else "黑"
    hue = next(n for lim, n in HUES if h < lim)
    if hue in ("橙", "红") and L < 45 and C < 45:
        hue = "棕" if hue == "橙" else "褐红"
    light = "极浅" if L > 85 else "浅" if L > 68 else "" if L > 45 else "深" if L > 25 else "暗"
    chroma = "灰" if C < 20 else "鲜" if C > 65 else ""
    if C < 20 and hue in ("棕",):
        chroma = ""
    return f"{light}{chroma}{hue}" or hue


# ---------------- 分割 & 聚类 ----------------
def garment_mask(rgba):
    rgb = rgba[..., :3]
    if rgba.shape[2] == 4 and (rgba[..., 3] < 20).mean() > 0.02:
        m = (rgba[..., 3] > 200).astype(np.uint8) * 255
    else:
        bgr = cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)
        h, w = m_shape = rgb.shape[:2]
        m = np.zeros(m_shape, np.uint8)
        bg, fg = np.zeros((1, 65)), np.zeros((1, 65))
        cv2.grabCut(bgr, m, (5, 5, w - 10, h - 10), bg, fg, 5, cv2.GC_INIT_WITH_RECT)
        m = np.where((m == 1) | (m == 3), 255, 0).astype(np.uint8)
    m = cv2.morphologyEx(m, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    return m


def cluster_colors(rgb, mask):
    px = rgb[mask > 0]
    lab = rgb2lab(px[None].astype(np.float64) / 255.0)[0]
    step = max(1, len(lab) // 150000)
    km = KMeans(K, n_init=4, random_state=0).fit(lab[::step])
    lbl = km.labels_ if step == 1 else km.predict(lab)
    cen = km.cluster_centers_
    counts = np.bincount(lbl, minlength=K)
    order = np.argsort(-counts)
    remap = np.arange(K)
    kept = []
    for i in order:  # 大簇优先, 小簇并入色差最近的大簇
        tgt = next((j for j in kept if deltaE_ciede2000(cen[i], cen[j], kL=2) < MERGE_DE), None)
        if tgt is None:
            kept.append(i)
        else:
            remap[i] = tgt
    lbl = remap[lbl]
    full = np.full(mask.shape, -1, int)
    full[mask > 0] = lbl
    return px, lbl, full


def region_of(sel_map, mask, is_main):
    if is_main:
        return "衣身底色"
    H, W = mask.shape
    ys, xs = np.nonzero(sel_map)
    if len(xs) == 0:
        return ""
    k = max(9, int(min(H, W) * 0.05)) | 1
    inner = cv2.erode(mask, np.ones((k, k), np.uint8))
    edge_ratio = (inner[ys, xs] == 0).mean()
    x0, x1 = np.nonzero(mask.any(0))[0][[0, -1]]
    y0 = np.nonzero(mask.any(1))[0][0]
    rx = (xs - x0) / max(1, x1 - x0)
    ry = (ys - y0) / max(1, H - y0)
    if ((rx < 0.12) | (rx > 0.88)).mean() > 0.5:
        return "袖口/袖缘"
    if (ry < 0.15).mean() > 0.5 and (np.abs(rx - 0.5) < 0.15).mean() > 0.5:
        return "领口"
    if edge_ratio > 0.45:
        return "衣缘镶边"
    return "衣身纹样"


def analyse(rgba):
    rgb = rgba[..., :3]
    mask = garment_mask(rgba)
    px, lbl, full = cluster_colors(rgb, mask)
    total = len(lbl)
    res = []
    for c in np.unique(lbl):
        sel = lbl == c
        share = sel.sum() / total
        r, g, b = (int(v) for v in np.median(px[sel], axis=0))
        res.append(dict(c=c, rgb=(r, g, b), hex=f"#{r:02X}{g:02X}{b:02X}",
                        share=share, name=color_name((r, g, b))))
    res.sort(key=lambda x: -x["share"])
    for i, x in enumerate(res):
        x["role"] = "主色" if i == 0 else "纹样色" if x["share"] >= PATTERN_MIN else \
            "点缀色" if x["share"] >= ACCENT_MIN else None
        x["region"] = region_of(full == x["c"], mask, i == 0) if x["role"] else ""
    res = [x for x in res if x["role"]]
    s = sum(x["share"] for x in res)
    for x in res:
        x["ratio"] = x["share"] / s
    return mask, res, full


# ---------------- 纹样线稿 ----------------
def line_art(rgba, mask):
    rgb = rgba[..., :3]
    scale = 1600 / max(rgb.shape[:2])
    if scale < 1:
        rgb = cv2.resize(rgb, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA)
        mask = cv2.resize(mask, (rgb.shape[1], rgb.shape[0]), interpolation=cv2.INTER_NEAREST)
    smooth = cv2.pyrMeanShiftFiltering(cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR), 10, 25)
    lab = cv2.cvtColor(smooth, cv2.COLOR_BGR2LAB)
    edges = np.zeros(mask.shape, np.uint8)
    for ch, (lo, hi) in zip(cv2.split(lab), [(30, 90), (20, 60), (20, 60)]):
        edges |= cv2.Canny(cv2.GaussianBlur(ch, (3, 3), 0), lo, hi)
    edges[cv2.erode(mask, np.ones((3, 3), np.uint8)) == 0] = 0
    n, cc, stats, _ = cv2.connectedComponentsWithStats(edges, 8)
    keep = np.zeros_like(edges)
    for i in range(1, n):
        if stats[i, cv2.CC_STAT_AREA] >= 12:
            keep[cc == i] = 255
    contour = np.zeros_like(mask)
    cnts, _ = cv2.findContours(mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_NONE)
    cv2.drawContours(contour, cnts, -1, 255, 2)
    return 255 - (keep | contour)


MOTIF_MIN = 0.003      # 单个纹样至少占衣身面积 0.3%
MOTIF_SHAPE = 0.6      # matchShapes 小于该值视为同一种纹样
MOTIF_MAX_TYPES = 8


def motif_sheet(rgba, mask, full, main_c):
    """每种纹样取一个代表，拼成一张线稿图；组合纹样作为整体保留。"""
    art = line_art(rgba, mask)
    H, W = art.shape
    small = lambda m: cv2.resize(m, (W, H), interpolation=cv2.INTER_NEAREST)
    body = small(mask)
    pat = small(((full >= 0) & (full != main_c)).astype(np.uint8) * 255)
    pat[cv2.erode(body, np.ones((5, 5), np.uint8)) == 0] = 0
    pat = cv2.morphologyEx(pat, cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    body_area = max(1, int((body > 0).sum()))
    bx, by, bw, bh = cv2.boundingRect(body)
    k = max(5, int(max(H, W) * 0.012)) | 1
    ell = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (k, k))

    # 镶边/编带：某一颜色连成一片且横贯或纵贯衣身大半
    labels = small(np.where(full >= 0, full, 255).astype(np.uint8))
    trim = np.zeros((H, W), np.uint8)
    for c in np.unique(labels):
        if c in (255, main_c):
            continue
        cm = cv2.morphologyEx(((labels == c) & (pat > 0)).astype(np.uint8) * 255, cv2.MORPH_CLOSE,
                              np.ones((5, 5), np.uint8))
        n, cc, st, _ = cv2.connectedComponentsWithStats(cm, 8)
        for i in range(1, n):
            if st[i, cv2.CC_STAT_WIDTH] > bw * 0.5 or st[i, cv2.CC_STAT_HEIGHT] > bh * 0.5:
                trim[cc == i] = 255
    trim = cv2.dilate(trim, np.ones((5, 5), np.uint8)) & pat
    rest = cv2.morphologyEx(cv2.subtract(pat, trim), cv2.MORPH_OPEN, np.ones((3, 3), np.uint8))
    rest = cv2.morphologyEx(rest, cv2.MORPH_CLOSE, ell)

    cnts = []
    for src in (trim, rest):
        found, _ = cv2.findContours(src, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        cnts += [(c, src) for c in found]
    motifs = []
    for c, src in cnts:
        area = cv2.contourArea(c)
        if area < body_area * MOTIF_MIN:
            continue
        x, y, w, h = cv2.boundingRect(c)
        own = np.zeros((H, W), np.uint8)
        cv2.drawContours(own, [c], -1, 255, -1)
        own &= src
        big = w > bw * 0.5 or h > bh * 0.5
        is_trim = src is trim or (big and (own > 0).sum() / max(1, w * h) < 0.35)
        if big:
            dist = cv2.distanceTransform(own, cv2.DIST_L2, 5)
            cy, cx = np.unravel_index(np.argmax(dist), dist.shape)
            s = int(np.clip(dist.max() * 8, min(bw, bh) * 0.12, min(bw, bh) * 0.35))
            x, y, w, h = max(0, cx - s // 2), max(0, cy - s // 2), s, s
        _, (rw, rh), _ = cv2.minAreaRect(c)
        motifs.append(dict(cnt=c, area=area, box=(x, y, w, h), trim=is_trim,
                           elong=max(rw, rh) / max(1, min(rw, rh)),
                           own=cv2.dilate(own, np.ones((5, 5), np.uint8))))

    def same(a, b):
        if a["trim"] or b["trim"]:
            return a["trim"] and b["trim"]
        if not 0.5 < a["area"] / b["area"] < 2:
            return False
        if min(a["elong"], b["elong"]) > 3:
            return abs(a["elong"] - b["elong"]) / max(a["elong"], b["elong"]) < 0.35
        return cv2.matchShapes(a["cnt"], b["cnt"], cv2.CONTOURS_MATCH_I1, 0) < MOTIF_SHAPE

    groups = []
    for m in sorted(motifs, key=lambda m: -m["area"]):
        for g in groups:
            if same(m, g[0]):
                g.append(m)
                break
        else:
            groups.append([m])
    groups.sort(key=lambda g: -sum(m["area"] for m in g))
    groups = groups[:MOTIF_MAX_TYPES]
    if not groups:
        return art, 0

    th = 260
    tiles = []
    for g in groups:
        x, y, w, h = g[0]["box"]
        p = int(max(w, h) * 0.08) + 4
        only = np.where(g[0]["own"] > 0, art, 255).astype(np.uint8)
        crop = only[max(0, y - p):y + h + p, max(0, x - p):x + w + p]
        s = min(th / crop.shape[0], 2.0)
        crop = cv2.resize(crop, (max(1, int(crop.shape[1] * s)), max(1, int(crop.shape[0] * s))),
                          interpolation=cv2.INTER_AREA if s < 1 else cv2.INTER_NEAREST)
        pt = th - crop.shape[0]
        crop = cv2.copyMakeBorder(crop, pt // 2, pt - pt // 2, 8, 8, cv2.BORDER_CONSTANT, value=255)
        tiles.append(cv2.copyMakeBorder(crop, 2, 2, 2, 2, cv2.BORDER_CONSTANT, value=180))
    gap = np.full((th + 4, 24), 255, np.uint8)
    row = [tiles[0]]
    for t in tiles[1:]:
        row += [gap, t]
    return np.hstack(row), len(groups)


def swatch(res, path):
    w, h = 900, 120
    img = np.full((h, w, 3), 255, np.uint8)
    x = 0
    for c in res:
        dx = max(1, round(c["ratio"] * w))
        img[:, x:x + dx] = c["rgb"]
        x += dx
    Image.fromarray(img).save(path)


# ---------------- 写表 ----------------
def merged_height(ws, coord):
    for rng in ws.merged_cells.ranges:
        if coord in rng:
            return sum((ws.row_dimensions[r].height or 15) for r in range(rng.min_row, rng.max_row + 1))
    return ws.row_dimensions[ws[coord].row].height or 15


def fmt_rgb(c):
    return f"{c['name']}（{c['rgb'][0]}，{c['rgb'][1]}，{c['rgb'][2]}）"


def write_row(ws, r, res, line_path):
    main = [c for c in res if c["role"] == "主色"]
    pat = [c for c in res if c["role"] == "纹样色"]
    acc = [c for c in res if c["role"] == "点缀色"]
    ws[f"{COL['main']}{r}"] = "、".join(map(fmt_rgb, main))
    ws[f"{COL['pat_part']}{r}"] = "\n".join(c["region"] for c in pat)
    ws[f"{COL['pat_val']}{r}"] = "\n".join(map(fmt_rgb, pat))
    ws[f"{COL['acc_part']}{r}"] = "\n".join(c["region"] for c in acc)
    ws[f"{COL['acc_val']}{r}"] = "\n".join(map(fmt_rgb, acc))
    ws[f"{COL['hex']}{r}"] = "、".join(f"{c['name']}:{c['hex']}" for c in res)
    ws[f"{COL['ratio']}{r}"] = "、".join(f"{c['name']} {c['ratio'] * 100:.1f}%" for c in res)
    for k in ("main", "pat_part", "pat_val", "acc_part", "acc_val", "hex", "ratio"):
        cell = ws[f"{COL[k]}{r}"]
        cell.alignment = Alignment(wrap_text=True, vertical="center",
                                   horizontal=cell.alignment.horizontal)
    coord = f"{COL['line']}{r}"
    def at_cell(im):
        a = im.anchor
        if isinstance(a, str):
            return a == coord
        return a._from.row == r - 1 and a._from.col == 13
    ws._images = [im for im in ws._images if not at_cell(im)]
    xi = XLImage(line_path)
    hpx = max(60, merged_height(ws, coord) * 96 / 72 - 6)
    s = hpx / xi.height
    xi.height, xi.width = xi.height * s, xi.width * s
    ws.add_image(xi, coord)


def restore_cell_images(src, dst, extra=None):
    """openpyxl 不识别 WPS 单元格图片，保存后把相关部件放回去。"""
    zs = zipfile.ZipFile(src)
    tmp = dst + ".tmp"
    with zipfile.ZipFile(dst) as zd, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
        names = set(zd.namelist())
        rels = read_part(zs, "xl/_rels/cellimages.xml.rels").decode("utf-8")
        media = re.findall(r'Target="media/([^"]+)"', rels)
        for m in set(media):
            rels = rels.replace(f'Target="media/{m}"', f'Target="media/cellimg_{m}"')
        exts = {m.rsplit(".", 1)[-1].lower() for m in media}
        if extra:
            exts.add("png")
        for n in zd.namelist():
            data = zd.read(n)
            if n == "[Content_Types].xml":
                t = data.decode("utf-8")
                if "/xl/cellimages.xml" not in t:
                    t = t.replace("</Types>", '<Override PartName="/xl/cellimages.xml" '
                                  'ContentType="application/vnd.wps-officedocument.cellimage+xml"/></Types>')
                for e in exts:
                    if f'Extension="{e}"' not in t:
                        ct = "image/jpeg" if e in ("jpg", "jpeg") else f"image/{e}"
                        t = t.replace("<Types ", "<Types ", 1).replace(
                            "<Default ", f'<Default Extension="{e}" ContentType="{ct}"/><Default ', 1)
                data = t.encode("utf-8")
            elif n == "xl/_rels/workbook.xml.rels":
                t = data.decode("utf-8")
                if "cellimages.xml" not in t:
                    t = t.replace("</Relationships>", '<Relationship Id="rIdCellImg" '
                                  'Type="http://www.wps.cn/officeDocument/2020/cellImage" '
                                  'Target="cellimages.xml"/></Relationships>')
                data = t.encode("utf-8")
            if n == "xl/worksheets/sheet1.xml":
                continue
            zo.writestr(n, data)
        sheet = zd.read("xl/worksheets/sheet1.xml").decode("utf-8")
        sheet = re.sub(
            r'<c r="([A-Z]+\d+)"([^>]*?)><f>_xlfn\.DISPIMG\(("|&quot;)(ID_[0-9A-Fa-f]+)\3,1\)</f><v\s*/?>(</v>)?</c>',
            lambda m: f'<c r="{m.group(1)}"{re.sub(r" t=\"[^\"]*\"", "", m.group(2))} t="str">'
                      f'<f>_xlfn.DISPIMG(&quot;{m.group(4)}&quot;,1)</f>'
                      f'<v>=DISPIMG(&quot;{m.group(4)}&quot;,1)</v></c>', sheet)
        zo.writestr("xl/worksheets/sheet1.xml", sheet)

        cimg = read_part(zs, "xl/cellimages.xml").decode("utf-8")
        ids = [int(x) for x in re.findall(r'cNvPr id="(\d+)"', cimg)] or [0]
        for i, e in enumerate(extra or []):
            rid, fn = f"rIdNew{i + 1}", f"cellimg_new_{e['id']}.png"
            cimg = cimg.replace("</etc:cellImages>", (
                f'<etc:cellImage><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{max(ids) + i + 1}" '
                f'name="{e["id"]}" descr="{e["descr"]}"/><xdr:cNvPicPr/></xdr:nvPicPr>'
                f'<xdr:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
                f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{e["cx"]}" cy="{e["cy"]}"/></a:xfrm>'
                f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></etc:cellImage>'
                f'</etc:cellImages>'))
            rels = rels.replace("</Relationships>", (
                f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                f'relationships/image" Target="media/{fn}"/></Relationships>'))
            zo.writestr(f"xl/media/{fn}", e["png"])
        zo.writestr("xl/cellimages.xml", cimg)
        zo.writestr("xl/_rels/cellimages.xml.rels", rels)
        for m in set(media):
            if f"xl/media/cellimg_{m}" not in names:
                zo.writestr(f"xl/media/cellimg_{m}", zs.read(f"xl/media/{m}"))
    os.replace(tmp, dst)


# ---------------- 原图导入：抠图 + 匹配行 ----------------
IMG_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")
PERIODS = ["清末民初", "晚清", "清末", "清代", "清光绪", "清道光", "民国时期", "民国", "近代", "20c"]


def norm(s):
    s = re.sub(r"\s+", "", str(s))
    for p in PERIODS:
        s = s.replace(p, "")
    return re.sub(r"(去版|去底|抠图|去)$", "", s)


def crop_caption(rgb):
    hsv = cv2.cvtColor(rgb, cv2.COLOR_RGB2HSV)
    h = rgb.shape[0]
    colorful = (hsv[..., 1] > 40).mean(axis=1)
    cut = h
    for y in range(h - 1, int(h * 0.6), -1):
        if colorful[y] > 0.02:
            break
        cut = y
    return rgb[:cut] if h - cut > h * 0.04 else rgb


_REMBG = None


def solid_bg_mask(rgb, thr=6.0):
    """纯色/渐变背景：从图像边缘泛洪，去掉与边缘背景色差小于 thr 的连通区域。"""
    scale = min(1.0, 1200 / max(rgb.shape[:2]))
    small = cv2.resize(rgb, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA) if scale < 1 else rgb
    lab = rgb2lab(cv2.GaussianBlur(small, (5, 5), 0) / 255.0)
    b = 4
    border = np.concatenate([lab[:b].reshape(-1, 3), lab[-b:].reshape(-1, 3),
                             lab[:, :b].reshape(-1, 3), lab[:, -b:].reshape(-1, 3)])
    if np.median(np.linalg.norm(border - np.median(border, 0), axis=1)) > 4:
        return None
    h, w = lab.shape[:2]
    bg_ref = np.median(border, 0)
    rows = np.linspace(0, 1, h)[:, None]
    top, bot = np.median(lab[:b].reshape(-1, 3), 0), np.median(lab[-b:].reshape(-1, 3), 0)
    grad_bg = top[None, None] * (1 - rows[..., None]) + bot[None, None] * rows[..., None]
    d = np.minimum(np.linalg.norm(lab - grad_bg, axis=2), np.linalg.norm(lab - bg_ref, axis=2))
    d_ab = np.linalg.norm(lab[..., 1:] - bg_ref[1:], axis=2)
    shadow = (d_ab < 4) & (lab[..., 0] > bg_ref[0] - 20) & (lab[..., 0] < bg_ref[0] + 3)
    near = ((d < thr) | shadow).astype(np.uint8)
    n, cc = cv2.connectedComponents(near, connectivity=4)
    edge_ids = set(np.unique(np.concatenate([cc[0], cc[-1], cc[:, 0], cc[:, -1]]))) - {0}
    bgm = np.isin(cc, list(edge_ids)) & (near > 0)
    fg = (~bgm).astype(np.uint8) * 255
    fg = cv2.morphologyEx(fg, cv2.MORPH_OPEN, np.ones((5, 5), np.uint8))
    n, cc, st, _ = cv2.connectedComponentsWithStats(fg, 8)
    if n <= 1:
        return None
    big = 1 + np.argmax(st[1:, cv2.CC_STAT_AREA])
    fg = np.where(cc == big, 255, 0).astype(np.uint8)
    if fg.mean() / 255 < 0.1:
        return None
    if scale < 1:
        fg = cv2.resize(fg, (rgb.shape[1], rgb.shape[0]), interpolation=cv2.INTER_LINEAR)
        fg = np.where(fg > 127, 255, 0).astype(np.uint8)
    return fg


def cutout(path):
    global _REMBG
    img = Image.open(path)
    if img.mode in ("RGBA", "LA", "P") and (np.array(img.convert("RGBA"))[..., 3] < 20).mean() > 0.02:
        rgba = np.array(img.convert("RGBA"))
    else:
        rgb = crop_caption(np.array(img.convert("RGB")))
        m = solid_bg_mask(rgb)
        if m is not None:
            rgba = np.dstack([rgb, m])
        else:
            try:
                from rembg import remove, new_session
                _REMBG = _REMBG or new_session("isnet-general-use")
                rgba = np.array(remove(Image.fromarray(rgb), session=_REMBG, post_process_mask=True))
            except Exception as e:
                print(f"  rembg 不可用({e})，改用 GrabCut")
                m = garment_mask(np.dstack([rgb, np.full(rgb.shape[:2], 255, np.uint8)]))
                rgba = np.dstack([rgb, m])
    a = rgba[..., 3]
    ys, xs = np.nonzero(a > 20)
    pad = 10
    rgba = rgba[max(0, ys.min() - pad):ys.max() + pad, max(0, xs.min() - pad):xs.max() + pad]
    return rgba


def find_row(ws, name):
    import difflib
    rows = {}
    for r in range(FIRST_ROW, ws.max_row + 1):
        v = ws[f"{COL['name']}{r}"].value
        if v:
            rows[norm(v)] = r
    key = norm(name)
    for k, r in rows.items():
        if key and (key in k or k in key):
            return r
    m = difflib.get_close_matches(key, rows, n=1, cutoff=0.75)
    return rows[m[0]] if m else None


def last_data_row(ws):
    last = FIRST_ROW - 1
    for row in ws.iter_rows(min_row=FIRST_ROW, min_col=2, max_col=15):
        if any(c.value not in (None, "") for c in row):
            last = row[0].row
    for rng in ws.merged_cells.ranges:
        if rng.min_col == 2 and rng.min_row <= last <= rng.max_row:
            last = rng.max_row
    return last


def first_blank_row(ws):
    for r in range(FIRST_ROW, ws.max_row + 1):
        if ws[f"B{r}"].value in (None, ""):
            continue
        if all(ws.cell(r, c).value in (None, "") for c in range(3, 16)):
            return r
    return None


def import_folder(ws, folder, images, replace):
    import uuid
    extra = []
    files, best = [], {}
    for dp, _, fs in os.walk(folder):
        if "__MACOSX" in dp or OUT_DIR in dp:
            continue
        for f in sorted(fs):
            if f.startswith("._") or not f.lower().endswith(IMG_EXTS):
                continue
            stem = os.path.splitext(f)[0]
            r = find_row(ws, stem)
            files.append((dp, f, stem, r))
            if r and len(stem) > len(best.get(r, "")):
                best[r] = stem
    for dp, f, stem, r in files:
            path = os.path.join(dp, f)
            if r and best[r] != stem:
                print(f"[重复] {f} 与 {best[r]} 都匹配第{r}行，使用名称更完整的后者")
                continue
            if r and ws[f"{COL['img']}{r}"].value and not replace:
                print(f"[已有图片] {f} -> 第{r}行，跳过（--replace-img 可替换）")
                continue
            rgba = cutout(path)
            buf = io.BytesIO()
            Image.fromarray(rgba).save(buf, "PNG")
            os.makedirs(os.path.join(OUT_DIR, "抠图"), exist_ok=True)
            Image.fromarray(rgba).save(os.path.join(OUT_DIR, "抠图", stem + ".png"))
            if r is None:
                r = first_blank_row(ws)
                if r is None:
                    r = last_data_row(ws) + 1
                    nums = [c.value for c in ws["B"][FIRST_ROW - 1:] if isinstance(c.value, (int, float))]
                    ws[f"B{r}"] = int(max(nums or [0])) + 1
                ws[f"C{r}"] = os.path.basename(os.path.normpath(dp))
                ws[f"{COL['name']}{r}"] = norm(stem)
                period = next((p for p in PERIODS if p in stem), None)
                if period:
                    ws[f"K{r}"] = period
                print(f"[新增行] {f} -> 第{r}行")
            else:
                print(f"[填入图片] {f} -> 第{r}行")
            ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, 120)
            iid = "ID_" + uuid.uuid4().hex.upper()
            ws[f"{COL['img']}{r}"] = f'=_xlfn.DISPIMG("{iid}",1)'
            h, w = rgba.shape[:2]
            emu = 9525 * 4
            extra.append(dict(id=iid, png=buf.getvalue(), descr=stem, cx=w * emu, cy=h * emu))
            images[iid] = buf.getvalue()
    return extra


def cell_box_px(ws, coord):
    from openpyxl.utils import column_index_from_string, get_column_letter
    rng = next((m for m in ws.merged_cells.ranges if coord in m), None)
    c0 = ws[coord]
    r0, r1 = (rng.min_row, rng.max_row) if rng else (c0.row, c0.row)
    k0, k1 = (rng.min_col, rng.max_col) if rng else (c0.column, c0.column)
    h = sum((ws.row_dimensions[r].height or 15) for r in range(r0, r1 + 1)) * 96 / 72
    w = sum((ws.column_dimensions[get_column_letter(k)].width or 8.43) for k in range(k0, k1 + 1)) * 7 + 5
    return w, h


def place_float_images(ws, images):
    os.makedirs(os.path.join(OUT_DIR, "图像"), exist_ok=True)
    col_idx = ord(COL["img"]) - 64
    rows = {r for r in range(FIRST_ROW, ws.max_row + 1)
            if "DISPIMG" in str(ws[f"{COL['img']}{r}"].value or "")}
    ws._images = [im for im in ws._images
                  if isinstance(im.anchor, str) or im.anchor._from.col != col_idx - 1
                  or im.anchor._from.row + 1 not in rows]
    n = 0
    for r in range(FIRST_ROW, ws.max_row + 1):
        coord = f"{COL['img']}{r}"
        m = re.search(r'DISPIMG\("([^"]+)"', str(ws[coord].value or ""))
        if not m or m.group(1) not in images:
            continue
        p = os.path.join(OUT_DIR, "图像", f"{r:03d}.png")
        Image.open(io.BytesIO(images[m.group(1)])).save(p)
        xi = XLImage(p)
        bw, bh = cell_box_px(ws, coord)
        s = min((bw - 8) / xi.width, (bh - 8) / xi.height)
        xi.width, xi.height = xi.width * s, xi.height * s
        ws.add_image(xi, coord)
        ws[coord].value = None
        n += 1
    return n


def parse_rows(s):
    out = set()
    for part in s.split(","):
        a, _, b = part.partition("-")
        out.update(range(int(a), int(b or a) + 1))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", default="auto", help="默认在上次的 _自动填写.xlsx 上继续累加")
    ap.add_argument("--out")
    ap.add_argument("--force", action="store_true")
    ap.add_argument("--rows")
    ap.add_argument("--import", dest="import_dir", help="原图文件夹：自动抠图并填入图像列")
    ap.add_argument("--replace-img", action="store_true", help="已有图片的行也用新抠图替换")
    ap.add_argument("--keep-dispimg", action="store_true", help="图像列保留 WPS 单元格图片，不转浮动图片")
    args = ap.parse_args()
    out_xlsx = args.out or os.path.splitext(SRC if args.src == "auto" else args.src)[0] + "_自动填写.xlsx"
    if args.src == "auto":
        args.src = out_xlsx if os.path.exists(out_xlsx) else SRC
    if os.path.abspath(args.src) == os.path.abspath(out_xlsx):
        bak = os.path.splitext(out_xlsx)[0] + "_上次备份.xlsx"
        shutil.copy2(out_xlsx, bak)
        args.src = bak
    os.makedirs(os.path.join(OUT_DIR, "线稿"), exist_ok=True)
    os.makedirs(os.path.join(OUT_DIR, "色卡"), exist_ok=True)

    images = load_cell_images(args.src)
    wb = load_workbook(args.src)
    ws = wb.worksheets[0]
    only = parse_rows(args.rows) if args.rows else None
    extra = import_folder(ws, args.import_dir, images, args.replace_img) if args.import_dir else []
    new_ids = {e["id"] for e in extra}
    done = 0
    if not any("DISPIMG" in str(ws[f"{COL['img']}{r}"].value or "") for r in range(FIRST_ROW, ws.max_row + 1)) \
            and not extra:
        print("没有需要处理的新图片。")
    for r in range(FIRST_ROW, ws.max_row + 1):
        f = ws[f"{COL['img']}{r}"].value
        m = re.search(r'DISPIMG\("([^"]+)"', str(f or ""))
        if not m or (only and r not in only):
            continue
        if ws[f"{COL['main']}{r}"].value and not args.force and m.group(1) not in new_ids:
            continue
        name = str(ws[f"{COL['name']}{r}"].value or f"row{r}").strip()
        data = images.get(m.group(1))
        if data is None:
            print(f"[跳过] 第{r}行 {name}: 找不到嵌入图片")
            continue
        try:
            rgba = np.array(Image.open(io.BytesIO(data)).convert("RGBA"))
            mask, res, full = analyse(rgba)
            safe = re.sub(r'[\\/:*?"<>|\s]', "_", name)[:60]
            lp = os.path.join(OUT_DIR, "线稿", f"{r:03d}_{safe}.png")
            sheet, n_types = motif_sheet(rgba, mask, full, res[0]["c"])
            Image.fromarray(sheet).save(lp)
            Image.fromarray(line_art(rgba, mask)).save(os.path.join(OUT_DIR, "线稿", f"{r:03d}_{safe}_全图.png"))
            print(f"  纹样代表 {n_types} 种")
            swatch(res, os.path.join(OUT_DIR, "色卡", f"{r:03d}_{safe}.png"))
            write_row(ws, r, res, lp)
            done += 1
            print(f"[完成] 第{r}行 {name}: " +
                  "  ".join(f"{c['role']}:{c['name']}{c['hex']}({c['ratio'] * 100:.1f}%,{c['region']})" for c in res))
        except Exception as e:
            print(f"[失败] 第{r}行 {name}: {e}")
    if not args.keep_dispimg:
        n = place_float_images(ws, images)
        print(f"图像列已改为浮动图片 {n} 张（兼容 Excel / WPS）")
    wb.save(out_xlsx)
    restore_cell_images(args.src, out_xlsx, extra)
    print(f"\n共处理 {done} 件，已保存到 {out_xlsx}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    main()

