import os
import random
import sys

import fitz
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import pdf_tools  # noqa: E402


def make_pdf(path, n, landscape=(), password=None, toc=None, image=False):
    doc = fitz.open()
    img = None
    if image:
        pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 400, 400), False)
        pix.set_rect(pix.irect, (200, 100, 50))
        img = pix.tobytes("png")
    for i in range(n):
        w, h = (842, 595) if i in landscape else (595, 842)
        page = doc.new_page(width=w, height=h)
        page.insert_text((72, 100), f"Page {i + 1}", fontsize=30)
        if img:
            page.insert_image(fitz.Rect(50, 150, 300, 400), stream=img)
    if toc:
        doc.set_toc(toc)
    opts = dict(garbage=4, deflate=True)
    if password:
        opts.update(encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=password, owner_pw=password)
    doc.save(str(path), **opts)
    doc.close()
    return str(path)


def pages_of(src, *indices, rotation=0):
    return [{"src": src, "orig_idx": i, "rotation": rotation} for i in indices]


def texts(path, password=None):
    doc = fitz.open(path)
    if password:
        doc.authenticate(password)
    result = [(pg.get_text().strip(), pg.rotation) for pg in doc]
    doc.close()
    return result


@pytest.fixture
def api(tmp_path, monkeypatch):
    # Keep settings out of the real user profile
    monkeypatch.setenv("APPDATA", str(tmp_path / "appdata"))
    return pdf_tools.API()


# ── helpers ──────────────────────────────────────────────────────────────────

def blank(width=595, height=842, rotation=0):
    return {"blank": True, "width": width, "height": height, "rotation": rotation}


def test_page_runs_groups_consecutive_pages():
    pages = (pages_of("a", 0, 1, 2, 5) + pages_of("b", 0) + [blank(100, 200)]
             + pages_of("a", 6, 3))
    assert pdf_tools._page_runs(pages) == [
        ["a", 0, 2], ["a", 5, 5], ["b", 0, 0], [None, 100, 200], ["a", 6, 6], ["a", 3, 3],
    ]


# ── opening ──────────────────────────────────────────────────────────────────

def test_open_returns_sizes_and_thumbnails(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3, landscape={1})
    res = api.open_pdf_for_editor(src)
    assert res["ok"]
    assert res["sizes"][0] == [595, 842]
    assert res["sizes"][1] == [842, 595]
    thumbs = api.get_thumbnails(src, 1, 10)
    assert thumbs["ok"] and len(thumbs["thumbs"]) == 2
    assert thumbs["thumbs"][0].startswith("data:image/jpeg;base64,")


def test_open_missing_file(api, tmp_path):
    assert not api.open_pdf_for_editor(str(tmp_path / "nope.pdf"))["ok"]


def test_open_encrypted_source(api, tmp_path):
    src = make_pdf(tmp_path / "locked.pdf", 2, password="abc")
    assert api.open_pdf_for_editor(src)["need_password"]
    wrong = api.open_pdf_for_editor(src, "x")
    assert wrong["need_password"] and not wrong["ok"]
    assert api.open_pdf_for_editor(src, "abc")["ok"]
    # password is remembered for thumbnails, preview and saving
    assert api.get_thumbnails(src, 0, 2)["ok"]
    assert api.get_preview(src, 1)["ok"]
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf(pages_of(src, 1, 0), out)["ok"]
    assert texts(out) == [("Page 2", 0), ("Page 1", 0)]


# ── saving ───────────────────────────────────────────────────────────────────

def test_save_reorders_rotates_and_merges(api, tmp_path):
    a = make_pdf(tmp_path / "a.pdf", 3)
    b = make_pdf(tmp_path / "b.pdf", 2)
    pages = pages_of(a, 2) + pages_of(b, 1, rotation=90) + pages_of(a, 0, rotation=270)
    out = str(tmp_path / "out.pdf")
    res = api.save_edited_pdf(pages, out)
    assert res["ok"] and res["path"] == out
    assert texts(out) == [("Page 3", 0), ("Page 2", 90), ("Page 1", 270)]


def test_save_with_blank_pages(api, tmp_path):
    toc = [[1, "One", 1], [1, "Two", 2]]
    src = make_pdf(tmp_path / "a.pdf", 2, toc=toc)
    out = str(tmp_path / "out.pdf")
    pages = [blank(842, 595)] + pages_of(src, 0) + [blank(rotation=90)] + pages_of(src, 1)
    assert api.save_edited_pdf(pages, out)["ok"]
    doc = fitz.open(out)
    assert [(pg.rect.width, pg.rect.height, pg.rotation) for pg in doc] == [
        (842, 595, 0), (595, 842, 0), (842, 595, 90), (595, 842, 0)]
    assert doc[0].get_text() == "" and doc[1].get_text().strip() == "Page 1"
    assert doc.get_toc() == [[1, "One", 2], [1, "Two", 4]]
    doc.close()
    # a document made of blank pages only
    assert api.save_edited_pdf([blank()], str(tmp_path / "b.pdf"))["ok"]


def test_save_does_not_bloat_shared_resources(api, tmp_path):
    src = make_pdf(tmp_path / "img.pdf", 20, image=True)
    out = str(tmp_path / "out.pdf")
    api.save_edited_pdf(pages_of(src, *range(20)), out)
    assert os.path.getsize(out) < os.path.getsize(src) * 1.2


def test_save_remaps_bookmarks(api, tmp_path):
    toc = [[1, "Intro", 1], [1, "Part A", 2], [2, "A.1", 3], [1, "Part B", 4]]
    src = make_pdf(tmp_path / "toc.pdf", 4, toc=toc)
    out = str(tmp_path / "out.pdf")
    # drop page 2 (Part A) and move page 4 to the front
    api.save_edited_pdf(pages_of(src, 3, 0, 2), out)
    doc = fitz.open(out)
    # "A.1" lost its parent, so it is promoted to keep the outline valid
    assert doc.get_toc() == [[1, "Intro", 2], [2, "A.1", 3], [1, "Part B", 1]]
    doc.close()


def test_save_duplicate_pages_keeps_first_bookmark(api, tmp_path):
    src = make_pdf(tmp_path / "dup.pdf", 3, toc=[[1, "Two", 2]])
    out = str(tmp_path / "out.pdf")
    api.save_edited_pdf(pages_of(src, 0, 1, 1, 2), out)
    doc = fitz.open(out)
    assert len(doc) == 4
    assert [doc[i].get_text().strip() for i in range(4)] == ["Page 1", "Page 2", "Page 2", "Page 3"]
    assert doc.get_toc() == [[1, "Two", 2]]
    doc.close()


def test_compress_downsamples_images(api, tmp_path):
    # a noisy (poorly compressible) 1500px image shown at ~3 inches -> ~500 DPI
    doc = fitz.open()
    page = doc.new_page()
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 1500, 1500), False)
    pix.set_rect(pix.irect, (255, 255, 255))
    rnd = random.Random(1)
    for _ in range(40000):
        pix.set_pixel(rnd.randrange(1500), rnd.randrange(1500), (rnd.randrange(256), 0, 0))
    page.insert_image(fitz.Rect(50, 50, 266, 266), pixmap=pix)
    src = str(tmp_path / "photo.pdf")
    doc.save(src)
    plain, small = str(tmp_path / "plain.pdf"), str(tmp_path / "small.pdf")
    api.save_edited_pdf(pages_of(src, 0), plain)
    api.save_edited_pdf(pages_of(src, 0), small, {"compress": "high"})
    assert os.path.getsize(small) < os.path.getsize(plain) / 3


def test_save_encrypted_restricts_copying(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 2)
    out = str(tmp_path / "enc.pdf")
    assert api.save_edited_pdf(pages_of(src, 0, 1), out, {"password": "pw"})["ok"]
    doc = fitz.open(out)
    assert doc.needs_pass
    assert doc.authenticate("pw") == 2          # user level, not owner
    assert not doc.permissions & fitz.PDF_PERM_COPY
    assert doc.permissions & fitz.PDF_PERM_PRINT
    doc.close()
    # the app can reopen its own encrypted output without asking again
    assert api.open_pdf_for_editor(out)["ok"]


def test_save_over_source(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3)
    api.open_pdf_for_editor(src)
    api.get_thumbnails(src, 0, 3)               # keeps the source open
    assert api.save_edited_pdf(pages_of(src, 2, 1), src)["ok"]
    assert texts(src) == [("Page 3", 0), ("Page 2", 0)]


def test_save_nothing(api):
    assert not api.save_edited_pdf([], "x.pdf")["ok"]


# ── output path ──────────────────────────────────────────────────────────────

def test_check_output(api, tmp_path):
    res = api.check_output(str(tmp_path / "result"))
    assert res["ok"] and res["path"] == str(tmp_path / "result.pdf") and not res["exists"]
    make_pdf(tmp_path / "result.pdf", 1)
    assert api.check_output(str(tmp_path / "result.pdf"))["exists"]
    assert not api.check_output(str(tmp_path / "missing" / "x.pdf"))["ok"]


# ── settings ─────────────────────────────────────────────────────────────────

def test_settings_persist(api, tmp_path):
    assert api.get_zoom() == 100
    api.apply_zoom(130)
    api._remember_dir(str(tmp_path / "a.pdf"))
    again = pdf_tools.API()
    assert again.get_zoom() == 130
    assert again._last_dir() == str(tmp_path)


def test_corrupt_settings_fall_back(api):
    os.makedirs(os.path.dirname(pdf_tools._settings_path()), exist_ok=True)
    with open(pdf_tools._settings_path(), "w") as f:
        f.write("{not json")
    assert pdf_tools.API().get_zoom() == 100


# ── overlays (watermark / page numbers) ──────────────────────────────────────

def _render_gray(page):
    return page.get_pixmap(matrix=fitz.Matrix(0.5, 0.5), colorspace=fitz.csGRAY)


def _same_as_upright(stamp, rotation):
    """Stamp a rotated page and an unrotated page of the displayed size the
    same way; rendered, they must look identical."""
    rotated = fitz.open().new_page(width=595, height=842)
    rotated.set_rotation(rotation)
    upright = fitz.open().new_page(width=rotated.rect.width, height=rotated.rect.height)
    stamp(rotated)
    stamp(upright)
    a, b = _render_gray(rotated), _render_gray(upright)
    assert (a.width, a.height) == (b.width, b.height)
    return sum(abs(x - y) for x, y in zip(a.samples, b.samples)) / len(a.samples) < 0.05


@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
def test_stamp_text_follows_page_rotation(rotation):
    def stamp(page):
        w, h = page.rect.width, page.rect.height
        pdf_tools._stamp_text(page, "Bottom 12", 30, (w / 2, h - 40))
        pdf_tools._stamp_text(page, "R", 30, (w - 40, 40), align="right")
        pdf_tools._stamp_text(page, "DRAFT", 80, (w / 2, h / 2), angle=40)
    assert _same_as_upright(stamp, rotation)


def test_watermark(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3)
    out = str(tmp_path / "wm.pdf")
    wm = {"text": "機密 DRAFT", "size": "large", "opacity": 0.3, "diagonal": True}
    assert api.save_edited_pdf(pages_of(src, 0, 1) + pages_of(src, 2, rotation=90), out,
                               {"watermark": wm})["ok"]
    doc = fitz.open(out)
    assert all("機密 DRAFT" in pg.get_text() for pg in doc)
    doc.close()
    # the CJK font is subset, not embedded whole (~3.5 MB)
    assert os.path.getsize(out) < 200_000
    assert _same_as_upright(lambda pg: pdf_tools._add_watermark(pg, wm), 90)


def test_page_numbers(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 4)
    out = str(tmp_path / "pn.pdf")
    spec = {"format": "第 {n} 頁，共 {total} 頁", "position": "bottom-right",
            "start": 1, "skip_first": True}
    pages = pages_of(src, 0, 1) + pages_of(src, 2, rotation=90) + pages_of(src, 3)
    assert api.save_edited_pdf(pages, out, {"page_numbers": spec})["ok"]
    doc = fitz.open(out)
    assert "第" not in doc[0].get_text()            # cover skipped
    assert "第 1 頁，共 3 頁" in doc[1].get_text()
    assert "第 3 頁，共 3 頁" in doc[3].get_text()
    # on the rotated page the number still sits at the displayed bottom-right
    words = doc[2].get_text("words")
    num = fitz.Rect(words[-1][:4]) * doc[2].rotation_matrix
    assert num.x1 > doc[2].rect.width * 0.8 and num.y1 > doc[2].rect.height * 0.9
    doc.close()


@pytest.mark.parametrize("rotation", [90, 270])
def test_page_number_follows_rotation(rotation):
    assert _same_as_upright(lambda pg: pdf_tools._add_page_number(pg, "12 / 30", "bottom-right"), rotation)


# ── images ───────────────────────────────────────────────────────────────────

def test_open_image_converts_to_pdf(api, tmp_path):
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 400, 300), False)
    pix.set_rect(pix.irect, (30, 120, 200))
    img = str(tmp_path / "photo.png")
    pix.save(img)
    res = api.open_pdf_for_editor(img)
    assert res["ok"] and res["name"] == "photo.png"
    assert res["path"].endswith(".pdf") and res["path"] != img
    assert res["sizes"] == [[300, 225]]          # 400x300 px at 96 DPI
    assert api.get_thumbnails(res["path"], 0, 1)["ok"]
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf(pages_of(res["path"], 0, rotation=90), out)["ok"]
    doc = fitz.open(out)
    assert len(doc) == 1 and doc[0].get_images()
    doc.close()


def test_open_broken_image(api, tmp_path):
    bad = tmp_path / "broken.jpg"
    bad.write_bytes(b"not an image")
    assert not api.open_pdf_for_editor(str(bad))["ok"]


def test_export_images(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3, landscape={2})
    out_dir = tmp_path / "imgs"
    out_dir.mkdir()
    pages = pages_of(src, 0) + [blank(200, 100)] + pages_of(src, 2, rotation=90)
    res = api.export_images(pages, str(out_dir), "png", 72, {"page_numbers": {}}, "my/doc")
    assert res["ok"] and res["count"] == 3
    names = sorted(os.listdir(out_dir))
    assert names == ["mydoc_001.png", "mydoc_002.png", "mydoc_003.png"]
    sizes = [(pix.width, pix.height) for pix in (fitz.Pixmap(str(out_dir / n)) for n in names)]
    assert sizes == [(595, 842), (200, 100), (595, 842)]   # landscape page turned upright
    # a second export never overwrites
    api.export_images(pages_of(src, 0), str(out_dir), "jpg", 50, None, "mydoc")
    api.export_images(pages_of(src, 0), str(out_dir), "jpg", 50, None, "mydoc")
    assert {"mydoc_001.jpg", "mydoc_001 (2).jpg"} <= set(os.listdir(out_dir))
    # lower JPG quality -> smaller file
    api.export_images(pages_of(src, 0), str(out_dir), "jpg", 150, None, "q", quality=95)
    api.export_images(pages_of(src, 0), str(out_dir), "jpg", 150, None, "q", quality=20)
    assert os.path.getsize(out_dir / "q_001 (2).jpg") < os.path.getsize(out_dir / "q_001.jpg")


def test_export_text(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3)
    out = tmp_path / "t"
    res = api.export_text(pages_of(src, 2, 0), str(out))
    assert res["ok"] and res["count"] == 2
    content = (tmp_path / "t.txt").read_text(encoding="utf-8")
    assert content.index("第 1 頁") < content.index("Page 3") < content.index("第 2 頁") < content.index("Page 1")
    assert not api.export_text([], str(out))["ok"]


def test_export_text_without_text_layer(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 1)
    res = api.export_text([blank()], str(tmp_path / "t.txt"))
    assert not res["ok"] and "掃描" in res["msg"]
    assert not (tmp_path / "t.txt").exists()
    assert api.export_text(pages_of(src, 0) + [blank()], str(tmp_path / "t.txt"))["ok"]


def test_detect_blank_pages(api, tmp_path):
    doc = fitz.open()
    doc.new_page()                                    # 0: pure white
    doc.new_page().insert_text((72, 100), "Hi", fontsize=30)  # 1: text
    noisy = doc.new_page()                            # 2: one tiny speck
    noisy.draw_rect(fitz.Rect(100, 100, 102, 102), fill=(0, 0, 0))
    doc.new_page().draw_rect(fitz.Rect(50, 50, 500, 700), fill=(0, 0, 0))  # 3: drawing only
    path = str(tmp_path / "b.pdf")
    doc.save(path)
    doc.close()
    res = api.detect_blank_pages(pages_of(path, 0, 1, 2, 3) + [blank()])
    assert res == {"ok": True, "blank": [0, 2, 4]}


def test_analyze_size(api, tmp_path):
    import os
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 200, 200))
    pix.set_rect(pix.irect, (10, 200, 30))
    big = os.urandom(200 * 200 * 3)
    noise = fitz.Pixmap(fitz.csRGB, 200, 200, big, False)
    doc = fitz.open()
    p0 = doc.new_page()
    p0.insert_image(fitz.Rect(0, 0, 100, 100), pixmap=pix)
    p1 = doc.new_page()
    p1.insert_image(fitz.Rect(0, 0, 100, 100), pixmap=noise)
    p2 = doc.new_page()
    p2.insert_text((72, 100), "text only")
    path = str(tmp_path / "s.pdf")
    doc.save(path, deflate=True)
    doc.close()
    res = api.analyze_size(pages_of(path, 0, 1, 2) + [blank()])
    assert res["ok"] and [r["index"] for r in res["pages"]][0] == 1
    by = {r["index"]: r for r in res["pages"]}
    assert by[1]["image_bytes"] > by[0]["image_bytes"] > 0
    assert by[2]["images"] == 0 and by[2]["image_bytes"] == 0
    d2 = fitz.open()
    q0 = d2.new_page()
    xref = q0.insert_image(fitz.Rect(0, 0, 100, 100), pixmap=noise)
    q1 = d2.new_page()
    q1.insert_image(fitz.Rect(0, 0, 100, 100), xref=xref)
    path2 = str(tmp_path / "s2.pdf")
    d2.save(path2)
    d2.close()
    dup = api.analyze_size(pages_of(path2, 0, 1))
    rows = {r["index"]: r for r in dup["pages"]}
    assert rows[0]["image_bytes"] > 0 and rows[1]["image_bytes"] == 0 and rows[1]["shared"] == 1


def test_suggest_crop(api, tmp_path):
    doc = fitz.open()
    pg = doc.new_page(width=595, height=842)
    pg.draw_rect(fitz.Rect(100, 150, 400, 600), fill=(0, 0, 0))
    doc.new_page()   # blank: ignored
    path = str(tmp_path / "c.pdf")
    doc.save(path)
    doc.close()
    mm = 72 / 25.4
    res = api.suggest_crop(pages_of(path, 0, 1), safety_mm=0)
    assert res["ok"] and res["pages"] == 1
    assert abs(res["left"] - 100 / mm) < 1.0 and abs(res["top"] - 150 / mm) < 1.0
    assert abs(res["right"] - 195 / mm) < 1.0 and abs(res["bottom"] - 242 / mm) < 1.0
    rot = api.suggest_crop(pages_of(path, 0, rotation=90), safety_mm=0)
    assert abs(rot["left"] - 242 / mm) < 1.0 and abs(rot["top"] - 100 / mm) < 1.0
    assert not api.suggest_crop(pages_of(path, 1))["ok"]


def test_split_pdf(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 5)
    out_dir = tmp_path / "parts"
    out_dir.mkdir()
    (out_dir / "a_1-2.pdf").write_bytes(b"existing")          # must not be overwritten
    groups = [{"name": "a_1-2", "pages": pages_of(src, 0, 1)},
              {"name": "a_5-4", "pages": pages_of(src, 4, 3)},
              {"name": "a_3", "pages": pages_of(src, 2) + [blank()]}]
    res = api.split_pdf(groups, str(out_dir), {"password": "pw"})
    assert res["ok"] and res["count"] == 3
    assert (out_dir / "a_1-2.pdf").read_bytes() == b"existing"
    assert texts(str(out_dir / "a_1-2 (2).pdf"), "pw") == [("Page 1", 0), ("Page 2", 0)]
    assert texts(str(out_dir / "a_5-4.pdf"), "pw") == [("Page 5", 0), ("Page 4", 0)]
    assert texts(str(out_dir / "a_3.pdf"), "pw") == [("Page 3", 0), ("", 0)]
    assert not api.split_pdf(groups, str(tmp_path / "missing"))["ok"]


def test_metadata_clear_removes_document_info(api, tmp_path):
    src = str(tmp_path / "meta.pdf")
    doc = fitz.open()
    doc.new_page()
    doc.set_metadata({"title": "T", "author": "Someone", "creator": "App"})
    doc.save(src)
    doc.close()
    out = str(tmp_path / "clean.pdf")
    assert api.save_edited_pdf(pages_of(src, 0), out, {"meta_mode": "clear"})["ok"]
    doc = fitz.open(out)
    assert not any(doc.metadata.get(k) for k in ("title", "author", "creator", "creationDate", "modDate"))
    doc.close()


def test_metadata_custom_and_with_encryption(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 1)
    out = str(tmp_path / "custom.pdf")
    opts = {"meta_mode": "custom", "title": "合約", "author": "我", "password": "pw"}
    assert api.save_edited_pdf(pages_of(src, 0), out, opts)["ok"]
    doc = fitz.open(out)
    assert doc.authenticate("pw")
    assert doc.metadata["title"] == "合約" and doc.metadata["author"] == "我"
    assert not doc.metadata["creator"]
    doc.close()


def test_open_returns_source_toc(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3, toc=[[1, "One", 1], [2, "Sub", 3]])
    res = api.open_pdf_for_editor(src)
    assert res["ok"] and res["toc"] == [[1, "One", 0], [2, "Sub", 2]]


def test_edited_bookmarks_follow_page_order_and_deletion(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3, toc=[[1, "Old", 1]])
    pages = [dict(p, bid=i) for i, p in enumerate(pages_of(src, 2, 0, 1), start=1)]
    marks = [
        {"level": 3, "title": "第一章", "bid": 2},     # level too deep: clamped to previous + 1
        {"level": 2, "title": "小節", "bid": 3},
        {"level": 1, "title": "附錄", "bid": 1},
        {"level": 1, "title": "已刪除頁", "bid": 99},   # page not in output: dropped
        {"level": 1, "title": "  ", "bid": 1},          # empty title: dropped
    ]
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf(pages, out, {"bookmarks": marks})["ok"]
    doc = fitz.open(out)
    assert doc.get_toc() == [[1, "附錄", 1], [2, "第一章", 2], [2, "小節", 3]]
    doc.close()


def test_filename_bookmarks_for_merged_files(api, tmp_path):
    a = make_pdf(tmp_path / "a.pdf", 2)
    b = make_pdf(tmp_path / "b.pdf", 2, toc=[[1, "B 內章", 2]])
    pages = [dict(p, bid=i) for i, p in enumerate(pages_of(a, 0, 1) + pages_of(b, 0, 1), start=1)]
    marks = [
        {"level": 1, "title": "a", "bid": 1},
        {"level": 1, "title": "b", "bid": 3},
        {"level": 2, "title": "B 內章", "bid": 4},     # source bookmark nested under the file's
    ]
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf(pages, out, {"bookmarks": marks})["ok"]
    doc = fitz.open(out)
    assert doc.get_toc() == [[1, "a", 1], [1, "b", 3], [2, "B 內章", 4]]
    doc.close()
    # drop every page of b.pdf: its bookmarks disappear with it
    out2 = str(tmp_path / "out2.pdf")
    assert api.save_edited_pdf(pages[:2], out2, {"bookmarks": marks})["ok"]
    doc = fitz.open(out2)
    assert doc.get_toc() == [[1, "a", 1]]
    doc.close()


def test_edited_bookmarks_empty_list_removes_all_and_none_keeps_source(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 2, toc=[[1, "One", 1]])
    pages = [dict(p, bid=i) for i, p in enumerate(pages_of(src, 0, 1), start=1)]
    cleared, kept = str(tmp_path / "cleared.pdf"), str(tmp_path / "kept.pdf")
    assert api.save_edited_pdf(pages, cleared, {"bookmarks": []})["ok"]
    assert api.save_edited_pdf(pages, kept, {})["ok"]
    for path, expected in ((cleared, []), (kept, [[1, "One", 1]])):
        doc = fitz.open(path)
        assert doc.get_toc() == expected
        doc.close()


@pytest.mark.parametrize("src_rot", [0, 90, 180, 270])
@pytest.mark.parametrize("edit_rot", [0, 90])
def test_crop_trims_margins_for_every_rotation(api, tmp_path, src_rot, edit_rot):
    src = make_pdf(tmp_path / "a.pdf", 1)
    doc = fitz.open(src)
    doc[0].set_rotation(src_rot)
    before = doc[0].search_for("Page 1")[0] * doc[0].rotation_matrix   # search_for ignores /Rotate
    before.normalize()
    view = doc[0].rect
    doc.save(str(tmp_path / "rot.pdf"))
    doc.close()

    left, top, right, bottom = 50, 60, 20, 10
    out = str(tmp_path / "out.pdf")
    page = {"src": str(tmp_path / "rot.pdf"), "orig_idx": 0, "rotation": edit_rot,
            "crop": [left, top, right, bottom]}
    assert api.save_edited_pdf([page], out)["ok"]

    res = fitz.open(out)
    pg = res[0]
    w, h = view.width - left - right, view.height - top - bottom
    expected = (w, h) if edit_rot == 0 else (h, w)
    assert (round(pg.rect.width), round(pg.rect.height)) == tuple(round(v) for v in expected)
    if edit_rot == 0:   # the text moved by exactly the cropped margins
        after = pg.search_for("Page 1")[0] * pg.rotation_matrix
        after.normalize()
        assert after.x0 == pytest.approx(before.x0 - left, abs=0.5)
        assert after.y0 == pytest.approx(before.y0 - top, abs=0.5)
    res.close()


def test_crop_skips_blank_pages_and_oversized_margins(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 1)
    out = str(tmp_path / "out.pdf")
    pages = [dict(blank(300, 400), crop=[10, 10, 10, 10]),
             {"src": src, "orig_idx": 0, "rotation": 0, "crop": [400, 0, 400, 0]}]
    assert api.save_edited_pdf(pages, out)["ok"]
    res = fitz.open(out)
    assert (res[0].rect.width, res[0].rect.height) == (300, 400)
    assert (res[1].rect.width, res[1].rect.height) == (595, 842)
    res.close()


def test_crop_respects_existing_cropbox(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 1)
    doc = fitz.open(src)
    doc[0].set_cropbox(fitz.Rect(30, 40, 500, 700))
    doc.save(str(tmp_path / "cb.pdf"))
    doc.close()
    out = str(tmp_path / "out.pdf")
    page = {"src": str(tmp_path / "cb.pdf"), "orig_idx": 0, "rotation": 0, "crop": [10, 20, 0, 0]}
    assert api.save_edited_pdf([page], out)["ok"]
    res = fitz.open(out)
    assert (round(res[0].rect.width), round(res[0].rect.height)) == (460, 640)
    res.close()


# ── image stamp ──────────────────────────────────────────────────────────────

def make_stamp(path, size=(200, 100), color=(255, 0, 0), alpha=False):
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, *size), alpha)
    pix.set_rect(pix.irect, color + ((255,) if alpha else ()))
    pix.save(str(path))
    return str(path)


def pixel_at(path, fx, fy):
    doc = fitz.open(path)
    pix = doc[0].get_pixmap(alpha=False)
    doc.close()
    return pix.pixel(int(fx * pix.width), int(fy * pix.height))


@pytest.mark.parametrize("src_rot", [0, 90, 180, 270])
@pytest.mark.parametrize("edit_rot", [0, 90])
def test_stamp_lands_at_displayed_position(api, tmp_path, src_rot, edit_rot):
    src = make_pdf(tmp_path / "a.pdf", 1)
    doc = fitz.open(src)
    doc[0].set_rotation(src_rot)
    doc.saveIncr()
    doc.close()
    stamp = make_stamp(tmp_path / "s.png")
    # Centre at (0.75, 0.25) of the displayed page, 40% of its width, wide:tall = 2:1
    page = {"src": src, "orig_idx": 0, "rotation": edit_rot,
            "stamp": {"path": stamp, "x": 0.75, "y": 0.25, "width": 0.4, "opacity": 1}}
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf([page], out)["ok"]
    assert pixel_at(out, 0.75, 0.25) == (255, 0, 0)
    assert pixel_at(out, 0.25, 0.75) == (255, 255, 255)
    # Wide, not tall: 2:1 as displayed, so just inside the width edge is red, just above is not
    assert pixel_at(out, 0.75 + 0.18, 0.25) == (255, 0, 0)
    doc = fitz.open(out)
    ratio = doc[0].rect.height / doc[0].rect.width
    doc.close()
    assert pixel_at(out, 0.75, 0.25 - 0.1 / ratio - 0.03) == (255, 255, 255)


def test_stamp_opacity_blends_with_page(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 1)
    stamp = make_stamp(tmp_path / "s.png", alpha=True)
    page = {"src": src, "orig_idx": 0, "rotation": 0,
            "stamp": {"path": stamp, "x": 0.5, "y": 0.5, "width": 0.5, "opacity": 0.5}}
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf([page], out)["ok"]
    r, g, b = pixel_at(out, 0.5, 0.52)
    assert r > 240 and 100 < g < 160 and 100 < b < 160


def test_stamp_applies_only_to_flagged_pages_and_blank_pages(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 2)
    stamp = make_stamp(tmp_path / "s.png")
    spec = {"path": stamp, "x": 0.5, "y": 0.5, "width": 0.3, "opacity": 1}
    pages = [dict(blank(), stamp=spec)] + pages_of(src, 0)
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf(pages, out)["ok"]
    doc = fitz.open(out)
    assert len(doc[0].get_images()) == 1
    assert len(doc[1].get_images()) == 0
    doc.close()


def test_stamp_with_unreadable_image_fails_cleanly(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 1)
    bad = tmp_path / "bad.png"
    bad.write_bytes(b"not an image")
    page = {"src": src, "orig_idx": 0, "rotation": 0,
            "stamp": {"path": str(bad), "x": 0.5, "y": 0.5, "width": 0.3, "opacity": 1}}
    assert not api.save_edited_pdf([page], str(tmp_path / "out.pdf"))["ok"]


def test_load_stamp_image_returns_preview_and_remembers_path(api, tmp_path):
    stamp = make_stamp(tmp_path / "s.png", size=(900, 300))
    res = api.load_stamp_image(stamp)
    assert res["ok"] and res["b64"].startswith("data:image/png;base64,")
    assert api.get_last_stamp_image()["path"] == stamp
    assert not api.load_stamp_image(str(tmp_path / "missing.png"))["ok"]


def test_redact_removes_text_layer(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3)
    out = str(tmp_path / "r.pdf")
    wm = {"text": "Page 1", "size": "medium", "opacity": 0.3, "diagonal": False}
    assert api.save_edited_pdf(pages_of(src, 0, 1, 2), out,
                               {"redact": {"keywords": ["Page 2", "  "]}})["ok"]
    doc = fitz.open(out)
    got = [pg.get_text() for pg in doc]
    doc.close()
    assert "Page 2" not in got[1] and "Page 1" in got[0] and "Page 3" in got[2]
    # black box is drawn where the text was
    doc = fitz.open(out)
    assert min(_render_gray(doc[1]).samples) == 0
    doc.close()
    # redaction happens before the watermark, so a watermark with the same words survives
    out2 = str(tmp_path / "r2.pdf")
    assert api.save_edited_pdf(pages_of(src, 0), out2,
                               {"redact": {"keywords": ["Page 1"]}, "watermark": wm})["ok"]
    doc = fitz.open(out2)
    assert "Page 1" in doc[0].get_text()
    doc.close()


def test_count_redactions(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3)
    res = api.count_redactions(pages_of(src, 0, 1, 2), ["Page", "Page 2"])
    assert res == {"ok": True, "hits": 4, "has_text": True}
    assert api.count_redactions(pages_of(src, 0), ["zzz"])["hits"] == 0
    assert not api.count_redactions(pages_of(src, 0), [" "])["ok"]


# ── 最近開啟 ─────────────────────────────────────────────────────────────────

def test_recent_files_dedupe_limit_and_missing(api, tmp_path):
    paths = [make_pdf(tmp_path / f"r{i}.pdf", 1) for i in range(12)]
    for p in paths:
        assert api.open_pdf_for_editor(str(p))["ok"]
    assert api.open_pdf_for_editor(str(paths[5]))["ok"]   # re-open → moves to front
    recent = api.get_recent_files()
    assert len(recent) == pdf_tools.RECENT_MAX
    assert recent[0]["name"] == "r5.pdf"
    assert [r["name"] for r in recent].count("r5.pdf") == 1
    os.remove(paths[5])
    assert api.get_recent_files()[0]["exists"] is False
    api.remove_recent(str(paths[5]))
    assert all(r["name"] != "r5.pdf" for r in api.get_recent_files())
    api.clear_recent()
    assert api.get_recent_files() == []


def test_recent_files_corrupt_settings(api):
    os.makedirs(os.path.dirname(pdf_tools._settings_path()), exist_ok=True)
    with open(pdf_tools._settings_path(), "w") as f:
        f.write("{not json")
    assert api.get_recent_files() == []


# ── 預估輸出大小 ─────────────────────────────────────────────────────────────

def test_estimate_output_size_matches_actual(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 2, image=True)
    pages = pages_of(src, 0, 1)
    res = api.estimate_output_size(pages, {"compress": "none"})
    assert res["ok"] and res["original"] == os.path.getsize(src)
    out = str(tmp_path / "o.pdf")
    saved = api.save_edited_pdf(pages, out, {"compress": "none"})
    assert saved["size"] == os.path.getsize(out)
    # the random trailer /ID can differ in length between two builds
    assert abs(res["current"] - saved["size"]) <= 16
    assert saved["original"] == res["original"]
    assert set(res["sizes"]) == {"none", "medium", "high"}
    assert res["sizes"]["high"] <= res["sizes"]["none"]
    assert not api.estimate_output_size([], {})["ok"]


# ── batch compress ───────────────────────────────────────────────────────────

def test_batch_compress(api, tmp_path):
    src, out = tmp_path / "in", tmp_path / "out"
    src.mkdir(); out.mkdir()
    # noisy image so it actually shrinks when downsampled
    doc = fitz.open()
    page = doc.new_page()
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 1600, 1600), False)
    pix.set_rect(pix.irect, (10, 20, 30))
    for i in range(0, 1600, 7):
        pix.set_rect(fitz.IRect(i, 0, i + 3, 1600), (i % 255, 200, (i * 3) % 255))
    page.insert_image(page.rect, pixmap=pix)
    doc.save(str(src / "big.pdf"))
    doc.close()
    make_pdf(src / "locked.pdf", 1, password="pw")
    (src / "broken.pdf").write_bytes(b"not a pdf")
    original = (src / "big.pdf").read_bytes()

    res = api.batch_compress(str(src), str(out), "high")
    assert res["ok"]
    by_name = {r["name"]: r for r in res["results"]}
    assert by_name["locked.pdf"]["status"] == "skip"
    assert by_name["broken.pdf"]["status"] == "skip"
    big = by_name["big.pdf"]
    assert big["status"] == "ok" and big["size"] < big["original"]
    assert os.path.getsize(out / "big_compressed.pdf") == big["size"]
    assert res["saved"] == big["original"] - big["size"]
    assert (src / "big.pdf").read_bytes() == original   # source untouched
    # a second run never overwrites the earlier output
    api.batch_compress(str(src), str(out), "high")
    assert (out / "big_compressed_1.pdf").exists() or len(list(out.iterdir())) == 2


def test_batch_compress_rejects_bad_folders(api, tmp_path):
    make_pdf(tmp_path / "a.pdf", 1)
    assert not api.batch_compress(str(tmp_path), str(tmp_path))["ok"]
    assert not api.batch_compress(str(tmp_path / "nope"), str(tmp_path))["ok"]
    empty = tmp_path / "empty"; empty.mkdir()
    assert not api.batch_compress(str(empty), str(tmp_path))["ok"]


def test_extract_embedded_images(api, tmp_path):
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 64, 64), False)
    pix.set_rect(pix.irect, (200, 30, 30))
    doc = fitz.open()
    for _ in range(2):   # same image on two pages -> saved once
        page = doc.new_page()
        page.insert_image(fitz.Rect(50, 50, 150, 150), pixmap=pix)
    doc.new_page()
    src = tmp_path / "img.pdf"
    doc.save(str(src)); doc.close()
    out = tmp_path / "out"; out.mkdir()
    assert api.open_pdf_for_editor(str(src))["ok"]
    pages = [{"src": str(src), "orig_idx": i, "rotation": 0} for i in range(3)]
    res = api.extract_embedded_images(pages, str(out), "doc")
    assert res["ok"] and res["count"] == 1
    files = list(out.iterdir())
    assert len(files) == 1 and files[0].name.startswith("doc_p001_1.")
    # no images / bad folder
    assert not api.extract_embedded_images(pages[2:], str(out), "doc")["ok"]
    assert not api.extract_embedded_images(pages, str(tmp_path / "nope"))["ok"]


def test_bookmark_split_groups():
    bm = lambda lvl, t, p: {"level": lvl, "title": t, "page": p}
    entries = [bm(2, "1.1", 3), bm(1, "第一章", 2), bm(1, "重複同頁", 2),
               bm(1, "第二章", 6), bm(2, "2.1", 8), bm(1, "超出", 99)]
    g = pdf_tools._bookmark_groups(entries, 10, level=1)
    # cover (page 1) joins chapter 1; same-page bookmark ignored; out-of-range dropped
    assert g == [{"name": "01_第一章", "first": 1, "last": 5},
                 {"name": "02_第二章", "first": 6, "last": 10}]
    g2 = pdf_tools._bookmark_groups(entries, 10, level=2)
    assert [(x["first"], x["last"]) for x in g2] == [(1, 2), (3, 5), (6, 7), (8, 10)]
    assert pdf_tools._bookmark_groups([], 10) == []


def test_clean_title_and_plan(api):
    assert pdf_tools._clean_title('a/b:c*?"<>|d. ') == "abcd"
    assert pdf_tools._clean_title("CON") == "_CON"
    assert len(pdf_tools._clean_title("x" * 200)) == 60
    g = pdf_tools._bookmark_groups([{"level": 1, "title": "???", "page": 1}], 3)
    assert g[0]["name"] == "01"
    res = api.plan_bookmark_split([], 5, 1)
    assert not res["ok"]
    assert api.plan_bookmark_split([{"level": 1, "title": "A", "page": 1}], 5, 1)["ok"]


# ── text boxes ───────────────────────────────────────────────────────────────

def _words_near(path, fx, fy, tol=0.06):
    """Words of page 1 whose box lies near (fx, fy) of the page as displayed."""
    doc = fitz.open(path)
    page = doc[0]
    w, h = page.rect.width, page.rect.height
    out = []
    for x0, y0, x1, y1, word, *_ in page.get_text("words", sort=True):
        # as displayed: map the unrotated word box through the rotation matrix
        r = fitz.Rect(x0, y0, x1, y1) * page.rotation_matrix
        if abs(r.x0 / w - fx) < tol and abs((r.y0 + r.y1) / 2 / h - fy) < tol:
            out.append(word)
    doc.close()
    return out


@pytest.mark.parametrize("src_rot", [0, 90, 180, 270])
@pytest.mark.parametrize("edit_rot", [0, 90])
def test_textbox_lands_at_displayed_position(api, tmp_path, src_rot, edit_rot):
    src = make_pdf(tmp_path / "a.pdf", 1)
    doc = fitz.open(src)
    doc[0].set_rotation(src_rot)
    doc.saveIncr()
    doc.close()
    box = {"text": "HELLO", "x": 0.6, "y": 0.8, "size": 0.05, "color": "#ff0000"}
    page = {"src": src, "orig_idx": 0, "rotation": edit_rot, "textboxes": [box]}
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf([page], out)["ok"]
    assert "HELLO" in _words_near(out, 0.6, 0.8)
    assert "HELLO" not in _words_near(out, 0.1, 0.1)


def test_textbox_chinese_and_multiline(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 2)
    box = {"text": "姓名：王小明\n日期 2026/10/01", "x": 0.2, "y": 0.5, "size": 0.04, "color": "#000000"}
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf([{"src": src, "orig_idx": 0, "rotation": 0, "textboxes": [box]},
                                {"src": src, "orig_idx": 1, "rotation": 0}], out)["ok"]
    doc = fitz.open(out)
    text = doc[0].get_text()
    assert "姓名：王小明" in text and "2026/10/01" in text
    assert "王小明" not in doc[1].get_text()
    doc.close()


@pytest.mark.parametrize("src_rot", [0, 90, 270])
@pytest.mark.parametrize("kind", ["highlight", "rect", "underline"])
def test_marks_land_at_displayed_position(api, tmp_path, src_rot, kind):
    src = make_pdf(tmp_path / "a.pdf", 1)
    doc = fitz.open(src)
    doc[0].set_rotation(src_rot)
    doc.saveIncr()
    doc.close()
    mark = {"kind": kind, "x0": 0.5, "y0": 0.6, "x1": 0.9, "y1": 0.7, "color": "#ff0000"}
    out = str(tmp_path / "out.pdf")
    assert api.save_edited_pdf([{"src": src, "orig_idx": 0, "rotation": 0, "marks": [mark]}], out)["ok"]
    doc = fitz.open(out)
    page = doc[0]
    rects = [d["rect"] for d in page.get_drawings()]
    assert rects, "mark was not drawn"
    union = fitz.Rect(rects[0])
    for r in rects[1:]:
        union |= r
    view = page.rect
    shown = (union * page.rotation_matrix).normalize()   # back to displayed coordinates
    assert abs(shown.x0 - 0.5 * view.width) < 3 and abs(shown.x1 - 0.9 * view.width) < 3
    low = 0.7 * view.height
    assert abs(shown.y1 - low) < 3
    if kind != "underline":
        assert abs(shown.y0 - 0.6 * view.height) < 3
    doc.close()


def test_page_size_unifies_mixed_pages(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 3, landscape=(1,), toc=[[1, "Two", 2]])
    out = str(tmp_path / "s.pdf")
    assert api.save_edited_pdf(pages_of(src, 0, 1, 2), out,
                               {"page_size": {"size": "A4", "fit": "contain"}})["ok"]
    doc = fitz.open(out)
    dims = [(round(pg.rect.width), round(pg.rect.height)) for pg in doc]
    assert dims == [(595, 842), (842, 595), (595, 842)]
    assert [pg.get_text().strip() for pg in doc] == ["Page 1", "Page 2", "Page 3"]
    assert doc.get_toc()[0][1:] == ["Two", 2]
    # text keeps its relative position (a portrait A4 source is unscaled)
    hit = doc[0].search_for("Page 1")[0]
    assert abs(hit.x0 - 72) < 2
    doc.close()
    out2 = str(tmp_path / "s2.pdf")
    assert api.save_edited_pdf(pages_of(src, 0), out2,
                               {"page_size": {"size": "custom", "width_mm": 100, "height_mm": 100, "fit": "cover"}})["ok"]
    doc = fitz.open(out2)
    assert round(doc[0].rect.width) == round(100 * 72 / 25.4)
    doc.close()
    assert not api.save_edited_pdf(pages_of(src, 0), str(tmp_path / "bad.pdf"),
                                   {"page_size": {"size": "custom", "width_mm": 0, "height_mm": 5}})["ok"]


def test_nup_layout(api, tmp_path):
    src = make_pdf(tmp_path / "n.pdf", 7, landscape=(1,))
    pages = pages_of(src, 0, 1, 2, 3, 4, 5, 6)
    out = str(tmp_path / "n4.pdf")
    assert api.save_edited_pdf(pages, out, {"nup": {"per_sheet": 4, "orientation": "portrait", "margin": 10, "border": True},
                                            "page_numbers": {"format": "{n}/{total}", "position": "bottom-center", "start": 1}})["ok"]
    doc = fitz.open(out)
    assert len(doc) == 2   # 7 pages -> 4 + 3
    assert (round(doc[0].rect.width), round(doc[0].rect.height)) == (595, 842)
    text = doc[0].get_text()
    assert all(f"Page {n}" in text for n in (1, 2, 3, 4)) and "Page 5" not in text
    assert "1/2" in text
    # 2x2 grid: page 2 sits right of page 1, page 3 below page 1
    r1, r2, r3 = (doc[0].search_for(f"Page {n}")[0] for n in (1, 2, 3))
    assert r2.x0 > r1.x0 + 100 and r3.y0 > r1.y0 + 100
    doc.close()
    out2 = str(tmp_path / "n2.pdf")
    assert api.save_edited_pdf(pages[:3], out2, {"nup": {"per_sheet": 2, "orientation": "landscape"}})["ok"]
    doc = fitz.open(out2)
    assert len(doc) == 2 and round(doc[0].rect.width) == 842
    doc.close()
    for bad in ({"per_sheet": 3}, {"per_sheet": 2, "margin": 99}):
        assert not api.save_edited_pdf(pages, str(tmp_path / "bad.pdf"), {"nup": bad})["ok"]


def test_color_mode_gray_and_bw(api, tmp_path):
    src = make_pdf(tmp_path / "c.pdf", 1, image=True)
    outs = {}
    for mode in ("keep", "gray", "bw"):
        out = str(tmp_path / f"{mode}.pdf")
        assert api.save_edited_pdf(pages_of(src, 0), out, {"color_mode": mode})["ok"]
        outs[mode] = out
    for mode, n in (("keep", 3), ("gray", 1), ("bw", 1)):
        doc = fitz.open(outs[mode])
        xref = doc[0].get_images(full=True)[0][0]
        assert fitz.Pixmap(doc, xref).colorspace.n == n
        assert "Page 1" in doc[0].get_text()      # text stays selectable
        doc.close()
    # (200,100,50) -> gray ~130 -> white after the 50% threshold: only 0/255 remain
    doc = fitz.open(outs["bw"])
    pix = fitz.Pixmap(doc, doc[0].get_images(full=True)[0][0])
    assert set(pix.samples) <= {0, 255}
    doc.close()


def make_form_pdf(path):
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    specs = [
        (fitz.PDF_WIDGET_TYPE_TEXT, "name", fitz.Rect(100, 100, 300, 130), None),
        (fitz.PDF_WIDGET_TYPE_CHECKBOX, "agree", fitz.Rect(100, 160, 120, 180), None),
        (fitz.PDF_WIDGET_TYPE_COMBOBOX, "city", fitz.Rect(100, 200, 300, 230), ["Taipei", "Tainan"]),
    ]
    for kind, name, rect, choices in specs:
        w = fitz.Widget()
        w.field_type, w.field_name, w.rect = kind, name, rect
        if choices:
            w.choice_values = choices
        if kind == fitz.PDF_WIDGET_TYPE_TEXT:
            w.text_fontsize = 12
        page.add_widget(w)
    doc.save(str(path))
    doc.close()
    return str(path)


def test_form_fields_read_and_fill(api, tmp_path):
    src = make_form_pdf(tmp_path / "form.pdf")
    res = api.get_form_fields(src, 0)
    assert res["ok"]
    by = {f["name"]: f for f in res["fields"]}
    assert set(by) == {"name", "agree", "city"}
    assert by["name"]["type"] == "text" and by["agree"]["type"] == "checkbox"
    assert by["city"]["choices"] == ["Taipei", "Tainan"]
    assert abs(by["name"]["x0"] - 100 / 595) < 0.01 and abs(by["name"]["y0"] - 100 / 842) < 0.01

    out = str(tmp_path / "out.pdf")
    fields = {"name": "Alice", "agree": True, "city": "Tainan"}
    assert api.save_edited_pdf([{"src": src, "orig_idx": 0, "rotation": 0, "fields": fields}], out)["ok"]
    doc = fitz.open(out)
    vals = {w.field_name: w.field_value for w in doc[0].widgets()}
    doc.close()
    assert vals["name"] == "Alice" and vals["city"] == "Tainan"
    assert vals["agree"] not in ("Off", False, "")


def test_form_fields_empty_on_plain_pdf(api, tmp_path):
    src = make_pdf(tmp_path / "a.pdf", 1)
    assert api.get_form_fields(src, 0) == {"ok": True, "fields": []}
