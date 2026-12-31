from __future__ import annotations

import io
import json
import tempfile
import threading
import urllib.request
import os
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, RGBColor
from PIL import Image

from app import DialogCallbacks, create_server
from docx_engine import (
    DocumentRegistry,
    compare_docs,
    export_diff_to_standalone_html,
    parse_docx,
)


def _make_png(color: tuple[int, int, int]) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (48, 32), color).save(buf, format="PNG")
    return buf.getvalue()


def _create_sample_docs(tmp_dir: Path) -> tuple[Path, Path, Path]:
    img1 = tmp_dir / "img_red.png"
    img2 = tmp_dir / "img_blue.png"
    img1.write_bytes(_make_png((220, 40, 40)))
    img2.write_bytes(_make_png((40, 90, 220)))

    # Doc A (Original)
    doc_a = Document()
    doc_a.add_heading("Báo cáo kiểm thử hệ thống WordDiff", level=1)
    p = doc_a.add_paragraph("Đoạn mở đầu giữ nguyên hoàn toàn ở cả hai phiên bản để kiểm tra khóa dòng.")
    p.add_run(" Chữ in đậm.").bold = True
    doc_a.add_paragraph("Đoạn này sẽ bị sửa một vài từ quan trọng như 100 triệu đồng và hạn chót ngày 15/12.")
    doc_a.add_paragraph("Đoạn này chỉ tồn tại ở Bản Gốc A và đã bị xóa trong Bản B.")
    t = doc_a.add_table(rows=3, cols=3)
    t.cell(0, 0).text = "STT"
    t.cell(0, 1).text = "Hạng mục"
    t.cell(0, 2).text = "Trạng thái"
    t.cell(1, 0).text = "1"
    t.cell(1, 1).text = "Kiểm tra đăng nhập"
    t.cell(1, 2).text = "Đạt"
    t.cell(2, 0).text = "2"
    t.cell(2, 1).text = "Kiểm tra thanh toán"
    t.cell(2, 2).text = "Chờ duyệt"
    doc_a.add_picture(str(img1), width=Inches(1.0))
    doc_a.add_paragraph("Đoạn kết luận cuối cùng phải luôn khớp ngang hàng bất kể chênh lệch phía trên.")
    path_a = tmp_dir / "01_Ban_Goc_A.docx"
    doc_a.save(str(path_a))

    # Doc B (Modified + extra paragraphs inserted that would normally cause Word sync scroll drift!)
    doc_b = Document()
    doc_b.add_heading("Báo cáo kiểm thử hệ thống WordDiff", level=1)
    p2 = doc_b.add_paragraph("Đoạn mở đầu giữ nguyên hoàn toàn ở cả hai phiên bản để kiểm tra khóa dòng.")
    p2.add_run(" Chữ in đậm.").bold = True
    doc_b.add_paragraph("Đoạn này sẽ bị sửa một vài từ quan trọng như 150 triệu đồng và hạn chót ngày 20/12.")
    # Insert 3 brand-new paragraphs (major drift trigger in MS Word!)
    doc_b.add_paragraph("Đoạn chèn mới #1: Bổ sung giải trình chi tiết khiến bản Word gốc thường lướt lệch dòng.")
    doc_b.add_paragraph("Đoạn chèn mới #2: Thêm điều khoản phụ lục số 02 về thời gian bảo hành.")
    doc_b.add_paragraph("Đoạn chèn mới #3: Ghi chú rà soát nội bộ trước khi bàn giao.")
    t2 = doc_b.add_table(rows=4, cols=3)
    # Simulate dark blue Word table header with white text (like Bảng 3.4!)
    for col_i, title in enumerate(["STT", "Hạng mục", "Trạng thái"]):
        cell = t2.cell(0, col_i)
        shd = OxmlElement("w:shd")
        shd.set(qn("w:fill"), "1F4E79")
        cell._tc.get_or_add_tcPr().append(shd)
        run = cell.paragraphs[0].add_run(title)
        run.bold = True
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    t2.cell(1, 0).text = "1"
    t2.cell(1, 1).text = "Kiểm tra đăng nhập"
    t2.cell(1, 2).text = "Đạt"
    t2.cell(2, 0).text = "1b"
    t2.cell(2, 1).text = "Kiểm tra SSO mới thêm"
    t2.cell(2, 2).text = "Mới"
    t2.cell(3, 0).text = "2"
    t2.cell(3, 1).text = "Kiểm tra thanh toán"
    t2.cell(3, 2).text = "Đã duyệt"
    doc_b.add_picture(str(img2), width=Inches(1.0))
    doc_b.add_paragraph("Đoạn kết luận cuối cùng phải luôn khớp ngang hàng bất kể chênh lệch phía trên.")
    path_b = tmp_dir / "02_Ban_Sua_B.docx"
    doc_b.save(str(path_b))

    # Doc C (Identical to A)
    path_c = tmp_dir / "03_Ban_Giong_A.docx"
    doc_a.save(str(path_c))
    return path_a, path_b, path_c


def test_engine_and_api() -> None:
    with tempfile.TemporaryDirectory() as td:
        tmp_dir = Path(td)
        path_a, path_b, path_c = _create_sample_docs(tmp_dir)

        pa = parse_docx(str(path_a), "docA")
        pb = parse_docx(str(path_b), "docB")
        pc = parse_docx(str(path_c), "docC")

        assert pa.error is None and pb.error is None and pc.error is None
        assert pa.stats["tables"] == 1 and pb.stats["tables"] == 1
        assert pa.stats["images"] == 1 and pb.stats["images"] == 1
        assert len(pa.headings) == 1

        # Zero-drift alignment check
        diff_ab = compare_docs(pa, pb)
        rows = diff_ab["rows"]
        summary = diff_ab["summary"]
        print("Summary A vs B:", summary)
        assert summary["equal"] == 3, f"Expected 3 equal blocks, got {summary}"
        assert summary["modified"] == 3, f"Expected 3 modified (1 para, 1 table, 1 image), got {summary}"
        assert summary["deleted"] == 1, f"Expected 1 deleted paragraph, got {summary}"
        assert summary["inserted"] == 3, f"Expected 3 inserted paragraphs, got {summary}"

        # Last row ("Đoạn kết luận cuối cùng...") MUST be equal & locked on the exact same row!
        last_row = rows[-1]
        assert last_row["status"] == "equal", f"Expected final block equal/locked, got {last_row}"
        assert last_row["idx_a"] is not None and last_row["idx_b"] is not None

        # Modified sentence check
        mod_text_rows = [r for r in rows if r["status"] == "modified" and r["kind"] == "paragraph"]
        assert len(mod_text_rows) >= 1
        assert 'class="diff-del"' in mod_text_rows[0]["html_a"]
        assert 'class="diff-ins"' in mod_text_rows[0]["html_b"]

        # Table row-level diff + dark header contrast check
        tbl_rows = [r for r in rows if r["kind"] == "table"]
        assert len(tbl_rows) == 1 and tbl_rows[0]["status"] == "modified"
        assert "tr-ins" in tbl_rows[0]["html_b"]
        assert "cell-mod" in tbl_rows[0]["html_b"]
        assert "background:#1F4E79" in tbl_rows[0]["html_b"], "Dark table header shading must be preserved!"

        # Packed side-by-side (zero zig-zag) check: 1 del + 3 ins -> 1 paired_diff + 2 insert = 9 total rows
        paired_rows = [r for r in rows if r["status"] == "paired_diff"]
        assert len(paired_rows) == 1, f"Expected 1 paired_diff row, got {len(paired_rows)}"
        assert summary["total_rows"] == 9

        # Moved-block detection check
        dm1 = Document()
        dm1.add_paragraph("Đoạn mở đầu giữ cố định ở trên cùng của tài liệu thử nghiệm.")
        dm1.add_paragraph("Mục 3.3.3 Cách tính và kiểm chứng bước hoán đổi PAM trong thuật toán gốc.")
        dm1.add_paragraph("Đoạn giữa cố định để ngăn hai vị trí không liền nhau trong văn bản.")
        dm2 = Document()
        dm2.add_paragraph("Đoạn mở đầu giữ cố định ở trên cùng của tài liệu thử nghiệm.")
        dm2.add_paragraph("Đoạn giữa cố định để ngăn hai vị trí không liền nhau trong văn bản.")
        dm2.add_paragraph("Mục 3.3.3 Cách tính và kiểm chứng bước hoán đổi PAM trong thuật toán gốc.")
        pm1_path, pm2_path = tmp_dir / "move1.docx", tmp_dir / "move2.docx"
        dm1.save(str(pm1_path))
        dm2.save(str(pm2_path))
        move_diff = compare_docs(parse_docx(str(pm1_path), "m1"), parse_docx(str(pm2_path), "m2"))
        assert move_diff["summary"]["moved"] == 1, f"Expected 1 moved block, got {move_diff['summary']}"
        pm1_path.unlink()
        pm2_path.unlink()

        # Compatibility Mode VML (o:relid + v:fill) & AlternateContent & anchored-vs-standalone image test
        import zipfile
        compat_a = tmp_dir / "compat_a.docx"
        compat_b = tmp_dir / "compat_b.docx"
        png_bytes = _make_png((20, 120, 200))
        # Slightly re-encoded JPEG of same solid color to test perceptual similarity
        jpg_buf = io.BytesIO()
        Image.new("RGB", (64, 48), (20, 120, 200)).save(jpg_buf, format="JPEG", quality=85)
        jpg_bytes = jpg_buf.getvalue()

        with zipfile.ZipFile(compat_a, "w") as zf:
            zf.writestr("word/media/pic1.png", png_bytes)
            zf.writestr("word/media/pic2.png", png_bytes)
            zf.writestr(
                "word/_rels/document.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic1.png"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic2.png"/>'
                '</Relationships>',
            )
            zf.writestr(
                "word/document.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:v="urn:schemas-microsoft-com:vml" '
                'xmlns:o="urn:schemas-microsoft-com:office:office" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
                '<w:body>'
                '<w:p><w:r><w:t>Đoạn văn có ảnh neo ngay trong cùng đoạn.</w:t></w:r>'
                '<w:r><w:pict><v:shape><v:imagedata o:relid="rId1"/></v:shape></w:pict></w:r></w:p>'
                '<w:p><w:r><mc:AlternateContent>'
                '<mc:Choice Requires="wps"><w:drawing><a:blip r:embed="rId2"/></w:drawing></mc:Choice>'
                '<mc:Fallback><w:pict><v:rect><v:fill r:id="rId2"/></v:rect></w:pict></mc:Fallback>'
                '</mc:AlternateContent></w:r></w:p>'
                '<w:p><w:r><w:t>Hình 1.3. Chú thích ảnh</w:t></w:r></w:p>'
                '</w:body></w:document>',
            )

        with zipfile.ZipFile(compat_b, "w") as zf:
            zf.writestr("word/media/pic1.jpg", jpg_bytes)
            zf.writestr("word/media/pic2.png", png_bytes)
            zf.writestr(
                "word/_rels/document.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic1.jpg"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic2.png"/>'
                '</Relationships>',
            )
            zf.writestr(
                "word/document.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                '<w:body>'
                '<w:p><w:r><w:t>Đoạn văn có ảnh neo ngay trong cùng đoạn.</w:t></w:r></w:p>'
                '<w:p><w:r><w:drawing><a:blip r:embed="rId1"/></w:drawing></w:r></w:p>'
                '<w:p><w:r><w:drawing><a:blip r:embed="rId2"/></w:drawing></w:r></w:p>'
                '<w:p><w:r><w:t>Hình 1.3. Chú thích ảnh</w:t></w:r></w:p>'
                '</w:body></w:document>',
            )

        pca = parse_docx(str(compat_a), "ca")
        pcb = parse_docx(str(compat_b), "cb")
        assert pca.stats["images"] == 2, f"Expected 2 compat images (no dupes), got {pca.stats}"
        assert pcb.stats["images"] == 2
        cdiff = compare_docs(pca, pcb)
        assert cdiff["summary"]["total_rows"] == 4, f"Anchored & standalone images must align cleanly: {cdiff['summary']}"
        assert cdiff["rows"][0]["status"] == "equal"
        assert cdiff["rows"][1]["kind"] == "image" and "Ảnh gần giống hệt" in cdiff["rows"][1]["html_a"]
        assert cdiff["rows"][2]["status"] == "equal" and cdiff["rows"][2]["kind"] == "image"
        assert cdiff["rows"][3]["status"] == "equal"
        compat_a.unlink()
        compat_b.unlink()

        # Image change check
        img_rows = [r for r in rows if r["kind"] == "image"]
        assert len(img_rows) == 1 and img_rows[0]["status"] == "modified"
        assert "Ảnh bản A khác" in img_rows[0]["html_a"]

        # Identical docs check
        diff_ac = compare_docs(pa, pc)
        assert diff_ac["summary"]["similarity"] == 100.0
        assert diff_ac["summary"]["diff_count"] == 0

        # Standalone HTML export check
        report_html = export_diff_to_standalone_html(diff_ab)
        assert "01_Ban_Goc_A.docx" in report_html and "02_Ban_Sua_B.docx" in report_html

        # Real-world docx check if available in scratch
        real_docx = Path(os.environ.get("REAL_DOCX_FIXTURE", "__none__"))
        if real_docx.is_file():
            pr = parse_docx(str(real_docx), "realDoc")
            assert pr.error is None and pr.stats["blocks"] > 0
            print(f"Real DOCX parsed OK: {pr.name} -> {pr.stats}")

        # Full HTTP server integration test
        reg = DocumentRegistry()
        reg.add_paths([str(tmp_dir)])
        srv = create_server(reg, DialogCallbacks(), host="127.0.0.1", port=0, is_desktop=True)
        port = srv.server_address[1]
        t_srv = threading.Thread(target=srv.serve_forever, daemon=True)
        t_srv.start()
        try:
            base = f"http://127.0.0.1:{port}"
            with urllib.request.urlopen(f"{base}/") as r:
                assert r.status == 200 and b"WordDiff" in r.read()
            with urllib.request.urlopen(f"{base}/static/app.js") as r:
                assert r.status == 200
            with urllib.request.urlopen(f"{base}/api/files") as r:
                files = json.loads(r.read().decode("utf-8"))["files"]
                assert len(files) == 3
            id_a, id_b, id_c = files[0]["id"], files[1]["id"], files[2]["id"]
            with urllib.request.urlopen(f"{base}/api/preview?id={id_a}") as r:
                prev = json.loads(r.read().decode("utf-8"))
                assert prev["stats"]["blocks"] == pa.stats["blocks"]
            with urllib.request.urlopen(f"{base}/api/compare?a={id_a}&b={id_b}") as r:
                cmp_res = json.loads(r.read().decode("utf-8"))
                assert cmp_res["summary"]["diff_count"] == summary["diff_count"]
            with urllib.request.urlopen(f"{base}/api/batch-scores?base={id_a}") as r:
                scores = json.loads(r.read().decode("utf-8"))["scores"]
                assert scores[id_c]["similarity"] == 100.0
                assert scores[id_b]["similarity"] < 100.0
            # Media fetch check
            media_name = next(iter(pa.media.keys()))
            with urllib.request.urlopen(f"{base}/api/media/{id_a}/{media_name}") as r:
                assert r.status == 200 and r.read().startswith(b"\x89PNG")
            print("HTTP API integration: ALL PASSED")
        finally:
            srv.shutdown()
            srv.server_close()

    print("ALL ENGINE & API TESTS PASSED!")


def test_qt_zero_drift_dom() -> None:
    import sys
    try:
        from PySide6.QtCore import QTimer, QUrl
        from PySide6.QtWebEngineCore import QWebEnginePage
        from PySide6.QtWebEngineWidgets import QWebEngineView
        from PySide6.QtWidgets import QApplication
    except ImportError:
        if "pytest" in sys.modules:
            sys.modules["pytest"].skip("PySide6 desktop optional dependency not installed")
        return

    with tempfile.TemporaryDirectory() as td:
        tmp_dir = Path(td)
        _create_sample_docs(tmp_dir)
        reg = DocumentRegistry()
        reg.add_paths([str(tmp_dir)])
        srv = create_server(reg, DialogCallbacks(), host="127.0.0.1", port=0, is_desktop=True)
        port = srv.server_address[1]
        threading.Thread(target=srv.serve_forever, daemon=True).start()

        qa = QApplication.instance() or QApplication(sys.argv)
        js_errors: list[str] = []
        probe_result: dict = {}

        class LoggingPage(QWebEnginePage):
            def javaScriptConsoleMessage(self, level, message, lineNumber, sourceID):
                if int(level) >= 2:
                    js_errors.append(f"L{lineNumber}: {message}")

        view = QWebEngineView()
        view.resize(1360, 820)
        page = LoggingPage(view)
        view.setPage(page)
        view.show()

        def inspect_dom() -> None:
            js = """
            (() => {
              const rows = Array.from(document.querySelectorAll('#diffGrid .diff-row'));
              let maxTopDrift = 0;
              let maxHeightDrift = 0;
              for (const r of rows) {
                const cells = r.querySelectorAll('.diff-cell');
                if (cells.length === 2) {
                  const a = cells[0].getBoundingClientRect();
                  const b = cells[1].getBoundingClientRect();
                  maxTopDrift = Math.max(maxTopDrift, Math.abs(a.top - b.top));
                  maxHeightDrift = Math.max(maxHeightDrift, Math.abs(a.height - b.height));
                }
              }
              return JSON.stringify({
                rowCount: rows.length,
                maxTopDrift,
                maxHeightDrift,
                simText: document.getElementById('simBadge')?.textContent || '',
                sidebarCount: document.querySelectorAll('#fileList .file-item').length
              });
            })();
            """
            def on_res(val):
                if isinstance(val, str):
                    probe_result.update(json.loads(val))
                elif isinstance(val, dict):
                    probe_result.update(val)
                qa.quit()
            page.runJavaScript(js, 0, on_res)

        def on_loaded(ok: bool) -> None:
            probe_result["loaded"] = ok
            QTimer.singleShot(800, inspect_dom)

        view.loadFinished.connect(on_loaded)
        QTimer.singleShot(9000, qa.quit)
        view.setUrl(QUrl(f"http://127.0.0.1:{port}"))
        qa.exec()
        srv.shutdown()
        srv.server_close()

        print("Qt DOM Probe:", probe_result, "JS Errors:", js_errors)
        assert probe_result.get("loaded") is True, f"Load failed: {probe_result}"
        assert not js_errors, f"JS console errors: {js_errors}"
        assert probe_result.get("sidebarCount") == 3, f"Expected 3 sidebar items: {probe_result}"
        assert probe_result.get("rowCount") == 9, f"Expected 9 aligned rows: {probe_result}"
        assert probe_result.get("maxTopDrift", 999) < 0.5, f"Vertical drift detected! {probe_result}"
        assert probe_result.get("maxHeightDrift", 999) < 0.5, f"Row height mismatch! {probe_result}"
        print("ZERO-DRIFT LIVE CHROMIUM DOM VERIFICATION PASSED (0.0px drift)!")


if __name__ == "__main__":
    import sys
    test_engine_and_api()
    if "--qt-dom" in sys.argv:
        test_qt_zero_drift_dom()
