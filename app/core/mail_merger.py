# VoterMail Engine — High-Volume Word & Excel DPT Mail-Merge Automation
# Created by Danang Satria (https://github.com/Smurffahh/votermail-engine)

__author__ = "Danang Satria"

import copy
import gc
import math
import os
from pathlib import Path
import re
import shutil
import tempfile
import threading
import time
from typing import Any, Callable
import zipfile
import docx
from lxml import etree
from pypdf import PdfReader, PdfWriter
import pythoncom
import win32com.client

from app.config.settings import (
    DEFAULT_PDF_BATCH_SHEETS,
    TEMP_DIR,
    WORD_COM_RECYCLE_SHEETS,
    get_optimal_batch_size,
)
from app.config.version import __version__, __author__, __repository__
from app.core.excel_scanner import VoterData, build_voter_address
from app.core.security import (
    check_file_accessible_for_writing,
    safe_delete_file,
    to_win_abs_path,
    validate_safe_template_tags,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
WPS_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
WPG_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
V_NS = "urn:schemas-microsoft-com:vml"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
WP14_NS = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
XML_NS = "http://www.w3.org/XML/1998/namespace"

DEFAULT_OOXML_NAMESPACES = {
    "mc": MC_NS,
    "w": W_NS,
    "w14": W14_NS,
    "wp14": WP14_NS,
    "wp": WP_NS,
    "v": V_NS,
    "wps": WPS_NS,
    "pic": PIC_NS,
    "wpg": WPG_NS,
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
}

W_P = f"{{{W_NS}}}p"
W_PPR = f"{{{W_NS}}}pPr"
W_PAGE_BREAK_BEFORE = f"{{{W_NS}}}pageBreakBefore"
W_BODY = f"{{{W_NS}}}body"
W_SECT_PR = f"{{{W_NS}}}sectPr"
W_T = f"{{{W_NS}}}t"
W_VAL = f"{{{W_NS}}}val"
MC_FALLBACK = f"{{{MC_NS}}}Fallback"
XML_SPACE = f"{{{XML_NS}}}space"

DRAWING_ID_TAGS = frozenset({
    f"{{{WP_NS}}}docPr",
    f"{{{PIC_NS}}}cNvPr",
    f"{{{WPS_NS}}}cNvPr",
    f"{{{WPG_NS}}}cNvPr",
})
VML_ID_TAGS = frozenset({
    f"{{{V_NS}}}shape",
    f"{{{V_NS}}}group",
    f"{{{V_NS}}}rect",
    f"{{{V_NS}}}oval",
    f"{{{V_NS}}}line",
})

PLACEHOLDER_PATTERN = re.compile(r"\{\{\s*([a-zA-Z_][a-zA-Z0-9_]*)\s*\}\}")
SPLIT_TAG_SPAN_PATTERN = re.compile(r"\{\{.*?\}\}", re.DOTALL)


def _set_text_preserving_space(t_elem: etree._Element, value: str) -> None:
    t_elem.text = value
    if value and (value[0].isspace() or value[-1].isspace()):
        t_elem.set(XML_SPACE, "preserve")
    elif not value and XML_SPACE in t_elem.attrib:
        del t_elem.attrib[XML_SPACE]


def _collect_own_paragraph_t_nodes(p_elem: etree._Element) -> list[etree._Element]:
    # Hentikan penelusuran pada mc:Fallback dan <w:p> bersarang (textbox) agar fragmen run tiap paragraf tidak tercampur.
    collected: list[etree._Element] = []
    stack = list(reversed(list(p_elem)))
    while stack:
        node = stack.pop()
        tag = node.tag
        if tag == MC_FALLBACK or tag == W_P:
            continue
        if tag == W_T:
            collected.append(node)
        children = list(node)
        if children:
            stack.extend(reversed(children))
    return collected


def normalize_split_placeholder_runs(xml_root: etree._Element) -> None:
    # Gabungkan placeholder {{...}} yang terpecah Word ke <w:t> pembuka sambil menjaga <w:rPr> tiap run.
    stack: list[etree._Element] = [xml_root]
    while stack:
        node = stack.pop()
        if node.tag == MC_FALLBACK:
            continue
        if node.tag == W_P:
            t_nodes = _collect_own_paragraph_t_nodes(node)
            if t_nodes:
                texts = [t.text or "" for t in t_nodes]
                full_text = "".join(texts)
                if "{{" in full_text and "}}" in full_text:
                    matches = list(SPLIT_TAG_SPAN_PATTERN.finditer(full_text))
                    if matches:
                        segments: list[tuple[int, int]] = []
                        cursor = 0
                        for txt in texts:
                            next_cursor = cursor + len(txt)
                            segments.append((cursor, next_cursor))
                            cursor = next_cursor

                        changed_indices: set[int] = set()
                        for m in reversed(matches):
                            m_start, m_end = m.start(), m.end()
                            first_idx = next(
                                (i for i, (s, e) in enumerate(segments) if s <= m_start < e),
                                None,
                            )
                            last_idx = next(
                                (i for i, (s, e) in enumerate(segments) if s < m_end <= e),
                                None,
                            )
                            if first_idx is None or last_idx is None or first_idx >= last_idx:
                                continue

                            local_start = m_start - segments[first_idx][0]
                            local_end = m_end - segments[last_idx][0]
                            texts[first_idx] = texts[first_idx][:local_start] + m.group(0)
                            changed_indices.add(first_idx)
                            for k in range(first_idx + 1, last_idx):
                                texts[k] = ""
                                changed_indices.add(k)
                            texts[last_idx] = texts[last_idx][local_end:]
                            changed_indices.add(last_idx)

                        for idx in changed_indices:
                            _set_text_preserving_space(t_nodes[idx], texts[idx])

        children = list(node)
        if children:
            stack.extend(reversed(children))


def _sanitize_ooxml_root_inplace(root: etree._Element, renumber_ids: bool = True) -> None:
    ns = {k: v for k, v in root.nsmap.items() if k is not None}
    ns.update({k: v for k, v in DEFAULT_OOXML_NAMESPACES.items() if k not in ns})

    ign_qname = f"{{{MC_NS}}}Ignorable"
    tokens = set(root.attrib.get(ign_qname, "").split())
    tokens.update(["w14", "wp14"])
    root.attrib[ign_qname] = " ".join(sorted(tokens))

    for ac in root.xpath(".//mc:AlternateContent", namespaces=ns):
        choices = ac.xpath("./mc:Choice", namespaces=ns)
        fallbacks = ac.xpath("./mc:Fallback", namespaces=ns)
        if choices and fallbacks:
            choice_texts = [
                t.text.strip()
                for t in choices[0].xpath(".//w:t", namespaces=ns)
                if t.text and t.text.strip()
            ]
            choice_textpaths = [
                tp.strip()
                for tp in choices[0].xpath(".//v:textpath/@string", namespaces=ns)
                if tp and tp.strip()
            ]
            combined_choice = set(choice_texts) | set(choice_textpaths)
            if combined_choice:
                for t in fallbacks[0].xpath(".//w:t", namespaces=ns):
                    if t.text and t.text.strip() in combined_choice:
                        t.text = ""

    empty_shapes = []
    for s in root.xpath(".//v:shape", namespaces=ns):
        has_fill = s.attrib.get("filled", "t").lower() not in ("f", "false", "0")
        has_stroke = s.attrib.get("stroked", "t").lower() not in ("f", "false", "0")
        text_runs = s.xpath(".//w:t[normalize-space(text()) != '']", namespaces=ns)
        textpaths = s.xpath(".//v:textpath", namespaces=ns)
        if not has_fill and not has_stroke and not text_runs and not textpaths:
            empty_shapes.append(s)
    for s in empty_shapes:
        parent = s.getparent()
        if parent is not None:
            parent.remove(s)

    if renumber_ids:
        for i, s in enumerate(root.xpath(".//v:shape | .//v:group | .//v:rect | .//v:oval | .//v:line", namespaces=ns), start=1025):
            s.set("id", f"_x0000_s{i}")
        for i, d in enumerate(root.xpath(".//wp:docPr", namespaces=ns), start=1):
            d.set("id", str(i))
        for i, c in enumerate(root.xpath(".//wps:cNvPr | .//pic:cNvPr | .//wpg:cNvPr", namespaces=ns), start=1001):
            c.set("id", str(i))


def _ensure_page_break_before(nodes: list[etree._Element]) -> None:
    # Pakai pageBreakBefore di awal lembar baru daripada paragraf <w:br/> kosong agar template F4 padat tidak melahirkan halaman kosong.
    first_p: etree._Element | None = None
    for node in nodes:
        if node.tag == W_P:
            first_p = node
            break
        nested_p = node.find(f".//{W_P}")
        if nested_p is not None:
            first_p = nested_p
            break

    if first_p is None:
        return

    p_pr = first_p.find(W_PPR)
    if p_pr is None:
        p_pr = etree.Element(W_PPR)
        first_p.insert(0, p_pr)

    pbb = p_pr.find(W_PAGE_BREAK_BEFORE)
    if pbb is None:
        p_pr.append(etree.Element(W_PAGE_BREAK_BEFORE))
    elif W_VAL in pbb.attrib:
        del pbb.attrib[W_VAL]


def _substitute_and_renumber_subtree(
    root_node: etree._Element,
    context: dict[str, str],
    drawing_counter: list[int],
    vml_counter: list[int],
) -> None:
    # Traversal iteratif 1x per lembar: hindari XPath global agar penyusunan tetap O(N) & <w:t> aman terhadap karakter XML.
    stack: list[tuple[etree._Element, bool]] = [(root_node, False)]
    while stack:
        elem, in_fallback = stack.pop()
        tag = elem.tag
        next_fallback = in_fallback or (tag == MC_FALLBACK)

        if not next_fallback and tag == W_T and elem.text and "{{" in elem.text:
            new_text = PLACEHOLDER_PATTERN.sub(lambda m: context.get(m.group(1), ""), elem.text)
            if new_text != elem.text:
                _set_text_preserving_space(elem, new_text)

        if tag in DRAWING_ID_TAGS:
            elem.set("id", str(drawing_counter[0]))
            drawing_counter[0] += 1
        elif tag in VML_ID_TAGS:
            elem.set("id", f"_x0000_s{vml_counter[0]}")
            vml_counter[0] += 1

        children = list(elem)
        if children:
            for child in reversed(children):
                stack.append((child, next_fallback))


class FastDocxBatchBuilder:
    def __init__(self, template_docx_path: str | Path) -> None:
        self.template_docx_path = to_win_abs_path(template_docx_path)
        self._static_entries: list[tuple[str, bytes]] = []
        self._root_tag: str = f"{{{W_NS}}}document"
        self._root_attrib: dict[str, str] = {}
        self._root_nsmap: dict[str | None, str] = {}
        self._page_blueprint_nodes: list[etree._Element] = []
        self._sect_pr_node: etree._Element | None = None
        self.requires_fallback: bool = False
        self._loaded: bool = False

    def load_template_blueprint(self) -> None:
        if self._loaded:
            return
        if not os.path.exists(self.template_docx_path):
            raise FileNotFoundError(f"Template Word tidak ditemukan: {self.template_docx_path}")

        static_entries: list[tuple[str, bytes]] = []
        document_xml_bytes: bytes | None = None

        with zipfile.ZipFile(self.template_docx_path, "r") as zin:
            for item in zin.infolist():
                raw_data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    document_xml_bytes = raw_data
                    static_entries.append((item.filename, b""))
                else:
                    static_entries.append((item.filename, raw_data))

        if document_xml_bytes is None:
            raise ValueError("Struktur .docx tidak valid: word/document.xml tidak ditemukan.")

        doc_root = etree.fromstring(document_xml_bytes)
        normalize_split_placeholder_runs(doc_root)
        _sanitize_ooxml_root_inplace(doc_root, renumber_ids=False)

        body = doc_root.find(W_BODY)
        if body is None:
            raise ValueError("Struktur .docx tidak valid: <w:body> tidak ditemukan.")

        visible_texts: list[str] = []
        complex_jinja = False
        stack: list[etree._Element] = [body]
        while stack:
            node = stack.pop()
            if node.tag == MC_FALLBACK:
                continue
            if node.tag == W_T and node.text:
                t_val = node.text
                visible_texts.append(t_val)
                if "{%" in t_val or "{#" in t_val:
                    complex_jinja = True
                elif "{{" in t_val:
                    stripped = PLACEHOLDER_PATTERN.sub("", t_val)
                    if "{{" in stripped or "}}" in stripped:
                        complex_jinja = True
            children = list(node)
            if children:
                stack.extend(reversed(children))

        is_safe, tag_err = validate_safe_template_tags(" ".join(visible_texts))
        if not is_safe:
            raise ValueError(tag_err)

        if complex_jinja:
            self.requires_fallback = True

        sect_nodes = [c for c in body if c.tag == W_SECT_PR]
        last_sect = sect_nodes[-1] if sect_nodes else None
        blueprint_nodes = [c for c in body if c is not last_sect]

        self._static_entries = static_entries
        self._root_tag = doc_root.tag
        self._root_attrib = dict(doc_root.attrib)
        self._root_nsmap = {k: v for k, v in doc_root.nsmap.items()}
        self._page_blueprint_nodes = blueprint_nodes
        self._sect_pr_node = last_sect
        self._loaded = True

    def build_batch_docx(
        self,
        batch_contexts: list[dict[str, Any]],
        output_docx_path: str | Path,
    ) -> str:
        if not self._loaded:
            self.load_template_blueprint()

        if not batch_contexts:
            raise ValueError("Batch context kosong.")

        abs_out = to_win_abs_path(output_docx_path)
        Path(abs_out).parent.mkdir(parents=True, exist_ok=True)

        doc_elem = etree.Element(self._root_tag, attrib=self._root_attrib, nsmap=self._root_nsmap)
        body_elem = etree.SubElement(doc_elem, W_BODY)

        drawing_counter = [1]
        vml_counter = [1025]

        for sheet_idx, raw_ctx in enumerate(batch_contexts):
            safe_ctx = {str(k): "" if v is None else str(v) for k, v in raw_ctx.items()}
            cloned_nodes = [copy.deepcopy(bp_node) for bp_node in self._page_blueprint_nodes]

            if sheet_idx > 0:
                _ensure_page_break_before(cloned_nodes)

            for cloned in cloned_nodes:
                _substitute_and_renumber_subtree(cloned, safe_ctx, drawing_counter, vml_counter)
                body_elem.append(cloned)

        if self._sect_pr_node is not None:
            body_elem.append(copy.deepcopy(self._sect_pr_node))

        xml_bytes = etree.tostring(doc_elem, xml_declaration=True, encoding="utf-8", standalone="yes")

        # Kompresi level 1 cukup karena berkas batch di data/temp/ hanya bersifat sementara sebelum konversi PDF.
        with zipfile.ZipFile(abs_out, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1) as zout:
            for fname, data in self._static_entries:
                if fname == "word/document.xml":
                    zout.writestr(fname, xml_bytes)
                else:
                    zout.writestr(fname, data)

        return abs_out


class WordComSession:
    # Memelihara 1 proses WINWORD.EXE lintas batch/Kadus dan mendaur ulangnya tiap 400 lembar agar RAM laptop 4 GB datar.
    def __init__(self, recycle_sheets: int = WORD_COM_RECYCLE_SHEETS) -> None:
        self.recycle_sheets = max(1, int(recycle_sheets))
        self._word: Any = None
        self._active_doc: Any = None
        self._coinitialized = False
        self._sheets_exported = 0

    def __enter__(self) -> "WordComSession":
        pythoncom.CoInitialize()
        self._coinitialized = True
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        self.close()

    def _start_word(self) -> None:
        word = win32com.client.DispatchEx("Word.Application")
        for attr, val in (
            ("Visible", False),
            ("DisplayAlerts", 0),
            ("ScreenUpdating", False),
            ("AutomationSecurity", 3),  # msoAutomationSecurityForceDisable: blokir makro berbahaya
        ):
            try:
                setattr(word, attr, val)
            except Exception:
                pass

        try:
            opts = word.Options
            for opt_attr, opt_val in (
                ("CheckSpellingAsYouType", False),
                ("CheckGrammarAsYouType", False),
                ("Pagination", False),
                ("SaveNormalPrompt", False),
            ):
                try:
                    setattr(opts, opt_attr, opt_val)
                except Exception:
                    pass
        except Exception:
            pass

        self._word = word
        self._sheets_exported = 0

    def _quit_word(self) -> None:
        if self._active_doc is not None:
            try:
                self._active_doc.Close(0)
            except Exception:
                pass
            self._active_doc = None

        if self._word is not None:
            try:
                self._word.Quit(0)
            except Exception:
                try:
                    self._word.Quit()
                except Exception:
                    pass
            self._word = None

        gc.collect()

    def _recycle_word(self) -> None:
        self._quit_word()
        self._start_word()

    def close(self) -> None:
        try:
            self._quit_word()
        finally:
            if self._coinitialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
                self._coinitialized = False

    def _open_doc_fast(self, abs_docx: str) -> Any:
        if self._word is None:
            self._start_word()
        try:
            return self._word.Documents.Open(
                FileName=abs_docx,
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                NoEncodingDialog=True,
                OpenAndRepair=False,
            )
        except Exception:
            return self._word.Documents.Open(abs_docx, False, True, False)

    def _export_active_doc_pdf(self, doc: Any, abs_pdf: str) -> tuple[bool, str]:
        last_error = ""
        for attempt in range(3):
            try:
                doc.ExportAsFixedFormat(
                    OutputFileName=abs_pdf,
                    ExportFormat=17,
                    OpenAfterExport=False,
                    OptimizeFor=0,
                    CreateBookmarks=0,
                    DocStructureTags=False,
                    BitmapMissingFonts=True,
                    UseISO19005_1=False,
                )
                return True, ""
            except Exception as e1:
                last_error = f"Tier 1 (ExportAsFixedFormat): {e1}"

            try:
                doc.ExportAsFixedFormat(abs_pdf, 17)
                return True, ""
            except Exception as e1b:
                last_error += f" | Tier 1b: {e1b}"

            try:
                doc.SaveAs2(abs_pdf, 17)
                return True, ""
            except Exception as e2:
                last_error += f" | Tier 2 (SaveAs2): {e2}"

            try:
                doc.SaveAs(abs_pdf, 17)
                return True, ""
            except Exception as e3:
                last_error += f" | Tier 3 (SaveAs): {e3}"

            if attempt < 2:
                time.sleep(0.5)

        return False, last_error

    def export_docx_to_pdf(
        self,
        docx_path: str | Path,
        pdf_path: str | Path,
        sheet_count: int = 1,
    ) -> tuple[bool, str, str]:
        abs_docx = to_win_abs_path(docx_path)
        abs_pdf = to_win_abs_path(pdf_path)

        if not os.path.exists(abs_docx):
            return False, f"File docx tidak ditemukan: {abs_docx}", abs_pdf

        Path(abs_pdf).parent.mkdir(parents=True, exist_ok=True)

        if self._word is not None and self._sheets_exported >= self.recycle_sheets:
            self._recycle_word()

        doc = None
        try:
            doc = self._open_doc_fast(abs_docx)
            self._active_doc = doc
            ok, export_err = self._export_active_doc_pdf(doc, abs_pdf)
            if not ok:
                # Pulihkan COM sekali jika proses WINWORD tiba-tiba terputus saat beban berat.
                try:
                    doc.Close(0)
                except Exception:
                    pass
                self._active_doc = None
                doc = None
                self._recycle_word()
                doc = self._open_doc_fast(abs_docx)
                self._active_doc = doc
                ok, retry_err = self._export_active_doc_pdf(doc, abs_pdf)
                if not ok:
                    return False, f"Gagal mengekspor PDF melalui MS Word: {retry_err or export_err}", abs_pdf

            self._sheets_exported += max(1, int(sheet_count))
            return True, "Berhasil", abs_pdf
        except Exception as exc:
            return False, f"Word COM error: {exc}", abs_pdf
        finally:
            if doc is not None:
                try:
                    doc.Close(0)
                except Exception:
                    pass
                self._active_doc = None


def apply_pdf_metadata(pdf_path: str, kadus_name: str = "") -> None:
    writer: PdfWriter | None = None
    try:
        reader = PdfReader(pdf_path)
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)

        title_str = f"Surat Pemberitahuan Pemilih - {kadus_name}" if kadus_name else "Surat Pemberitahuan Pemilih"
        metadata = {
            "/Title": title_str,
            "/Author": f"{__author__} (VoterMail Engine)",
            "/Creator": f"VoterMail Engine v{__version__} — Created by {__author__}",
            "/Producer": f"VoterMail Engine ({__repository__})",
        }
        writer.add_metadata(metadata)

        temp_pdf = f"{pdf_path}.meta.tmp"
        with open(temp_pdf, "wb") as f:
            writer.write(f)

        shutil.move(temp_pdf, pdf_path)
    except Exception:
        pass
    finally:
        if writer is not None:
            try:
                writer.close()
            except Exception:
                pass


def merge_pdf_batches(
    batch_pdf_paths: list[str | Path],
    output_pdf_path: str | Path,
    kadus_name: str = "",
) -> str:
    abs_target = to_win_abs_path(output_pdf_path)
    Path(abs_target).parent.mkdir(parents=True, exist_ok=True)
    writer = PdfWriter()
    temp_out = f"{abs_target}.merge.tmp"
    try:
        for batch_pdf in batch_pdf_paths:
            writer.append(to_win_abs_path(batch_pdf))

        title_str = f"Surat Pemberitahuan Pemilih - {kadus_name}" if kadus_name else "Surat Pemberitahuan Pemilih"
        writer.add_metadata(
            {
                "/Title": title_str,
                "/Author": f"{__author__} (VoterMail Engine)",
                "/Creator": f"VoterMail Engine v{__version__} — Created by {__author__}",
                "/Producer": f"VoterMail Engine ({__repository__})",
            }
        )

        with open(temp_out, "wb") as f:
            writer.write(f)

        shutil.move(temp_out, abs_target)
        return abs_target
    except Exception:
        if os.path.exists(temp_out):
            safe_delete_file(temp_out)
        raise
    finally:
        try:
            writer.close()
        except Exception:
            pass


def sanitize_merged_ooxml_shapes(docx_path: str) -> None:
    abs_path = to_win_abs_path(docx_path)
    if not os.path.exists(abs_path):
        return

    tmp_path = f"{abs_path}.sanitized.tmp"
    try:
        with zipfile.ZipFile(abs_path, "r") as zin:
            if "word/document.xml" not in zin.namelist():
                return
            with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "word/document.xml":
                        root = etree.fromstring(data)
                        _sanitize_ooxml_root_inplace(root, renumber_ids=True)
                        data = etree.tostring(root, xml_declaration=True, encoding="utf-8", standalone="yes")
                    zout.writestr(item, data)

        shutil.move(tmp_path, abs_path)
    except Exception:
        if os.path.exists(tmp_path):
            safe_delete_file(tmp_path)


def export_docx_to_pdf_via_word(docx_path: str, pdf_path: str) -> tuple[bool, str, str]:
    abs_docx = to_win_abs_path(docx_path)
    abs_pdf = to_win_abs_path(pdf_path)

    if not os.path.exists(abs_docx):
        return False, f"File docx tidak ditemukan: {abs_docx}", abs_pdf

    Path(abs_pdf).parent.mkdir(parents=True, exist_ok=True)
    sanitize_merged_ooxml_shapes(abs_docx)

    accessible, lock_err = check_file_accessible_for_writing(abs_pdf)
    if not accessible:
        stem = Path(abs_pdf).stem
        ext = Path(abs_pdf).suffix
        ts = int(time.time())
        fallback_pdf = to_win_abs_path(Path(abs_pdf).parent / f"{stem}_{ts}{ext}")
        fallback_ok, _ = check_file_accessible_for_writing(fallback_pdf)
        if fallback_ok:
            abs_pdf = fallback_pdf
        else:
            return False, lock_err, abs_pdf

    with WordComSession() as session:
        return session.export_docx_to_pdf(abs_docx, abs_pdf, sheet_count=1)


def _build_sheet_contexts(
    voters: list[VoterData],
    layout_mode: str = "2-UP",
    address_format: str | None = None,
) -> list[dict[str, str]]:
    contexts: list[dict[str, str]] = []
    if layout_mode == "1-UP":
        for v1 in voters:
            addr_1 = build_voter_address(v1, address_format) if address_format else v1.alamat
            ctx: dict[str, str] = {
                "nomor_1": str(v1.nomor or ""),
                "nama_1": str(v1.nama or ""),
                "jk_1": str(v1.jenis_kelamin or ""),
                "umur_1": str(v1.umur or ""),
                "alamat_1": str(addr_1 or ""),
                "nomor": str(v1.nomor or ""),
                "nama": str(v1.nama or ""),
                "jk": str(v1.jenis_kelamin or ""),
                "umur": str(v1.umur or ""),
                "alamat": str(addr_1 or ""),
            }
            for k, v in v1.extra_fields.items():
                val = str(v or "")
                ctx[k] = val
                ctx[f"{k}_1"] = val
            contexts.append(ctx)
    else:
        total = len(voters)
        for i in range(0, total, 2):
            v1 = voters[i]
            v2 = voters[i + 1] if (i + 1) < total else None
            addr_1 = build_voter_address(v1, address_format) if address_format else v1.alamat
            addr_2 = (build_voter_address(v2, address_format) if address_format else v2.alamat) if v2 else ""
            ctx = {
                "nomor_1": str(v1.nomor or ""),
                "nama_1": str(v1.nama or ""),
                "jk_1": str(v1.jenis_kelamin or ""),
                "umur_1": str(v1.umur or ""),
                "alamat_1": str(addr_1 or ""),
                "nomor_2": str(v2.nomor or "") if v2 else "",
                "nama_2": str(v2.nama or "") if v2 else "",
                "jk_2": str(v2.jenis_kelamin or "") if v2 else "",
                "umur_2": str(v2.umur or "") if v2 else "",
                "alamat_2": str(addr_2 or ""),
            }
            for k, v in v1.extra_fields.items():
                ctx[f"{k}_1"] = str(v or "")
            if v2:
                for k, v in v2.extra_fields.items():
                    ctx[f"{k}_2"] = str(v or "")
            contexts.append(ctx)
    return contexts


def _fallback_build_batch_docx_via_composer(
    abs_template: str,
    batch_contexts: list[dict[str, str]],
    output_docx_path: str,
    temp_dir: str,
    layout_mode: str,
) -> None:
    from docxcompose.composer import Composer
    from docxtpl import DocxTemplate

    page_files: list[str] = []
    for idx, ctx in enumerate(batch_contexts):
        tpl = DocxTemplate(abs_template)
        tpl.render(ctx)
        page_path = os.path.join(temp_dir, f"fallback_page_{idx}.docx")
        tpl.save(page_path)
        page_files.append(page_path)

    base_doc = docx.Document(page_files[0])
    composer = Composer(base_doc)
    for next_page in page_files[1:]:
        if layout_mode == "1-UP":
            composer.doc.add_page_break()
        composer.append(docx.Document(next_page))

    composer.save(output_docx_path)
    sanitize_merged_ooxml_shapes(output_docx_path)

    for pf in page_files:
        safe_delete_file(pf)


def merge_voters_to_pdf_via_word_com(
    template_docx_path: str,
    voters: list[VoterData],
    sheet_name: str,
    wilayah_name: str,
    output_pdf_path: str,
    progress_callback: Callable[[int, int, str], None] | None = None,
    phase_callback: Callable[[str, float], None] | None = None,
    cancel_event: threading.Event | None = None,
    layout_mode: str = "2-UP",
    address_format: str | None = None,
    word_session: WordComSession | None = None,
    batch_sheets: int | None = None,
) -> tuple[bool, int, str]:
    if not voters:
        return False, 0, "Daftar pemilih kosong."

    abs_template = to_win_abs_path(template_docx_path)
    abs_target_pdf = to_win_abs_path(output_pdf_path)
    Path(abs_target_pdf).parent.mkdir(parents=True, exist_ok=True)

    accessible, lock_err = check_file_accessible_for_writing(abs_target_pdf)
    if not accessible:
        return False, 0, lock_err

    temp_dir = tempfile.mkdtemp(prefix="mailmerge_work_", dir=str(TEMP_DIR))
    total_voters = len(voters)
    sheet_contexts = _build_sheet_contexts(voters, layout_mode=layout_mode, address_format=address_format)
    total_sheets = len(sheet_contexts)
    effective_batch_size = max(
        1,
        int(batch_sheets) if batch_sheets is not None else get_optimal_batch_size(total_sheets),
    )

    batches = [
        sheet_contexts[i : i + effective_batch_size]
        for i in range(0, total_sheets, effective_batch_size)
    ]
    total_batches = len(batches)
    display_name = wilayah_name or sheet_name
    voters_per_sheet = 1 if layout_mode == "1-UP" else 2

    owned_session: WordComSession | None = None
    try:
        if cancel_event is not None and cancel_event.is_set():
            return False, 0, "Proses mailing dibatalkan pengguna."

        if phase_callback:
            phase_callback(f"[{display_name}] Memuat blueprint template Word...", 0.0)

        builder = FastDocxBatchBuilder(abs_template)
        try:
            builder.load_template_blueprint()
        except ValueError:
            raise
        except Exception:
            builder.requires_fallback = True

        active_session = word_session
        if active_session is None:
            owned_session = WordComSession()
            owned_session.__enter__()
            active_session = owned_session

        batch_pdf_paths: list[str] = []
        processed_voters = 0

        for batch_idx, batch_ctx in enumerate(batches, start=1):
            if cancel_event is not None and cancel_event.is_set():
                return False, 0, "Proses mailing dibatalkan pengguna."

            pct_compose = (processed_voters / total_voters) * 0.92 if total_voters > 0 else 0.0
            if phase_callback:
                phase_callback(
                    f"[{display_name}] Menyusun surat Batch {batch_idx}/{total_batches} ({processed_voters:,}/{total_voters:,} pemilih)...",
                    pct_compose,
                )

            batch_docx_path = os.path.join(temp_dir, f"batch_{batch_idx:03d}.docx")
            batch_pdf_path = os.path.join(temp_dir, f"batch_{batch_idx:03d}.pdf")

            if not builder.requires_fallback:
                builder.build_batch_docx(batch_ctx, batch_docx_path)
            else:
                _fallback_build_batch_docx_via_composer(
                    abs_template,
                    batch_ctx,
                    batch_docx_path,
                    temp_dir,
                    layout_mode,
                )

            if cancel_event is not None and cancel_event.is_set():
                safe_delete_file(batch_docx_path)
                return False, 0, "Proses mailing dibatalkan pengguna."

            pct_export = min(0.95, pct_compose + 0.02)
            if phase_callback:
                phase_callback(
                    f"[{display_name}] Mengekspor PDF Batch {batch_idx}/{total_batches}...",
                    pct_export,
                )

            ok, msg, exported_batch_pdf = active_session.export_docx_to_pdf(
                batch_docx_path,
                batch_pdf_path,
                sheet_count=len(batch_ctx),
            )
            safe_delete_file(batch_docx_path)

            if not ok:
                if os.path.exists(abs_target_pdf):
                    safe_delete_file(abs_target_pdf)
                return False, 0, msg

            batch_pdf_paths.append(exported_batch_pdf)
            processed_voters = min(total_voters, processed_voters + len(batch_ctx) * voters_per_sheet)

            if progress_callback:
                progress_callback(processed_voters, total_voters, sheet_name)

        if cancel_event is not None and cancel_event.is_set():
            return False, 0, "Proses mailing dibatalkan pengguna."

        if phase_callback:
            merge_label = (
                f"[{display_name}] Menggabungkan {total_batches} batch PDF..."
                if total_batches > 1
                else f"[{display_name}] Menyelesaikan berkas PDF..."
            )
            phase_callback(merge_label, 0.96)

        merge_pdf_batches(batch_pdf_paths, abs_target_pdf, kadus_name=display_name)
        return True, total_sheets, "Berhasil"
    except Exception as exc:
        if os.path.exists(abs_target_pdf):
            safe_delete_file(abs_target_pdf)
        return False, 0, str(exc)
    finally:
        if owned_session is not None:
            owned_session.close()
        shutil.rmtree(temp_dir, ignore_errors=True)


def generate_preview_via_word(
    template_docx_path: str,
    sample_voters: list[VoterData],
    output_pdf_path: str,
    layout_mode: str = "2-UP",
    address_format: str | None = None,
) -> tuple[bool, str, str]:
    if not sample_voters:
        sample_voters = [
            VoterData(
                nomor="1",
                nama="ALIF MUBAROK",
                jenis_kelamin="Laki-laki",
                umur="21 Tahun",
                alamat="KARANGJENGKOL, RT 001 / RW 001",
                sheet_name="KADUS 1",
                wilayah="KADUS 1",
                row_index=12,
            ),
            VoterData(
                nomor="2",
                nama="HAYATUNISA",
                jenis_kelamin="Perempuan",
                umur="19 Tahun",
                alamat="KARANGJENGKOL, RT 001 / RW 001",
                sheet_name="KADUS 1",
                wilayah="KADUS 1",
                row_index=13,
            ),
        ]
    elif len(sample_voters) == 1 and layout_mode == "2-UP":
        sample_voters = [
            sample_voters[0],
            VoterData(
                nomor="2",
                nama="HAYATUNISA",
                jenis_kelamin="Perempuan",
                umur="19 Tahun",
                alamat="KARANGJENGKOL, RT 001 / RW 001",
                sheet_name=sample_voters[0].sheet_name,
                wilayah=sample_voters[0].wilayah,
                row_index=13,
            ),
        ]

    limit = 1 if layout_mode == "1-UP" else 2
    ok, _pages, msg = merge_voters_to_pdf_via_word_com(
        template_docx_path=template_docx_path,
        voters=sample_voters[:limit],
        sheet_name=sample_voters[0].sheet_name,
        wilayah_name=sample_voters[0].wilayah,
        output_pdf_path=output_pdf_path,
        layout_mode=layout_mode,
        address_format=address_format,
    )
    final_pdf = to_win_abs_path(output_pdf_path)
    return ok, msg, final_pdf
