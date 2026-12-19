import asyncio
import csv
import logging
import os
import sys
import zipfile

import ftfy
import requests
from azure.identity import DefaultAzureCredential
from langchain_community.document_loaders import (
    AzureAIDocumentIntelligenceLoader,
    BSHTMLLoader,
    CSVLoader,
    Docx2txtLoader,
    PyPDFLoader,
    TextLoader,
)
from langchain_core.documents import Document
from open_webui.env import (
    AIOHTTP_CLIENT_SESSION_SSL,
    GLOBAL_LOG_LEVEL,
    MINERU_MAX_MARKDOWN_BYTES,
    REQUESTS_VERIFY,
)
from open_webui.retrieval.loaders.datalab_marker import DatalabMarkerLoader
from open_webui.retrieval.loaders.external_document import ExternalDocumentLoader
from open_webui.retrieval.loaders.mineru import MinerULoader
from open_webui.retrieval.loaders.mistral import MistralLoader
from open_webui.retrieval.loaders.paddleocr_vl import PADDLEOCR_VL_SUPPORTED_EXTENSIONS, PaddleOCRVLLoader
from open_webui.utils.headers import get_user_groups_for_custom_headers
from open_webui.utils.json_codec import JSONCodec

logging.basicConfig(stream=sys.stdout, level=GLOBAL_LOG_LEVEL)
log = logging.getLogger(__name__)

known_source_ext = [
    'go',
    'py',
    'java',
    'sh',
    'bat',
    'ps1',
    'cmd',
    'js',
    'ts',
    'css',
    'cpp',
    'hpp',
    'h',
    'c',
    'cs',
    'sql',
    'log',
    'ini',
    'pl',
    'pm',
    'r',
    'dart',
    'dockerfile',
    'env',
    'php',
    'hs',
    'hsc',
    'lua',
    'nginxconf',
    'conf',
    'm',
    'mm',
    'plsql',
    'perl',
    'rb',
    'rs',
    'db2',
    'scala',
    'bash',
    'swift',
    'vue',
    'svelte',
    'ex',
    'exs',
    'erl',
    'tsx',
    'jsx',
    'hs',
    'lhs',
    'json',
    'yaml',
    'yml',
    'toml',
]

known_archive_ext = {'docx', 'epub', 'odt', 'pptx', 'xlsx'}
known_archive_content_types = {
    'application/epub+zip',
    'application/vnd.oasis.opendocument.text',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
}


class MsgOleLoader:
    """C2 (bas 2026-11-03): lenient .msg body reader via OLE property streams.

    unstructured's UnstructuredEmailLoader returns empty for many real client
    .msg files (complex/forwarded OLE). This reads the body straight from the
    OLE substg streams by PROPERTY-ID prefix (allows the type suffix some
    files use, e.g. __substg1.0_1000001F vs __substg1.0_1000) and decodes by
    property type (001F=Unicode, 001E=ASCII). Proven against corpus .msg that
    unstructured failed on. 100% local, no network (Invariant 9).
    """

    def __init__(self, file_path: str):
        self.file_path = file_path

    def load(self):
        from langchain_core.documents import Document

        text = self._extract()
        if not text:
            return []
        return [Document(page_content=text, metadata={"source": self.file_path})]

    async def aload(self):
        return self.load()

    def _extract(self) -> str:
        try:
            import olefile
        except ImportError:
            return ""
        try:
            ole = olefile.OleFileIO(self.file_path)
        except Exception:
            return ""
        with ole:
            # property-id -> (label, priority)
            props = {
                "1000": ("Body", 0),
                "0037": ("Subject", 1),
                "0C1A": ("Headers", 2),
            }
            found = []
            for stream in ole.listdir(streams=True, storages=False):
                if len(stream) != 1:
                    continue
                name = stream[0]
                if not name.startswith("__substg1.0_"):
                    continue
                rest = name[len("__substg1.0_"):]
                # rest is <4-hex property id> optionally + <4-hex type>
                pid = rest[:4]
                if pid not in props:
                    continue
                ptype = rest[4:8] if len(rest) >= 8 else ""
                try:
                    raw = ole.openstream(name).read()
                except Exception:
                    continue
                if ptype == "001E":
                    s = raw.decode("latin-1", "ignore")
                elif ptype == "001F":
                    # unicode: some writers prepend a 4-byte length; decode whole then trim
                    s = raw.decode("utf-16-le", "ignore")
                else:
                    s = raw.decode("utf-16-le", "ignore")
                s = s.strip()
                if s:
                    label, prio = props[pid]
                    found.append((prio, label, s))
            if not found:
                return ""
            found.sort(key=lambda x: x[0])
            seen, out = set(), []
            for _, _, s in found:
                key = s[:200]
                if key in seen:
                    continue
                seen.add(key)
                out.append(s)
            return "\n\n".join(out).strip()



class MailLoader:
    """C3 (bas 2026-11-03): .eml/.msg loader that extracts the BODY and the
    ATTACHMENT contents (text attachments inline; image attachments OCR'd via
    the local OCR backend). Replaces the bare <file/> reference problem: content
    reaches the model's context. 100% local (Invariant 9). Each attachment
    capped at ~30 pages (60k chars)."""

    ATTACH_CAP = 60000
    _TEXT_EXT = {".txt", ".md", ".csv", ".log", ".json", ".xml", ".html", ".htm", ".rtf"}
    _IMG_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"}
    _DOC_EXT = {".docx", ".dotx", ".xlsx", ".xls", ".doc"}

    def __init__(self, file_path: str):
        self.file_path = file_path

    def load(self):
        from langchain_core.documents import Document
        ext = os.path.splitext(self.file_path)[1].lower()
        try:
            if ext == ".eml":
                text = self._eml()
            elif ext == ".msg":
                text = self._msg()
            else:
                text = ""
        except Exception:
            text = ""
        if not text:
            return []
        return [Document(page_content=text, metadata={"source": self.file_path})]

    async def aload(self):
        return self.load()

    def _cap(self, s):
        if len(s) > self.ATTACH_CAP:
            return s[:self.ATTACH_CAP] + f"\n\n[... truncated at {self.ATTACH_CAP} of {len(s)} chars ...]"
        return s

    def _attach_text(self, name, data):
        if not data:
            return ""
        ext = os.path.splitext(name or "")[1].lower()
        tmp = None
        try:
            if ext in self._IMG_EXT:
                return self._ocr_image(name, data)
            if ext in self._TEXT_EXT:
                return self._cap(data.decode("utf-8", "ignore").strip())
            if ext in self._DOC_EXT or ext in (".eml", ".msg"):
                import tempfile
                fd, tmp = tempfile.mkstemp(suffix=ext)
                with os.fdopen(fd, "wb") as f:
                    f.write(data)
                return self._cap(self._parse_path(tmp, ext).strip())
            return f"[attachment {name}: {len(data)} bytes, type {ext or 'unknown'} not text-extracted]"
        except Exception as e:
            return f"[attachment {name}: extraction failed ({str(e)[:80]})]"
        finally:
            if tmp and os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass

    def _parse_path(self, path, ext):
        # Reuse the loader-selection logic for doc attachments (docx/xls/etc).
        try:
            if ext in self._DOC_EXT:
                if ext in (".docx", ".dotx"):
                    from docx import Document as Docx
                    d = Docx(path)
                    parts = [p.text for p in d.paragraphs if p.text]
                    for tbl in d.tables:
                        for row in tbl.rows:
                            parts.append("\t".join(c.text for c in row.cells))
                    return "\n".join(parts)
                if ext in (".xlsx", ".xls"):
                    return self._xls_text(path, ext)
                if ext == ".doc":
                    import subprocess
                    r = subprocess.run(["catdoc", path], capture_output=True, text=True)
                    return r.stdout or ""
            # nested eml/msg
            if ext == ".eml":
                return self._eml_file(path)
            if ext == ".msg":
                return self._msg_file(path)
        except Exception:
            return ""
        return ""

    def _xls_text(self, path, ext):
        try:
            if ext == ".xlsx":
                import openpyxl
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
                out = []
                for ws in wb.worksheets:
                    for row in ws.iter_rows(values_only=True):
                        cells = [str(c) for c in row if c is not None]
                        if cells:
                            out.append("\t".join(cells))
                return "\n".join(out)
            import xlrd
            wb = xlrd.open_workbook(path)
            out = []
            for sh in wb.sheets():
                for r in range(sh.nrows):
                    cells = [str(sh.cell_value(r, c)) for c in range(sh.ncols)]
                    if any(c.strip() for c in cells):
                        out.append("\t".join(cells))
            return "\n".join(out)
        except Exception:
            return ""

    def _ocr_image(self, name, data):
        # Route image attachment to the local OCR backend (ocr-backend:8002).
        import base64, json as _json, urllib.request
        try:
            b64 = base64.b64encode(data).decode()
            import mimetypes
            mt = mimetypes.guess_type(name)[0] or "image/png"
            payload = _json.dumps({
                "model": "ocr",
                "messages": [{"role": "user", "content": [
                    {"type": "text", "text": "Transcribe all text in this image."},
                    {"type": "image_url", "image_url": {"url": f"data:{mt};base64,{b64}"}},
                ]}],
                "max_tokens": 4000,
            }).encode()
            url = os.environ.get("OCR_VLLM_CHAT_URL", "http://ocr-backend:8002/v1/chat/completions")
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=60) as resp:
                r = _json.loads(resp.read())
            txt = r["choices"][0]["message"]["content"]
            return self._cap(txt.strip()) if txt else f"[image attachment {name}: OCR returned no text]"
        except Exception as e:
            return f"[image attachment {name}: OCR failed ({str(e)[:80]})]"

    def _eml(self):
        return self._eml_file(self.file_path)

    def _eml_file(self, path):
        import email
        from email import policy
        with open(path, "rb") as f:
            msg = email.message_from_binary_file(f, policy=policy.default)
        out = []
        for h in ("From", "To", "Cc", "Subject", "Date"):
            v = msg.get(h)
            if v:
                out.append(f"{h}: {v}")
        body = ""
        if msg.is_multipart():
            for part in msg.walk():
                ct = part.get_content_type()
                if ct == "text/plain":
                    body = part.get_content()
                    break
                if ct == "text/html" and not body:
                    import re as _re
                    body = _re.sub(r"<[^>]+>", " ", part.get_content())
        else:
            body = msg.get_content()
        if body:
            out.append("")
            out.append(body)
        # attachments
        if msg.is_multipart():
            for part in msg.walk():
                cd = part.get("Content-Disposition", "") or ""
                fn = part.get_filename()
                is_att = "attachment" in cd.lower() or (fn and not part.get_content_type().startswith("text/"))
                if not is_att:
                    continue
                fn = fn or "attachment"
                try:
                    payload = part.get_payload(decode=True)
                except Exception:
                    payload = None
                if not payload:
                    continue
                atxt = self._attach_text(fn, payload)
                if atxt:
                    out.append("")
                    out.append(f"[Attachment: {fn}]")
                    out.append(atxt)
        return "\n".join(out).strip()

    def _msg(self):
        return self._msg_file(self.file_path)

    def _msg_file(self, path):
        # body via MsgOleLoader logic + attachments via OLE attach streams
        body = MsgOleLoader(path)._extract() if MsgOleLoader else ""
        out = [body] if body else []
        # attachments from OLE __attach_version1.0_#NNNNNNNN streams
        try:
            import olefile
            ole = olefile.OleFileIO(path)
            with ole:
                attach_dirs = sorted({s[0] for s in ole.listdir(streams=True, storages=False)
                                      if len(s) > 1 and s[0].startswith("__attach_version1.0_")})
                for ad in attach_dirs:
                    # filename in __substg1.0_3001001F, data in __substg1.0_37010102
                    fname, data = "", None
                    try:
                        fnraw = ole.openstream([ad, "__substg1.0_3001001F"]).read()
                        fname = fnraw.decode("utf-16-le", "ignore").strip("\x00").strip()
                    except Exception:
                        pass
                    for datastream in ("__substg1.0_37010102", "__substg1.0_3701001F"):
                        try:
                            data = ole.openstream([ad, datastream]).read()
                            if data:
                                break
                        except Exception:
                            continue
                    if data:
                        atxt = self._attach_text(fname or "attachment", data)
                        if atxt:
                            out.append("")
                            out.append(f"[Attachment: {fname or 'attachment'}]")
                            out.append(atxt)
        except Exception:
            pass
        return "\n\n".join(x for x in out if x).strip()

class ExcelLoader:
    """Fallback Excel loader using pandas when unstructured is not installed."""

    def __init__(self, file_path):
        self.file_path = file_path

    def load(self) -> list[Document]:
        import pandas as pd

        text_parts = []
        xls = pd.ExcelFile(self.file_path)
        for sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name)
            text_parts.append(f'Sheet: {sheet_name}\n{df.to_string(index=False)}')
        return [
            Document(
                page_content='\n\n'.join(text_parts),
                metadata={'source': self.file_path},
            )
        ]


def get_csv_summary(filename: str, file_path: str, encoding: str) -> str | None:
    try:
        with open(file_path, newline='', encoding=encoding) as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample)
            except csv.Error:
                dialect = csv.excel

            total_rows = 0
            max_columns = 0
            headers = []
            for row in csv.reader(f, dialect):
                total_rows += 1
                max_columns = max(max_columns, len(row))
                if total_rows == 1:
                    headers = [header.lstrip('\ufeff') for header in row]
    except Exception:
        return None

    if total_rows == 0:
        return None

    return (
        f'Table: {total_rows} rows incl. header; '
        f'{max(total_rows - 1, 0)} data rows; '
        f'{max_columns} columns: {", ".join(headers)}.'
    )


class CSVLoaderWithSummary:
    def __init__(self, file_path: str, filename: str, encoding: str):
        self.file_path = file_path
        self.filename = filename
        self.encoding = encoding

    def load(self) -> list[Document]:
        docs = CSVLoader(self.file_path, encoding=self.encoding).load()
        if os.getenv('ENABLE_RAG_CSV_SUMMARY', 'False').lower() == 'true':
            summary = get_csv_summary(self.filename, self.file_path, self.encoding)
            if summary:
                docs.insert(0, Document(page_content=summary, metadata={'source': self.file_path, 'row': -1}))
        return docs


class PptxLoader:
    """Fallback PowerPoint loader using python-pptx when unstructured is not installed."""

    def __init__(self, file_path):
        self.file_path = file_path

    def load(self) -> list[Document]:
        from pptx import Presentation

        prs = Presentation(self.file_path)
        text_parts = []
        for i, slide in enumerate(prs.slides, 1):
            slide_texts = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    slide_texts.append(shape.text_frame.text)
            if slide_texts:
                text_parts.append(f'Slide {i}:\n' + '\n'.join(slide_texts))
        return [
            Document(
                page_content='\n\n'.join(text_parts),
                metadata={'source': self.file_path},
            )
        ]


class TikaLoader:
    def __init__(self, url, file_path, mime_type=None, extract_images=None, server_version='3'):
        self.url = url
        self.file_path = file_path
        self.mime_type = mime_type
        self.server_version = str(server_version or '3')

        self.extract_images = extract_images

    def load(self) -> list[Document]:
        with open(self.file_path, 'rb') as f:
            data = f.read()

        if self.mime_type is not None:
            headers = {'Content-Type': self.mime_type}
        else:
            headers = {}

        if self.extract_images == True:
            headers['X-Tika-PDFextractInlineImages'] = 'true'

        # Hauzen patch 2026-11-11: Tika 3.2.3 does NOT return X-TIKA:content from
        # /tika/text (it returns X-TIKA:Parsed-By etc.), so text came back empty for
        # every Office document. /tika with Accept: text/plain yields clean text.
        endpoint_path = 'tika'
        content_key = None
        endpoint = f'{self.url.rstrip("/")}/{endpoint_path}'

        # Tika 3.x needs an explicit Content-Type; fall back to octet-stream so the
        # header is always present (a missing one yields empty extraction).
        if not any(k.lower() == 'content-type' for k in headers):
            headers['Content-Type'] = 'application/octet-stream'
        headers['Accept'] = 'text/plain'
        r = requests.put(endpoint, data=data, headers=headers, verify=REQUESTS_VERIFY)

        if r.ok:
            if content_key is None:
                text = (r.text or '').strip()
            else:
                raw_metadata = r.json()
                text = raw_metadata.get(content_key, '<No text content found>').strip()

            if content_key is not None and 'Content-Type' in raw_metadata:
                headers['Content-Type'] = raw_metadata['Content-Type']

            log.debug('Tika extracted text: %s', text)

            return [Document(page_content=text, metadata=headers)]
        else:
            raise Exception(f'Error calling Tika: {r.reason}')


class TikaWithOCRFallback:
    """Hauzen patch (2026-10-14): Tika first; fall back to PaddleOCR-VL for
    PDFs/images whose extracted text is empty (scans, incl. rotated). Keeps
    text-PDF ingestion fast while making scanned uploads carry real text.
    """

    def __init__(self, url, file_path, mime_type=None, server_version='3',
                 extract_images=None, fallback_url=None, fallback_token=None):
        self._tika = TikaLoader(url=url, file_path=file_path, mime_type=mime_type,
                                server_version=server_version,
                                extract_images=extract_images)
        self._fallback_url = fallback_url
        self._fallback_token = fallback_token or 'hauzen'
        self._file_path = file_path
        self._mime_type = mime_type

    @staticmethod
    def _looks_garbled(text, file_path):
        """Hauzen patch (2026-11-09): detect a BROKEN TEXT LAYER that still yields
        many characters (CID fonts without a ToUnicode map -> mojibake). The old
        gate (len >= 40) passed such garbage as success and never reached OCR.
        Conservative signals only:
        - CJK-named file whose extracted text has <5% CJK chars, or
        - replacement-char ratio >10%.
        """
        try:
            if not text:
                return False
            n = len(text)
            cjk = sum(1 for c in text if '一' <= c <= '鿿')
            repl = text.count('�')
            name_cjk = any('一' <= c <= '鿿' for c in (file_path or '').rsplit('/', 1)[-1])
            if name_cjk and (cjk / n) < 0.05:
                return True
            if (repl / n) > 0.10:
                return True
            return False
        except Exception:
            return False

    def _is_scannable(self):
        ext = (self._file_path.rsplit('.', 1)[-1] or '').lower()
        return ext in ('pdf', 'png', 'jpg', 'jpeg', 'bmp', 'tiff', 'webp')

    def load(self):
        try:
            docs = self._tika.load()
            text = ''.join(getattr(d, 'page_content', '') or '' for d in docs)
            # Gate applies ONLY to scannable types (PDF/images): a CJK-named
            # .docx with English content is legitimate and must NOT be sent to
            # the OCR fallback (mass false "empty content" failures, 2026-11-10).
            if len(text.strip()) >= 40:
                if (not self._is_scannable()) or (not self._looks_garbled(text, self._file_path)) \
                        or (not self._fallback_url):
                    return docs
        except Exception:
            if not self._is_scannable() or not self._fallback_url:
                raise
        from open_webui.retrieval.loaders.paddleocr_vl import PaddleOCRVLLoader
        return PaddleOCRVLLoader(api_url=self._fallback_url,
                                 token=self._fallback_token,
                                 file_path=self._file_path).load()


class DoclingLoader:
    def __init__(self, url, api_key=None, file_path=None, mime_type=None, params=None):
        self.url = url.rstrip('/')
        self.api_key = api_key
        self.file_path = file_path
        self.mime_type = mime_type

        self.params = params or {}

    def load(self) -> list[Document]:
        page_break_marker = '\f'
        with open(self.file_path, 'rb') as f:
            headers = {}
            if self.api_key:
                headers['X-Api-Key'] = f'{self.api_key}'

            r = requests.post(
                f'{self.url}/v1/convert/file',
                files={
                    'files': (
                        self.file_path,
                        f,
                        self.mime_type or 'application/octet-stream',
                    )
                },
                data={
                    'image_export_mode': 'placeholder',
                    'md_page_break_placeholder': page_break_marker,
                    # Keep Docling params as user-provided form values. Encoding nested
                    # values here would make Open WebUI responsible for Docling's API
                    # quirks and could break when Docling changes its form contract.
                    **self.params,
                },
                headers=headers,
                verify=AIOHTTP_CLIENT_SESSION_SSL,
            )
        if r.ok:
            result = r.json()
            document_data = result.get('document', {})
            md_content = document_data.get('md_content', '')
            text = md_content or '<No text content found>'

            metadata = {'Content-Type': self.mime_type} if self.mime_type else {}
            if page_break_marker in md_content:
                documents = [
                    Document(page_content=page.strip(), metadata={**metadata, 'page': page_idx})
                    for page_idx, page in enumerate(md_content.split(page_break_marker))
                    if page.strip()
                ]
                if documents:
                    log.debug('Docling extracted text: %s', text)
                    return documents

            log.debug('Docling extracted text: %s', text)
            return [Document(page_content=text, metadata=metadata)]
        else:
            error_msg = f'Error calling Docling API: {r.reason}'
            if r.text:
                try:
                    error_data = r.json()
                    if 'detail' in error_data:
                        error_msg += f' - {error_data["detail"]}'
                except Exception:
                    error_msg += f' - {r.text}'
            raise Exception(f'Error calling Docling: {error_msg}')


class Loader:
    def __init__(self, engine: str = '', **kwargs):
        self.engine = engine
        self.user = kwargs.get('user', None)
        self.user_groups = kwargs.get('user_groups', None)
        self.metadata = kwargs.get('metadata', {})
        self.kwargs = kwargs

    def load(self, filename: str, file_content_type: str, file_path: str) -> list[Document]:
        loader = self._get_loader(filename, file_content_type, file_path)
        docs = loader.load()
        return [Document(page_content=ftfy.fix_text(doc.page_content), metadata=doc.metadata) for doc in docs]

    async def aload(self, filename: str, file_content_type: str, file_path: str) -> list[Document]:
        """
        Async wrapper around `load`.

        Document loaders dispatched by `_get_loader` (PyMuPDF, Unstructured,
        python-docx, Tika, etc.) are uniformly synchronous and CPU/IO-bound.
        Calling `load` directly from an async handler would block the event
        loop for the entire parse — minutes for large PDFs. This offloads
        the work to a worker thread so the loop stays responsive.
        """
        # Group lookup is async-only, so it must happen before `load`
        # is offloaded to a thread without a running event loop.
        if self.engine == 'external' and self.user_groups is None:
            self.user_groups = await get_user_groups_for_custom_headers(
                self.kwargs.get('EXTERNAL_DOCUMENT_LOADER_HEADERS'), self.user
            )

        return await asyncio.to_thread(self.load, filename, file_content_type, file_path)

    def _is_text_file(self, file_ext: str, file_content_type: str) -> bool:
        return file_ext in known_source_ext or (
            file_content_type
            and file_content_type.find('text/') >= 0
            # Avoid text/html files being detected as text
            and not file_content_type.find('html') >= 0
        )

    def _detect_text_encoding(self, file_path: str) -> str:
        """Detect the encoding of a text file with CJK-aware fallbacks.

        Langchain's ``TextLoader`` uses chardet internally when
        ``autodetect_encoding=True``, but chardet frequently misidentifies
        CJK encodings (e.g. GB18030 detected as GB2312 or even Cyrillic).
        This method replaces that by:

        1. Trying UTF-8 first (fast path for the vast majority of files).
        2. Using chardet as a *hint* to prioritise the right CJK codec
           family, but mapping subset names to their superset
           (e.g. GB2312 → gb18030).
        3. Validating that decoded text actually contains CJK characters,
           guarding against codecs that "succeed" but produce garbage.
        4. Falling back to latin-1 (always valid, ftfy fixes mojibake later).
        """
        try:
            with open(file_path, 'rb') as f:
                raw = f.read()
        except OSError:
            return 'utf-8'

        if not raw:
            return 'utf-8'

        # Fast path: most files are UTF-8
        try:
            raw.decode('utf-8')
            return 'utf-8'
        except UnicodeDecodeError as e:
            first_non_utf8 = e.start

        # Use chardet as a hint, not as ground truth
        import chardet

        # chardet is pure Python (~1.3s/MB), so sample around the first bad byte
        window = 256 * 1024
        sample_start = max(0, first_non_utf8 - window // 2)
        sample = raw[sample_start : sample_start + window]
        detected = chardet.detect(sample)
        # A stray byte can sit far from the real payload, leaving the sample with nothing to read
        if len(sample.translate(None, delete=bytes(range(128)))) < 64 and len(sample) < len(raw):
            detected = chardet.detect(raw)
        detected_enc = (detected.get('encoding') or '').lower().replace('-', '').replace('_', '')

        # Map chardet's detected encoding to the correct superset codec.
        # chardet often reports GB2312 for content that is actually GB18030;
        # GB18030 is a strict superset of both GB2312 and GBK.
        _ENC_FAMILY = {
            'gb2312': 'gb18030',
            'gb18030': 'gb18030',
            'gbk': 'gb18030',
            'big5': 'big5',
            'euckr': 'euc-kr',
            'eucjp': 'euc-jp',
            'iso2022jp': 'euc-jp',
            'shiftjis': 'shift_jis',
        }

        # Build priority list: chardet-hinted codec first, then remaining CJK
        base_order = ['gb18030', 'big5', 'euc-kr', 'euc-jp']
        hinted = _ENC_FAMILY.get(detected_enc)
        if hinted and hinted in base_order:
            ordered = [hinted] + [e for e in base_order if e != hinted]
        else:
            ordered = base_order

        for enc in ordered:
            try:
                text = raw.decode(enc)
                if text.strip() and self._has_cjk_characters(text):
                    log.info(
                        'Detected encoding %s for %s (chardet guessed %s)',
                        enc,
                        file_path,
                        detected.get('encoding'),
                    )
                    return enc
            except (UnicodeDecodeError, LookupError):
                continue

        # If chardet gave a non-CJK answer that isn't in our family map,
        # try it directly — it might be a valid Western encoding.
        chardet_encoding = detected.get('encoding')
        if chardet_encoding:
            try:
                raw.decode(chardet_encoding)
                log.info(
                    'Using chardet-detected encoding %s for %s',
                    chardet_encoding,
                    file_path,
                )
                return chardet_encoding
            except (UnicodeDecodeError, LookupError):
                pass

        # latin-1 is the ultimate fallback: every byte 0x00–0xFF is valid.
        # ftfy.fix_text() (applied downstream) repairs most mojibake that
        # results from treating Windows-1252 content as Latin-1.
        log.info('Falling back to latin-1 encoding for %s', file_path)
        return 'latin-1'

    @staticmethod
    def _has_cjk_characters(text: str, threshold: float = 0.05) -> bool:
        """Check if decoded text contains a meaningful proportion of CJK characters.

        This guards against codecs that technically "succeed" but decode the
        bytes into wrong Unicode codepoints (e.g. PUA chars, random symbols).
        A genuine CJK document should have at least ``threshold`` fraction of
        its non-whitespace characters in CJK Unicode blocks.
        """
        if not text:
            return False

        cjk_count = 0
        total = 0
        for ch in text:
            if ch.isspace():
                continue
            total += 1
            cp = ord(ch)
            if (
                0x4E00 <= cp <= 0x9FFF  # CJK Unified Ideographs
                or 0x3400 <= cp <= 0x4DBF  # CJK Extension A
                or 0x20000 <= cp <= 0x2A6DF  # CJK Extension B
                or 0x2A700 <= cp <= 0x2B73F  # CJK Extension C
                or 0x2B740 <= cp <= 0x2B81F  # CJK Extension D
                or 0xF900 <= cp <= 0xFAFF  # CJK Compatibility Ideographs
                or 0x3000 <= cp <= 0x303F  # CJK Symbols and Punctuation
                or 0x3040 <= cp <= 0x309F  # Hiragana
                or 0x30A0 <= cp <= 0x30FF  # Katakana
                or 0xAC00 <= cp <= 0xD7AF  # Hangul Syllables
                or 0xFF00 <= cp <= 0xFFEF  # Halfwidth and Fullwidth Forms
            ):
                cjk_count += 1

        if total == 0:
            return False

        return (cjk_count / total) >= threshold

    def _get_loader(self, filename: str, file_content_type: str, file_path: str):
        file_ext = filename.split('.')[-1].lower()

        if file_ext in known_archive_ext or file_content_type in known_archive_content_types:
            max_file_size = self.kwargs.get('FILE_MAX_SIZE')
            try:
                max_file_size_bytes = int(max_file_size) * 1024 * 1024 if max_file_size else 100 * 1024 * 1024
            except (TypeError, ValueError):
                max_file_size_bytes = 100 * 1024 * 1024

            if max_file_size_bytes > 0:
                try:
                    with zipfile.ZipFile(file_path) as archive:
                        uncompressed_size = sum(entry.file_size for entry in archive.infolist())
                except (zipfile.BadZipFile, OSError):
                    pass
                else:
                    max_bytes = min(
                        max(10 * 1024 * 1024, os.path.getsize(file_path) * 100),
                        max_file_size_bytes,
                    )
                    if uncompressed_size > max_bytes:
                        raise ValueError('Document archive is too large after decompression')

        if (
            self.engine == 'external'
            and self.kwargs.get('EXTERNAL_DOCUMENT_LOADER_URL')
            and self.kwargs.get('EXTERNAL_DOCUMENT_LOADER_API_KEY')
        ):
            loader = ExternalDocumentLoader(
                file_path=file_path,
                url=self.kwargs.get('EXTERNAL_DOCUMENT_LOADER_URL'),
                api_key=self.kwargs.get('EXTERNAL_DOCUMENT_LOADER_API_KEY'),
                mime_type=file_content_type,
                user=self.user,
                user_groups=self.user_groups,
                headers=self.kwargs.get('EXTERNAL_DOCUMENT_LOADER_HEADERS'),
                metadata={
                    **self.metadata,
                    'file_name': filename,
                    'file_content_type': file_content_type,
                },
            )
        elif self.engine == 'tika' and self.kwargs.get('TIKA_SERVER_URL'):
            if self._is_text_file(file_ext, file_content_type):
                loader = TextLoader(file_path, encoding=self._detect_text_encoding(file_path))
            else:
                loader = TikaWithOCRFallback(
                    url=self.kwargs.get('TIKA_SERVER_URL'),
                    file_path=file_path,
                    server_version=self.kwargs.get('TIKA_SERVER_VERSION'),
                    extract_images=self.kwargs.get('PDF_EXTRACT_IMAGES'),
                    fallback_url=self.kwargs.get('PADDLEOCR_VL_BASE_URL'),
                    fallback_token=self.kwargs.get('PADDLEOCR_VL_TOKEN'),
                )
        elif (
            self.engine == 'datalab_marker'
            and self.kwargs.get('DATALAB_MARKER_API_KEY')
            and file_ext
            in [
                'pdf',
                'xls',
                'xlsx',
                'ods',
                'doc',
                'docx',
                'odt',
                'ppt',
                'pptx',
                'odp',
                'html',
                'epub',
                'png',
                'jpeg',
                'jpg',
                'webp',
                'gif',
                'tiff',
            ]
        ):
            api_base_url = self.kwargs.get('DATALAB_MARKER_API_BASE_URL', '')
            if not api_base_url or api_base_url.strip() == '':
                api_base_url = 'https://www.datalab.to/api/v1/marker'  # https://github.com/open-webui/open-webui/pull/16867#issuecomment-3218424349

            loader = DatalabMarkerLoader(
                file_path=file_path,
                api_key=self.kwargs['DATALAB_MARKER_API_KEY'],
                api_base_url=api_base_url,
                additional_config=self.kwargs.get('DATALAB_MARKER_ADDITIONAL_CONFIG'),
                use_llm=self.kwargs.get('DATALAB_MARKER_USE_LLM', False),
                skip_cache=self.kwargs.get('DATALAB_MARKER_SKIP_CACHE', False),
                force_ocr=self.kwargs.get('DATALAB_MARKER_FORCE_OCR', False),
                paginate=self.kwargs.get('DATALAB_MARKER_PAGINATE', False),
                strip_existing_ocr=self.kwargs.get('DATALAB_MARKER_STRIP_EXISTING_OCR', False),
                disable_image_extraction=self.kwargs.get('DATALAB_MARKER_DISABLE_IMAGE_EXTRACTION', False),
                format_lines=self.kwargs.get('DATALAB_MARKER_FORMAT_LINES', False),
                output_format=self.kwargs.get('DATALAB_MARKER_OUTPUT_FORMAT', 'markdown'),
            )
        elif self.engine == 'docling' and self.kwargs.get('DOCLING_SERVER_URL'):
            if self._is_text_file(file_ext, file_content_type):
                loader = TextLoader(file_path, encoding=self._detect_text_encoding(file_path))
            else:
                # Build params for DoclingLoader
                params = self.kwargs.get('DOCLING_PARAMS', {})
                if not isinstance(params, dict):
                    try:
                        params = JSONCodec.loads(params)
                    except JSONCodec.JSONDecodeError:
                        log.error('Invalid DOCLING_PARAMS format, expected JSON object')
                        params = {}

                loader = DoclingLoader(
                    url=self.kwargs.get('DOCLING_SERVER_URL'),
                    api_key=self.kwargs.get('DOCLING_API_KEY', None),
                    file_path=file_path,
                    mime_type=file_content_type,
                    params=params,
                )
        elif (
            self.engine == 'document_intelligence'
            and self.kwargs.get('DOCUMENT_INTELLIGENCE_ENDPOINT') != ''
            and (
                file_ext in ['pdf', 'docx', 'ppt', 'pptx']
                or file_content_type
                in [
                    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                    'application/vnd.ms-powerpoint',
                    'application/vnd.openxmlformats-officedocument.presentationml.presentation',
                ]
            )
        ):
            if self.kwargs.get('DOCUMENT_INTELLIGENCE_KEY') != '':
                loader = AzureAIDocumentIntelligenceLoader(
                    file_path=file_path,
                    api_endpoint=self.kwargs.get('DOCUMENT_INTELLIGENCE_ENDPOINT'),
                    api_key=self.kwargs.get('DOCUMENT_INTELLIGENCE_KEY'),
                    api_model=self.kwargs.get('DOCUMENT_INTELLIGENCE_MODEL'),
                )
            else:
                loader = AzureAIDocumentIntelligenceLoader(
                    file_path=file_path,
                    api_endpoint=self.kwargs.get('DOCUMENT_INTELLIGENCE_ENDPOINT'),
                    azure_credential=DefaultAzureCredential(),
                    api_model=self.kwargs.get('DOCUMENT_INTELLIGENCE_MODEL'),
                )
        elif self.engine == 'mineru' and file_ext in self.kwargs.get('MINERU_FILE_EXTENSIONS', ['pdf']):
            mineru_timeout = self.kwargs.get('MINERU_API_TIMEOUT', 300)
            if mineru_timeout:
                try:
                    mineru_timeout = int(mineru_timeout)
                except ValueError:
                    mineru_timeout = 300
            loader = MinerULoader(
                file_path=file_path,
                api_mode=self.kwargs.get('MINERU_API_MODE', 'local'),
                api_url=self.kwargs.get('MINERU_API_URL', 'http://localhost:8000'),
                api_key=self.kwargs.get('MINERU_API_KEY', ''),
                params=self.kwargs.get('MINERU_PARAMS', {}),
                timeout=mineru_timeout,
                max_markdown_bytes=MINERU_MAX_MARKDOWN_BYTES,
            )
        elif (
            self.engine == 'mistral_ocr'
            and self.kwargs.get('MISTRAL_OCR_API_KEY') != ''
            and file_ext in ['pdf']  # Mistral OCR currently only supports PDF and images
        ):
            loader = MistralLoader(
                base_url=self.kwargs.get('MISTRAL_OCR_API_BASE_URL'),
                api_key=self.kwargs.get('MISTRAL_OCR_API_KEY'),
                file_path=file_path,
                use_base64=self.kwargs.get('MISTRAL_OCR_USE_BASE64', False),
                user=self.user,
            )
        elif (
            self.engine == 'paddleocr_vl'
            and self.kwargs.get('PADDLEOCR_VL_BASE_URL')
            and self.kwargs.get('PADDLEOCR_VL_TOKEN')
            and file_ext in PADDLEOCR_VL_SUPPORTED_EXTENSIONS
        ):
            loader = PaddleOCRVLLoader(
                api_url=self.kwargs.get('PADDLEOCR_VL_BASE_URL'),
                token=self.kwargs.get('PADDLEOCR_VL_TOKEN'),
                file_path=file_path,
            )
        else:
            if file_ext == 'pdf':
                loader = PyPDFLoader(
                    file_path,
                    extract_images=self.kwargs.get('PDF_EXTRACT_IMAGES'),
                    mode=self.kwargs.get('PDF_LOADER_MODE', 'page'),
                )
            elif file_ext == 'csv':
                loader = CSVLoaderWithSummary(
                    file_path,
                    filename,
                    self._detect_text_encoding(file_path),
                )
            elif file_ext == 'rst':
                try:
                    from langchain_community.document_loaders import UnstructuredRSTLoader

                    loader = UnstructuredRSTLoader(file_path, mode='elements')
                except ImportError:
                    log.warning(
                        "The 'unstructured' package is not installed. "
                        'Falling back to plain text loading for .rst file. '
                        'Install it with: pip install unstructured'
                    )
                    loader = TextLoader(file_path, encoding=self._detect_text_encoding(file_path))
            elif file_ext == 'xml':
                try:
                    from langchain_community.document_loaders import UnstructuredXMLLoader

                    loader = UnstructuredXMLLoader(file_path)
                except ImportError:
                    log.warning(
                        "The 'unstructured' package is not installed. "
                        'Falling back to plain text loading for .xml file. '
                        'Install it with: pip install unstructured'
                    )
                    loader = TextLoader(file_path, encoding=self._detect_text_encoding(file_path))
            elif file_ext in ['htm', 'html']:
                loader = BSHTMLLoader(file_path, open_encoding='unicode_escape')
            elif file_ext == 'md':
                loader = TextLoader(file_path, encoding=self._detect_text_encoding(file_path))
            elif file_content_type == 'application/epub+zip':
                try:
                    from langchain_community.document_loaders import UnstructuredEPubLoader

                    loader = UnstructuredEPubLoader(file_path)
                except ImportError:
                    raise ValueError(
                        "Processing .epub files requires the 'unstructured' package. "
                        'Install it with: pip install unstructured'
                    )
            elif (
                file_content_type == 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                or file_ext == 'docx'
            ):
                loader = Docx2txtLoader(file_path)
            elif file_ext == 'doc' or file_content_type == 'application/msword':
                try:
                    from langchain_community.document_loaders import UnstructuredWordDocumentLoader

                    loader = UnstructuredWordDocumentLoader(file_path)
                except ImportError:
                    raise ValueError(
                        "Processing .doc files requires the 'unstructured' package. "
                        'Install it with: pip install unstructured'
                    )
            elif file_content_type in [
                'application/vnd.ms-excel',
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            ] or file_ext in ['xls', 'xlsx']:
                try:
                    from langchain_community.document_loaders import UnstructuredExcelLoader

                    loader = UnstructuredExcelLoader(file_path)
                except ImportError:
                    log.warning(
                        "The 'unstructured' package is not installed. "
                        'Falling back to pandas for Excel file loading. '
                        'Install unstructured for better results: pip install unstructured'
                    )
                    loader = ExcelLoader(file_path)
            elif file_content_type in [
                'application/vnd.ms-powerpoint',
                'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            ] or file_ext in ['ppt', 'pptx']:
                try:
                    from langchain_community.document_loaders import UnstructuredPowerPointLoader

                    loader = UnstructuredPowerPointLoader(file_path)
                except ImportError:
                    log.warning(
                        "The 'unstructured' package is not installed. "
                        'Falling back to python-pptx for PowerPoint file loading. '
                        'Install unstructured for better results: pip install unstructured'
                    )
                    loader = PptxLoader(file_path)
            elif file_ext == 'eml':
                # C3 (bas 2026-11-03): .eml -> MailLoader (body + attachments).
                loader = MailLoader(file_path)
            elif file_ext == 'msg':
                # C3 (bas 2026-11-03): MailLoader extracts body + attachment contents
                # (text inline, images OCR'd). Replaces bare <file/> reference.
                loader = MailLoader(file_path)
            elif file_ext == 'odt':
                try:
                    from langchain_community.document_loaders import UnstructuredODTLoader

                    loader = UnstructuredODTLoader(file_path)
                except ImportError:
                    raise ValueError(
                        "Processing .odt files requires the 'unstructured' package. "
                        'Install it with: pip install unstructured'
                    )
            elif self._is_text_file(file_ext, file_content_type):
                loader = TextLoader(file_path, encoding=self._detect_text_encoding(file_path))
            else:
                loader = TextLoader(file_path, encoding=self._detect_text_encoding(file_path))

        return loader
