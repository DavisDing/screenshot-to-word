from __future__ import annotations

import hashlib
from contextlib import contextmanager
import os
import re
from tempfile import NamedTemporaryFile
import threading
import time
import unicodedata
from pathlib import Path
from typing import Iterator

REPORT_IMAGE_MM = 142.24
CHECKPOINT_STYLE = "ScreenshotCheckpoint"
INVALID_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]+')
_OUTPUT_LOCKS_GUARD = threading.Lock()
_OUTPUT_LOCKS: dict[str, threading.RLock] = {}


class WordService:
    def __init__(self, output_dir: Path, logger):
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.logger = logger

    def add_image(
        self, case_name: str, checkpoint: str, image_path: Path, step_note: str = "",
        *, sheet_name: str = "", operation_id: str = "",
    ) -> Path:
        with self._lock_output_directory():
            return self._add_image_locked(
                case_name,
                checkpoint,
                image_path,
                step_note,
                sheet_name=sheet_name,
                operation_id=operation_id,
            )

    @contextmanager
    def _lock_output_directory(self) -> Iterator[None]:
        lock_path = self.output_dir / ".screenshot-to-word.lock"
        lock_key = str(self.output_dir.resolve())
        with _OUTPUT_LOCKS_GUARD:
            thread_lock = _OUTPUT_LOCKS.setdefault(lock_key, threading.RLock())

        with thread_lock:
            with lock_path.open("a+b") as lock_file:
                if os.name == "nt":
                    import msvcrt

                    lock_file.seek(0, os.SEEK_END)
                    if lock_file.tell() == 0:
                        lock_file.write(b"\0")
                        lock_file.flush()
                    lock_file.seek(0)
                    deadline = time.monotonic() + 60
                    while True:
                        try:
                            msvcrt.locking(lock_file.fileno(), msvcrt.LK_NBLCK, 1)
                            break
                        except OSError:
                            if time.monotonic() >= deadline:
                                raise TimeoutError("等待 Word 报告目录锁定超时")
                            time.sleep(0.05)
                    unlock = lambda: msvcrt.locking(lock_file.fileno(), msvcrt.LK_UNLCK, 1)
                else:
                    import fcntl

                    fcntl.flock(lock_file.fileno(), fcntl.LOCK_EX)
                    unlock = lambda: fcntl.flock(lock_file.fileno(), fcntl.LOCK_UN)
                try:
                    yield
                finally:
                    unlock()

    def _add_image_locked(
        self, case_name: str, checkpoint: str, image_path: Path, step_note: str = "",
        *, sheet_name: str = "", operation_id: str = "",
    ) -> Path:
        # Lazy import: python-docx is only needed when the user actually finishes a screenshot.
        from docx import Document
        from docx.shared import Mm

        doc_path, doc, original_signature = self._resolve_report(case_name, sheet_name=sheet_name)
        if doc is not None:
            self.logger.log(f"打开已有 Word 报告：{doc_path}")
        else:
            doc = Document()
            doc.add_heading(case_name, level=1)
            self.logger.log(f"创建 Word 报告：{doc_path}")
        identity = self._case_identifier(case_name) if not sheet_name else self._sheet_case_identifier(sheet_name, case_name)
        doc.core_properties.identifier = identity

        marker = f"screenshot-to-word-entry:{operation_id}" if operation_id else ""
        if marker and self._has_entry(doc, marker):
            return doc_path

        section_end = self._checkpoint_end(doc, checkpoint) if checkpoint else None
        new_elements = []
        if step_note:
            for line in step_note.splitlines():
                if line.strip():
                    new_elements.append(doc.add_paragraph(line.strip())._p)
        picture_paragraph = doc.add_paragraph()
        inline_shape = picture_paragraph.add_run().add_picture(str(image_path), width=Mm(REPORT_IMAGE_MM))  # 5.6 in, within default A4 text width
        if marker:
            inline_shape._inline.docPr.set("descr", marker)
        new_elements.append(picture_paragraph._p)
        new_elements.append(doc.add_paragraph()._p)
        if section_end is not None:
            for element in new_elements:
                section_end.addprevious(element)
        temporary_path = None
        try:
            with NamedTemporaryFile(dir=self.output_dir, prefix=".screenshot-word-", suffix=".docx", delete=False) as temporary:
                temporary_path = Path(temporary.name)
            doc.save(str(temporary_path))
            if original_signature is not None:
                self._check_report_unchanged(doc_path, original_signature)
                temporary_path.replace(doc_path)
            else:
                # Create the chosen name only if it is still free. The hard link
                # is atomic on the same filesystem as the temporary document.
                os.link(temporary_path, doc_path)
        finally:
            if temporary_path is not None:
                temporary_path.unlink(missing_ok=True)
        self.logger.log(f"截图已写入 Word：{doc_path}")
        return doc_path

    def _resolve_report(self, case_name: str, *, sheet_name: str = ""):
        from docx import Document

        base = self._safe_filename(case_name)
        identity = self._case_identifier(case_name) if not sheet_name else self._sheet_case_identifier(sheet_name, case_name)
        digest = identity.rsplit(":", 1)[1][:12]

        def candidate(index: int) -> str:
            if index == 0:
                return f"{base}.docx"
            suffix = f"-{digest}" + (f"-{index}" if index > 1 else "")
            return f"{base[:80 - len(suffix)].rstrip(' ._')}{suffix}.docx"

        # Treat case/Unicode-equivalent names as occupied on every platform. This
        # also protects reports copied between case-sensitive and macOS/Windows disks.
        existing = {}
        for path in self.output_dir.iterdir():
            existing.setdefault(self._filename_key(path.name), []).append(path)

        indices = {0, 1}
        suffix_pattern = re.compile(rf"-{digest}(?:-(\d+))?\.docx$", re.IGNORECASE)
        for filename in existing:
            match = suffix_pattern.search(filename)
            if match:
                index = int(match.group(1) or "1")
                if index > 0 and filename == self._filename_key(candidate(index)):
                    indices.add(index)

        # Find our report before choosing a free name, including after another
        # colliding report was removed. The heading is the identity used by old reports.
        for index in sorted(indices):
            paths = existing.get(self._filename_key(candidate(index)), [])
            if len(paths) != 1 or not paths[0].is_file():
                continue
            try:
                signature = self._report_signature(paths[0])
                doc = Document(str(paths[0]))
            except Exception:
                # An unreadable/foreign file must never be overwritten or appended to.
                continue
            self._check_report_unchanged(paths[0], signature)
            stored_identity = doc.core_properties.identifier
            if stored_identity:
                matches_case = stored_identity == identity
            elif sheet_name:
                # Legacy reports have no sheet identity; do not guess ownership
                # and accidentally append a different sheet's case to them.
                matches_case = False
            else:
                heading = next(
                    (p.text for p in doc.paragraphs if p.style and p.style.style_id == "Heading1"),
                    None,
                )
                matches_case = heading == case_name
            if matches_case:
                return paths[0], doc, signature

        index = 0
        while self._filename_key(candidate(index)) in existing:
            index += 1
        return self.output_dir / candidate(index), None, None

    @staticmethod
    def _report_signature(path: Path) -> tuple[int, int, int, int]:
        stat = path.stat()
        return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns

    def _check_report_unchanged(self, path: Path, expected: tuple[int, int, int, int]) -> None:
        try:
            current = self._report_signature(path)
        except FileNotFoundError as exc:
            raise OSError("Word 报告已被移动或删除，请重新保存") from exc
        if current != expected:
            raise OSError("Word 报告已被其他程序修改，请重新保存")

    @staticmethod
    def _filename_key(name: str) -> str:
        return unicodedata.normalize("NFC", name).casefold()

    @staticmethod
    def _case_identifier(case_name: str) -> str:
        digest = hashlib.sha256(case_name.encode("utf-8")).hexdigest()
        return f"screenshot-to-word:case-sha256:{digest}"

    @staticmethod
    def _sheet_case_identifier(sheet_name: str, case_name: str) -> str:
        digest = hashlib.sha256(f"{sheet_name}\0{case_name}".encode("utf-8")).hexdigest()
        return f"screenshot-to-word:sheet-case-sha256:{digest}"

    @staticmethod
    def _has_entry(doc, marker: str) -> bool:
        return any(shape._inline.docPr.get("descr") == marker for shape in doc.inline_shapes)

    @staticmethod
    def _checkpoint_end(doc, checkpoint: str):
        """Ensure a checkpoint exists and return the next heading, if any."""
        from docx.enum.style import WD_STYLE_TYPE

        styles = doc.styles
        if CHECKPOINT_STYLE not in styles:
            style = styles.add_style(CHECKPOINT_STYLE, WD_STYLE_TYPE.PARAGRAPH)
            style.base_style = styles["Normal"]
        else:
            style = styles[CHECKPOINT_STYLE]

        # Step notes may contain entire lines identical to checkpoint headings.
        expected = f"验证点：{checkpoint}"
        found = False
        for paragraph in doc.paragraphs:
            if paragraph._p.style != style.style_id:
                continue
            if found:
                return paragraph._p
            found = paragraph.text == expected
        if not found:
            doc.add_paragraph(expected, style=style)
        return None

    def _safe_filename(self, name: str) -> str:
        cleaned = INVALID_FILENAME_CHARS.sub("_", name).strip(" ._")
        return cleaned[:80].rstrip(" ._") or "未命名用例"
