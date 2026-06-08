"""XLSX parser that preserves workbook drawing/layout parts."""

from __future__ import annotations

from pathlib import Path
from typing import Dict, List, Optional
import posixpath
import re
import uuid
import zipfile
import xml.etree.ElementTree as ET

from models.file_item import TextSegment
from .base_parser import BaseParser
from utils.logger import get_logger

logger = get_logger(__name__)

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"

NS_MAIN = {"main": MAIN_NS}
NS_DRAWING = {"a": DRAWING_NS}
NS_PACKAGE_REL = {"pkg": PKG_REL_NS}
XML_SPACE_KEY = f"{{{XML_NS}}}space"

ET.register_namespace("", MAIN_NS)
ET.register_namespace("r", REL_NS)
ET.register_namespace("a", DRAWING_NS)


class XlsxParser(BaseParser):
    """Extracts and inserts text for XLSX while preserving original package parts."""

    def __init__(self, file_path: str):
        super().__init__(file_path)
        self._zip_infos: List[zipfile.ZipInfo] = []
        self._archive_entries: Dict[str, bytes] = {}

        self._sheet_name_to_path: Dict[str, str] = {}
        self._sheet_to_drawing_paths: Dict[str, List[str]] = {}
        self._shared_strings: List[str] = []

        self._sheet_roots: Dict[str, ET.Element] = {}
        self._drawing_roots: Dict[str, ET.Element] = {}
        self._sheet_root_namespaces: Dict[str, Dict[str, str]] = {}
        self._drawing_root_namespaces: Dict[str, Dict[str, str]] = {}
        self._drawing_modified_payloads: Dict[str, bytes] = {}
        self._dirty_sheet_paths: set[str] = set()
        self._dirty_drawing_paths: set[str] = set()

        self._load_archive()

    def _load_archive(self) -> None:
        """Loads all package entries and relationship maps."""
        try:
            with zipfile.ZipFile(self.file_path, "r") as archive:
                self._zip_infos = archive.infolist()
                for info in self._zip_infos:
                    self._archive_entries[info.filename] = archive.read(info.filename)

            self._load_sheet_map()
            self._load_shared_strings()
            self._load_sheet_drawings()
            logger.debug(f"Loaded XLSX archive: {self.file_path}")
        except Exception as exc:
            logger.error(f"Failed to load XLSX archive: {exc}")

    def _load_sheet_map(self) -> None:
        workbook_xml = self._archive_entries.get("xl/workbook.xml")
        workbook_rels_xml = self._archive_entries.get("xl/_rels/workbook.xml.rels")
        if not workbook_xml or not workbook_rels_xml:
            logger.error("Workbook XML metadata is missing.")
            return

        try:
            workbook_root = ET.fromstring(workbook_xml)
            rels_root = ET.fromstring(workbook_rels_xml)
        except Exception as exc:
            logger.error(f"Failed to parse workbook XML: {exc}")
            return

        rel_targets: Dict[str, str] = {}
        for rel in rels_root.findall("pkg:Relationship", NS_PACKAGE_REL):
            rel_id = rel.attrib.get("Id")
            rel_type = rel.attrib.get("Type", "")
            target = rel.attrib.get("Target")
            if not rel_id or not target:
                continue
            if rel_type.endswith("/worksheet"):
                rel_targets[rel_id] = self._resolve_path("xl", target)

        for sheet in workbook_root.findall("main:sheets/main:sheet", NS_MAIN):
            sheet_name = sheet.attrib.get("name")
            rel_id = sheet.attrib.get(f"{{{REL_NS}}}id")
            if not sheet_name or not rel_id:
                continue

            sheet_path = rel_targets.get(rel_id)
            if sheet_path and sheet_path in self._archive_entries:
                self._sheet_name_to_path[sheet_name] = sheet_path
            else:
                logger.warning(f"Worksheet part not found for sheet: {sheet_name}")

    def _load_shared_strings(self) -> None:
        shared_xml = self._archive_entries.get("xl/sharedStrings.xml")
        if not shared_xml:
            self._shared_strings = []
            return

        try:
            root = ET.fromstring(shared_xml)
            for item in root.findall("main:si", NS_MAIN):
                self._shared_strings.append(self._collect_text_nodes(item))
        except Exception as exc:
            logger.warning(f"Failed to parse shared strings; continuing without them: {exc}")
            self._shared_strings = []

    def _load_sheet_drawings(self) -> None:
        """Builds a map of sheet name -> drawing part paths."""
        for sheet_name, sheet_path in self._sheet_name_to_path.items():
            rel_targets = self._load_sheet_relationship_targets(sheet_path)
            if not rel_targets:
                continue

            root = self._get_sheet_root(sheet_path)
            if root is None:
                continue

            drawing_paths: List[str] = []
            for drawing_tag in ("drawing", "legacyDrawing"):
                nodes = root.findall(f".//main:{drawing_tag}", NS_MAIN)
                for node in nodes:
                    rel_id = node.attrib.get(f"{{{REL_NS}}}id")
                    if not rel_id:
                        continue
                    target_path = rel_targets.get(rel_id)
                    if target_path and target_path in self._archive_entries:
                        drawing_paths.append(target_path)

            if drawing_paths:
                self._sheet_to_drawing_paths[sheet_name] = list(dict.fromkeys(drawing_paths))

    def _load_sheet_relationship_targets(self, sheet_path: str) -> Dict[str, str]:
        rels_path = self._to_relationship_path(sheet_path)
        rels_xml = self._archive_entries.get(rels_path)
        if not rels_xml:
            return {}

        try:
            root = ET.fromstring(rels_xml)
        except Exception as exc:
            logger.warning(f"Failed to parse worksheet relationships ({rels_path}): {exc}")
            return {}

        base_dir = posixpath.dirname(sheet_path)
        targets: Dict[str, str] = {}
        for rel in root.findall("pkg:Relationship", NS_PACKAGE_REL):
            rel_id = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if not rel_id or not target:
                continue
            targets[rel_id] = self._resolve_path(base_dir, target)
        return targets

    def _get_sheet_root(self, sheet_path: str) -> Optional[ET.Element]:
        if sheet_path in self._sheet_roots:
            return self._sheet_roots[sheet_path]

        xml_bytes = self._archive_entries.get(sheet_path)
        if not xml_bytes:
            return None

        try:
            self._sheet_root_namespaces[sheet_path] = self._extract_root_namespaces(xml_bytes)
            root = ET.fromstring(xml_bytes)
            self._sheet_roots[sheet_path] = root
            return root
        except Exception as exc:
            logger.error(f"Failed to parse worksheet XML ({sheet_path}): {exc}")
            return None

    def _get_drawing_root(self, drawing_path: str) -> Optional[ET.Element]:
        if drawing_path in self._drawing_roots:
            return self._drawing_roots[drawing_path]

        xml_bytes = self._archive_entries.get(drawing_path)
        if not xml_bytes:
            return None

        try:
            self._drawing_root_namespaces[drawing_path] = self._extract_root_namespaces(xml_bytes)
            root = ET.fromstring(xml_bytes)
            self._drawing_roots[drawing_path] = root
            return root
        except Exception as exc:
            logger.error(f"Failed to parse drawing XML ({drawing_path}): {exc}")
            return None

    def extract(self) -> List[TextSegment]:
        """Extracts text from worksheet cells and drawing textboxes/shapes."""
        if not self._archive_entries:
            logger.error("Workbook archive is not loaded.")
            return []

        segments: List[TextSegment] = []
        cell_count = 0
        drawing_text_count = 0

        try:
            for sheet_name, sheet_path in self._sheet_name_to_path.items():
                root = self._get_sheet_root(sheet_path)
                if root is None:
                    continue

                for cell in root.findall(".//main:c", NS_MAIN):
                    coordinate = cell.attrib.get("r")
                    if not coordinate:
                        continue

                    text = self._extract_cell_text(cell)
                    if not text or not text.strip():
                        continue

                    segments.append(
                        TextSegment(
                            id=str(uuid.uuid4()),
                            original_text=text,
                            location={
                                "sheet": sheet_name,
                                "cell": coordinate,
                                "source": "cell",
                            },
                        )
                    )
                    cell_count += 1

            for sheet_name, drawing_paths in self._sheet_to_drawing_paths.items():
                for drawing_path in drawing_paths:
                    drawing_root = self._get_drawing_root(drawing_path)
                    if drawing_root is None:
                        continue

                    text_nodes = drawing_root.findall(".//a:t", NS_DRAWING)
                    for text_index, text_node in enumerate(text_nodes):
                        text = text_node.text or ""
                        if not text.strip():
                            continue

                        segments.append(
                            TextSegment(
                                id=str(uuid.uuid4()),
                                original_text=text,
                                location={
                                    "sheet": sheet_name,
                                    "source": "drawing_text",
                                    "drawing_path": drawing_path,
                                    "text_index": text_index,
                                },
                            )
                        )
                        drawing_text_count += 1

            logger.info(
                f"XLSX extraction complete: {len(segments)} segments "
                f"(cells={cell_count}, drawing_text={drawing_text_count})"
            )
            return segments
        except Exception as exc:
            logger.error(f"Error while extracting XLSX text: {exc}")
            return []

    def _extract_cell_text(self, cell: ET.Element) -> Optional[str]:
        """Reads text value from a worksheet cell element."""
        if cell.find("main:f", NS_MAIN) is not None:
            return None

        cell_type = cell.attrib.get("t")
        if cell_type == "s":
            value_node = cell.find("main:v", NS_MAIN)
            if value_node is None or value_node.text is None:
                return None
            try:
                shared_index = int(value_node.text)
            except ValueError:
                return None

            if 0 <= shared_index < len(self._shared_strings):
                return self._shared_strings[shared_index]
            return None

        if cell_type == "inlineStr":
            return self._collect_text_nodes(cell.find("main:is", NS_MAIN))

        if cell_type == "str":
            value_node = cell.find("main:v", NS_MAIN)
            return value_node.text if value_node is not None else None

        return None

    def insert(self, segments: List[TextSegment]) -> bool:
        """Inserts translated text back into cells and drawing text nodes."""
        if not self._archive_entries:
            logger.error("Workbook archive is not loaded.")
            return False

        try:
            cell_updates_by_sheet: Dict[str, Dict[str, str]] = {}
            drawing_updates_by_path: Dict[str, Dict[int, str]] = {}

            for segment in segments:
                if not segment.location:
                    continue

                translated = (
                    segment.translated_text
                    if segment.translated_text
                    else segment.original_text
                )
                source = segment.location.get("source")

                if source == "drawing_text":
                    drawing_path = segment.location.get("drawing_path")
                    text_index = segment.location.get("text_index")
                    if not drawing_path or not isinstance(text_index, int):
                        continue
                    drawing_updates_by_path.setdefault(drawing_path, {})[text_index] = translated
                    continue

                sheet_name = segment.location.get("sheet")
                cell_ref = segment.location.get("cell")
                if not sheet_name or not cell_ref:
                    continue
                cell_updates_by_sheet.setdefault(sheet_name, {})[cell_ref] = translated

            updated_cells = self._apply_cell_updates(cell_updates_by_sheet)
            updated_drawing_text = self._apply_drawing_updates(drawing_updates_by_path)

            logger.info(
                f"XLSX insertion complete: cells={updated_cells}, "
                f"drawing_text={updated_drawing_text}"
            )
            return True
        except Exception as exc:
            logger.error(f"Error while inserting XLSX text: {exc}")
            return False

    def _apply_cell_updates(self, updates_by_sheet: Dict[str, Dict[str, str]]) -> int:
        updated_count = 0

        for sheet_name, cell_updates in updates_by_sheet.items():
            sheet_path = self._sheet_name_to_path.get(sheet_name)
            if not sheet_path:
                continue

            root = self._get_sheet_root(sheet_path)
            if root is None:
                continue

            cell_by_ref: Dict[str, ET.Element] = {}
            for node in root.findall(".//main:c", NS_MAIN):
                cell_ref = node.attrib.get("r")
                if cell_ref:
                    cell_by_ref[cell_ref] = node

            modified = False
            for cell_ref, translated_text in cell_updates.items():
                cell_node = cell_by_ref.get(cell_ref)
                if cell_node is None:
                    continue
                if self._set_cell_inline_text(cell_node, translated_text):
                    updated_count += 1
                    modified = True

            if modified:
                self._dirty_sheet_paths.add(sheet_path)

        return updated_count

    def _apply_drawing_updates(self, updates_by_path: Dict[str, Dict[int, str]]) -> int:
        updated_count = 0

        for drawing_path, text_updates in updates_by_path.items():
            replaced_count, payload = self._replace_drawing_text_nodes_preserving_xml(
                drawing_path,
                text_updates,
            )
            if replaced_count > 0 and payload is not None:
                self._drawing_modified_payloads[drawing_path] = payload
                updated_count += replaced_count
                self._dirty_drawing_paths.add(drawing_path)

        return updated_count

    def _replace_drawing_text_nodes_preserving_xml(
        self,
        drawing_path: str,
        text_updates: Dict[int, str],
    ) -> tuple[int, Optional[bytes]]:
        """Replace <a:t> values in drawing XML without structural re-serialization."""
        if not text_updates:
            return 0, None

        original_bytes = self._archive_entries.get(drawing_path)
        if not original_bytes:
            return 0, None

        encoding = self._detect_xml_encoding(original_bytes)
        try:
            xml_text = original_bytes.decode(encoding, errors="strict")
        except UnicodeDecodeError:
            logger.warning(
                "drawing xml decode failed with declared encoding; falling back to utf-8 replacement-safe decode: %s",
                drawing_path,
            )
            encoding = "utf-8"
            xml_text = original_bytes.decode("utf-8", errors="replace")
        pattern = re.compile(r"(<a:t\b[^>]*>)(.*?)(</a:t>)", re.DOTALL)

        current_index = 0
        replaced_count = 0

        def replace_match(match: re.Match[str]) -> str:
            nonlocal current_index, replaced_count

            opening_tag = match.group(1)
            closing_tag = match.group(3)

            translated_text = text_updates.get(current_index)
            current_index += 1
            if translated_text is None:
                return match.group(0)

            clean_text = self._sanitize_xml_text(translated_text)
            escaped_text = self._escape_xml_text(clean_text)
            opening_tag = self._normalize_xml_space_preserve(opening_tag, clean_text)
            replaced_count += 1
            return f"{opening_tag}{escaped_text}{closing_tag}"

        updated_xml = pattern.sub(replace_match, xml_text)

        if replaced_count == 0:
            return 0, None

        updated_bytes = updated_xml.encode(encoding, errors="strict")
        try:
            ET.fromstring(updated_bytes)
        except Exception as exc:
            logger.warning(
                "drawing xml integrity check failed after replacement; skipping updates for %s: %s",
                drawing_path,
                exc,
            )
            return 0, None

        return replaced_count, updated_bytes

    @staticmethod
    def _escape_xml_text(text: str) -> str:
        return (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )

    @staticmethod
    def _detect_xml_encoding(xml_bytes: bytes) -> str:
        header = xml_bytes[:200]
        match = re.search(
            br'encoding\s*=\s*["\']([A-Za-z0-9._-]+)["\']',
            header,
            flags=re.IGNORECASE,
        )
        if match:
            try:
                return match.group(1).decode("ascii")
            except Exception:
                pass
        return "utf-8"

    def _normalize_xml_space_preserve(self, opening_tag: str, text: str) -> str:
        has_xml_space = "xml:space=" in opening_tag
        needs_preserve = self._needs_space_preserve(text)
        if needs_preserve and not has_xml_space:
            return opening_tag[:-1] + ' xml:space="preserve">'
        return opening_tag

    def _set_cell_inline_text(self, cell_node: ET.Element, translated_text: str) -> bool:
        """Sets a cell value as inline string while preserving formulas when present."""
        if cell_node.find("main:f", NS_MAIN) is not None:
            return False

        cell_node.attrib["t"] = "inlineStr"

        for node in list(cell_node.findall("main:v", NS_MAIN)):
            cell_node.remove(node)
        for node in list(cell_node.findall("main:is", NS_MAIN)):
            cell_node.remove(node)

        inline_node = ET.Element(f"{{{MAIN_NS}}}is")
        text_node = ET.SubElement(inline_node, f"{{{MAIN_NS}}}t")
        self._set_text_node(text_node, translated_text)
        cell_node.append(inline_node)
        return True

    def _set_text_node(self, text_node: ET.Element, text: str) -> None:
        clean_text = self._sanitize_xml_text(text)
        text_node.text = clean_text
        if self._needs_space_preserve(clean_text):
            text_node.set(XML_SPACE_KEY, "preserve")
        elif XML_SPACE_KEY in text_node.attrib:
            del text_node.attrib[XML_SPACE_KEY]

    @staticmethod
    def _needs_space_preserve(text: str) -> bool:
        if not text:
            return False
        if text != text.strip(" "):
            return True
        if "\n" in text or "\t" in text:
            return True
        return "  " in text

    @staticmethod
    def _collect_text_nodes(node: Optional[ET.Element]) -> str:
        if node is None:
            return ""
        parts: List[str] = []
        for text_node in node.findall(".//main:t", NS_MAIN):
            if text_node.text:
                parts.append(text_node.text)
        return "".join(parts)

    @staticmethod
    def _extract_root_namespaces(xml_bytes: bytes) -> Dict[str, str]:
        """Extracts xmlns declarations from the root start tag."""
        try:
            match = re.search(rb"<[^!?][^>]*>", xml_bytes)
            if not match:
                return {}
            root_tag = match.group(0)
            namespaces: Dict[str, str] = {}
            for ns_match in re.finditer(
                rb'\sxmlns(?::([A-Za-z_][A-Za-z0-9_.-]*))?="([^"]+)"',
                root_tag,
            ):
                prefix_bytes = ns_match.group(1)
                uri_bytes = ns_match.group(2)
                prefix = prefix_bytes.decode("utf-8") if prefix_bytes else ""
                uri = uri_bytes.decode("utf-8")
                namespaces[prefix] = uri
            return namespaces
        except Exception:
            return {}

    @staticmethod
    def _serialize_with_preserved_root_namespaces(
        root: ET.Element,
        root_namespaces: Optional[Dict[str, str]],
    ) -> bytes:
        """Serialize XML and re-inject original root xmlns declarations."""
        xml_bytes = ET.tostring(
            root,
            encoding="utf-8",
            xml_declaration=True,
        )
        if not root_namespaces:
            return xml_bytes

        xml_text = xml_bytes.decode("utf-8")
        root_start = xml_text.find("<", xml_text.find("?>") + 2)
        if root_start < 0:
            return xml_bytes

        root_end = xml_text.find(">", root_start)
        if root_end < 0:
            return xml_bytes

        head = xml_text[:root_end]
        tail = xml_text[root_end:]

        missing_attrs: List[str] = []
        for prefix, uri in root_namespaces.items():
            if prefix:
                marker = f'xmlns:{prefix}="'
                if marker not in head:
                    missing_attrs.append(f' xmlns:{prefix}="{uri}"')
            else:
                marker = 'xmlns="'
                if marker not in head:
                    missing_attrs.append(f' xmlns="{uri}"')

        if not missing_attrs:
            return xml_bytes

        rebuilt = head + "".join(missing_attrs) + tail
        return rebuilt.encode("utf-8")

    @staticmethod
    def _sanitize_xml_text(text: str) -> str:
        if not text:
            return ""

        def is_valid_xml_char(ch: str) -> bool:
            code = ord(ch)
            if code in (0x9, 0xA, 0xD):
                return True
            if 0x20 <= code <= 0xD7FF:
                return True
            if 0xE000 <= code <= 0xFFFD:
                return True
            if 0x10000 <= code <= 0x10FFFF:
                return True
            return False

        return "".join(ch for ch in text if is_valid_xml_char(ch))

    @staticmethod
    def _to_relationship_path(part_path: str) -> str:
        base_dir = posixpath.dirname(part_path)
        filename = posixpath.basename(part_path)
        if base_dir:
            return f"{base_dir}/_rels/{filename}.rels"
        return f"_rels/{filename}.rels"

    @staticmethod
    def _resolve_path(base_dir: str, target: str) -> str:
        normalized_target = target.replace("\\", "/")
        if normalized_target.startswith("/"):
            return normalized_target.lstrip("/")
        return posixpath.normpath(posixpath.join(base_dir, normalized_target))

    def save(self, output_path: str) -> bool:
        """Writes a new XLSX archive while preserving untouched parts byte-for-byte."""
        if not self._archive_entries:
            logger.error("No workbook archive available to save.")
            return False

        try:
            modified_entries: Dict[str, bytes] = {}

            for sheet_path in self._dirty_sheet_paths:
                root = self._sheet_roots.get(sheet_path)
                if root is not None:
                    modified_entries[sheet_path] = self._serialize_with_preserved_root_namespaces(
                        root,
                        self._sheet_root_namespaces.get(sheet_path),
                    )

            for drawing_path in self._dirty_drawing_paths:
                payload = self._drawing_modified_payloads.get(drawing_path)
                if payload is not None:
                    modified_entries[drawing_path] = payload

            Path(output_path).parent.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(output_path, "w") as out_archive:
                for info in self._zip_infos:
                    payload = modified_entries.get(
                        info.filename,
                        self._archive_entries.get(info.filename, b""),
                    )
                    out_archive.writestr(info, payload)

            logger.info(f"XLSX save complete: {output_path}")
            return True
        except Exception as exc:
            logger.error(f"Failed to save XLSX file: {exc}")
            return False
