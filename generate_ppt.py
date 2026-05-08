#!/usr/bin/env python3
"""
Automated Presentation Generator
Reads a YAML config + local PPTX → converts to PDF → splits if >12 pages → uploads each chunk to NotebookLM
→ generates Slide Deck → downloads as .pptx → removes NotebookLM watermark
"""

import asyncio
import logging
import shutil
import tempfile
from copy import deepcopy
from pathlib import Path

import sys
import yaml
from pypdf import PdfReader, PdfWriter
from pptx import Presentation
from pptx.opc.package import XmlPart

from notebooklm import NotebookLMClient
from notebooklm.rpc.types import SlideDeckFormat, SlideDeckLength

# Import WatermarkRemover from remover.py in the same directory
sys.path.insert(0, str(Path(__file__).parent))
from remover import WatermarkRemover, WatermarkConfig

# ─── Logging ──────────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

MAX_PAGES_PER_CHUNK = 12


# ─── Step 2: YAML → English Prompt ───────────────────────────────────────────

def build_prompt(config: dict, pdf_name: str = "the uploaded PDF") -> str:
    si = config.get("system_instructions", {})
    sd = config.get("slide_deck", {})
    sc = sd.get("strict_constraints", [])
    design = sd.get("design_style", {})
    typo = sd.get("typography", {})
    tpl = sd.get("output_format_template", {})
    citation = sd.get("citation_footer", {})

    lines = []

    role = si.get("role", "Expert Presentation Designer")
    directive = si.get("primary_directive", "")
    lines.append(f"You are a {role}.")
    if directive:
        directive = directive.replace("{pdf_name}", pdf_name)
        lines.append(f"\nPrimary directive: {directive}")

    constraints = []
    if isinstance(sc, list):
        for item in sc:
            if isinstance(item, dict):
                constraints.extend(item.values())
            elif isinstance(item, str):
                constraints.append(item)
    elif isinstance(sc, dict):
        constraints = list(sc.values())

    if constraints:
        lines.append("\n## STRICT CONSTRAINTS (must follow exactly):")
        for i, c in enumerate(constraints, 1):
            lines.append(f"{i}. {c}")

    n_slides = sd.get("slides", "")
    audience = sd.get("audience", "")
    tone = sd.get("tone", "")
    language = sd.get("language", "English")
    deck_type = sd.get("type", "")

    lines.append(f"\n## SLIDE DECK SPECIFICATIONS:")
    lines.append("- Total slides: MUST equal the source PDF page count exactly (see rule_1, 1-to-1 mapping). Do not use any other slide count.")
    if deck_type:
        lines.append(f"- Format: {deck_type}")
    if audience:
        lines.append(f"- Target audience: {audience}")
    if tone:
        lines.append(f"- Tone: {tone}")
    lines.append(f"- Language: {language}")

    title_fs = typo.get("title_font_size", "")
    title_bold = typo.get("title_bold", False)
    body_fs = typo.get("body_font_size", "")
    en_font = typo.get("english_font", "")
    zh_font = typo.get("chinese_font", "")
    scale_note = typo.get("scale_note", "")
    if any([title_fs, body_fs, en_font, zh_font, title_bold, scale_note]):
        lines.append("\n## TYPOGRAPHY:")
        if title_fs:
            bold_tag = " (BOLD — every slide title must be bold)" if title_bold else ""
            lines.append(f"- Title font size: {title_fs}pt{bold_tag}")
        if body_fs:
            lines.append(f"- Body font size: {body_fs}pt")
        if en_font:
            lines.append(f"- English font: {en_font}")
        if zh_font:
            lines.append(f"- CJK font: {zh_font}")
        if scale_note:
            lines.append(f"- Note: {scale_note}")

    aesthetic = design.get("aesthetic", "")
    heading_color = design.get("primary_heading_color", "")
    stats_color = design.get("highlight_color_stats", "")
    struct_color = design.get("highlight_color_structural", "")
    bg_color = design.get("background_color", "")
    accent_color = design.get("accent_color", "")
    border_style = design.get("border_style", "")
    layout = design.get("layout", "")
    header_bg = design.get("header_background", "")
    header_grad_start = design.get("header_background_gradient_start", "")
    header_grad_end = design.get("header_background_gradient_end", "")
    header_fg = design.get("header_text_color", "")
    chart_bar = design.get("chart_bar_color", "")
    table_hdr_bg = design.get("table_header_background", "")
    table_hdr_fg = design.get("table_header_text_color", "")
    effects = design.get("effects", {}) or {}

    lines.append("\n## DESIGN STYLE:")
    if aesthetic:
        lines.append(f"- Aesthetic: {aesthetic}")
    if heading_color:
        lines.append(f"- Primary heading color: {heading_color}")
    if stats_color:
        lines.append(f"- Key statistics highlight color: {stats_color} (use ONLY for critical statistics and emphasized phrases)")
    if struct_color:
        lines.append(f"- Structural / secondary highlight color: {struct_color}")
    if accent_color:
        lines.append(f"- Accent color: {accent_color}")
    if bg_color:
        lines.append(f"- Background color: {bg_color}")
    if border_style:
        lines.append(f"- Border style: {border_style}")
    if layout:
        lines.append(f"- Layout: {layout}")
    if header_grad_start and header_grad_end:
        lines.append(f"- Header box fill: subtle horizontal gradient from {header_grad_start} (left) to {header_grad_end} (right)")
    elif header_bg:
        lines.append(f"- Header background: {header_bg}")
    if header_fg:
        lines.append(f"- Header text color: {header_fg}")
    if chart_bar:
        lines.append(f"- Chart bar / data series color: {chart_bar}")
    if table_hdr_bg:
        lines.append(f"- Table header background: {table_hdr_bg}")
    if table_hdr_fg:
        lines.append(f"- Table header text color: {table_hdr_fg}")

    if effects:
        disabled = [k for k, v in effects.items() if v is False]
        if disabled:
            lines.append(
                "- VISUAL EFFECTS DISABLED (must be OFF on every element — text, images, charts, tables, shapes): "
                + ", ".join(disabled)
            )

    instruction = tpl.get("instruction", "")
    template = tpl.get("template", "")
    if instruction or template:
        lines.append(f"\n## OUTPUT FORMAT:")
        if instruction:
            lines.append(instruction)
        if template:
            lines.append(template.strip())

    if citation.get("enabled"):
        fmt = citation.get("format", "")
        weight = citation.get("font_weight", "")
        lines.append(f"\n## CITATION FOOTER:")
        lines.append(f"- Enabled: yes")
        if weight:
            lines.append(f"- Font weight: {weight}")
        if fmt:
            lines.append(f"- Format: {fmt}")

    return "\n".join(lines)


def map_slide_format(config: dict) -> SlideDeckFormat:
    deck_type = config.get("slide_deck", {}).get("type", "").lower()
    if "presenter" in deck_type:
        return SlideDeckFormat.PRESENTER_SLIDES
    return SlideDeckFormat.DETAILED_DECK


def map_slide_length(config: dict) -> SlideDeckLength:
    n = config.get("slide_deck", {}).get("slides", 0)
    if isinstance(n, int) and n <= 15:
        return SlideDeckLength.SHORT
    return SlideDeckLength.DEFAULT


# ─── PDF Splitting ────────────────────────────────────────────────────────────

def split_pdf(pdf_path: Path, chunk_size: int, tmp_dir: Path) -> list[Path]:
    """Split PDF into chunks of chunk_size pages. Returns list of chunk paths."""
    reader = PdfReader(str(pdf_path))
    total = len(reader.pages)
    log.info(f"PDF has {total} pages, chunk size = {chunk_size}")

    if total <= chunk_size:
        log.info("No splitting needed.")
        return [pdf_path]

    chunks = []
    for i, start in enumerate(range(0, total, chunk_size)):
        end = min(start + chunk_size, total)
        writer = PdfWriter()
        for page_num in range(start, end):
            writer.add_page(reader.pages[page_num])
        chunk_path = tmp_dir / f"chunk_{i+1:02d}_p{start+1}-{end}.pdf"
        with open(chunk_path, "wb") as f:
            writer.write(f)
        log.info(f"  Chunk {i+1}: pages {start+1}–{end} → {chunk_path.name}")
        chunks.append(chunk_path)

    log.info(f"Split into {len(chunks)} chunks.")
    return chunks


# ─── PPTX Merging ─────────────────────────────────────────────────────────────

_RELS_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_REL_ATTRS = {_RELS_NS + "id", _RELS_NS + "embed", _RELS_NS + "link"}


def _pick_blank_layout(pres):
    for layout in pres.slide_layouts:
        if (layout.name or "").lower() == "blank":
            return layout
    return pres.slide_layouts[0]


def _partname_template(partname: str) -> str:
    """Convert e.g. '/ppt/media/image3.png' → '/ppt/media/image%d.png'."""
    import re
    m = re.match(r"^(.*?)(\d+)?(\.[^./]+)?$", partname)
    if not m:
        return partname
    prefix, _, ext = m.groups()
    ext = ext or ""
    return f"{prefix}%d{ext}"


class _PartCloner:
    """Clones parts from foreign packages into `base_pkg` with unique partnames."""

    def __init__(self, base_pkg):
        self.base_pkg = base_pkg
        self.cache: dict[int, object] = {}  # id(src_part) → new_part

    def clone(self, src_part):
        key = id(src_part)
        if key in self.cache:
            return self.cache[key]
        template = _partname_template(str(src_part.partname))
        new_partname = self.base_pkg.next_partname(template)
        PartCls = type(src_part)
        if isinstance(src_part, XmlPart):
            # XmlPart.__init__(partname, content_type, package, element)
            new_part = PartCls(
                new_partname,
                src_part.content_type,
                self.base_pkg,
                deepcopy(src_part._element),
            )
        else:
            # Part.__init__(partname, content_type, package, blob)
            new_part = PartCls(
                new_partname,
                src_part.content_type,
                self.base_pkg,
                src_part.blob,
            )
        self.cache[key] = new_part
        return new_part


def _append_slide(base, src_slide, cloner: _PartCloner):
    """Append src_slide (from another Presentation) into `base`. Preserves images."""
    new_slide = base.slides.add_slide(_pick_blank_layout(base))

    # Strip placeholders inherited from the layout
    for ph in list(new_slide.shapes):
        ph.element.getparent().remove(ph.element)

    # Import every relationship from source slide; build rId remap
    rel_map: dict[str, str] = {}
    for rId, rel in src_slide.part.rels.items():
        if rel.is_external:
            new_rId = new_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            cloned = cloner.clone(rel.target_part)
            new_rId = new_slide.part.relate_to(cloned, rel.reltype)
        rel_map[rId] = new_rId

    # Deepcopy shapes; remap r:id / r:embed / r:link attrs to new rIds
    spTree = new_slide.shapes._spTree
    for shape in src_slide.shapes:
        new_el = deepcopy(shape.element)
        for el in new_el.iter():
            for attr in list(el.attrib.keys()):
                if attr in _REL_ATTRS:
                    val = el.attrib[attr]
                    if val in rel_map:
                        el.attrib[attr] = rel_map[val]
        spTree.insert_element_before(new_el, "p:extLst")


def merge_pptx(parts: list[Path], output: Path) -> None:
    """Merge multiple PPTX files into a single PPTX at `output`."""
    if not parts:
        raise ValueError("No PPTX parts to merge")

    output.parent.mkdir(parents=True, exist_ok=True)

    if len(parts) == 1:
        if Path(parts[0]).resolve() != output.resolve():
            shutil.copy(str(parts[0]), str(output))
        return

    log.info(f"[Merge] Combining {len(parts)} PPTX files → {output.name}")
    base = Presentation(str(parts[0]))
    cloner = _PartCloner(base.part.package)
    log.info(f"[Merge]   base: {parts[0].name} ({len(base.slides)} slides)")

    for src_path in parts[1:]:
        src = Presentation(str(src_path))
        log.info(f"[Merge]   +    {src_path.name} ({len(src.slides)} slides)")
        for src_slide in src.slides:
            _append_slide(base, src_slide, cloner)

    base.save(str(output))
    log.info(f"[Merge] Saved: {output} ({len(base.slides)} total slides)")


# ─── Watermark Removal ────────────────────────────────────────────────────────

def remove_notebooklm_watermark(pptx_path: Path) -> None:
    """Remove NotebookLM watermark from slide images using inpainting (remover.py)."""
    remover = WatermarkRemover(WatermarkConfig())
    success = remover.process_pptx(str(pptx_path), str(pptx_path))
    if success:
        log.info(f"  Watermark removed via inpainting.")
    else:
        log.warning(f"  Watermark removal returned False — watermark may not have been found.")


# ─── Single chunk pipeline ────────────────────────────────────────────────────

async def process_chunk(
    client: NotebookLMClient,
    chunk_pdf: Path,
    out_pptx: Path,
    prompt: str,
    slide_format: SlideDeckFormat,
    slide_length: SlideDeckLength,
    chunk_label: str,
) -> None:
    notebook_title = f"AutoPPT: {chunk_pdf.stem}"
    log.info(f"[{chunk_label}] Creating notebook: '{notebook_title}'")
    notebook = await client.notebooks.create(title=notebook_title)
    notebook_id = notebook.id
    log.info(f"[{chunk_label}] Notebook created: {notebook_id}")

    try:
        log.info(f"[{chunk_label}] Uploading: {chunk_pdf.name}")
        source = await client.sources.add_file(
            notebook_id,
            file_path=str(chunk_pdf),
            wait=True,
            wait_timeout=180.0,
        )
        log.info(f"[{chunk_label}] Uploaded: source_id={source.id}")

        log.info(f"[{chunk_label}] Generating Slide Deck...")
        status = await client.artifacts.generate_slide_deck(
            notebook_id=notebook_id,
            source_ids=[source.id],
            language="en",
            instructions=prompt,
            slide_format=slide_format,
            slide_length=slide_length,
        )
        log.info(f"[{chunk_label}] Generation started: task_id={status.task_id}")

        final_status = await client.artifacts.wait_for_completion(
            notebook_id=notebook_id,
            task_id=status.task_id,
            timeout=1200.0,
        )
        log.info(f"[{chunk_label}] Generation complete: {final_status.status}")

        out_pptx.parent.mkdir(parents=True, exist_ok=True)
        result_path = await client.artifacts.download_slide_deck(
            notebook_id=notebook_id,
            output_path=str(out_pptx),
            output_format="pptx",
        )
        log.info(f"[{chunk_label}] Downloaded: {result_path}")

        log.info(f"[{chunk_label}] Removing NotebookLM watermark...")
        remove_notebooklm_watermark(out_pptx)
        log.info(f"[{chunk_label}] Done → {out_pptx}")

    except Exception as e:
        log.error(f"[{chunk_label}] Failed: {e}")
        log.info(f"[{chunk_label}] Cleaning up notebook {notebook_id}...")
        try:
            await client.notebooks.delete(notebook_id)
            log.info(f"[{chunk_label}] Notebook deleted.")
        except Exception as cleanup_err:
            log.warning(f"[{chunk_label}] Cleanup failed: {cleanup_err}")
        raise


# ─── Main pipeline ────────────────────────────────────────────────────────────

async def run(pdf_path: str, config_path: str, output_path: str, keep_parts: bool = False):
    pdf = Path(pdf_path).resolve()
    cfg_file = Path(config_path).resolve()
    out = Path(output_path).resolve()

    # Step 1: Load YAML
    log.info(f"[Step 1] Loading config: {cfg_file}")
    if not cfg_file.exists():
        raise FileNotFoundError(f"Config not found: {cfg_file}")
    with open(cfg_file) as f:
        config = yaml.safe_load(f)
    log.info("Config loaded OK")

    # Step 2: Build prompt
    log.info("[Step 2] Building NotebookLM prompt from YAML...")
    prompt = build_prompt(config, pdf_name=pdf.name)
    log.info(f"Prompt built ({len(prompt)} chars)")

    if not pdf.exists():
        raise FileNotFoundError(f"Input PDF not found: {pdf}")

    slide_format = map_slide_format(config)
    slide_length = map_slide_length(config)

    # Step 3: Split PDF if needed
    log.info(f"[Step 3] Checking PDF page count...")
    with tempfile.TemporaryDirectory() as tmp_dir:
        chunks = split_pdf(pdf, MAX_PAGES_PER_CHUNK, Path(tmp_dir))
        n_chunks = len(chunks)

        if n_chunks == 1:
            chunk_outputs = [out]
        else:
            chunk_outputs = [
                out.parent / f"{out.stem}_part{i+1:02d}{out.suffix}"
                for i in range(n_chunks)
            ]
            log.info(f"Will generate {n_chunks} intermediate PPTX files (will be merged):")
            for p in chunk_outputs:
                log.info(f"  {p.name}")

        # Step 4: Process all chunks in parallel
        log.info(f"[Step 4] Connecting to NotebookLM... (processing {n_chunks} chunk(s) in parallel)")
        async with await NotebookLMClient.from_storage() as client:
            tasks = [
                process_chunk(
                    client=client,
                    chunk_pdf=chunk_pdf,
                    out_pptx=out_pptx,
                    prompt=prompt,
                    slide_format=slide_format,
                    slide_length=slide_length,
                    chunk_label=f"Chunk {i+1}/{n_chunks}",
                )
                for i, (chunk_pdf, out_pptx) in enumerate(zip(chunks, chunk_outputs))
            ]
            await asyncio.gather(*tasks)

    # Step 5: Merge chunks into single output
    if n_chunks > 1:
        log.info(f"[Step 5] Merging {n_chunks} parts into {out.name}")
        merge_pptx(chunk_outputs, out)
        if not keep_parts:
            for p in chunk_outputs:
                try:
                    p.unlink()
                    log.info(f"  Removed intermediate: {p.name}")
                except OSError as e:
                    log.warning(f"  Could not remove {p.name}: {e}")

    log.info("=" * 60)
    log.info(f"All done! Output: {out}")


# ─── CLI entry point ──────────────────────────────────────────────────────────

def main():
    import argparse

    parser = argparse.ArgumentParser(
        description="Generate .pptx from PPTX via NotebookLM (auto-splits if >12 pages)",
    )
    parser.add_argument("--pdf", default="input.pdf", help="Input PDF path")
    parser.add_argument("--config", default="config.yaml", help="YAML config path")
    parser.add_argument("--output", default="output.pptx", help="Output .pptx path")
    parser.add_argument("--keep-parts", action="store_true",
                        help="Keep intermediate _partNN.pptx files after merge (default: delete)")
    args = parser.parse_args()

    try:
        asyncio.run(run(args.pdf, args.config, args.output, keep_parts=args.keep_parts))
    except KeyboardInterrupt:
        log.info("Interrupted by user.")
        sys.exit(1)
    except Exception as e:
        log.error(f"Fatal error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
