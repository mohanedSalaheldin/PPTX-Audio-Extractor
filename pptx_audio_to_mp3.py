
#!/usr/bin/env python3
"""
pptx_audio_to_mp3.py

Extract slide-ordered audio tracks from a PowerPoint (.pptx) file and concatenate
them into a single MP3 using ffmpeg.

Usage:
    python pptx_audio_to_mp3.py /path/to/input.pptx -o /path/to/output.mp3

Requirements:
    - Python 3.8+
    - ffmpeg available in PATH (https://ffmpeg.org/)

Notes:
    - The script tries to respect the *actual slide order* as defined in
      ppt/presentation.xml (not just numerical slide filenames).
    - It finds per‑slide audio by parsing each slide's relationships (.rels)
      and collecting media files with audio extensions.
    - If it can't find audio via relationships, it falls back to scanning ppt/media
      and sorting by natural order.
    - If input audio files use different codecs/parameters, the script will re-encode
      them to MP3 so concatenation is reliable.
"""

import argparse
import sys
from pathlib import Path, PurePosixPath
import zipfile
import tempfile
import shutil
import xml.etree.ElementTree as ET
import subprocess
import os
import re
from typing import List, Tuple, Optional

AUDIO_EXTS = ('.m4a', '.mp3', '.wav', '.wma', '.aac', '.aiff', '.aif', '.flac', '.ogg', '.oga')

NS = {
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
}

def natural_key(s: str):
    return [int(text) if text.isdigit() else text.lower() for text in re.split(r'(\d+)', s)]

def resolve_target(base_rel_path: PurePosixPath, target: str) -> PurePosixPath:
    # Resolve a relationship Target (which is relative) to a posix path under ppt/
    rel_dir = base_rel_path.parent  # e.g., ppt/slides/_rels
    joined = (rel_dir / PurePosixPath(target)).resolve()  # PurePosix for zip internal
    # Normalize by removing any "../"
    parts = []
    for part in joined.parts:
        if part == '..':
            if parts:
                parts.pop()
        elif part == '.':
            continue
        else:
            parts.append(part)
    return PurePosixPath(*parts)

def parse_slide_order(tmp_dir: Path) -> List[PurePosixPath]:
    """Return slide xml paths in the true order according to presentation.xml"""
    pres_xml = tmp_dir / "ppt/presentation.xml"
    pres_rels = tmp_dir / "ppt/_rels/presentation.xml.rels"
    if not pres_xml.exists():
        return []
    rmap = {}
    if pres_rels.exists():
        rels_tree = ET.parse(pres_rels)
        rels_root = rels_tree.getroot()
        for rel in rels_root.findall('Relationship', namespaces={'': NS['r']}):
            rId = rel.attrib.get('Id') or rel.attrib.get('{%s}Id' % NS['r'])
            target = rel.attrib.get('Target', '')
            if rId:
                rmap[rId] = PurePosixPath("ppt") / PurePosixPath(target)
    # slide order from presentation.xml
    tree = ET.parse(pres_xml)
    root = tree.getroot()
    slides = []
    for sldId in root.findall('.//p:sldIdLst/p:sldId', NS):
        rid = sldId.attrib.get('{%s}id' % NS['r']) or sldId.attrib.get('{%s}link' % NS['r'])
        rid = sldId.attrib.get('{%s}id' % NS['r']) or sldId.attrib.get('{%s}id' % NS['r'])
        rid = sldId.attrib.get('{%s}id' % NS['r'])
        # Some libraries write 'r:id'; ElementTree requires the full namespace
        rid = sldId.attrib.get('{%s}id' % NS['r'])
        if rid and rid in rmap:
            slides.append(rmap[rid])
    if not slides:
        # Fallback: numerical order of ppt/slides/slide*.xml
        slides_dir = tmp_dir / "ppt/slides"
        if slides_dir.exists():
            for s in sorted(slides_dir.glob("slide*.xml"), key=lambda p: natural_key(p.name)):
                slides.append(PurePosixPath("ppt/slides") / PurePosixPath(s.name))
    return slides

def find_audio_for_slide(tmp_dir: Path, slide_xml_posix: PurePosixPath) -> List[Path]:
    """Return list of audio file Paths (inside tmp_dir) referenced by a slide's .rels"""
    # slide rels path is ppt/slides/_rels/slideN.xml.rels
    rels_posix = PurePosixPath("ppt/slides/_rels") / PurePosixPath(slide_xml_posix.name + ".rels")
    rels_fs = tmp_dir / Path(*rels_posix.parts)
    found = []
    if rels_fs.exists():
        rels_tree = ET.parse(rels_fs)
        rels_root = rels_tree.getroot()
        # In .rels, tag is Relationship without a namespace prefix
        for rel in rels_root.findall('Relationship'):
            target = rel.attrib.get('Target', '')
            if not target:
                continue
            tgt_posix = resolve_target(rels_posix, target)
            if tgt_posix.suffix.lower() in AUDIO_EXTS:
                audio_fs = tmp_dir / Path(*tgt_posix.parts)
                if audio_fs.exists():
                    found.append(audio_fs)
    return found

def collect_audio_in_order(tmp_dir: Path) -> List[Path]:
    order = parse_slide_order(tmp_dir)
    audio_files: List[Path] = []
    for slide in order:
        found = find_audio_for_slide(tmp_dir, slide)
        audio_files.extend(found)
    if audio_files:
        return audio_files
    # Fallback: scan ppt/media for audio files, natural sort
    media_dir = tmp_dir / "ppt/media"
    if media_dir.exists():
        files = [p for p in media_dir.iterdir() if p.suffix.lower() in AUDIO_EXTS]
        files.sort(key=lambda p: natural_key(p.name))
        return files
    return []

def run_ffmpeg_concat(file_list: List[Path], output: Path, ffmpeg: str = "ffmpeg", reencode: bool = True) -> int:
    # Write list.txt
    list_path = output.parent / "list.txt"
    with list_path.open("w", encoding="utf-8") as f:
        for p in file_list:
            # Use posix-style escaping for ffmpeg concat demuxer
            f.write(f"file '{p.as_posix()}'\n")
    # Build command
    if reencode:
        cmd = [
            ffmpeg, "-y", "-f", "concat", "-safe", "0", "-i", str(list_path),
            "-vn", "-acodec", "libmp3lame", "-b:a", "160k", str(output)
        ]
    else:
        cmd = [
            ffmpeg, "-y", "-f", "concat", "-safe", "0", "-i", str(list_path),
            "-c", "copy", str(output)
        ]
    print("Running:", " ".join(cmd))
    try:
        proc = subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        print(proc.stdout)
        print(proc.stderr)
        return proc.returncode
    except FileNotFoundError:
        print("ERROR: ffmpeg not found. Please install ffmpeg and ensure it is in your PATH.")
        print("Download: https://ffmpeg.org/download.html")
        return 127
    except subprocess.CalledProcessError as e:
        print("ffmpeg failed with error code", e.returncode)
        print(e.stdout)
        print(e.stderr)
        return e.returncode

def extract_pptx_to_tmp(pptx: Path) -> Path:
    tmp_dir = Path(tempfile.mkdtemp(prefix="pptx_audio_"))
    with zipfile.ZipFile(pptx, 'r') as z:
        z.extractall(tmp_dir)
    return tmp_dir

def main(argv=None):
    parser = argparse.ArgumentParser(description="Extract and concatenate PPTX audio to MP3.")
    parser.add_argument("pptx", type=Path, help="Path to input .pptx file")
    parser.add_argument("-o", "--output", type=Path, default=None, help="Output MP3 path (default: alongside PPTX)")
    parser.add_argument("--ffmpeg", type=str, default="ffmpeg", help="Path to ffmpeg executable")
    parser.add_argument("--no-reencode", action="store_true", help="Try stream copy (faster). Use only if all inputs have same codec/params.")
    parser.add_argument("--keep-temp", action="store_true", help="Do not delete temp extracted folder (for debugging).")

    args = parser.parse_args(argv)

    pptx_path = args.pptx.resolve()
    if not pptx_path.exists():
        print("Input PPTX not found:", pptx_path)
        return 1
    output = args.output
    if output is None:
        output = pptx_path.with_suffix(".mp3")
    else:
        output = output.resolve()

    tmp_dir = extract_pptx_to_tmp(pptx_path)
    try:
        audio_files = collect_audio_in_order(tmp_dir)
        if not audio_files:
            print("No audio media found in PPTX.")
            return 2
        print("Found audio files in order:")
        for p in audio_files:
            print(" -", p)
        # Ensure absolute paths for ffmpeg
        audio_files = [p.resolve() for p in audio_files]
        rc = run_ffmpeg_concat(audio_files, output, ffmpeg=args.ffmpeg, reencode=not args.no_reencode)
        if rc == 0:
            print("Done. Output:", output)
        return rc
    finally:
        if not args.keep_temp:
            shutil.rmtree(tmp_dir, ignore_errors=True)

if __name__ == "__main__":
    sys.exit(main())
