#!/usr/bin/env python3
"""Compile standalone templates with LuaLaTeX; optionally verify/render with PyMuPDF."""
from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='backslashreplace')

ROOT = Path(__file__).resolve().parents[1]


def compile_one(tex: Path, args, engine: str):
    relative = tex.relative_to(ROOT / 'templates')
    scratch = ROOT / '.build' / relative.with_suffix('')
    scratch.mkdir(parents=True, exist_ok=True)
    output = ROOT / 'pdf' / relative.with_suffix('.pdf')
    preview = ROOT / 'previews' / relative.with_suffix('.png')
    row = {'source': tex.relative_to(ROOT).as_posix(), 'status': 'failed',
           'source_sha256': hashlib.sha256(tex.read_bytes()).hexdigest()}
    logpath = scratch / (tex.stem + '.log')
    started = time.monotonic()
    cmd = [engine, '-interaction=nonstopmode', '-halt-on-error', '-file-line-error',
           '-no-shell-escape', f'-output-directory={scratch}', tex.name]
    try:
        inputs = [tex] + list((tex.parent / 'assets').rglob('*')) + list((ROOT / 'fonts').rglob('*.ttf'))
        latest_input = max(p.stat().st_mtime_ns for p in inputs if p.is_file())
        cached_log = logpath.read_text(encoding='utf-8', errors='replace') if logpath.exists() else ''
        if (args.resume and output.exists() and output.stat().st_mtime_ns >= latest_input
                and 'Output written on' in cached_log and 'Missing character:' not in cached_log):
            row['reused'] = True
        else:
            for attempt in range(3):
                result = subprocess.run(cmd, cwd=tex.parent, stdout=subprocess.PIPE,
                                        stderr=subprocess.STDOUT, timeout=args.timeout)
                transient = b'no writeable' in result.stdout or b"local 'resources'" in result.stdout
                if result.returncode and transient and attempt < 2:
                    time.sleep(.3 * (attempt + 1))
                    continue
                break
            (scratch / 'console.log').write_bytes(result.stdout)
            if result.returncode:
                tail = result.stdout.decode('utf-8', errors='replace').splitlines()
                row['error'] = '\n'.join(tail[-25:])
                return row
            fresh = scratch / (tex.stem + '.pdf')
            if not fresh.exists():
                row['error'] = 'Compiler returned success without a PDF'
                return row
            output.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(fresh, output)
        log = logpath.read_text(encoding='utf-8', errors='replace') if logpath.exists() else ''
        missing = sorted(set(re.findall(r'Missing character:.*', log)))
        warnings = sorted(set(re.findall(r'(?:LaTeX|Package \S+) Warning:.*|Overfull \\[hv]box.*', log)))
        row.update(pdf=output.relative_to(ROOT).as_posix(),
                   sha256=hashlib.sha256(output.read_bytes()).hexdigest(),
                   missing_characters=missing, warnings=warnings)
        if args.verify or args.previews:
            import fitz
            with fitz.open(output) as document:
                row['pages'] = len(document)
                if len(document) != 1:
                    raise ValueError(f'Expected one page, found {len(document)}')
                page = document[0]
                row['width_cm'] = round(page.rect.width * 2.54 / 72, 3)
                row['height_cm'] = round(page.rect.height * 2.54 / 72, 3)
                source = tex.read_text(encoding='utf-8')
                dimensions = re.search(r'paperwidth=([\d.]+)cm,paperheight=([\d.]+)cm', source)
                if dimensions and any(abs(float(n) - row[k]) > .02 for n, k in
                                      zip(dimensions.groups(), ('width_cm', 'height_cm'))):
                    raise ValueError('PDF dimensions do not match source geometry')
                if args.previews:
                    preview.parent.mkdir(parents=True, exist_ok=True)
                    zoom = args.preview_width / page.rect.width
                    page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False).save(preview)
                    row['preview'] = preview.relative_to(ROOT).as_posix()
        if missing:
            raise ValueError(f'{len(missing)} missing character warning(s)')
        if getattr(args, 'strict_layout', False) and any(w.startswith('Overfull') for w in warnings):
            raise ValueError('Text overflow found; inspect the layout warnings')
        row['status'] = 'passed'
    except subprocess.TimeoutExpired:
        row['error'] = f'Compilation timed out after {args.timeout}s'
    except Exception as exc:
        row['error'] = f'{type(exc).__name__}: {exc}'
    finally:
        row['seconds'] = round(time.monotonic() - started, 2)
    return row


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('target', nargs='?', default='templates', help='File or directory relative to repository root')
    parser.add_argument('--jobs', type=int, default=min(4, os.cpu_count() or 1))
    parser.add_argument('--timeout', type=int, default=240)
    parser.add_argument('--engine', default='lualatex')
    parser.add_argument('--verify', action='store_true', help='Check page count/dimensions and missing glyphs with PyMuPDF')
    parser.add_argument('--previews', action='store_true', help='Render previews with PyMuPDF')
    parser.add_argument('--preview-width', type=int, default=1200)
    parser.add_argument('--resume', action='store_true', help='Reuse existing PDFs and rerun validation')
    parser.add_argument('--strict-layout', action='store_true', help='Fail validation on any overfull text box')
    args = parser.parse_args()
    if args.jobs < 1 or args.timeout < 1 or args.preview_width < 1:
        parser.error('jobs, timeout and preview-width must be positive')
    engine = shutil.which(args.engine)
    if not engine:
        parser.error(f'Compiler not found: {args.engine}')
    if args.verify or args.previews:
        try:
            import fitz
        except ImportError:
            parser.error('Install preview/validation dependency: python -m pip install PyMuPDF')
    target = (ROOT / args.target).resolve()
    if not target.is_relative_to((ROOT / 'templates').resolve()):
        parser.error('target must be inside templates/')
    sources = [target] if target.is_file() and target.suffix == '.tex' else sorted(target.rglob('*.tex'))
    if not sources:
        parser.error('No .tex templates found')
    reports = ROOT / 'reports'
    reports.mkdir(exist_ok=True)
    version = subprocess.run([engine, '--version'], stdout=subprocess.PIPE, stderr=subprocess.STDOUT).stdout.decode('utf-8', errors='replace').splitlines()[0]
    rows = []
    started = time.monotonic()
    with (reports / 'progress.jsonl').open('w', encoding='utf-8') as progress:
        with ThreadPoolExecutor(max_workers=args.jobs) as pool:
            futures = {pool.submit(compile_one, tex, args, engine): tex for tex in sources}
            for future in as_completed(futures):
                row = future.result()
                rows.append(row)
                progress.write(json.dumps(row, ensure_ascii=False) + '\n')
                progress.flush()
                print(f'[{len(rows):3}/{len(sources)}] {row["status"]}: {row["source"]}', flush=True)
                if row.get('error'):
                    print(row['error'][-1600:], flush=True)
    rows.sort(key=lambda row: row['source'])
    report = {'built_at_utc': datetime.now(timezone.utc).isoformat(), 'compiler': version,
              'target': target.relative_to(ROOT).as_posix(), 'templates': len(rows),
              'strict_layout': args.strict_layout,
              'passed': sum(row['status'] == 'passed' for row in rows),
              'failed': sum(row['status'] != 'passed' for row in rows),
              'seconds': round(time.monotonic() - started, 2), 'results': rows}
    (reports / 'build-results.json').write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(f'Done: {report["passed"]} passed, {report["failed"]} failed in {report["seconds"]}s')
    return 1 if report['failed'] else 0


if __name__ == '__main__':
    sys.exit(main())
