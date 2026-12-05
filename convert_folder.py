"""Convert a folder of voter PDFs using a bounded number of local OCR processes."""
import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from itertools import zip_longest
import json
from pathlib import Path
import subprocess
import sys
from threading import Event

from filelock import FileLock, Timeout
import openpyxl

from voter_pdf_to_excel import ROOT, read_schema, sha256


DEFAULT_FOLDER = ROOT / '318_Maharajganj' / '318_Maharajganj'
CONVERTER = ROOT / 'voter_pdf_to_excel.py'


def existing_result(output, audit, digest, headers, sheet):
    # The same PDF may have moved. Match its contents and the saved rows.
    report = json.loads((audit / 'audit.json').read_text(encoding='utf-8'))
    config = report['configuration']
    validation = report['validation']
    if (config['pdf_sha256'] != digest or config['text_only']
            or not validation['complete_pdf_processed'] or report['headers'] != headers):
        raise ValueError(f'Existing output does not match this full OCR job: {output}')
    records = report['records']
    workbook = openpyxl.load_workbook(output, read_only=True)
    try:
        rows = iter(workbook[sheet].values)
        expected = (tuple(record['values'].get(key) for key in headers) for record in records)
        if (next(rows, None) != tuple(headers) or len(records) != validation['rows']
                or any(a != b for a, b in zip_longest(rows, expected))):
            raise ValueError(f'Existing workbook differs from its audit: {output}')
    finally:
        workbook.close()
    if validation['structural_errors']:
        return 'validation issues', ', '.join(validation['structural_errors'])
    return 'skipped', f"{validation['rows']} previously verified rows"


def convert_one(pdf, output, template, schema, stop):
    digest = sha256(pdf)
    audit = output.with_name(output.stem + '_audit')
    # Identical PDFs in different subfolders share the converter's OCR page cache.
    lock = FileLock(ROOT / '.ocr_cache' / 'batch_locks' / (digest + '.lock'))
    with lock:
        if stop.is_set():
            return 'interrupted', ''
        if output.exists():
            return existing_result(output, audit, digest, *schema)
        audit.mkdir(parents=True, exist_ok=True)
        log_path = audit / 'conversion.log'
        command = [sys.executable, str(CONVERTER), '--pdf', str(pdf), '--template',
                   str(template), '--output', str(output), '--device', 'auto']
        print(f'Starting {pdf.name} (log: {log_path})', flush=True)
        with log_path.open('w', encoding='utf-8') as log, subprocess.Popen(
                command, stdout=log, stderr=subprocess.STDOUT) as process:
            while process.poll() is None:
                if stop.wait(1):
                    if process.poll() is None:
                        process.terminate()
                    return 'interrupted', str(log_path)
            code = process.returncode
        if code == 0:
            return 'converted', str(output)
        if code == 2 and output.is_file():
            return 'validation issues', str(audit / 'audit.json')
        return 'failed', f'converter exit {code}, see {log_path}'


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('folder', type=Path, nargs='?', default=DEFAULT_FOLDER)
    parser.add_argument('--template', type=Path, default=ROOT.parent / 'output.xlsx')
    parser.add_argument('--output-dir', type=Path, help='Default: outputs/<input folder name>')
    parser.add_argument('--workers', type=int, default=2, help='Simultaneous conversions (default: 2)')
    args = parser.parse_args(argv)
    if args.workers < 1:
        parser.error('--workers must be at least 1')
    folder = args.folder.resolve()
    if not folder.is_dir():
        parser.error(f'Input folder does not exist: {folder}')
    files = sorted(p for p in folder.rglob('*') if p.suffix.lower() == '.pdf' and p.is_file())
    if not files:
        parser.error(f'No PDF files found under {folder}')
    template = args.template.resolve()
    schema = read_schema(template)
    destination = (args.output_dir or ROOT / 'outputs' / folder.name).resolve()
    destination.mkdir(parents=True, exist_ok=True)
    jobs = [(pdf, destination / pdf.relative_to(folder).with_suffix('.xlsx')) for pdf in files]
    if any(output.resolve() == template for _, output in jobs):
        parser.error('An output path would replace the template. Choose a different --output-dir.')
    (ROOT / '.ocr_cache' / 'batch_locks').mkdir(parents=True, exist_ok=True)
    stop = Event()
    counts = Counter()
    print(f'{len(files)} PDFs, {args.workers} workers. Output: {destination}', flush=True)
    with FileLock(destination / '.batch.lock', timeout=0), ThreadPoolExecutor(args.workers) as pool:
        futures = {}
        try:
            for pdf, output in jobs:
                futures[pool.submit(convert_one, pdf, output, template, schema, stop)] = pdf
            for index, future in enumerate(as_completed(futures), 1):
                try:
                    status, detail = future.result()
                except Exception as error:
                    status, detail = 'failed', str(error)
                counts[status] += 1
                print(f'[{index}/{len(files)}] {futures[future].relative_to(folder)}: '
                      f'{status} ({detail})', flush=True)
        finally:
            stop.set()
            for future in futures:
                future.cancel()
    print('Batch results: ' + ', '.join(f'{n} {status}' for status, n in sorted(counts.items())))
    return 1 if counts['failed'] else 2 if counts['validation issues'] else 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit('Batch interrupted. Rerun the same command to resume.')
    except Timeout:
        sys.exit('A batch is already running in this output folder.')
    except (OSError, ValueError) as error:
        sys.exit(str(error))
