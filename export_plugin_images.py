#!/usr/bin/env python3
"""Read plugin manifests without extracting archive contents to disk."""
import argparse
from http.client import HTTPException
from datetime import datetime
import os
from pathlib import Path
import re
import sys
import tarfile
import tempfile
import time
from urllib.error import HTTPError, URLError
from urllib.parse import unquote, urlsplit
from urllib.request import urlopen

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


class PluginError(Exception):
    pass


def log(message):
    print(f'[{datetime.now().astimezone().isoformat(timespec="seconds")}] {message}', flush=True)


def read_images(path):
    # Streaming avoids walking/decompressing the rest of a large plugin package.
    try:
        with tarfile.open(path, 'r|gz') as archive:
            for member in archive:
                if member.name not in ('/manifest.yaml', 'manifest.yaml', './manifest.yaml'):
                    continue
                if not member.isfile() or member.size > 16 * 1024 * 1024:
                    raise PluginError('manifest 必须为普通文件，且不超过 16 MiB')
                with archive.extractfile(member) as stream:
                    manifest = yaml.safe_load(stream)
                if not isinstance(manifest, dict) or not isinstance(manifest.get('spec'), dict):
                    raise PluginError('manifest 缺少 spec 对象')
                images = manifest['spec'].get('relatedImages')
                if not isinstance(images, list):
                    raise PluginError('spec.relatedImages 缺失或不是列表')
                result = []
                for item in images:
                    value = item.get('image') if isinstance(item, dict) else item
                    if not isinstance(value, str) or not value.strip():
                        raise PluginError('relatedImages 中存在无效镜像地址')
                    if len(value) > 32767:
                        raise PluginError('镜像地址超过 Excel 单元格长度限制')
                    result.append(value)
                return result
    except (tarfile.TarError, EOFError, OSError):
        raise PluginError('插件压缩包读取失败或格式无效') from None
    except yaml.YAMLError:
        raise PluginError('manifest YAML 解析失败') from None
    raise PluginError('压缩包根目录中没有 manifest.yaml')


def download(url, destination, timeout, retries):
    for attempt in range(retries + 1):
        try:
            with urlopen(url, timeout=timeout) as response, open(destination, 'wb') as target:
                length = response.headers.get('Content-Length', '')
                total = int(length) if length.isdigit() else 0
                received = 0
                last = time.monotonic()
                log('  下载开始')
                while chunk := response.read(1024 * 1024):
                    target.write(chunk)
                    received += len(chunk)
                    now = time.monotonic()
                    if now - last >= 1:
                        fraction = f' / {total / 1048576:.1f} MiB ({received / total:.0%})' if total else ' MiB'
                        log(f'  下载进度 {received / 1048576:.1f}{fraction}')
                        last = now
                if total and received != total:
                    raise PluginError('下载文件长度与 Content-Length 不一致')
                log(f'  下载完成 {received / 1048576:.1f} MiB')
                return
        except HTTPError as exc:
            reason = f'HTTP {exc.code}'
            retryable = exc.code == 429 or exc.code >= 500
            exc.close()
        except (URLError, TimeoutError, ConnectionError, HTTPException):
            reason, retryable = '网络连接或 TLS 校验失败/超时', True
        except ValueError:
            raise PluginError('URL 格式无效') from None
        if not retryable or attempt == retries:
            raise PluginError(f'下载失败：{reason}') from None
        log(f'  {reason}；即将重试 {attempt + 1}/{retries}')
        time.sleep(min(2 ** attempt, 8))


def literal(cell, value):
    # Treat external names and image values as text, including leading '='.
    cell.value = ILLEGAL_CHARACTERS_RE.sub('', str(value))
    cell.data_type = 's'


def write_excel(records, output):
    book = Workbook()
    sheet = book.active
    sheet.title = '镜像清单'
    sheet.append(['extension name', 'package name', 'image'])
    status = book.create_sheet('处理结果')
    status.append(['序号', '来源', '插件文件名', '状态', '镜像数量', '错误信息'])
    for number, record in enumerate(records, 1):
        name, images, error, source = record
        start = sheet.max_row + 1
        if start + max(1, len(images)) - 1 > 1048576:
            raise PluginError('镜像行数超过 Excel 工作表上限')
        for image in images or ['']:
            sheet.append(['', '', ''])
            literal(sheet.cell(sheet.max_row, 3), image)
            sheet.row_dimensions[sheet.max_row].height = 32
        end = sheet.max_row
        literal(sheet.cell(start, 2), name)
        if end > start:
            for column in ('A', 'B'):
                sheet.merge_cells(f'{column}{start}:{column}{end}')
        state = '失败' if error else ('成功' if images else '无镜像')
        status.append([number, source, name, state, len(images), error])
        for column in (2, 3, 4, 6):
            literal(status.cell(status.max_row, column), status.cell(status.max_row, column).value)
    thin = Side(style='thin', color='DCE3EB')
    for ws in book:
        ws.freeze_panes = 'C2' if ws == sheet else 'A2'
        for row in ws:
            for cell in row:
                cell.alignment = Alignment(vertical='center', wrap_text=True)
                cell.border = Border(bottom=thin)
        for cell in ws[1]:
            cell.fill = PatternFill('solid', fgColor='17365D')
            cell.font = Font(color='FFFFFF', bold=True)
        ws.row_dimensions[1].height = 28
        ws.sheet_view.showGridLines = False
    for col, width in {'A': 26, 'B': 55, 'C': 110}.items():
        sheet.column_dimensions[col].width = width
    for col, width in {'A': 10, 'B': 28, 'C': 55, 'D': 14, 'E': 14, 'F': 70}.items():
        status.column_dimensions[col].width = width
    status.auto_filter.ref = status.dimensions
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    # Temporary file lives on the destination filesystem for atomic replacement.
    fd, temp = tempfile.mkstemp(prefix='.plugin-images-', suffix='.xlsx', dir=output.parent)
    os.close(fd)
    try:
        book.save(temp)
        os.replace(temp, output)
    finally:
        book.close()
        Path(temp).unlink(missing_ok=True)


def main(argv=None):
    parser = argparse.ArgumentParser(description='批量提取插件 spec.relatedImages，导出合并单元格 Excel')
    parser.add_argument('--urls', type=Path, help='每行一个原始 HTTP(S) URL 的 UTF-8 文件')
    parser.add_argument('--packages', type=Path, help='只读挂载的插件目录（递归查找 .tgz/.tar.gz）')
    parser.add_argument('--output', type=Path, default=Path('/output/plugin-images.xlsx'))
    parser.add_argument('--timeout', type=float, default=60, help='网络读操作超时秒数，默认 60')
    parser.add_argument('--retries', type=int, default=2, help='下载失败重试次数，默认 2')
    args = parser.parse_args(argv)
    if not (args.urls or args.packages):
        parser.error('至少指定 --urls 或 --packages，可同时指定')
    if args.timeout <= 0 or args.retries < 0:
        parser.error('timeout 必须大于 0，retries 不能小于 0')
    jobs = []
    if args.urls:
        try:
            for line_number, line in enumerate(args.urls.read_text(encoding='utf-8-sig').splitlines(), 1):
                url = line.strip()
                if url and not url.startswith('#'):
                    jobs.append(('url', url, f'URL 第 {line_number} 行'))
        except (OSError, UnicodeError):
            parser.error('URL 清单不存在、不可读或不是 UTF-8 编码')
    if args.packages:
        if not args.packages.is_dir():
            parser.error('--packages 必须是存在的目录')
        for path in sorted(args.packages.rglob('*')):
            if path.is_file() and path.name.lower().endswith(('.tgz', '.tar.gz')):
                jobs.append(('local', path, str(path.relative_to(args.packages))))
    if not jobs:
        parser.error('没有可处理的 URL 或插件包')
    log(f'开始：共 {len(jobs)} 个插件任务')
    records = []
    for index, (kind, value, source) in enumerate(jobs, 1):
        name = Path(value).name if kind == 'local' else f'URL 第 {source.split()[1]} 行'
        images, error = [], ''
        try:
            if kind == 'url':
                parsed = urlsplit(value)
                if parsed.scheme not in ('http', 'https') or not parsed.hostname or parsed.username or parsed.password:
                    raise PluginError('仅支持不含用户名密码的 HTTP(S) 原始 URL')
                name = unquote(parsed.path.rsplit('/', 1)[-1])
                if not name or '/' in name or '\\' in name or any(ord(c) < 32 for c in name):
                    raise PluginError('URL 路径没有有效文件名')
            log(f'[{index}/{len(jobs)}] {name}')
            if kind == 'url':
                with tempfile.TemporaryDirectory(prefix='plugin-') as work:
                    path = Path(work) / 'package.tgz'
                    download(value, path, args.timeout, args.retries)
                    log('  解析 manifest.yaml')
                    images = read_images(path)
            else:
                log('  解析 manifest.yaml')
                images = read_images(value)
            log(f'  完成：{len(images)} 个镜像')
        except (PluginError, ValueError, OSError) as exc:
            # Raw network exceptions can contain signed URLs: only explicit safe errors go to output.
            error = str(exc) if isinstance(exc, PluginError) else '输入格式或文件读写失败'
            log(f'  失败：{error}')
        records.append((name, images, error, source))
    log('正在写入 Excel')
    write_excel(records, args.output)
    failures = sum(bool(record[2]) for record in records)
    log(f'结果：{len(records) - failures} 个成功，{failures} 个失败，{sum(len(r[1]) for r in records)} 条镜像；Excel: {args.output}')
    return 1 if failures else 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except (PluginError, OSError):
        log('任务失败：无法完成 Excel 写入，请检查输出目录权限和磁盘空间')
        sys.exit(2)
