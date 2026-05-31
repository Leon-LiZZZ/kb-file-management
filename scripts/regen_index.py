"""
重新生成 INDEX.md（增强版 v2）
- 解析 YAML Frontmatter，提取 source_path/file_size/页数/tags 等元数据
- 生成带 file:/// 可点击链接的详细索引
- 支持 --simple 简化模式、--check-stale 过期检测
"""
import argparse, os, re
from datetime import datetime
from pathlib import Path
from collections import defaultdict

try:
    import yaml
    HAS_YAML = True
except ImportError:
    HAS_YAML = False


def parse_frontmatter(filepath: str) -> dict:
    """解析 MD 文件的 YAML Frontmatter，返回元数据字典"""
    if not HAS_YAML:
        return {}
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            content = f.read(4096)  # 只读前4KB，Frontmatter 一般在最前面
        if not content.startswith('---'):
            return {}
        m = re.match(r'^---[\r\n]+(.*?)[\r\n]+---', content, re.DOTALL)
        if not m:
            return {}
        return yaml.safe_load(m.group(1)) or {}
    except Exception:
        return {}


def format_size(size_bytes: int) -> str:
    """格式化文件大小"""
    if size_bytes >= 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.1f}MB"
    if size_bytes >= 1024:
        return f"{size_bytes / 1024:.0f}KB"
    return f"{size_bytes}B"


def get_page_info(meta: dict) -> str:
    """从元数据提取页数信息"""
    for key in ['slide_count', 'page_count', 'sheet_count']:
        val = meta.get(key)
        if val:
            label = {'slide_count': '页', 'page_count': '页', 'sheet_count': '表'}[key]
            return f"{val}{label}"
    return "-"


def get_file_link(kb_root: str, rel_path: str, filename: str) -> str:
    """生成 file:/// 可点击链接"""
    abs_path = Path(kb_root) / rel_path / filename
    return abs_path.as_posix()


def build_index(kb: Path, skip_dirs: set, simple: bool = False):
    """扫描知识库，构建索引内容"""
    lines = [
        '# 文件知识库索引',
        '',
        f'生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}',
        '',
    ]

    total = 0
    total_size = 0
    with_source = 0
    orphan_count = 0
    type_counts = defaultdict(int)

    top_dirs = sorted([d for d in os.listdir(kb)
                       if os.path.isdir(kb / d) and d not in skip_dirs
                       and not d.startswith('.')])

    for td in top_dirs:
        tp = kb / td
        section_files = []

        for root, dirs, files in os.walk(tp):
            dirs[:] = [d for d in dirs if d not in skip_dirs and not d.startswith('.')]
            rel = str(Path(root).relative_to(kb)).replace('\\', '/')

            for f in sorted(files):
                if not f.endswith('.md') or f == 'INDEX.md':
                    continue

                filepath = os.path.join(root, f)
                fsize = os.path.getsize(filepath)
                total += 1
                total_size += fsize

                if simple:
                    section_files.append((f, rel, '', '', '', ''))
                    continue

                meta = parse_frontmatter(filepath)
                source_path = meta.get('source_path', '')
                file_type = meta.get('file_type', 'md')
                pages = get_page_info(meta)
                tags = ', '.join(meta.get('tags', [])[:3]) if meta.get('tags') else '-'

                type_counts[file_type] += 1
                if source_path:
                    with_source += 1
                    if not os.path.exists(source_path):
                        orphan_count += 1

                section_files.append((f, rel, file_type, format_size(fsize), pages, tags))

        if section_files:
            lines.append(f'## {td}')
            lines.append('')

            if simple:
                lines.append('| 文件名 | 路径 |')
                lines.append('|--------|------|')
                for name, rel, *_ in section_files:
                    lines.append(f'| {name} | {rel} |')
            else:
                lines.append('| 文件名 | 类型 | 大小 | 页数 | Tags | 路径 |')
                lines.append('|--------|------|------|------|------|------|')
                for name, rel, ftype, fsize_str, pages, tags in section_files:
                    link = get_file_link(str(kb), rel, name)
                    lines.append(
                        f'| [{name}](file:///{link}) | {ftype} | {fsize_str} '
                        f'| {pages} | {tags} | {rel} |'
                    )
            lines.append('')

    # 汇总统计
    summary = [
        f'总文件数: {total}',
        f'总大小: {format_size(total_size)}',
    ]
    if not simple and with_source > 0:
        summary.append(f'可溯源文件: {with_source}/{total}')
        if orphan_count > 0:
            summary.append(f'⚠️ 原始文件已删除: {orphan_count}')
    summary.append('')
    lines[3:3] = summary

    # 文件类型统计
    if not simple and type_counts:
        lines.append('## 文件类型统计')
        lines.append('')
        for ft, cnt in sorted(type_counts.items(), key=lambda x: -x[1]):
            lines.append(f'- {ft.upper()}: {cnt} 个')
        lines.append('')

    return '\n'.join(lines), total, with_source, orphan_count


def cmd_index(args):
    """生成索引"""
    kb = Path(args.kb).resolve()
    skip_dirs = {'.qoder', '_隔离区', '_历史版本', '__pycache__', '.git', '00-临时文件'}

    print(f'[INFO] 知识库: {kb}')
    print(f'[INFO] 模式: {"简化" if args.simple else "详细"}')

    if not kb.exists():
        print(f'[ERROR] 知识库目录不存在: {kb}')
        return

    content, total, with_source, orphan = build_index(kb, skip_dirs, args.simple)

    index_path = kb / 'INDEX.md'
    with open(index_path, 'w', encoding='utf-8') as f:
        f.write(content)

    print(f'[OK] INDEX.md 已更新（{total} 个文件）')
    if not args.simple and with_source > 0:
        print(f'[OK] 可溯源: {with_source}/{total}')
        if orphan:
            print(f'[WARN] 原始文件已删除: {orphan}')


def cmd_check_stale(args):
    """检测索引过期状态"""
    kb = Path(args.kb).resolve()
    index_path = kb / 'INDEX.md'

    if not index_path.exists():
        print('[WARN] INDEX.md 不存在，请先运行 index 命令生成')
        return

    # 扫描当前文件系统
    current_files = set()
    skip_dirs = {'.qoder', '_隔离区', '_历史版本', '__pycache__', '.git', '00-临时文件'}

    for root, dirs, files in os.walk(kb):
        dirs[:] = [d for d in dirs if d not in skip_dirs and not d.startswith('.')]
        rel = str(Path(root).relative_to(kb)).replace('\\', '/')
        for f in files:
            if f.endswith('.md') and f != 'INDEX.md':
                current_files.add(f'{rel}/{f}' if rel != '.' else f)

    # 解析 INDEX.md 中记录的文件
    index_files = set()
    with open(index_path, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line.startswith('|') or '---' in line or '文件名' in line:
                continue
            # 按 | 分割，提取文件名和路径
            parts = [p.strip() for p in line.split('|')]
            if len(parts) < 3:
                continue
            # 第一列：可能是 [name](link) 或纯文本 name.md
            first_col = parts[1]
            link_m = re.search(r'\[([^\]]+)\]', first_col)
            name = link_m.group(1) if link_m else first_col
            if not name.endswith('.md'):
                continue
            # 最后一列是路径
            rel = parts[-2].strip() if len(parts) >= 3 else ''
            if rel:
                index_files.add(f'{rel}/{name}' if rel != '.' else name)

    new_files = current_files - index_files
    deleted_files = index_files - current_files

    index_mtime = datetime.fromtimestamp(index_path.stat().st_mtime)
    days_ago = (datetime.now() - index_mtime).days

    print(f'\n知识库索引状态报告')
    print(f'{"=" * 50}')
    print(f'INDEX.md 最后更新: {index_mtime.strftime("%Y-%m-%d %H:%M")} ({days_ago}天前)')
    print(f'索引记录文件数: {len(index_files)}')
    print(f'当前实际文件数: {len(current_files)}')
    print(f'新增文件: {len(new_files)} {"⚠️" if new_files else "✅"}')
    print(f'已删除文件: {len(deleted_files)} {"⚠️" if deleted_files else "✅"}')

    if new_files:
        print(f'\n新增文件（前20个）:')
        for f in sorted(new_files)[:20]:
            print(f'  + {Path(f).name}')
        if len(new_files) > 20:
            print(f'  ... 还有 {len(new_files) - 20} 个')

    if deleted_files:
        print(f'\n已删除文件（前20个）:')
        for f in sorted(deleted_files)[:20]:
            print(f'  - {Path(f).name}')
        if len(deleted_files) > 20:
            print(f'  ... 还有 {len(deleted_files) - 20} 个')

    if not new_files and not deleted_files:
        print('\n✅ 索引与文件系统一致')


def main():
    parser = argparse.ArgumentParser(description='重建知识库 INDEX.md 索引（增强版）')
    sub = parser.add_subparsers(dest='cmd')

    p_idx = sub.add_parser('index', help='生成/重建索引')
    p_idx.add_argument('-k', '--kb', default=r'd:\AI知识库', help='知识库根目录路径')
    p_idx.add_argument('--simple', action='store_true', help='简化模式（仅文件名+路径）')

    p_stale = sub.add_parser('check-stale', help='检测索引过期状态')
    p_stale.add_argument('-k', '--kb', default=r'd:\AI知识库', help='知识库根目录路径')

    args = parser.parse_args()

    if args.cmd == 'index':
        cmd_index(args)
    elif args.cmd == 'check-stale':
        cmd_check_stale(args)
    else:
        # 向后兼容：无子命令时默认为 index
        if not hasattr(args, 'simple'):
            args.simple = False
        cmd_index(args)


if __name__ == '__main__':
    main()
