#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
知识库文件整理与归档工具 v2
- organize: 按10大分类目录并行整理文件
- archive: 归档同方案多版本文件（>=4个）保留最新版
- check: 检查分类与版本状态
- rollback: 回滚上次整理操作
"""
import argparse, json, os, re, shutil, sys, time
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from typing import Dict, List, Tuple
from collections import defaultdict

try:
    import yaml
    HAS_YAML = True
except ImportError:
    HAS_YAML = False

# ── 规则加载（优先从 YAML 配置读取，失败则用硬编码兜底）──
def _load_rules():
    """从 classification_rules.yaml 加载分类规则，返回编译后的规则集"""
    rules_path = Path(__file__).parent / 'classification_rules.yaml'
    if HAS_YAML and rules_path.exists():
        with open(rules_path, 'r', encoding='utf-8') as f:
            data = yaml.safe_load(f)
        return {
            'discard': [(re.compile(item['pattern'], re.I), item['target'])
                        for item in data.get('isolation', [])],
            'dir_rules': [(re.compile(item['pattern'], re.I), item['target'])
                          for item in data.get('dir_rules', [])],
            'name_rules': [(re.compile(item['pattern'], re.I), item['target'])
                           for item in data.get('name_rules', [])],
            'skip_dirs': set(data.get('skip_dirs', [])),
            'stable_prefixes': data.get('stable_prefixes', []),
            'final_keywords': data.get('archive', {}).get('final_keywords', []),
            'min_versions': data.get('archive', {}).get('min_versions', 4),
        }
    return None

_RULES = _load_rules()

if _RULES:
    DISCARD_PATTERNS = _RULES['discard']
    DIR_RULES = _RULES['dir_rules']
    NAME_RULES = _RULES['name_rules']
    SKIP_DIRS = _RULES['skip_dirs']
    STABLE_PREFIXES = _RULES['stable_prefixes']
    FINAL_KEYWORDS = _RULES['final_keywords']
else:
    # === 硬编码兜底规则 ===
    DISCARD_PATTERNS = [
        (re.compile(r'XXX公司简介|XXX产品介绍|XXX流程制度|XXX.*晋升模板', re.I), '_隔离区/旧公司资料'),
        (re.compile(r'学习情境|汽车美容|汽车文化|接车检查流程', re.I), '_隔离区/个人家庭资料'),
    ]
    DIR_RULES = [
        (re.compile(r'2025.*项目支持|项目支持.*2025|^2025$'), '03-项目支持/2025'),
        (re.compile(r'2026.*项目支持|项目支持.*2026|^2026$'), '03-项目支持/2026'),
        (re.compile(r'项目支持.*其他'), '03-项目支持/历史项目'),
        (re.compile(r'2026.*年度技术峰会|年度技术峰会.*2026'), '04-市场活动/2026-年度技术峰会'),
        (re.compile(r'2026.*行业大会'), '04-市场活动/2026-行业大会'),
        (re.compile(r'2025.*行业大会'), '04-市场活动/2025-行业大会'),
        (re.compile(r'2025.*华南市场活动'), '04-市场活动/2025-华南市场活动'),
        (re.compile(r'2025.*华东市场活动'), '04-市场活动/2025-华东市场活动'),
        (re.compile(r'2025.*东北市场活动'), '04-市场活动/2025-东北市场活动'),
        (re.compile(r'2025.*特训营'), '04-市场活动/2025-特训营'),
        (re.compile(r'2025.*客户参访'), '04-市场活动/2025-客户参访'),
        (re.compile(r'2025.*产品峰会'), '04-市场活动/2025-产品峰会'),
        (re.compile(r'产品培训'), '02-产品资料/产品培训'),
        (re.compile(r'招投标|招标'), '06-招投标'),
        (re.compile(r'竞品分析|竞争分析'), '02-产品资料/竞争分析'),
        (re.compile(r'产品蓝图'), '02-产品资料/产品蓝图'),
        (re.compile(r'产品特性|汇总特性'), '02-产品资料/产品特性'),
        (re.compile(r'产品介绍册|产品介绍'), '02-产品资料/产品介绍册'),
    ]
    NAME_RULES = [
        (re.compile(r'Agent开发解决方案|Agent.*平台.*V[0-9]', re.I), '01-解决方案/AI平台与Agent开发'),
        (re.compile(r'新一代企业级AI平台|企业级AI平台|AI原生PaaS|企业级应用开发解决方案', re.I), '01-解决方案/AI平台与Agent开发'),
        (re.compile(r'集成.*解决方案|开放.*解决方案|OpenAPI.*方案|集成与开放|应用集成.*方案', re.I), '01-解决方案/集成与开放'),
        (re.compile(r'数据云.*解决方案|ChatBI|数据分析治理|智能问数|智能数据分析', re.I), '01-解决方案/数据与分析'),
        (re.compile(r'低代码.*开发|应用开发.*运营|应用开发与运营', re.I), '01-解决方案/应用开发'),
        (re.compile(r'安全.*解决方案|信创.*解决方案', re.I), '01-解决方案/安全与信创'),
        (re.compile(r'XXX解决方案.*模板|解决方案.*提纲|述标方案模板', re.I), '01-解决方案/方案模板'),
        (re.compile(r'产品蓝图'), '02-产品资料/产品蓝图'),
        (re.compile(r'产品培训|课程录制规范'), '02-产品资料/产品培训'),
        (re.compile(r'竞争分析|竞品分析|竞品.*报告'), '02-产品资料/竞争分析'),
        (re.compile(r'汇总特性|产品特性|V8\.0.*特性'), '02-产品资料/产品特性'),
        (re.compile(r'产品介绍册|集团介绍|.*介绍.*中文版'), '02-产品资料/产品介绍册'),
        (re.compile(r'联合实验室'), '03-项目支持/历史项目'),
        (re.compile(r'域见项目'), '03-项目支持/历史项目'),
        (re.compile(r'XX银行.*营销|信用卡.*营销平台'), '03-项目支持/历史项目'),
        (re.compile(r'金蝶.*数智跃迁|企业数智跃迁'), '04-市场活动/2026-创建者大会'),
        (re.compile(r'AI管理.*|.*AI超级套件'), '04-市场活动/2026-创建者大会'),
        (re.compile(r'^P1[0-2].*更新|^P11\+P12'), '04-市场活动/2026-创建者大会'),
        (re.compile(r'基于数据云的本体'), '04-市场活动/2026-创建者大会'),
        (re.compile(r'数据予力.*|数据予力'), '04-市场活动/2025-苍穹520峰会'),
        (re.compile(r'生态素材|生态合作伙伴活动'), '04-市场活动/2025-创建者大会'),
        (re.compile(r'AI\+管理.*制造|AI.*制造新动能'), '04-市场活动/2025-重庆市场活动'),
        (re.compile(r'总裁报告|产品演示|企业管理AI.*客户参访|前端分享.*客户|组织.*权限.*客户'), '04-市场活动/2025-客户参访'),
        (re.compile(r'标杆客户案例|XX企业AI问数'), '05-客户案例'),
        (re.compile(r'述标方案模板|标书'), '06-招投标'),
        (re.compile(r'年度总结.*工作规划|工作规划.*年度|H[12].*规划.*建议'), '07-工作规划与绩效/年度总结与规划'),
        (re.compile(r'述职报告|晋升述职|转正答辩|转正.*材料|答辩材料'), '07-工作规划与绩效/述职与晋升'),
        (re.compile(r'个人工作总结|晋升.*模[版板]|特殊晋升'), '07-工作规划与绩效/述职与晋升'),
        (re.compile(r'DCMM|四级答辩|部门.*建设|培训学习.*结业'), '07-工作规划与绩效/部门建设'),
        (re.compile(r'Harness|Agent.*Architecture|Multi.?Agent|Memory_Layer|RAG_KAG|Static_to_Dynamic|Build_Engineering|Code_Build|AgentOps', re.I), '08-工程代码/project'),
        (re.compile(r'部署配置|私有化部署.*资源'), '08-工程代码/config'),
        (re.compile(r'数据云.*本体|数据.*本体'), '08-工程代码/database'),
        (re.compile(r'产品规划.*架构|架构图'), '08-工程代码/architecture'),
        (re.compile(r'专利|IDEA.*201[0-9]|埋点质量|商场判断'), '08-工程代码/patent'),
        (re.compile(r'Spark源码|大数据生态'), '08-工程代码/docs'),
        (re.compile(r'AI商业模式|行业报告'), '09-其他'),
        (re.compile(r'方案'), '01-解决方案/AI平台与Agent开发'),
    ]
    SKIP_DIRS = {'_隔离区', '_历史版本', '.git', '__pycache__', '.qoder', '00-临时文件', '_隔离区'}
    STABLE_PREFIXES = [
        '01-解决方案/', '02-产品资料/', '03-项目支持/2025/', '03-项目支持/2026/',
        '03-项目支持/历史项目/', '04-市场活动/', '05-客户案例/', '06-招投标/',
        '07-工作规划与绩效/', '08-工程代码/', '09-其他/',
    ]
    FINAL_KEYWORDS = ['终稿', '最终版', '最终', '打印版', '三审', '二审']

UNIT_RE = re.compile(r'^单元[1-8]\.md$')

# === 版本归档相关 ===
VER_RE = re.compile(
    r'^(.{4,}?)\s*[-_]?\s*'                     # 基础名（至少4字符，非贪婪）
    r'[Vv](\d+\.\d+(?:\.\d+)*(?:-[a-zA-Z0-9]+)?)' # 版本号：数字.数字，可选短横线后缀
    r'(?:\s*[-_]\s*(?:终稿|最终版|最终|打印版|三审|二审))?\s*' # 可选审批关键词
    r'(?:\.md)?$',                               # 可选.md后缀
    re.IGNORECASE
)
VER_INT_RE = re.compile(
    r'^(.{8,}?)\s*[-_]?\s*'
    r'[Vv](\d{1,2})'
    r'(?:\s*[-_]\s*\S.*)?'
    r'\s*(?:\.md)?$',
    re.IGNORECASE
)
def classify(name: str, rel_dir: str) -> Tuple[str, str]:
    """分类：返回 (目标目录, 原因)"""
    # 跳过
    for skip in SKIP_DIRS:
        if rel_dir.startswith(skip) or rel_dir == skip:
            return ('', '跳过')
    if not rel_dir or rel_dir == '.':
        return ('', '根目录跳过')

    # 隔离
    for pat, dest in DISCARD_PATTERNS:
        if pat.search(name):
            return (dest, '隔离')
    if UNIT_RE.match(name):
        return ('_隔离区/个人家庭资料', '隔离')

    # 目录规则（当前目录名中包含关键词）
    full_path = rel_dir + '/' + name
    for pat, dest in DIR_RULES:
        if pat.search(rel_dir) or pat.search(full_path):
            # 项目支持需要保留子目录
            if dest.startswith('03-项目支持/202'):
                # 从 rel_dir 提取子目录
                parts = rel_dir.split('/')
                if len(parts) > 1:
                    sub = parts[-1]  # 最后一级子目录（如"双汇"）
                    return (f'{dest}/{sub}', '目录')
            return (dest, '目录')

    # 文件名规则
    for pat, dest in NAME_RULES:
        if pat.search(name):
            return (dest, '文件名')

    # 兜底：检查是否已在稳定目录中
    for prefix in STABLE_PREFIXES:
        if rel_dir.startswith(prefix.rstrip('/')):
            return ('', '已在目标目录')

    # 真正兜底
    if '08-其他' in rel_dir or '其他' in rel_dir:
        return ('09-其他', '兜底')
    return ('', '保持不变')


def scan_files(kb: Path) -> List[Tuple[str, str, str]]:
    """扫描所有MD文件，返回 [(abs_path, rel_dir, filename)]"""
    results = []
    for root, dirs, files in os.walk(kb):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS and not d.startswith('.')]
        rel = str(Path(root).relative_to(kb)).replace('\\', '/')
        if rel == '.':
            rel = ''
        for f in files:
            if f.endswith('.md') and f != 'INDEX.md':
                results.append((os.path.join(root, f), rel, f))
    return results


def build_plan(files: List[Tuple[str, str, str]], kb: Path) -> List[Tuple[str, str, str]]:
    """构建移动计划"""
    moves = []
    for abs_path, rel_dir, name in files:
        dst_dir, reason = classify(name, rel_dir)
        if not dst_dir:
            continue
        # 规范化比较
        norm_cur = rel_dir.strip('/')
        norm_dst = dst_dir.strip('/')
        if norm_cur == norm_dst:
            continue
        dst_abs = str(kb / dst_dir / name)
        moves.append((abs_path, dst_abs, reason))
    return moves


def do_move(src: str, dst: str) -> Tuple[bool, str]:
    try:
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        if not os.path.exists(src):
            return False, '源不存在'
        if os.path.exists(dst):
            b, e = os.path.splitext(dst)
            dst = f"{b}_{int(time.time())}{e}"
        shutil.move(src, dst)
        return True, ''
    except Exception as e:
        return False, str(e)


def cmd_check(kb: Path):
    files = scan_files(kb)
    print(f'\n知识库实际文件分布（共 {len(files)} 个MD文件）：')
    counts: Dict[str, int] = {}
    for _, rel_dir, name in files:
        top = rel_dir.split('/')[0] if rel_dir else '(根目录)'
        counts[top] = counts.get(top, 0) + 1
    print('-' * 55)
    for d, c in sorted(counts.items(), key=lambda x: -x[1]):
        print(f'  {d:<45} {c:>4}')

    # 分类预览
    moves = build_plan(files, kb)
    if moves:
        dst_counts: Dict[str, int] = {}
        for s, d, r in moves:
            key = '/'.join(Path(d).parts[:3]) if len(Path(d).parts) >= 3 else str(Path(d).parent)
            dst_counts[key] = dst_counts.get(key, 0) + 1
        print(f'\n待移动文件（共 {len(moves)} 个）：')
        print('-' * 55)
        for d, c in sorted(dst_counts.items(), key=lambda x: -x[1]):
            print(f'  -> {d:<43} {c:>4}')
    else:
        print('\n所有文件已在正确位置')


def cmd_organize(kb: Path, workers: int, dry_run: bool, force: bool):
    files = scan_files(kb)
    moves = build_plan(files, kb)
    print(f'[INFO] 扫描到 {len(files)} 个文件，待移动 {len(moves)} 个')

    if not moves:
        print('[OK] 无需移动'); return

    # 统计
    dst_counts: Dict[str, int] = {}
    for s, d, r in moves:
        key = '/'.join(Path(d).parts[:3]) if len(Path(d).parts) >= 3 else str(Path(d).parent)
        dst_counts[key] = dst_counts.get(key, 0) + 1
    print('\n移动计划：')
    for d, c in sorted(dst_counts.items(), key=lambda x: -x[1]):
        print(f'  -> {d:<43} {c:>4}')

    if dry_run:
        print(f'\n[DRY-RUN] 去掉 --dry-run 执行'); return
    if not force:
        if input(f'\n确认移动 {len(moves)} 个文件？[y/N]: ').strip().lower() not in ('y','yes'):
            print('已取消'); return

    ok = fail = 0
    log_recs = []
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(do_move, s, d): (s, d, r) for s, d, r in moves}
        for fut in as_completed(futs):
            s, d, r = futs[fut]
            success, err = fut.result()
            log_recs.append({'src': s, 'dst': d, 'success': success, 'error': err})
            if success: ok += 1
            else: fail += 1; print(f'  FAIL: {os.path.basename(s)}: {err}')

    log_path = kb / '.organize_log.json'
    with open(log_path, 'w', encoding='utf-8') as f:
        json.dump({'timestamp': datetime.now().isoformat(), 'records': log_recs}, f, ensure_ascii=False, indent=2)
    print(f'\n[OK] 完成：成功 {ok}，失败 {fail}')
    print(f'[OK] 日志: {log_path}')


def cmd_rollback(kb: Path):
    log_path = kb / '.organize_log.json'
    if not log_path.exists():
        print('[ERROR] 无日志'); return
    with open(log_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    recs = [r for r in data.get('records', []) if r.get('success')]
    print(f'将回滚 {len(recs)} 个文件')
    for r in reversed(recs):
        s, d = r['dst'], r['src']
        if os.path.exists(d):
            os.makedirs(os.path.dirname(s), exist_ok=True)
            shutil.move(d, s)
            print(f'  恢复: {os.path.basename(d)}')
    print('[OK] 回滚完成')


# === 版本归档功能 ===

def extract_base_and_version(filename: str):
    """提取基础名和版本号，返回 (base_name, version_str) 或 None"""
    stem = filename[:-3] if filename.endswith('.md') else filename
    m = VER_RE.match(stem)
    if m:
        return m.group(1).strip().rstrip('-_'), m.group(2)
    m = VER_INT_RE.match(stem)
    if m:
        return m.group(1).strip().rstrip('-_'), m.group(2)
    return None


def find_final_version(filenames: list) -> str:
    """从文件列表中找出最佳保留版本"""
    for kw in FINAL_KEYWORDS:
        for fn in filenames:
            if kw in fn:
                return fn
    return max(filenames, key=lambda f: (len(f), f))


def scan_and_group(kb: Path) -> dict:
    """扫描所有目录，按基础名分组"""
    groups = defaultdict(lambda: defaultdict(list))
    for root, dirs, files in os.walk(kb):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS and not d.startswith('.')]
        for f in files:
            if not f.endswith('.md') or f == 'INDEX.md':
                continue
            result = extract_base_and_version(f)
            if result:
                groups[root][result[0]].append(f)
    return groups


def build_archive_plan(groups: dict, min_versions: int = 4, kb_root: Path = None) -> list:
    """构建归档计划"""
    plan = []
    for dir_path, base_groups in groups.items():
        for base, fnames in base_groups.items():
            if len(fnames) < min_versions:
                continue
            keep = find_final_version(fnames)
            to_archive = [f for f in fnames if f != keep]
            hist_dir = os.path.join(dir_path, '_历史版本')
            for f in to_archive:
                src = os.path.join(dir_path, f)
                dst = os.path.join(hist_dir, f)
                plan.append({
                    'src': src, 'dst': dst,
                    'base': base, 'keep': keep,
                    'dir': os.path.relpath(dir_path, kb_root)
                })
    return plan


def print_archive_plan(plan: list):
    """打印归档计划"""
    if not plan:
        print('\n无需归档的版本文件')
        return
    dir_stats = defaultdict(lambda: {'total': 0, 'bases': set()})
    for item in plan:
        d = item['dir']
        dir_stats[d]['total'] += 1
        dir_stats[d]['bases'].add(item['base'])
    print(f'\n归档计划（共 {len(plan)} 个文件）：')
    print('=' * 70)
    for d, info in sorted(dir_stats.items(), key=lambda x: -x[1]['total']):
        print(f'\n  {d}')
        print(f'    归档 {info["total"]} 个版本（{len(info["bases"])} 个方案）')
    print(f'\n前15条详情：')
    for i, item in enumerate(plan[:15]):
        fname = os.path.basename(item['src'])
        print(f'  {i+1:>3}. {fname[:55]:<55} -> _历史版本/')
        print(f'       保留: {item["keep"][:50]}')
    if len(plan) > 15:
        print(f'  ... 还有 {len(plan)-15} 条')


def cmd_archive(kb: Path, min_versions: int, dry_run: bool, force: bool):
    """执行版本归档"""
    print(f'[INFO] 知识库: {kb}')
    print(f'[INFO] 最小版本数: {min_versions}')
    groups = scan_and_group(kb)
    plan = build_archive_plan(groups, min_versions, kb)
    print_archive_plan(plan)
    if not plan:
        print('\n[OK] 无需归档'); return
    if dry_run:
        print(f'\n[DRY-RUN] 预览完毕，共 {len(plan)} 个文件待归档')
        print('[提示] 去掉 --dry-run 执行实际归档'); return
    if not force:
        if input(f'\n确认归档 {len(plan)} 个历史版本？[y/N]: ').strip().lower() not in ('y','yes'):
            print('已取消'); return
    ok = fail = 0
    log_recs = []
    for item in plan:
        src, dst = item['src'], item['dst']
        try:
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            if os.path.exists(src):
                if os.path.exists(dst):
                    b, e = os.path.splitext(dst)
                    dst = f"{b}_{int(time.time())}{e}"
                shutil.move(src, dst)
                log_recs.append({'src': src, 'dst': dst, 'success': True})
                ok += 1
            else:
                log_recs.append({'src': src, 'dst': dst, 'success': False, 'error': '源不存在'})
                fail += 1
        except Exception as e:
            log_recs.append({'src': src, 'dst': dst, 'success': False, 'error': str(e)})
            fail += 1
    if log_recs:
        log_path = kb / '.archive_log.json'
        with open(log_path, 'w', encoding='utf-8') as f:
            json.dump({'timestamp': datetime.now().isoformat(), 'records': log_recs}, f, ensure_ascii=False, indent=2)
    print(f'\n[OK] 归档完成：成功 {ok}，失败 {fail}')


def cmd_health(kb: Path):
    """健康检查：输出知识库全面诊断报告"""
    print(f'\n{"=" * 60}')
    print(f'  知识库健康报告 - {datetime.now().strftime("%Y-%m-%d %H:%M")}')
    print(f'  知识库: {kb}')
    print(f'{"=" * 60}')

    # 1. 扫描文件
    files = scan_files(kb)
    total_md = len(files)
    total_size = 0
    with_frontmatter = 0
    with_source = 0
    source_exists = 0
    source_missing = 0
    no_source = 0
    dir_dist = defaultdict(int)

    for abs_path, rel_dir, name in files:
        fsize = os.path.getsize(abs_path)
        total_size += fsize
        top = rel_dir.split('/')[0] if rel_dir else '(根目录)'
        dir_dist[top] += 1

        # 解析 Frontmatter
        source_path = ''
        if HAS_YAML:
            try:
                with open(abs_path, 'r', encoding='utf-8') as f:
                    content = f.read(4096)
                if content.startswith('---'):
                    m = re.match(r'^---[\r\n]+(.*?)[\r\n]+---', content, re.DOTALL)
                    if m:
                        meta = yaml.safe_load(m.group(1)) or {}
                        source_path = meta.get('source_path', '')
                        with_frontmatter += 1
            except Exception:
                pass

        if source_path:
            with_source += 1
            if os.path.exists(source_path):
                source_exists += 1
            else:
                source_missing += 1
        else:
            no_source += 1

    # 2. 格式大小
    def fmt_size(b):
        if b >= 1024 * 1024: return f'{b / (1024 * 1024):.1f}MB'
        if b >= 1024: return f'{b / 1024:.0f}KB'
        return f'{b}B'

    print(f'\n📊 概览')
    print(f'  {"─" * 50}')
    print(f'  总MD文件: {total_md}       总大小: {fmt_size(total_size)}')
    print(f'  有Frontmatter: {with_frontmatter}/{total_md}')

    print(f'\n🔗 溯源状态')
    print(f'  {"─" * 50}')
    print(f'  有source_path: {with_source} ({100 * with_source // max(total_md, 1)}%)')
    print(f'  原始文件仍存在: {source_exists} {"✅" if source_missing == 0 else ""}')
    if source_missing:
        print(f'  原始文件已删除: {source_missing} ⚠️')
    if no_source:
        print(f'  缺少source_path: {no_source} ⚠️')

    # 3. 索引状态
    index_path = kb / 'INDEX.md'
    print(f'\n📑 索引状态')
    print(f'  {"─" * 50}')
    if index_path.exists():
        idx_mtime = datetime.fromtimestamp(index_path.stat().st_mtime)
        days_ago = (datetime.now() - idx_mtime).days
        idx_size = index_path.stat().st_size
        print(f'  INDEX.md 存在: ✅ ({fmt_size(idx_size)})')
        print(f'  最后更新: {idx_mtime.strftime("%Y-%m-%d %H:%M")} ({days_ago}天前)')
        if days_ago > 7:
            print(f'  ⚠️ 索引已过期，建议运行 regen_index.py')
    else:
        print(f'  INDEX.md 不存在: ❌')
        print(f'  建议: python regen_index.py index -k "{kb}"')

    # 4. 分类分布
    print(f'\n📂 分类分布')
    print(f'  {"─" * 50}')
    for d, c in sorted(dir_dist.items(), key=lambda x: -x[1]):
        bar = '█' * min(c // 2, 25)
        print(f'  {d:<30} {c:>4}  {bar}')

    # 5. 散落文件
    moves = build_plan(files, kb)
    scattered = [m for m in moves if m[2] != '隔离']
    print(f'\n📌 待整理文件')
    print(f'  {"─" * 50}')
    if scattered:
        print(f'  共 {len(scattered)} 个文件不在正确位置:')
        for s, d, r in scattered[:10]:
            name = os.path.basename(s)
            print(f'    {name[:50]:<50} -> {Path(d).parent.name}')
        if len(scattered) > 10:
            print(f'    ... 还有 {len(scattered) - 10} 个')
    else:
        print(f'  ✅ 所有文件分类正确')

    # 6. 版本堆积
    groups = scan_and_group(kb)
    plan = build_archive_plan(groups, 4, kb)
    print(f'\n🔄 版本堆积')
    print(f'  {"─" * 50}')
    if plan:
        dir_stats = defaultdict(lambda: {'total': 0, 'bases': set()})
        for item in plan:
            d = item['dir']
            dir_stats[d]['total'] += 1
            dir_stats[d]['bases'].add(item['base'])
        for d, info in sorted(dir_stats.items(), key=lambda x: -x[1]['total']):
            print(f'  {d}: {info["total"]} 个历史版本（{len(info["bases"])} 个方案）')
        print(f'\n  建议: python organize_files.py archive --kb "{kb}" --dry-run')
    else:
        print(f'  ✅ 无版本堆积（<4个版本）')

    # 7. 清理建议
    print(f'\n🧹 清理建议')
    print(f'  {"─" * 50}')
    suggestions = []
    if scattered:
        suggestions.append(f'运行 organize --force 归位 {len(scattered)} 个散落文件')
    if plan:
        suggestions.append(f'运行 archive --force 归档 {len(plan)} 个历史版本')
    if not index_path.exists() or (index_path.exists() and (datetime.now() - datetime.fromtimestamp(index_path.stat().st_mtime)).days > 7):
        suggestions.append('运行 regen_index.py index 更新过期索引')
    if source_missing:
        suggestions.append(f'检查 {source_missing} 个已删除原始文件的MD是否仍需要')
    if not suggestions:
        print(f'  ✅ 知识库状态良好，无需清理')
    else:
        for i, s in enumerate(suggestions, 1):
            print(f'  {i}. {s}')

    print()


def cmd_dedup(kb: Path):
    """去重检测：查找重复文件（MD5相同 / 同名不同内容 / source_path重复）"""
    import hashlib

    print(f'\n{"=" * 60}')
    print(f'  去重检测 - {datetime.now().strftime("%Y-%m-%d %H:%M")}')
    print(f'  知识库: {kb}')
    print(f'{"=" * 60}')

    files = scan_files(kb)
    md5_map = defaultdict(list)     # md5 → [(path, size)]
    name_map = defaultdict(list)    # name → [(path, md5)]
    source_map = defaultdict(list)  # source_path → [md_path]

    print(f'\n[INFO] 扫描 {len(files)} 个文件，计算 MD5...')

    for i, (abs_path, rel_dir, name) in enumerate(files):
        if (i + 1) % 100 == 0:
            print(f'  进度: {i + 1}/{len(files)}')

        # MD5
        try:
            h = hashlib.md5()
            with open(abs_path, 'rb') as f:
                while True:
                    chunk = f.read(8192)
                    if not chunk:
                        break
                    h.update(chunk)
            fhash = h.hexdigest()
            md5_map[fhash].append((abs_path, os.path.getsize(abs_path)))
        except Exception:
            pass

        name_map[name].append(abs_path)

        # source_path
        if HAS_YAML:
            try:
                with open(abs_path, 'r', encoding='utf-8') as f:
                    content = f.read(4096)
                if content.startswith('---'):
                    m = re.match(r'^---[\r\n]+(.*?)[\r\n]+---', content, re.DOTALL)
                    if m:
                        meta = yaml.safe_load(m.group(1)) or {}
                        sp = meta.get('source_path', '')
                        if sp:
                            source_map[sp].append(abs_path)
            except Exception:
                pass

    # ── 结果输出 ──

    # 1. MD5 重复
    md5_dups = {h: paths for h, paths in md5_map.items() if len(paths) > 1}
    print(f'\n🔁 MD5完全重复（相同内容，不同位置）')
    print(f'  {"─" * 50}')
    if md5_dups:
        print(f'  发现 {len(md5_dups)} 组重复（共 {sum(len(v) for v in md5_dups.values())} 个文件）:')
        for h, paths in sorted(md5_dups.items(), key=lambda x: -len(x[1]))[:10]:
            size = paths[0][1]
            print(f'\n  MD5: {h[:16]}... ({len(paths)} 个副本, 各 {size / 1024:.0f}KB)')
            for p, _ in paths[:5]:
                rel = str(Path(p).relative_to(kb)).replace('\\', '/')
                print(f'    - {rel}')
    else:
        print(f'  ✅ 无MD5重复文件')

    # 2. 同名不同内容
    name_dups = {n: paths for n, paths in name_map.items() if len(paths) > 1}
    name_diff = {}
    for n, paths in name_dups.items():
        hashes = set()
        for p in paths:
            for h, hpaths in md5_map.items():
                if any(p == hp for hp, _ in hpaths):
                    hashes.add(h)
                    break
        if len(hashes) > 1:
            name_diff[n] = paths

    print(f'\n📛 同名不同内容')
    print(f'  {"─" * 50}')
    if name_diff:
        print(f'  发现 {len(name_diff)} 组同名但内容不同的文件:')
        for n, paths in sorted(name_diff.items())[:10]:
            print(f'\n  文件名: {n} ({len(paths)} 个版本)')
            for p in paths[:5]:
                rel = str(Path(p).relative_to(kb)).replace('\\', '/')
                print(f'    - {rel}')
    else:
        print(f'  ✅ 无同名内容冲突')

    # 3. source_path 重复
    source_dups = {sp: mds for sp, mds in source_map.items() if len(mds) > 1}
    print(f'\n🔗 source_path 重复（多个MD指向同一原始文件）')
    print(f'  {"─" * 50}')
    if source_dups:
        print(f'  发现 {len(source_dups)} 组重复溯源:')
        for sp, mds in sorted(source_dups.items(), key=lambda x: -len(x[1]))[:10]:
            print(f'\n  原始文件: {Path(sp).name}')
            for md in mds[:5]:
                rel = str(Path(md).relative_to(kb)).replace('\\', '/')
                print(f'    -> {rel}')
    else:
        print(f'  ✅ 无重复溯源')

    if not md5_dups and not name_diff and not source_dups:
        print(f'\n✅ 知识库无重复文件')

    print()


def main():
    p = argparse.ArgumentParser(description='知识库文件整理与归档工具 v2')
    sub = p.add_subparsers(dest='cmd')
    o = sub.add_parser('organize', help='按分类规则并行整理文件')
    o.add_argument('--kb', '-k', default=r'd:\AI知识库')
    o.add_argument('--workers', '-w', type=int, default=8)
    o.add_argument('--dry-run', '-d', action='store_true')
    o.add_argument('--force', action='store_true')
    c = sub.add_parser('check', help='检查分类与版本状态')
    c.add_argument('--kb', '-k', default=r'd:\AI知识库')
    r = sub.add_parser('rollback', help='回滚上次整理操作')
    r.add_argument('--kb', '-k', default=r'd:\AI知识库')
    a = sub.add_parser('archive', help='归档同方案多版本文件')
    a.add_argument('--kb', '-k', default=r'd:\AI知识库')
    a.add_argument('--min-versions', '-m', type=int, default=4, help='触发归档的最小版本数')
    a.add_argument('--dry-run', '-d', action='store_true')
    a.add_argument('--force', action='store_true')
    h = sub.add_parser('health', help='知识库健康检查（溯源/索引/分类/版本全面诊断）')
    h.add_argument('--kb', '-k', default=r'd:\AI知识库')
    d = sub.add_parser('dedup', help='去重检测（MD5重复/同名不同内容/source_path重复）')
    d.add_argument('--kb', '-k', default=r'd:\AI知识库')
    args = p.parse_args()
    if not args.cmd:
        p.print_help(); sys.exit(1)
    kb = Path(args.kb).resolve()
    if args.cmd == 'check':
        cmd_check(kb)
        # 同时显示版本堆积情况
        groups = scan_and_group(kb)
        plan = build_archive_plan(groups, 4, kb)
        if plan:
            print(f'\n版本归档提示：{len(plan)} 个文件可归档（同方案>=4个版本）')
        else:
            print('\n版本状态：无堆积')
    elif args.cmd == 'organize': cmd_organize(kb, args.workers, args.dry_run, args.force)
    elif args.cmd == 'rollback': cmd_rollback(kb)
    elif args.cmd == 'archive': cmd_archive(kb, args.min_versions, args.dry_run, args.force)
    elif args.cmd == 'health': cmd_health(kb)
    elif args.cmd == 'dedup': cmd_dedup(kb)


if __name__ == '__main__':
    main()
