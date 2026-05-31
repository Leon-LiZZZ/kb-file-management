---
name: kb-file-management
description: 知识库文件全生命周期管理：Office文件转换为Markdown、文件分类整理归档、版本管理、索引重建、文件查找定位并输出可点击链接。当用户需要转换PPTX/PDF/Excel文件、整理知识库目录、归档历史版本、重建INDEX索引、查找/搜索文件时使用。
---

# 知识库文件管理技能 (kb-file-management)

## 快速开始

```
典型工作流：
  新文件入库 → convert（增量转换）→ organize --dry-run（预览分类）
      → organize --force（执行整理）→ regen_index.py index（重建索引）
      → archive --dry-run（检查版本堆积）→ archive --force（归档旧版本）

日常维护：
  python organize_files.py health -k "<知识库>"    # 一键诊断
  python organize_files.py dedup -k "<知识库>"     # 去重检测
  python regen_index.py check-stale -k "<知识库>"  # 索引进度检测
```

## 能力矩阵

| 能力 | 类型 | 命令 | 说明 |
|------|------|------|------|
| 文件转换 | 脚本 | `convert_office.py convert` | PPTX/PDF/Excel → Markdown |
| 文件溯源 | 脚本 | `convert_office.py locate` | 从MD反向定位原始文件 |
| 文件整理 | 脚本 | `organize_files.py organize` | 按10大分类自动归位 |
| 版本归档 | 脚本 | `organize_files.py archive` | 同方案>=4版本自动归档 |
| 索引重建 | 脚本 | `regen_index.py index` | 生成含元数据的详细索引 |
| 索引过期检测 | 脚本 | `regen_index.py check-stale` | 对比文件系统与索引 |
| 健康检查 | 脚本 | `organize_files.py health` | 溯源/索引/分类/版本全面诊断 |
| 去重检测 | 脚本 | `organize_files.py dedup` | MD5重复/同名不同内容/溯源重复 |
| 文件查找 | AI流程 | — | 索引优先查找，输出可点击链接 |
| 回滚 | 脚本 | `organize_files.py rollback` | 撤销上次整理操作 |

## 依赖安装

```bash
pip install python-pptx pdfplumber openpyxl pyyaml
```

## 脚本与配置文件

```
scripts/
├── classification_rules.yaml   # 统一分类规则（两个脚本共享）
├── convert_office.py           # 文件转换（convert / locate）
├── organize_files.py           # 整理/归档/检查/健康/去重/回滚
└── regen_index.py              # 索引重建（index / check-stale）
```

### 分类规则配置

`classification_rules.yaml` 是所有分类规则的**单一真相源**，`convert_office.py` 和 `organize_files.py` 优先从该文件加载规则。修改规则只需编辑 YAML，无需改 Python 代码。

规则结构（四级优先级）：
1. **隔离规则** — 旧公司/个人资料移入 `_隔离区/`
2. **目录规则** — 根据当前所在目录名关键词匹配
3. **文件名规则** — 根据文件名关键词匹配
4. **兜底规则** — convert 专用，基于文件名关键词

---

## 1. 文件转换（convert）

将办公文件转换为带溯源元数据的 Markdown，自动按主题分类。

### 基本用法

```bash
# 增量转换（默认，MD5跳过已处理文件）
python scripts/convert_office.py convert -i "<源目录1>" "<源目录2>" -o "<输出目录>"

# 整理模式（已转换文件只移动目录不重转，最快）
python scripts/convert_office.py convert -i "<源目录>" -o "<输出目录>" --reorganize

# 强制全量重转（清空输出后重建）
python scripts/convert_office.py convert -i "<源目录>" -o "<输出目录>" --force
```

### 参数

| 参数 | 缩写 | 说明 |
|------|------|------|
| `--input` | `-i` | 一个或多个源目录路径（必填） |
| `--output` | `-o` | 输出目录路径（必填） |
| `--workers` | `-w` | 并行 worker 数量（默认=CPU核心数） |
| `--force` | | 强制重新转换所有文件 |
| `--reorganize` | | 整理模式：只移动不重转 |

### 支持格式

`.pptx`、`.ppt`、`.pdf`、`.xlsx`、`.xls`

### 输出格式

每个 MD 文件包含 YAML Frontmatter：

```yaml
---
source_path: "原始文件绝对路径"
source_name: "原始文件名"
file_type: "pptx"
file_hash_md5: "MD5哈希"
file_size: 文件大小(字节)
slide_count: 30        # 或 page_count / sheet_count
category: "01-解决方案"
tags: ["标签1", "标签2"]
extractor: "python-pptx"
---
```

### 文件溯源（locate）

```bash
python scripts/convert_office.py locate -o "<输出目录>" --scan "<扫描目录>" -k "<关键词>"
```

---

## 2. 文件整理（organize）

按10大分类规则并行移动文件到正确目录。基于文件系统扫描，不依赖 INDEX.md。

### 基本用法

```bash
# 检查当前分类状态
python scripts/organize_files.py check --kb "<知识库目录>"

# 预览整理计划（dry-run）
python scripts/organize_files.py organize --kb "<知识库目录>" --dry-run

# 执行整理
python scripts/organize_files.py organize --kb "<知识库目录>" --force

# 撤销上次整理
python scripts/organize_files.py rollback --kb "<知识库目录>"
```

### 10大分类目录

```
<知识库>/
├── 00-临时文件/          # 不自动处理
├── 01-解决方案/          # 按主题：AI平台/集成/数据/应用/安全
├── 02-产品资料/          # 产品蓝图/培训/特性/介绍册/竞争分析
├── 03-项目支持/          # 按年/客户
├── 04-市场活动/          # 峰会与市场活动
├── 05-客户案例/
├── 06-招投标/
├── 07-工作规划与绩效/    # 年度总结/述职晋升/部门建设
├── 08-工程代码/          # project/config/database/patent
└── 09-其他/
```

### 分类优先级（四级，由 classification_rules.yaml 定义）

1. **隔离规则**（最高）：旧公司资料 → `_隔离区/`，个人家庭资料 → `_隔离区/`
2. **目录规则**：根据当前所在目录名关键词匹配
3. **文件名规则**：根据文件名中的关键词匹配
4. **兜底规则**：convert 专用关键词匹配

---

## 3. 版本归档（archive）

同方案多版本文件（>=4个）自动归档，保留终稿/最新版。

```bash
# 预览归档计划
python scripts/organize_files.py archive --kb "<知识库目录>" --dry-run

# 执行归档
python scripts/organize_files.py archive --kb "<知识库目录>" --force
```

| 项目 | 说明 |
|------|------|
| 触发条件 | 同目录下相同基础名文件 >= 4 个 |
| 版本号识别 | 严格匹配末尾 `V数字.数字` 格式 |
| 保留策略 | 优先含"终稿/最终版/三审/二审"，否则取最大版本号 |
| 归档位置 | 同目录 `_历史版本/` 子目录 |

---

## 4. 索引管理（index）

基于文件系统扫描重建 INDEX.md，**自动解析 YAML Frontmatter** 生成包含元数据的详细索引。

```bash
# 生成详细索引（含类型/大小/页数/Tags/可点击链接）
python scripts/regen_index.py index -k "<知识库目录>"

# 简化模式（仅文件名+路径，兼容旧版）
python scripts/regen_index.py index -k "<知识库目录>" --simple

# 检测索引过期状态（对比文件系统与 INDEX.md）
python scripts/regen_index.py check-stale -k "<知识库目录>"
```

生成的 INDEX.md 包含：
- 文件名字段为 `file:///` 可点击链接
- 文件类型（pptx/pdf/xlsx/md）
- 格式化文件大小
- 页数/幻灯片数/表数
- 前3个 Tags
- 相对路径
- 文件类型统计
- 可溯源文件数量及原始文件删除警告

---

## 5. 健康检查（health）🆕

一键诊断知识库整体健康状态，覆盖6个维度。

```bash
python scripts/organize_files.py health -k "<知识库目录>"
```

输出包含：
- 📊 **概览**：总文件数、总大小、Frontmatter 覆盖率
- 🔗 **溯源状态**：source_path 可用率、原始文件存在/删除数量
- 📑 **索引状态**：INDEX.md 存在性、最后更新时间、过期警告
- 📂 **分类分布**：各分类目录文件数量柱状图
- 📌 **待整理文件**：不在正确位置的文件列表
- 🔄 **版本堆积**：可归档方案列表
- 🧹 **清理建议**：具体可执行的操作建议

---

## 6. 去重检测（dedup）🆕

从三个维度检测重复文件。

```bash
python scripts/organize_files.py dedup -k "<知识库目录>"
```

检测维度：
- 🔁 **MD5完全重复**：相同内容出现在不同位置
- 📛 **同名不同内容**：相同文件名但 MD5 不同（避免误覆盖）
- 🔗 **source_path重复**：多个 MD 指向同一原始文件

---

## 7. 文件查找（search）

当用户要求查找/搜索文件时，**必须自动输出可点击的文件链接**。

### 查找流程（索引优先）

**第一步：索引查找（优先）**
1. 用 `read_file` 读取知识库根目录下的 `INDEX.md`
2. 在 INDEX.md 中用关键词搜索文件名，快速定位匹配的 MD 文件及其所在目录
3. INDEX.md 现包含 `file:///` 可点击链接和元数据，一个文件即可概览全局

**第二步：元数据溯源**
4. 对 INDEX.md 中匹配的文件，用 `read_file` 读取其 YAML Frontmatter（前15行即可），提取 `source_path`、`file_size`、`slide_count` 等元数据
5. `source_path` 字段即为原始 Office 文件的绝对路径

**第三步：验证与输出**
6. 用 `run_in_terminal` 执行 `Test-Path` 检查原始文件是否仍存在
7. 输出带链接的结果

**降级策略（INDEX.md 不存在或过期时）**
- 若 INDEX.md 不存在或内容明显过时，改用 `grep_code` 在知识库 MD 文件中直接搜索关键词
- 或用 `search_file` 按文件名 glob 模式搜索
- 找到后同样读取 YAML Frontmatter 溯源原始文件

### 输出格式（必须遵守）

每个匹配文件输出一组信息，格式如下：

```markdown
### 文件名（不含.md后缀）

- **MD版本**：[文件名.md](file:///d:/知识库/分类目录/子目录/文件名.md)（20KB，38页）
- **原始文件**（28.9MB）✅ 存在：
  ```
  D:\原始路径\原始文件名.pptx
  ```
```

**链接规则：**
- **MD 文件**：使用 `[文件名](file:///路径)` 格式的可点击链接，路径中 `/` 为正斜杠
- **原始文件**：不使用 `file:///` 链接，路径放在代码块中，用户可复制到文件资源管理器打开
- **快速打开命令**：当用户需要打开原始文件时，主动提供 `Invoke-Item` 或 `Start-Process` 命令：
  ```powershell
  Invoke-Item "D:\原始路径\原始文件名.pptx"
  ```
- 文件存在性：用 `Test-Path` 验证后标注 `✅ 存在` 或 `❌ 已删除`
- 按相关性和版本号排序，最新/最全的排最前

### 汇总表格（文件较多时使用）

当匹配文件 >= 5 个时，额外输出汇总表格：

```markdown
| 文件 | 类型 | 大小 | 页数 | MD版本 | 原始路径 | 状态 |
|------|------|------|------|--------|----------|------|
| 文件名A | pptx | 33.6MB | 38 | [MD](file:///...) | `D:\路径\文件.pptx` | ✅ |
| 文件名B | pptx | 25.4MB | 21 | [MD](file:///...) | `D:\路径\文件.pptx` | ✅ |
```

### 版本系列处理

当搜索到同一方案的多个版本时：
- **标注最新版本**（版本号最大或含"终稿/三审/最终版"关键词）
- 按版本号从高到低排序
- 用 `_历史版本/` 目录下的文件标注为"已归档"

### 示例交互

用户："查找年度峰会的技术论坛PPT"

输出：
```markdown
### 2026年度峰会_技术论坛V0.40-多人协作版 ⭐ 最全
- **MD版本**：[2026年度峰会_技术论坛V0.40...md](file:///d:/知识库/04-市场活动/2026-年度峰会/2026年度峰会_技术论坛V0.40-多人协作版.md)（5MB，26页）
- **原始文件**（5MB）✅ 存在：
  ```
  D:\专项支持\2026年度峰会\过程文件\2026年度峰会_技术论坛V0.40-多人协作版.pptx
  ```

### 2026年度峰会_技术论坛V0.3.1-三审 ⭐ 终稿
- **MD版本**：[2026年度峰会_技术论坛V0.3.1-三审.md](file:///d:/知识库/04-市场活动/2026-年度峰会/2026年度峰会_技术论坛V0.3.1-三审.md)（1.6MB，25页）
- **原始文件**（1.6MB）✅ 存在：
  ```
  D:\专项支持\2026年度峰会\过程文件\2026年度峰会_技术论坛V0.3.1-三审.pptx
  ```
```

---

## 执行注意事项

1. **优先 dry-run**：首次或规则修改后，先加 `--dry-run` 预览
2. **rollback 可恢复**：整理/归档自动生成日志（`.organize_log.json` / `.archive_log.json`），一键撤销
3. **00-临时文件不处理**：该目录下的文件不会被自动移动
4. **幂等性**：已在正确目录的文件不会重复移动
5. **PowerShell 中文路径**：路径含中文时用引号包裹，避免编码问题
6. **INDEX.md 需单独更新**：整理完后运行 `regen_index.py index` 重建索引
7. **`--reorganize` 最快**：只移动目录不重转内容，适合目录结构调整
8. **文件查找双通道输出**：MD 文件用 `file:///` 可点击链接；原始 Office 文件用代码块输出路径 + `Invoke-Item` 打开命令
9. **分类规则统一管理**：修改 `classification_rules.yaml` 后两个脚本自动同步，无需改 Python 代码
10. **定期健康检查**：建议每周运行 `health` 命令，及时发现溯源断裂、索引过期、版本堆积等问题
