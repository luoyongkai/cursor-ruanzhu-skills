---
name: generate-info-collection-form
description: >-
  根据源码生成《软著信息采集表》Word（.docx）。字段与材料信息采集表一致，用两列表格呈现（采集项目 | 填写内容）。
  源码能确定的字段必须填满；申请人、完成日期、发表信息等留空，提醒文字只写在对应单元格内（括号提示），不要文末催填清单、不要状态列。
  Use when the user asks to 生成信息采集表、软著采集表、材料信息采集表, fill copyright intake form from source, or provides a source path for 软著材料.
---

# 从源码生成软著信息采集表

本步是软著材料流水线的**第 1 步**（见 `generate-ruanzhu-materials`）。

输入：源码目录路径。
输出：当前**项目根目录**下 `result/信息采集表.docx` 与 `result/info-collection-content.json`（不要写到源码子目录）。

空项提醒只写在对应单元格里，不要在文档末尾或对话里再做一个催填清单。采集表一经生成，即可应要求继续生成软件说明书。

## 工作流

```
- [ ] 1. 扫描源码（README、应用名、平台、语言、依赖、页面功能）
- [ ] 2. 统计源程序量（运行 count_source.py）
- [ ] 3. 写 content.json：能填则填，不能填则 ""
- [ ] 4. 运行 build_form.py 生成 Word
```

### 版式（以用户提供的表格截图为准）

- 页眉居中小字：`sichuanruidun`（每页）
- 一张两列表格：首行合并，居中加粗「软著信息采集表」（不要「采集项目/填写内容」表头，不要状态列）
- 左列项目名（可带冒号）；约束红字，如 `（选填）` `（四选一）` `（50字内）`
- 右列填写内容：名称/版本等用蓝色；环境/功能等用红色；未填只用浅蓝色斜体括号提示，写在该单元格内
- 申请人接在同一张表后面（姓名 / 信用代码 / 省市各一行），预留 4 组
- 末行合并红字：「重要提示：最后需要公司或个人确认实名通过」

未填时填写行示例（只写在该处）：

- 软件开发完成日期 → `（公司注册日期4个月之后的任意一天）`
- 是否发表 → `（未发表/已发表）`
- 发表日期 → `（软件开发完成日期后一天起）`
- 申请人姓名 → `（请填写公司名称或个人姓名）`
- 信用代码 → `（请填写统一社会信用代码或身份证号）`
- 省市 → `（如：四川/成都）`

### 字段规则

对照 [reference.md](reference.md)。

**从本机实测填写（禁止写「Windows或macOS」这类推测）**：

- 开发的硬件环境：在本机执行 `system_profiler SPHardwareDataType`（或 Windows 的 `wmic computersystem` / `Get-ComputerInfo`），写入机型、芯片/CPU、内存，≤50 字，不要序列号。
- 开发该软件的操作系统：`sw_vers` / `ver`，写入系统名称与具体版本号，≤50 字。

**从源码填写**：全称、简称、版本、分类、运行硬件/平台/支持软件、开发工具、语言、行数、目的、领域、功能、标签、技术特点。

**JSON 留空、由脚本在填写行给出括号提示**：完成日期、是否发表、发表日期、全部申请人。

禁止抄示例表中的姓名、证件号、城市。禁止编造申请人与日期。

### 生成命令

```bash
python3 ~/.cursor/skills/generate-info-collection-form/scripts/count_source.py --root "<源码路径>"
python3 ~/.cursor/skills/generate-info-collection-form/scripts/build_form.py \
  --input "<content.json>" \
  --output "<输出.docx>"
```

缺库：`pip3 install python-docx`

默认输出目录：`<项目根目录>/result/`（与说明书、源码鉴别材料同一文件夹）

```
<项目根目录>/result/info-collection-content.json
<项目根目录>/result/信息采集表.docx
```
