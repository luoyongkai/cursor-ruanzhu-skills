---
name: generate-ruanzhu-materials
description: >-
  软著材料三步流水线：输入源码文件夹，先生成材料信息采集表到 result/；只要 result 中已有信息采集表（或 content.json），即可生成软件说明书；最后生成源代码鉴别材料。全部输出集中在同一个 result 文件夹。
  Use when the user provides a source folder for 软著、信息采集表、软件说明书、源码鉴别材料, or asks to 按流程生成软著材料.
---

# 软著材料流水线

用户给出**源码文件夹路径**后，严格按三步走。三份成品都放在**当前项目根目录**下的同一个 `result/`（不要放到源码子目录里，不要写到 `docs/`）。

```
<项目根目录>/result/
  信息采集表.docx
  info-collection-content.json
  软件说明书.docx              ← 仅第 2 步
  software-manual-content.json ← 仅第 2 步
  源代码鉴别材料.docx          ← 仅第 3 步
```

源码路径只用于扫描，`--root` 指向源码；`--output` 一律写到 `<项目根目录>/result/`。

缺 `python-docx`：`pip3 install python-docx`

## 总流程

```
- [ ] 第 1 步 生成信息采集表（申请人、日期等可空）
- [ ] 第 2 步 只要已有采集表（docx 或 json）→ 生成软件说明书
- [ ] 第 3 步 生成源代码鉴别材料
```

有采集表即可做第 2 步，不要求日期、发表、申请人已经填完。用户直接要说明书时：若 `result/信息采集表.docx` 或 `info-collection-content.json` 已存在，立即生成说明书；若都不存在，先做第 1 步再做第 2 步。

---

## 第 1 步：材料信息采集表

读取并执行 `~/.cursor/skills/generate-info-collection-form/SKILL.md`。

输出：

```bash
python3 ~/.cursor/skills/generate-info-collection-form/scripts/count_source.py --root "<源码>"
python3 ~/.cursor/skills/generate-info-collection-form/scripts/build_form.py \
  --input "<result>/info-collection-content.json" \
  --output "<result>/信息采集表.docx"
```

JSON 与 Word 都放在 `result/`。

采集表生成后告知路径。申请人、完成日期、发表信息允许为空。用户接着要说明书即可进入第 2 步。

---

## 第 2 步：软件说明书（有采集表即可）

前置：`result/信息采集表.docx` 或 `result/info-collection-content.json` 已存在。用其中的软件全称、版本作说明书页眉；空着的申请人/日期不影响本步。

读取并执行 `~/.cursor/skills/generate-software-manual/SKILL.md`。

- `software-manual-content.json` 与说明书都放 `result/`
- 页眉用采集表中的软件全称 + 版本
- 功能必须来自源码，不要编造

```bash
python3 ~/.cursor/skills/generate-software-manual/scripts/build_manual.py \
  --input "<result>/software-manual-content.json" \
  --output "<result>/软件说明书.docx"
```

生成后可提示：说明书配图为占位，需按拍摄说明自行贴图。不要自动进入第 3 步，问一句是否继续生成源码鉴别材料；若用户说继续则做第 3 步。

---

## 第 3 步：源代码鉴别材料

读取并执行 `~/.cursor/skills/generate-source-code-evidence/SKILL.md`。

页眉 = 采集表软件全称（建议加版本）。

```bash
python3 ~/.cursor/skills/generate-source-code-evidence/scripts/build_source_evidence.py \
  --root "<源码>" \
  --title "<软件全称 V1.0>" \
  --sort path \
  --output "<result>/源代码鉴别材料.docx"
```

按开发时间排序时 `--sort mtime`；按功能主次时加 `--priority`。

完成后列出 `result/` 中三份 Word 的路径。
