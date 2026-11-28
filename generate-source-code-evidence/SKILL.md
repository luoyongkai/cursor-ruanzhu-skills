---
name: generate-source-code-evidence
description: >-
  根据源码目录生成《源代码鉴别材料》Word。页眉为产品名称；正文为连续源程序，每页不少于 50 行；
  取连续前 30 页与连续后 30 页（可按开发时间或功能主次排序）；不足 60 页则提交全部源程序。
  Use when the user asks to 生成源码鉴别材料、源代码鉴别材料、软著源程序、前30页后30页.
---

# 从源码生成源代码鉴别材料

本步是软著材料流水线的**最后一步**。须已有 `result/` 中的信息采集表，并建议已有软件说明书。采集表中的申请人、日期未填不影响本步。

输入：源码目录、产品名称（优先用采集表「软件全称」）。
输出：当前**项目根目录**下 `result/源代码鉴别材料.docx`（不要写到源码子目录）。

## 规则（必须遵守）

- 页眉：产品名称（可带版本，如 `归元数字生命助手软件 V1.0`）
- 页脚：`第 n 页`
- 正文：源程序原文，Consolas 10.5 磅，行距固定 12 磅；空行写成一个空格，保证行高
- 每页正好 50 行（不足用空行补齐，保证每页不少于 50 行）
- 源程序整体 **≥ 60 页**（3000 行）：截取连续前 30 页 + 连续后 30 页
- 源程序整体 **< 60 页**：提交全部源程序
- 不添加文件名标题、不添加行号、不添加文末说明
- 排除 `node_modules`、`dist`、`build`、`.git`、`Pods`、`result` 等

## 排序

`--sort path`：按路径（默认，便于按模块连续）
`--sort mtime`：按文件修改时间（开发时间）
`--priority auth,base,login`：这些路径关键字排在前面（功能主次）

用户未指定时：用采集表/说明书里的核心模块做 `--priority`，其余按 path。

## 命令

```bash
python3 ~/.cursor/skills/generate-source-code-evidence/scripts/build_source_evidence.py \
  --root "<源码路径>" \
  --title "<软件全称 V1.0>" \
  --sort path \
  --priority "<核心模块关键字，可空>" \
  --output "<项目根目录>/result/源代码鉴别材料.docx"
```

缺库：`pip3 install python-docx`
