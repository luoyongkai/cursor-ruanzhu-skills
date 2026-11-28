# Cursor 软著材料生成 Skills

在 [Cursor](https://cursor.com) 里根据**源码文件夹**自动生成软件著作权常用材料（Word）：

1. **软著信息采集表**
2. **软件说明书（操作手册）**
3. **源代码鉴别材料**

三份成品都输出到当前项目根目录的 `result/` 文件夹。

## 功能

| Skill | 作用 |
| --- | --- |
| `generate-ruanzhu-materials` | 总流程：按 1→2→3 步生成，统一写到 `result/` |
| `generate-info-collection-form` | 从源码填写采集表；开发硬件/操作系统读取本机；申请人、完成日期、发表信息留空（提示写在单元格内） |
| `generate-software-manual` | 生成说明书：目录、概述、功能简述、使用说明；每节含介绍/入口/界面/步骤/结果判据/异常；配图灰色占位 + 拍摄说明；页眉为产品名 |
| `generate-source-code-evidence` | 生成源程序鉴别材料：页眉产品名；每页不少于 50 行；连续前 30 页 + 后 30 页；不足 60 页则提交全部 |

### 采集表

- 版式：两列表格，页眉 `sichuanruidun`
- 能从源码确定的字段自动填（名称、版本、语言、行数、功能、技术特点等）
- **开发硬件、开发操作系统**：读取生成时所用电脑的真实机型与系统版本
- 运行环境按产品类型填写（如微信小程序）
- 日期、发表、申请人不编造，空单元格内用括号提示

### 软件说明书

- 有采集表即可生成（不要求申请人已填完）
- 只写源码里真实存在的功能
- 目录为静态章节列表，打开即可阅读，不必「更新域」
- 配图为占位框，需按「拍摄说明」自行粘贴截图

### 源代码鉴别材料

- Consolas 10.5 磅，每页 50 行
- 源程序 ≥ 60 页：截取连续前 30 页 + 连续后 30 页
- 源程序 < 60 页：提交全部
- 可按路径或修改时间排序，也可用 `--priority` 把核心模块提前

## 安装

需要已安装 [Cursor](https://cursor.com) 与 Python 3。

```bash
git clone https://github.com/luoyongkai/cursor-ruanzhu-skills.git
cd cursor-ruanzhu-skills
pip3 install python-docx
```

把四个 Skill 目录复制到 Cursor 个人 Skills 目录（各项目都可用）：

```bash
cp -R generate-ruanzhu-materials generate-info-collection-form \
      generate-software-manual generate-source-code-evidence \
      ~/.cursor/skills/
```

也可以只复制到某个仓库的 `.cursor/skills/`，仅该项目可用。

复制后**新开一个 Agent 对话**（或重载窗口），Skill 才会被加载。

## 使用方法

在 Cursor 中打开你的项目（或任意工作区），对新的 Agent 说出源码路径即可。

### 推荐：走完整流水线

```
请根据 /绝对路径/到/源码 按软著材料流程生成
```

顺序：

1. 生成 `result/信息采集表.docx`  
2. 再说「生成软件说明书」→ `result/软件说明书.docx`  
3. 再说「生成源码鉴别材料」→ `result/源代码鉴别材料.docx`

也可以分句：

- `请根据 /path/to/code 生成信息采集表`
- `生成软件说明书`
- `生成源代码鉴别材料`

### 输出位置

始终在**当前 Cursor 项目根目录**：

```
<项目根目录>/result/
  信息采集表.docx
  软件说明书.docx
  源代码鉴别材料.docx
```

源码可以在子目录（例如 `code/`），不要把 `result` 写进源码目录。

### 手动调用脚本（可选）

一般由 Agent 调用。若要自己跑：

```bash
# 统计源程序量
python3 ~/.cursor/skills/generate-info-collection-form/scripts/count_source.py \
  --root /path/to/code

# 采集表（需先写好 info-collection-content.json）
python3 ~/.cursor/skills/generate-info-collection-form/scripts/build_form.py \
  --input ./result/info-collection-content.json \
  --output ./result/信息采集表.docx

# 说明书
python3 ~/.cursor/skills/generate-software-manual/scripts/build_manual.py \
  --input ./result/software-manual-content.json \
  --output ./result/软件说明书.docx

# 源码鉴别材料
python3 ~/.cursor/skills/generate-source-code-evidence/scripts/build_source_evidence.py \
  --root /path/to/code \
  --title "软件全称 V1.0" \
  --sort path \
  --output ./result/源代码鉴别材料.docx
```

## 目录结构

```
generate-ruanzhu-materials/     # 总流程
generate-info-collection-form/  # 采集表 + count_source.py / build_form.py
generate-software-manual/       # 说明书 + build_manual.py
generate-source-code-evidence/  # 鉴别材料 + build_source_evidence.py
```

每个 Skill 的入口都是目录内的 `SKILL.md`。

## 依赖

- Python 3
- `python-docx`（`pip3 install python-docx`）
- 采集表「本机硬件/系统」在 macOS 上使用 `system_profiler`、`sw_vers`

## 注意

- 说明书与鉴别材料中的健康/医疗类表述仅供参考，不能替代诊疗。
- 不要把密钥、`.env`、身份证号提交进仓库。采集表中的申请人信息由使用方本地填写。
- 粘贴说明书截图后，静态目录的章节名不会变，正文页数会增加。
