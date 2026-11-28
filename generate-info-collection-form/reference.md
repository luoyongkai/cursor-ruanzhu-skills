# 软著信息采集表字段与 JSON

对齐《材料信息采集表》字段顺序。Word 用两列表格：左列项目（含红色约束说明），右列内容。未填时括号提示只写在右列单元格内，不生成文末催填清单，不要状态列。

## 字段表

| JSON 键 | 表头 | 限制 | 源码策略 |
|---|---|---|---|
| software_full_name | 软件全称 | — | 应用显示名 + 系统/平台后缀，如「眠喵睡眠健康管理系统」 |
| software_short_name | 软件简称（选填） | — | 品牌名 + 形态，如「眠喵（app）」；没有可空 |
| version | 版本号（默认V1.0） | — | package/pubspec/Info.plist；没有则 `V1.0` |
| category | 软件分类（四选一） | 应用软件 / 嵌入式软件 / 操作系统 / 支持软件 | App/Web/后台填应用软件 |
| complete_date | 软件开发完成日期 | — | **留空**；说明：公司注册日期4个月之后的任意一天 |
| published | 是否发表（未发表/已发表） | 未发表 / 已发表 | **留空**（业务确认项） |
| publish_date | 发表日期（未发表不填） | — | **留空**；说明：软件开发完成日期后一天起 |
| dev_hardware | 开发的硬件环境 | ≤50字 | **本机实测**：机型、芯片/CPU、内存（macOS 用 `system_profiler SPHardwareDataType`） |
| run_hardware | 运行的硬件环境 | ≤50字 | 最低支持设备 |
| dev_os | 开发该软件的操作系统 | ≤50字 | **本机实测**：系统名+版本号（macOS 用 `sw_vers`），可补开发工具 |
| dev_tools | 软件开发环境 / 开发工具 | ≤50字 | 如 Xcode、VS Code、Android Studio、IntelliJ |
| run_platform | 该软件的运行平台 / 操作系统 | ≤50字 | iOS/Android/Web 版本下限 |
| run_support | 软件运行支持软件 | ≤50字 | 运行所需系统或运行时，如 iOS 14.0+、Chrome、JDK |
| languages | 编程语言 | — | 按行数主语言，可并列，如「Swift」「TypeScript、Java」 |
| loc | 源程序量 | — | `count_source.py` 结果，写成「N行」 |
| purpose | 开发目的 | ≤50字 | 从 README/产品文案概括 |
| industry | 面向领域/行业 | ≤50字 | 从功能推断，无把握则留空 |
| main_functions | 软件的主要功能 | ≤200字 | 列 4～8 条用户可感知功能，勿写接口名 |
| tech_tags | 上面技术特点标签必选 | 最多 3 项 | 从 APP / 小程序 / Web / 系统平台 / 算法 / 数据库 / 物联网 / 人工智能 中选 |
| tech_features | 软件的技术特点 | ≤100字 | 架构 + 2～4 条核心技术，面向软著陈述，避免堆组件名 |
| applicants | 申请人信息 | 最多 4 组 | **全部留空** |

## 申请人结构

每组：

```json
{ "name": "", "id_code": "", "region": "" }
```

Word 固定输出 4 组空行，供人工填写。`region` 格式示例：`四川/成都`。

文末固定句：`重要提示：最后需要公司或个人确认实名通过`

## content.json

```json
{
  "software_full_name": "示例睡眠健康管理系统",
  "software_short_name": "示例（app）",
  "version": "V1.0",
  "category": "应用软件",
  "complete_date": "",
  "published": "",
  "publish_date": "",
  "dev_hardware": "适配 iPhone 12+ 机型，基于 iOS 14+ 与 Xcode 开发。",
  "run_hardware": "适配 iPhone 12 及以上机型，支持 iOS 14.0+。",
  "dev_os": "开发操作系统：macOS，搭配 Xcode 进行 iOS 应用开发。",
  "dev_tools": "Xcode，VS Code",
  "run_platform": "运行平台：iOS 14.0 及以上，适配 iPhone 12 及后续机型。",
  "run_support": "需在 iOS 14.0+ 的 iPhone 环境中运行。",
  "languages": "Swift",
  "loc": "12000行",
  "purpose": "帮助用户记录与改善睡眠，提供助眠与作息建议。",
  "industry": "移动健康领域，服务有睡眠改善需求的用户。",
  "main_functions": "1.睡眠评估\n2.睡眠日记\n3.助眠音频\n4.作息提醒",
  "tech_tags": ["APP"],
  "tech_features": "1.技术架构：SwiftUI，MVVM。\n2.核心技术：本地音频播放与通知提醒。",
  "applicants": [
    { "name": "", "id_code": "", "region": "" }
  ],
  "need_manual": [
    {
      "field": "软件开发完成日期",
      "reason": "需按公司注册日期4个月之后选择，源码无法确定"
    }
  ]
}
```

`need_manual` 可省略。空项由脚本在对应填写行写入括号提示，不要另附清单。

## 主要功能与技术特点写法（对照原表）

功能：编号短句，再可跟一句总述。技术特点：`1.技术架构：…` 然后 `2.核心技术：` 分点。注意 100 字上限，点到为止。
