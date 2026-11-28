# 使用示例

用户说：

> 请根据 `/path/to/app` 源码生成软件说明书 Word

Agent 应：

1. 扫描该目录的路由、导航、文案
2. 写出 `/path/to/app/docs/software-manual-content.json`
3. 执行：

```bash
python3 ~/.cursor/skills/generate-software-manual/scripts/build_manual.py \
  --input /path/to/app/docs/software-manual-content.json \
  --output /path/to/app/docs/示例应用_软件说明书.docx
```

`content.json` 最小模块示例：

```json
{
  "title": "示例应用",
  "subtitle": "软件说明书（操作手册）",
  "version": "V1.0",
  "overview": {
    "positioning": "示例应用是面向个人用户的……",
    "environment": ["客户端：支持 iOS 与 Android。"],
    "startup": ["1. 安装并打开应用。", "2. 勾选协议后登录。"],
    "navigation": [{ "name": "首页", "desc": "查看摘要并进入对话。" }],
    "figures": [
      {
        "caption": "软件启动页",
        "hint": "冷启动品牌页，需含产品名。"
      }
    ]
  },
  "feature_briefs": [
    { "id": "2.1", "name": "账号与身份", "summary": "手机验证码登录；登录前须勾选协议。" }
  ],
  "modules": [
    {
      "id": "3.1",
      "title": "注册、登录与密码找回",
      "sections": [
        {
          "id": "3.1.1",
          "title": "登录",
          "intro": "登录用于验证用户身份并进入主功能。",
          "entry": "应用冷启动且未登录时自动进入。",
          "ui": ["主按钮「登录」。", "协议勾选区。"],
          "steps": ["打开应用，进入登录页。", "勾选协议后点击登录。"],
          "result": "进入带底部导航的主界面。",
          "exceptions": "未勾选协议时提示先阅读并同意。",
          "figures": [
            {
              "caption": "登录页",
              "hint": "未登录登录页；需含协议勾选与登录按钮。"
            }
          ]
        }
      ]
    }
  ]
}
```
