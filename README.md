# ✍ Novel Copilot —— Word 小说续写侧边栏助手

一款运行在 Windows 桌面端的轻量级 Word / WPS 写作侧边栏工具。写作时自动读取文档光标前的上下文，每隔约 2 分钟（可调）调用大模型给出**一段**自然衔接的续写推荐，支持流式输出与一键插入光标处。

## ✨ 核心功能

- **跟随光标续写**：通过 COM 接口实时读取 Word / WPS 当前活动文档光标前的内容（长文档会自动附带开头 500 字以保留题材与设定，若光标在文中间也会兼顾光标后文）。
- **定时触发 + 防浪费**：默认每 120 秒自动检查一次；若文档内容无变化或改动字数过少，自动跳过不消耗 Token。
- **侧边栏交互**：支持屏幕左/右停靠切换、窗口置顶、进度条倒计时、流式生成、历史建议翻看（最近 30 条）。
- **直接编辑与插入**：生成的建议可在侧边栏内直接修改后，一键插入到 Word 光标处。
- **作品设定注入**：可在设置中填写人物小传、世界观、大纲与文风要求，每次续写都会一并发送给模型。
- **多模型兼容**：支持所有 OpenAI 兼容接口，内置快捷预设：
  - DeepSeek（`deepseek-flash` / `deepseek-v4-pro`）
  - 通义千问（Qwen）
  - Kimi（月之暗面）
  - 智谱 GLM
  - 硅基流动（SiliconFlow）
  - OpenAI
  - 本地 Ollama

## 📋 运行环境

- **操作系统**：Windows 10 / 11
- **Python**：3.8 及以上版本（需包含 `tkinter`，官方安装包默认自带）
- **办公软件**：Microsoft Word 或 WPS 文字

## 🚀 快速开始

### 1. 获取代码

```bash
git clone https://github.com/rhodadillard171992tab-cell/novel-copilot.git
cd novel-copilot
```

或直接在 GitHub 页面点击 **Code → Download ZIP** 下载并解压。

### 2. 启动程序

双击运行 **`启动.bat`**（首次运行会自动检测并安装 `requirements.txt` 中的依赖）。

也可以手动在终端安装并运行：

```bash
pip install -r requirements.txt
python app.py
```

### 3. 配置模型

首次启动会自动弹出设置窗口：
1. 在「快速预设」中选择你要使用的模型平台（或手动填写 `API 地址` 和 `模型名`）。
2. 填入你的 **API Key**（本地 Ollama 可留空）。
3. 点击「测试连接」确认可用后，点击「保存」即可开始在 Word 中写作。

## ⌨️ 操作与快捷键

| 按钮 / 快捷键 | 功能说明 |
|---|---|
| `⤵ 插入到光标处` / `Ctrl + Enter` | 将侧边栏当前文本写入 Word 光标位置 |
| `↻ 换一个` / `F5` | 立即忽略防抖，重新生成一段续写 |
| `◀` / `▶` | 浏览最近 30 条历史生成记录 |
| `⏸ 暂停自动` | 暂停/恢复自动定时续写（不影响手动生成） |
| `■ 停止` | 中断当前正在流式生成的内容 |
| `⇆` | 切换侧边栏停靠在屏幕左侧或右侧 |
| `📌` | 开启/取消窗口始终置顶 |

## 📁 项目结构

```text
novel-copilot/
├── app.py                # 侧边栏主界面、定时调度与设置弹窗
├── word_bridge.py        # Word / WPS COM 通信（读取上下文与光标插入）
├── llm.py                # Prompt 构建与 OpenAI 兼容流式请求
├── 启动.bat              # Windows 一键安装依赖并后台启动脚本
├── requirements.txt      # Python 依赖（pywin32, requests）
├── config.example.json   # 配置文件模板
├── .gitignore            # 忽略本地 config.json（含 Key）与日志
├── LICENSE               # MIT 开源协议
└── README.md             # 说明文档
```

## 🔒 隐私与安全说明

- 你的 API Key、作品设定及配置均保存在本地 `config.json` 中（首次保存设置时自动生成），已通过 `.gitignore` 排除，**不会**被提交到 Git 仓库。
- 调用异常日志会记录在本地 `error.log` 中，同样已被 `.gitignore` 排除。
