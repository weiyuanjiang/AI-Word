<div align="center">

<img src="docs/assets/logo.png" alt="AI-Word" width="96" height="96" />

# AI-Word

**像用 Cursor 写代码一样写 Word —— 实时看见每一处修改、按块确认应用、与 Microsoft Word 接近 100% 一致**

**简体中文** · [**English**](README.en.md)

[![Version](https://img.shields.io/badge/Version-v0.7.0-4F46E5?style=flat-square)](https://github.com/weiyuanjiang/AI-Word/releases)
[![License](https://img.shields.io/badge/License-MIT-059669?style=flat-square)](LICENSE)
[![Pure Rust](https://img.shields.io/badge/Pure_Rust_%2B_WASM-19.9_MB_极速轻量-0F766E?style=flat-square)](#纯-rust-轻量化极速内核)
[![Word Parity](https://img.shields.io/badge/Microsoft_Word-接近_100%25_格式一致_%7C_18_语种-1D4ED8?style=flat-square)](#2-与-microsoft-word-接近-100-完全一致)
[![Models](https://img.shields.io/badge/AI_Models-Claude_%7C_DeepSeek_%7C_OpenAI_%7C_Gemini_%7C_Kimi-7C3AED?style=flat-square)](#5-历史模版一键训练与多厂商模型秒切)

</div>

![AI-Word 主界面全景：AI 自动生成《AI-Word 项目设计说明书》](docs/assets/shot-01-hero-workspace.png)

---

## 核心优势

| 对比维度 | 其他 AI 处理 Word 工具 | **AI-Word** |
| :--- | :--- | :--- |
| **修改与审阅方式** | 每次只能重新给出一份完整的新 Word 文件，改了哪里全靠**人工肉眼逐段比对** | **直接在文档原地高亮修改区块**，一键切换「修改前 ↔ 修改后」对比，按块点击接受或拒绝 |
| **Word 兼容与还原度** | 多为 Markdown 硬转，常见刺眼蓝标题、丢页眉页脚、表格与排版失真 | **原生 Word 结构直写**，保留标准 Word 经典 UI，生成文件在 Microsoft Word 中打开**接近 100% 完全一致** |
| **多步回滚与重应用** | 改坏只能重来，撤回后后续改动丢失 | **每步自动生成「还原到此」节点**，全工程任意状态自由切换，撤回后仍可一键重新应用最新修改 |
| **软件体积与运行速度** | 传统桌面壳通常 **100 MB+**，启动慢、占用高 | **纯 Rust + WebAssembly 重构**，单文件仅 **`19.9 MB`**（压缩包仅 `9.5 MB`，体积缩减 **82%**），双击秒开、极速流畅 |

---

## 功能实录展示

### 1. 实时看见修改位置，按块对比与一键应用

告别“下载新文件 → 人工找不同”。让 AI 根据项目内容直接起草或修改《AI-Word 项目设计说明书》，所有新增与改动都会在页面上以柔和底纹实时标出，点击 `⇄` 原地对比原样，点击 `✓ 接受` 立即定稿：

![实时生成《AI-Word 项目设计说明书》并按块审阅应用](docs/assets/demo-01-live-edit-and-review.gif)

---

### 2. 与 Microsoft Word 接近 100% 完全一致（内置 18 种官方语种）

左侧保持标准 Microsoft Word 经典功能区与快捷键习惯，并支持**简中、繁中、英、日、韩、法、德、西、葡、俄、阿拉伯语（原生 RTL 镜像）等 18 种官方 Word 界面语种**实时切换；下图为 AI-Word 生成的《AI-Word 项目设计说明书.docx》在 **AI-Word 内部渲染** 与 **本机 Microsoft Word 原生打开** 的实测同屏对比 —— 富页眉徽标、书籍点线目录、字距换行、学术三线表、原生组合流程图与双栏页脚完全一致：

![AI-Word 与 Microsoft Word 打开同一份设计说明书实测对比](docs/assets/shot-02-word-parity-compare.png)

---

### 3. 多步「还原到此」：工程任意状态自由来回切换

每次 AI 处理完毕自动锁定状态节点。无论修改了多少步，都可以随时退回任意历史步骤；即便点击了「拒绝」或按 `Ctrl+Z` 撤回了改动，也能随时点击最新的 **「还原到此」** 将后续修改一键重新应用回来：

![多步状态节点回退与撤回后一键重新应用](docs/assets/demo-02-checkpoint-restore.gif)

---

### 4. 原生可编辑流程图与数据图表

支持直接在文档内绘制紧凑的 **Word 原生形状组合流程图/架构图** 与 **Office 原生数据图表**（导出 `.docx` 后在 Microsoft Word 中同样可直接双击编辑文字与数据），并支持粘贴截图与 AI 生图混排：

![插入纯 Rust 轻量化体积与内存对比原生图表](docs/assets/demo-03-diagram-and-chart.gif)

---

### 5. 历史模版一键训练与多厂商模型秒切

- **历史 Word 模版训练**：导入任意历史 `.docx` 或从当前文档一键提取版式、页眉 Logo、标题层级与表格规范，命名为专属系统模版，后续生成高度一致。
- **两级模型分类选择**：支持 Claude、DeepSeek、OpenAI、Gemini、Kimi 等全部主流 API，「先选厂商 → 再选模型」清晰直观。

![两级厂商模型切换与历史文档模版训练](docs/assets/demo-04-template-and-models.gif)

---

## 纯 Rust 轻量化极速内核

基于 **Rust (Win32 + WebView2 + Tokio 流式网关) + WebAssembly** 全量重构，彻底移除臃肿运行时：

- **`19.9 MB` 单文件便携包**（ZIP 压缩包仅 `9.5 MB`）：相比旧版 `108.0 MB` 架构体积直降 **82%**，无需安装环境，双击即用。
- **`~64 MB` 极低常驻内存**：毫秒级冷启动，内置 DirectWrite 系统字体直连与 Rust Myers 高速词级 Diff。

```mermaid
flowchart LR
  A["多模型流式网关<br/>(Rust Tokio / Reqwest)"] <--> B["24 项原生 Word 工具<br/>(块级审阅 / 状态时光机)"]
  B <--> C["WASM 高速算法核<br/>(词级 Diff / 排版守卫)"]
  B --> D["标准 OOXML 引擎<br/>(与 Microsoft Word ~100% 一致)"]
```

---

## 快速开始与常用快捷键

```powershell
npm install          # 安装前端构建依赖
npm start            # 启动纯 Rust 原生桌面端
npm run dist         # 打包单文件便携版 (release/AI-Word-0.7.0-x64.exe)
```

| 快捷键 | 功能 |
| :--- | :--- |
| `Alt + L` | 展开 / 收起右侧 AI 助手 |
| `Alt + K` | 选中文本行内极简 AI 改写 |
| `Alt + Shift + Enter` / `Backspace` | 一键全部接受 / 全部撤回待确认修改 |
| `/`（输入框内） | 唤起排版技能与已训练系统模版库 |
| `Ctrl + V`（输入框内） | 直接粘贴截图或图片发送给 AI |
