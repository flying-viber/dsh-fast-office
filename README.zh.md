# dsh-fast-office

[English](README.md) | 中文

面向 [DeepSeek Harness (DSH)](https://github.com/deepseek-ai/dsh) 的**极速 Office 预览与编辑插件**，基于 [dake6767/dsh-onlyoffice](https://github.com/dake6767/dsh-onlyoffice) 深度优化，专注解决大文档打开慢、PPT 加载耗时数十秒、编辑后无法直观保存以及纯内网离线不可用等痛点。

## 核心特性

- **< 1 秒极速默认预览**：打开 `.docx` / `.xlsx` / `.xls` / `.csv` / `.pptx` 默认走纯前端轻量预览引擎（`docx-preview` + SheetJS + 自研 OOXML 幻灯片渲染器），无需等待 `x2t.wasm` 与 OnlyOffice `iframe` 启动。
- **按需无缝切入 OnlyOffice 完整编辑**：点击顶部工具栏 **「编辑文档」** 即可切换至完整 OnlyOffice 编辑器；浏览预览期间会在浏览器空闲时（`requestIdleCallback`）静默预热当前文档类型的压缩 SDK 缓存，不占额外内存，切入编辑更快。
- **开箱即用自动保存 + 多入口保存**：
  - 默认启用自动保存（`autoSave: true`，编辑停顿 1.5 秒自动原子写回原文件）。
  - 工具栏提供显式 **「保存」** 按钮与实时状态徽标（`未保存` / `保存中…` / `已保存`），同时支持 `Ctrl/Cmd+S` 与 OnlyOffice 左上角保存图标。
  - 点击 **「返回预览」** 时自动 flush 保存并即时刷新预览画面。
- **随包内置精简离线 SDK + 零 CPU Gzip 流式传输**：
  - 内置精简版 OnlyOffice 9.4.0-develop 静态 SDK（`sdk/9.4.0-develop/`，含中英文语言包与核心字体，预压缩为 `.gz`）。
  - 彻底拦截 `preload.html` 避免跨编辑器 50 MB+ 抢占连接。
  - 默认优先走本地离线 SDK，缺失冷门资源秒返 404 不卡外网；如需回源可在配置中设置 `allowUpstreamFallback: true`。
- **独立路由与 ID，可与原版共存**：插件 ID `fast-office`，路由前缀 `/dsh-fast-office`。

## 安装

### 通过 dsh-market（推荐）

在 DeepSeek Harness 中打开 **插件市场**，搜索 `dsh-fast-office` 点击安装并启用。

### 命令行安装

```sh
dsh plugin --profile web add dsh-fast-office
```

## 插件配置（可选）

在 `cordis.patch.yml` 中可按需覆写以下配置：

```yaml
- id: fast-office
  name: dsh-fast-office
  config:
    autoSave: true                # 默认 true：停顿 1.5s 自动写回原文件
    saveEnabled: true             # 默认 true：允许写回工作区文件
    allowUpstreamFallback: false  # 内置离线 SDK 存在时默认 false（缺失秒返 404）；设为 true 允许回源下载
```

## 本地开发与构建

```sh
npm install
npm run pack:sdk   # 从 onlyoffice-web-comp 源目录抽取并预压缩精简离线 SDK（可选）
npm run build      # 构建压缩版 lib/client.js 与 host 模块
npm test           # 运行全部单元测试
```

## 致谢与开源协议

- 本项目基于 [dake6767/dsh-onlyoffice](https://github.com/dake6767/dsh-onlyoffice) 进行深度二次优化，并沿用其内嵌的 [onlyoffice-web-comp](https://github.com/electroluxcode/onlyoffice-web-comp) 静态组件。
- 遵循 **AGPL-3.0-only** 开源协议，详见 [LICENSE](LICENSE) 与 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
