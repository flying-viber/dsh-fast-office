# dsh-fast-office

面向 [DeepSeek Harness (DSH)](https://github.com/deepseek-ai/dsh) 的**一体化全离线极速 Office 文档插件**，支持 **Word、Excel、PowerPoint、Markdown、Draw.io 与 PDF** 全格式**秒级预览**与**一键在线编辑保存**。

所有运行引擎均已离线内置打包，安装时**无需下载任何额外依赖包**，运行时**零外网请求**，文档数据全程留在本机/内网。

---

## 核心亮点

- **全格式秒级极速预览**：
  - **Word (`.docx`) / Excel (`.xlsx`)**：客户端原生轻量解析渲染，约 **100~300 ms** 首屏直出，告别长达数十秒的文档转换等待。
  - **PowerPoint (`.pptx`)**：服务端按需流式提取幻灯片 XML 与媒体，秒级翻页预览。
  - **Draw.io (`.drawio` / `.dio`)**：内置离线 Draw.io 画布，**毫秒级渲染**矢量流程图。
  - **Markdown (`.md` / `.markdown`)**：内置 GFM 渲染器与可点击目录大纲，支持工作区相对路径图片加载。
  - **PDF (`.pdf`)**：同源内联直出，无需格式转换。
- **一键切换在线编辑，实时保存回写**：
  - **Word / Excel / PPT 编辑**：后台智能预热与预挂载内嵌 OnlyOffice 静态编辑引擎（含 `x2t.wasm` 原生压缩与流式编译、缺失字体零 404 回退），点击「编辑」即可在 **3 秒内（预热后 ~150 ms）** 进入完整编辑界面，支持 `Ctrl/Cmd+S` 保存、防抖自动保存与原文件无损写回。
  - **Draw.io 编辑**：点击「编辑图表」直接进入完整离线 Draw.io 编辑器（含全套常用图形库），支持拖拽修改、保存回写及导出 PNG / SVG / XML。
  - **Markdown 编辑**：点击「编辑文档」进入左右分栏实时编辑（源码 + 实时预览 + 格式化工具栏 + Tab 缩进），支持 `Ctrl/Cmd+S` 保存与导出 HTML / Markdown。
- **100% 离线完整集成**：
  - `package.json` **零运行时 npm 依赖**，客户端单包（`< 1 MiB`）+ 内置预压缩 OnlyOffice SDK + 内置离线 Draw.io 引擎，纯内网环境开箱即用。
- **双入口无缝兼容**：
  - 同时兼容 DSH 原生右侧文档预览、`dsh-better-sidebar` 以及 `dsh-workbench-hub` 工作台（支持无活跃会话工作空间编辑）。

---

## 效果截图

### Word 文档在线编辑（`.docx`）
![Word 在线编辑](docs/images/word-edit.png)

### Excel 表格秒级预览（`.xlsx`）
![Excel 秒级预览](docs/images/excel-preview.png)

### PowerPoint 演示文稿秒级预览（`.pptx`）
![PPT 秒级预览](docs/images/ppt-preview.png)

### Draw.io 流程图离线编辑（`.drawio`）
![Draw.io 离线编辑](docs/images/drawio-edit.png)

### Markdown 文档预览与分栏编辑（`.md`）
![Markdown 预览与编辑](docs/images/markdown-preview.png)

---

## 支持格式一览

| 类型 | 支持后缀 | 预览能力 | 编辑与回写 |
| :--- | :--- | :--- | :--- |
| **Word** | `.docx` `.doc` `.odt` `.rtf` | 秒级极速预览 | `.docx` 原位编辑保存；其余支持编辑后导出 |
| **Excel** | `.xlsx` `.xls` `.ods` `.csv` | 秒级极速预览（多工作表） | `.xlsx` 原位编辑保存；其余支持编辑后导出 |
| **PowerPoint** | `.pptx` `.ppt` `.odp` | 服务端流式秒级预览 | `.pptx` 原位编辑保存；其余支持编辑后导出 |
| **Draw.io** | `.drawio` `.dio` | 离线矢量画布预览 | 完整离线编辑器修改、保存与导出 PNG/SVG/XML |
| **Markdown** | `.md` `.markdown` | GFM 极速渲染 + 目录大纲 | 分栏实时编辑、工具栏、保存与导出 HTML |
| **PDF** | `.pdf` | 浏览器原生内联直出 | 只读预览 / 下载 |

---

## 安装方式

### 方式一：通过 GitHub Release 离线包安装（推荐）

```bash
dsh plugin --profile web add https://github.com/flying-viber/dsh-fast-office/releases/download/v1.0.0/dsh-fast-office-1.0.0.tgz
```

### 方式二：通过 GitHub 仓库安装

```bash
dsh plugin --profile web add github:flying-viber/dsh-fast-office
```

安装完成后重启 DSH，点击文件树或工作台中的任意 Office / Markdown / Draw.io / PDF 文件即可使用。

---

## 本地开发与构建

```bash
npm install
npm run build
npm run test:client
```

---

## 致谢与许可证

- 本项目基于 [dake6767/dsh-onlyoffice](https://github.com/dake6767/dsh-onlyoffice) 进行深度性能优化与多格式离线扩展，内嵌 [onlyoffice-web-comp](https://github.com/electroluxcode/onlyoffice-web-comp) 与离线 Draw.io 运行时，完整第三方声明见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
- 许可证：GNU Affero General Public License v3.0（[LICENSE](LICENSE)）。
