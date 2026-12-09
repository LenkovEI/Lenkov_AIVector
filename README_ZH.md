# Lenkov_AIVector - 适用于 CorelDRAW 的本地 AI 矢量图与中心线工程图生成器

**[English Documentation (README.md)](README.md)** | **[Русская документация (README_RU.md)](README_RU.md)**

**Lenkov_AIVector (v1.1.0)** 是一款免费开源的 **CorelDRAW (2020–2026)** VBA 宏插件。它集成了本地 **Ollama**（提示词翻译与优化）和 **ComfyUI**（**Flux.1 / Flux.2 + LoRA**），可直接在 CorelDRAW 文档中生成印刷级 CMYK 矢量插画、平面图标以及适用于激光切割和 CNC 雕刻的单线条中心线路径。

---

## 核心功能

* **100% 本地运行，保护隐私：** 完全基于本地显卡（推荐 NVIDIA RTX >= 11.5 GB 显存）通过 ComfyUI 和 Ollama 运行，无需云端订阅或 API 费用。
* **非阻塞浮动界面：** 非模态 VBA 窗口允许您在后台生成矢量图的同时继续在 CorelDRAW 中正常编辑。
* **三种矢量化引擎：**
  * **彩色矢量（4–64 色）：** 自适应 MEDIANCUT 调色板量化 + VTracer 样条描摹，生成干净的图标、贴纸和多层矢量插画。
  * **黑白剪影 / 镂空模板（2 色）：** 高对比度二值矢量化，自动清除白色背景，适合刻字机切割。
  * **中心线追踪（激光 / CNC / 雕刻）：** 采用 AutoTrace (--centerline) 与线条桥接算法，生成无双层轮廓的**单条中心线曲线**（无填充，0.5 mm 或 0.1 mm 轮廓线）。
* **支持 Flux.2 与 Flux.1 + LoRA：** 切换中心线模式时自动切换模型与工作流。
* **匹配所选对象风格与尺寸：** 在页面上选中任意矢量或位图对象，生成的矢量图将自动继承其尺寸比例、画面密度和调色板色彩分布。
* **印刷级色彩管理：** 导入时一键转换为 **CMYK** 或 **RGB** 色彩空间。
* **多语言界面（中文 / EN / RU）与内置可滚动手册：** 支持在 **简体中文**、**English** 和 **Русский** 之间即时切换，内置可滚动用户指南（**? 帮助**）及 GitHub 新版本自动检查提醒。

---

## 界面截图与功能演示

| 主生成选项卡（Generate） | 设置选项卡与用户指南（? 帮助） |
| :---: | :---: |
| ![生成选项卡](assets/ui_generate_en.png) | ![设置与用户指南](assets/ui_settings_en.png) |

| 1. 中心线追踪（激光 / CNC / 雕刻） | 2. 多色矢量插画（VTracer，16 色） |
| :---: | :---: |
| ![中心线追踪演示](assets/demo_centerline.png) | ![多色矢量演示](assets/demo_color_vector.png) |

| 3. 黑白剪影 / 镂空模板（2 色） | 4. 参考对象风格与调色板匹配 |
| :---: | :---: |
| ![黑白剪影演示](assets/demo_bw_stencil.png) | ![风格与尺寸匹配演示](assets/demo_style_match.png) |

---

## 系统要求

1. **操作系统：** Windows 10 / 11（64位）。
2. **CorelDRAW Graphics Suite**（2020–2026，64位），需启用 VBA 宏组件。
3. **显卡硬件：** 独立 **NVIDIA 显卡**，显存 **>= 11.5 GB VRAM**。
4. **存储空间：** 高速 **SSD 固态硬盘**至少 **35 GB** 可用空间。

---

## 快速安装（通过 Install.gms 安装向导）

1. 前往 [Releases](https://github.com) 页面下载最新压缩包 **Lenkov_AIVector_v1.1.0.zip** 并解压到本地文件夹。
2. 启动 **CorelDRAW**，将解压文件夹中的 **Install.gms** 直接拖拽到 CorelDRAW 工作区窗口中。
3. 打开 **工具 -> 脚本 -> 脚本管理器**（Alt + Shift + F11），展开 **Global Macros -> Install -> ThisMacroStorage**，双击运行 **StartInstaller**。
4. 选择目标 **SSD 磁盘**（或指定已安装的 **Ollama** 和 **ComfyUI** 目录），点击 **继续**。

---

## 作者与许可证

* **作者：** Evgeny Igorevich Lenkov（Леньков Евгений Игоревич）
* **联系邮箱：** [8011366@gmail.com](mailto:8011366@gmail.com)
* **开源协议：** [MIT License](LICENSE)
