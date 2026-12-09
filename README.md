# Lenkov_AIVector — Local AI Vector & CAD Centerline Generator for CorelDRAW

**[Русская документация (README_RU.md)](README_RU.md)** | **[&#33521;&#25991;&#25991;&#26723; (README_ZH.md)](README_ZH.md)**

**Lenkov_AIVector (v1.1.0)** is a free, open-source VBA macro plugin for **CorelDRAW (2020–2026)** that integrates local **Ollama** (prompt translation & optimization) and **ComfyUI** (**Flux.1 / Flux.2 + LoRA**) to generate production-ready vector graphics, print-ready CMYK illustrations, and single-line CAD/laser engraving paths directly inside your document.

---

## ✨ Key Features

* **100% Local & Private:** Runs entirely on your local GPU (NVIDIA RTX with >= 11.5 GB VRAM recommended) via ComfyUI and Ollama — no cloud subscriptions or API fees.
* **Non-Blocking Floating UI:** Modeless VBA window allows you to keep working in CorelDRAW while vectors generate in the background.
* **Three Vectorization Engines:**
  * **Color Vector (4–64 Colors):** Adaptive `MEDIANCUT` palette quantization + `VTracer` spline tracing for clean icons, stickers, and multi-layered illustrations.
  * **B&W Stencil / Silhouette (2 Colors):** High-contrast binary vectorization with automatic white background removal for plotter cutting.
  * **Centerline Trace (Laser / CNC / Engraving):** Uses `AutoTrace (--centerline)` + morphological line bridging to generate **single-stroke centerline curves** (`fill="none"`, `0.5 mm` or `0.1 mm` outline) without double contours.
* **Flux.1 + LoRA & Flux.2 Support:** Automatically switches workflows depending on the selected model (`flux1-schnell-Q5_K_S.gguf` + `lineart_flux.safetensors` for centerline; `flux-2-klein-9b-Q5_K_M.gguf` / `fp8.gguf` for color illustrations) and injects LoRA trigger words.
* **Reference Style & Size Matching:** Select any existing vector or bitmap in CorelDRAW to inherit its exact dimensions, layout density, and color palette proportions.
* **Print-Ready Color Management:** Instant conversion to **CMYK** or **RGB** upon import.
* **Multilingual UI (EN / RU / ZH) & Scrollable Guide:** Built-in **English**, **Russian**, and **Simplified Chinese** interface switcher with an integrated scrollable User Guide (`? Help`) and automatic GitHub release update notifications.

---

## 📸 Screenshots & Capabilities Showcase

### User Interface & Built-in Scrollable Guide

| Main Generation Tab | Settings Tab & User Guide (`? Help`) |
| :---: | :---: |
| ![Generate Tab](assets/ui_generate_en.png) | ![Settings & Quick Guide](assets/ui_settings_en.png) |

---

### Vectorization Modes & Style Transfer in CorelDRAW

| 1. Centerline Trace (Laser / CNC / Engraving) | 2. Multi-Color Vector Illustration (VTracer) |
| :---: | :---: |
| ![Centerline Trace Demo](assets/demo_centerline.png) | ![Multi-Color Vector Demo](assets/demo_color_vector.png) |
| *Single-stroke centerline paths (`fill="none"`, `0.5 mm` outline) with visible Bézier nodes along the axis.* | *16-color adaptive `MEDIANCUT` quantization + `VTracer` spline paths ready for CMYK printing.* |

| 3. B&W Stencil / Silhouette (2 Colors) | 4. Reference Style & Palette Matching |
| :---: | :---: |
| ![Binary Stencil Demo](assets/demo_bw_stencil.png) | ![Style & Size Matching Demo](assets/demo_style_match.png) |
| *High-contrast binary vectorization with automatic white background removal for plotter cutting.* | *Inherits exact color proportions and dimensions from a selected reference object (3 variants).* |

---

## 💻 System Requirements

1. **OS:** Windows 10 / 11 (64-bit).
2. **CorelDRAW Graphics Suite** (2020–2026, 64-bit) with Visual Basic for Applications (VBA) enabled.
3. **Hardware:** Discrete **NVIDIA GPU** with **>= 11.5 GB VRAM** (RTX 3060 12 GB / RTX 4070 or higher recommended).
4. **Storage:** **>= 35 GB** free space on a fast **SSD** drive.

---

## 🚀 Quick Installation (Automated Installer)

1. Download the latest release archive **`Lenkov_AIVector_v1.1.0.zip`** from the [Releases](https://github.com) page and extract it.
2. Launch **CorelDRAW** and drag-and-drop **`Install.gms`** from the extracted folder directly into the CorelDRAW workspace window.
3. Open **Tools → Scripts → Scripts Manager** (`Alt + Shift + F11`), expand **Global Macros → Install → ThisMacroStorage**, and double-click **`StartInstaller`**.
4. Choose your target **SSD drive** (or existing **Ollama** and **ComfyUI** folders) and click **Continue**.
5. The installer will automatically deploy **`Lenkov_AIVector.gms`**, custom nodes (`ComfyUI-GGUF`, `ComfyUI-ToSVG`), workflows, AI models, and add the **Lenkov AI Vector** button with its icon to the **Standard** toolbar.

---

## 📂 Repository Structure

```text
Lenkov_AIVector/
├── README.md                          # English documentation
├── README_RU.md                       # Russian documentation
├── README_ZH.md                       # Simplified Chinese documentation
├── LICENSE                            # MIT License
├── .gitignore                         # Git ignore rules
├── install_comfy_node.bat             # Standalone ComfyUI node & dependencies installer
│
├── assets/                            # UI screenshots, demo renders & toolbar .ico icon
├── release/
│   ├── Install.gms                    # Automated GUI installer macro for CorelDRAW
│   └── Lenkov_AIVector.gms            # Compiled CorelDRAW generator macro (v1.1.0)
├── src/                               # Open VBA source modules & forms (.bas, .frm)
├── comfyui_node/
│   └── ComfyUI-ToSVG/                 # Custom ComfyUI node (VTracer + AutoTrace Centerline)
└── workflows/                         # ComfyUI API workflow templates (Flux.2 & Flux.1 + LoRA)
```

---

## 👤 Author & License

* **Author:** Evgeny Igorevich Lenkov (Леньков Евгений Игоревич)
* **Contact:** [8011366@gmail.com](mailto:8011366@gmail.com)
* **License:** [MIT License](LICENSE)
