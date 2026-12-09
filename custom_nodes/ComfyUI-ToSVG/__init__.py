import os
import re
import tempfile
import numpy as np
from PIL import Image, ImageFilter
import folder_paths
import vtracer

try:
    from autotrace import Bitmap as AutoTraceBitmap, VectorFormat
    HAS_PYAUTOTRACE = True
except ImportError:
    HAS_PYAUTOTRACE = False

try:
    from scipy.ndimage import binary_closing
    HAS_SCIPY = True
except ImportError:
    HAS_SCIPY = False

try:
    from skimage.morphology import skeletonize
    from skimage.measure import approximate_polygon
    HAS_SKIMAGE = True
except ImportError:
    HAS_SKIMAGE = False


def sanitize_centerline_svg(svg_path):
    """Очищает SVG после AutoTrace: удаляет белый фон и жёстко ставит fill='none' stroke='#000000'."""
    with open(svg_path, "r", encoding="utf-8", errors="ignore") as f:
        text = f.read()

    text = re.sub(
        r'<path[^>]*?(?:fill|stroke)\s*[:=]\s*["\']?#(?:ffffff|fff|fefefe)["\']?[^>]*?/?>',
        '',
        text,
        flags=re.IGNORECASE
    )

    def fix_path_tag(match):
        tag = match.group(0)
        d_match = re.search(r'\bd\s*=\s*"([^"]+)"', tag)
        if not d_match:
            return ""
        d_val = d_match.group(1)
        return (
            f'<path d="{d_val}" fill="none" stroke="#000000" '
            f'stroke-width="1" stroke-linecap="round" stroke-linejoin="round" />'
        )

    text = re.sub(r'<path\b[^>]*?>', fix_path_tag, text, flags=re.IGNORECASE | re.DOTALL)

    with open(svg_path, "w", encoding="utf-8") as f:
        f.write(text)


def prepare_continuous_line_mask(img):
    """Подготавливает растр для осевой трассировки: утолщает тонкие штрихи и склеивает разрывы."""
    gray = img.convert("L")
    blurred = gray.filter(ImageFilter.GaussianBlur(radius=1.1))
    arr = np.array(blurred)
    line_mask = arr < 225

    if HAS_SCIPY:
        struct = np.ones((5, 5), dtype=bool)
        line_mask = binary_closing(line_mask, structure=struct)

    return np.where(line_mask, 0, 255).astype(np.uint8)


def trace_centerline_skimage(bw_array, svg_path, error_threshold=1.5):
    binary = bw_array < 128
    skel = skeletonize(binary)
    h, w = skel.shape
    visited = np.zeros_like(skel, dtype=bool)
    paths = []

    neighbors = [
        (-1, -1), (-1, 0), (-1, 1),
        (0, -1),           (0, 1),
        (1, -1),  (1, 0),  (1, 1)
    ]

    deg = np.zeros((h, w), dtype=int)
    ys, xs = np.where(skel)
    for y, x in zip(ys, xs):
        c = 0
        for dy, dx in neighbors:
            ny, nx = y + dy, x + dx
            if 0 <= ny < h and 0 <= nx < w and skel[ny, nx]:
                c += 1
        deg[y, x] = c

    start_pts = [(y, x) for y, x in zip(ys, xs) if deg[y, x] != 2]
    all_pts = start_pts + [(y, x) for y, x in zip(ys, xs) if deg[y, x] == 2]

    for sy, sx in all_pts:
        if visited[sy, sx]:
            continue
        chain = [(sx, sy)]
        visited[sy, sx] = True
        cy, cx = sy, sx
        while True:
            next_pt = None
            for dy, dx in neighbors:
                ny, nx = cy + dy, cx + dx
                if 0 <= ny < h and 0 <= nx < w and skel[ny, nx] and not visited[ny, nx]:
                    next_pt = (ny, nx)
                    break
            if next_pt is None:
                break
            cy, cx = next_pt
            visited[cy, cx] = True
            chain.append((cx, cy))
            if deg[cy, cx] != 2:
                break

        if len(chain) >= 4:
            pts = np.array(chain, dtype=float)
            approx = approximate_polygon(pts, tolerance=max(0.6, float(error_threshold)))
            if len(approx) >= 2:
                d_str = f"M {approx[0][0]:.2f},{approx[0][1]:.2f} " + " ".join(
                    f"L {p[0]:.2f},{p[1]:.2f}" for p in approx[1:]
                )
                paths.append(d_str)

    svg_lines = [
        f'<svg xmlns="http://w3.org" width="{w}" height="{h}" viewBox="0 0 {w} {h}">'
    ]
    for d in paths:
        svg_lines.append(
            f'  <path d="{d}" fill="none" stroke="#000000" stroke-width="1" stroke-linecap="round" stroke-linejoin="round" />'
        )
    svg_lines.append("</svg>")

    with open(svg_path, "w", encoding="utf-8") as f:
        f.write("\n".join(svg_lines))


class ImageToSVGFile:
    @classmethod
    def INPUT_TYPES(cls):
        return {
            "required": {
                "images": ("IMAGE",),
                "filename_prefix": ("STRING", {"default": "CorelVector"}),
                "trace_engine": (["vtracer", "autotrace_centerline"], {"default": "vtracer"}),
                "colormode": (["color", "binary"], {"default": "color"}),
                "hierarchical": (["stacked", "cutout"], {"default": "stacked"}),
                "color_precision": ("INT", {"default": 6, "min": 1, "max": 8}),
                "filter_speckle": ("INT", {"default": 4, "min": 0, "max": 128}),
                "corner_threshold": ("INT", {"default": 60, "min": 0, "max": 180}),
                "error_threshold": ("FLOAT", {"default": 1.5, "min": 0.2, "max": 10.0, "step": 0.1}),
                "length_threshold": ("FLOAT", {"default": 4.0, "min": 3.5, "max": 10.0, "step": 0.5}),
                "splice_threshold": ("INT", {"default": 45, "min": 0, "max": 180}),
            }
        }

    RETURN_TYPES = ()
    FUNCTION = "convert_to_svg"
    OUTPUT_NODE = True
    CATEGORY = "image/vector"

    def convert_to_svg(self, images, filename_prefix, trace_engine, colormode, hierarchical, color_precision,
                       filter_speckle, corner_threshold, error_threshold, length_threshold, splice_threshold):
        output_dir = folder_paths.get_output_directory()
        full_output_folder, filename, counter, subfolder, filename_prefix = folder_paths.get_save_image_path(
            filename_prefix, output_dir, images.shape, images.shape
        )
        results = []
        for idx, image in enumerate(images):
            i = 255.0 * image.cpu().numpy()
            img = Image.fromarray(np.clip(i, 0, 255).astype(np.uint8))

            svg_filename = f"{filename}_{counter:05}_.svg"
            svg_full_path = os.path.join(full_output_folder, svg_filename)

            # Сохраняем исходный растр для визуального контроля качества генерации Flux
            preview_png_path = os.path.join(full_output_folder, f"{filename}_{counter:05}_raw.png")
            img.save(preview_png_path)

            if trace_engine == "autotrace_centerline":
                bw_arr = prepare_continuous_line_mask(img)

                if HAS_PYAUTOTRACE:
                    try:
                        rgb_arr = np.stack([bw_arr, bw_arr, bw_arr], axis=-1)
                        bm = AutoTraceBitmap(rgb_arr)
                        vec = bm.trace(
                            centerline=True,
                            color_count=2,
                            corner_threshold=float(corner_threshold),
                            despeckle_level=min(20, max(2, int(filter_speckle))),
                            error_threshold=float(error_threshold),
                            filter_iterations=4,
                            line_reversion_threshold=0.05,
                            line_threshold=0.5,
                        )
                        try:
                            vec.save(svg_full_path, VectorFormat.SVG)
                        except TypeError:
                            vec.save(svg_full_path)
                        sanitize_centerline_svg(svg_full_path)
                    except Exception:
                        if HAS_SKIMAGE:
                            trace_centerline_skimage(bw_arr, svg_full_path, error_threshold)
                        else:
                            raise
                elif HAS_SKIMAGE:
                    trace_centerline_skimage(bw_arr, svg_full_path, error_threshold)
                else:
                    raise RuntimeError("Установите pyautotrace или scikit-image для центральной трассировки!")
            else:
                # Переводим color_precision (1..7) в точное число адаптивных цветов палитры
                palette_map = {1: 2, 2: 4, 3: 8, 4: 16, 5: 32, 6: 48, 7: 64}
                target_colors = palette_map.get(color_precision, 16)

                # Адаптивное квантование с сохранением ключевых акцентов и контраста
                quant_img = img.quantize(colors=target_colors, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE).convert("RGB")

                with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp_png:
                    tmp_png_path = tmp_png.name
                    quant_img.save(tmp_png_path)

                vtracer.convert_image_to_svg_py(
                    tmp_png_path,
                    svg_full_path,
                    colormode=colormode,
                    hierarchical=hierarchical,
                    mode="spline",
                    filter_speckle=filter_speckle,
                    color_precision=6,
                    layer_difference=4,
                    corner_threshold=corner_threshold,
                    length_threshold=length_threshold,
                    max_iterations=10,
                    splice_threshold=splice_threshold,
                    path_precision=3
                )
                os.remove(tmp_png_path)

            results.append({"filename": svg_filename, "subfolder": subfolder, "type": "output"})
            counter += 1

        return {"ui": {"images": results}}


NODE_CLASS_MAPPINGS = {"ImageToSVGFile": ImageToSVGFile}
NODE_DISPLAY_NAME_MAPPINGS = {"ImageToSVGFile": "Convert Image to SVG (VTracer + Centerline)"}
