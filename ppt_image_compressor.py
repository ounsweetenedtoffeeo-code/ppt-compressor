"""Portable Windows PPTX source and image-based presentation compressor."""

from __future__ import annotations

import argparse
from copy import copy
from dataclasses import dataclass
from io import BytesIO
import os
from pathlib import Path
import posixpath
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import xml.etree.ElementTree as ET
import zipfile

from PIL import Image


MODES = {
    "lossless": ("严格无损", None, None),
    "native_high": ("高清压缩", 2400, 65),
    "native_extreme": ("极限压缩", 1280, 40),
    "native_ultra": ("超级极限压缩", 960, 28),
    "image_only": ("仅转图片 PPT（PNG）", 3840, None),
    "light": ("轻度压缩", 2560, 90),
    "normal": ("标准压缩", 1920, 85),
    "extreme": ("极限压缩", 1600, 75),
}
NATIVE_MODES = ("lossless", "native_high", "native_extreme", "native_ultra")
IMAGE_MODES = ("image_only", "light", "normal", "extreme")
NATIVE_SETTINGS = {
    "native_high": {"edge": 2400, "jpeg_quality": 65, "alpha_palette": False, "wdp_quality": 0.65},
    "native_extreme": {"edge": 1280, "jpeg_quality": 40, "alpha_palette": True, "palette_colors": 128, "wdp_quality": 0.4},
    "native_ultra": {"edge": 960, "jpeg_quality": 28, "alpha_palette": True, "palette_colors": 64, "wdp_quality": 0.28},
}
VIDEO_EXTENSIONS = {".mp4", ".m4v", ".mov", ".webm", ".wmv", ".avi", ".mpg", ".mpeg", ".mkv"}
VIDEO_SETTINGS = {
    "native_high": {"width": 1920, "height": 1080, "crf": 23, "audio_bitrate": "160k"},
    "native_extreme": {"width": 1280, "height": 720, "crf": 28, "audio_bitrate": "128k"},
    "native_ultra": {"width": 854, "height": 480, "crf": 32, "audio_bitrate": "96k"},
}
MODE_NOTES = {
    "lossless": "图片像素完全不变，保留原 PPT 结构；已压缩的 JPEG 往往只能再缩小少量。此档不图片化，仅支持 PPTX。",
    "native_high": "压缩源文件中的图片，长边最高 2400 像素；保留文字、动画和可编辑结构。图片可能有轻微画质损失。仅支持 PPTX。",
    "native_extreme": "压缩源文件中的图片，长边最高 1280 像素；保留文字、动画和可编辑结构。仅支持 PPTX。",
    "native_ultra": "图片长边最高 960 像素，压缩更强；保留文字、动画和可编辑结构，但细小图片内容可能变糊。仅支持 PPTX。",
    "image_only": "每页转为长边最高 3840 像素的 PNG 图片。转换后可继续压缩；文件可能较大，原动画和视频不会保留。",
    "light": "每页转为一张图片，优先保留细小文字；原动画和视频不会保留。",
    "normal": "每页转为一张清晰图片，适合日常演示与分享；原动画和视频不会保留。",
    "extreme": "每页转为一张图片，文件更小，细小文字可能不够清楚；原动画和视频不会保留。",
}


@dataclass
class Result:
    source_bytes: int
    output_bytes: int
    slides: int
    mode: str
    width: int | None = None
    quality: int | None = None
    target_bytes: int | None = None
    optimized_pngs: int = 0
    optimized_images: int = 0
    optimized_wdps: int = 0
    videos_found: int = 0
    videos_compressed: int = 0
    video_bytes_saved: int = 0
    video_requested: bool = False

    @property
    def target_met(self) -> bool:
        return self.target_bytes is None or self.output_bytes <= self.target_bytes


def mb(size: int) -> str:
    return f"{size / 1_000_000:.2f} MB"


def report(callback, fraction: float, message: str) -> None:
    if callback:
        callback(max(0.0, min(1.0, fraction)), message)


def count_slides(names) -> int:
    return sum(bool(re.fullmatch(r"ppt/slides/slide\d+\.xml", name)) for name in names)


def optimize_png_losslessly(data: bytes) -> bytes:
    """Re-encode only simple PNGs, retaining pixels and recognized color data."""
    try:
        with Image.open(BytesIO(data)) as original:
            if original.format != "PNG":
                return data  # Some PPTX packages give JPEG data a .png name.
            allowed = {"dpi", "icc_profile"}
            if set(original.info) - allowed:
                return data  # Preserve unknown metadata rather than risk display changes.
            original.load()
            save_args = {"format": "PNG", "optimize": True, "compress_level": 9}
            if "icc_profile" in original.info:
                save_args["icc_profile"] = original.info["icc_profile"]
            if "dpi" in original.info:
                save_args["dpi"] = original.info["dpi"]
            buffer = BytesIO()
            original.save(buffer, **save_args)
            candidate = buffer.getvalue()
            if len(candidate) >= len(data):
                return data
            with Image.open(BytesIO(candidate)) as check:
                check.load()
                if original.size != check.size or original.convert("RGBA").tobytes() != check.convert("RGBA").tobytes():
                    return data
            return candidate
    except Exception:
        return data


def lossless_optimize(source: Path, destination: Path, callback=None) -> Result:
    if source.suffix.lower() != ".pptx":
        raise ValueError("无损优化仅支持 .pptx 文件。")
    if not zipfile.is_zipfile(source):
        raise ValueError("输入文件不是有效的 PPTX。")
    optimized = 0
    with tempfile.TemporaryDirectory(prefix="ppt_lossless_") as td:
        temp = Path(td) / "optimized.pptx"
        with zipfile.ZipFile(source, "r") as src_zip, zipfile.ZipFile(temp, "w") as out_zip:
            entries = src_zip.infolist()
            slide_count = count_slides(i.filename for i in entries)
            for n, entry in enumerate(entries, 1):
                data = src_zip.read(entry.filename)
                if entry.filename.startswith("ppt/media/") and data.startswith(b"\x89PNG\r\n\x1a\n"):
                    smaller = optimize_png_losslessly(data)
                    if len(smaller) < len(data):
                        optimized += 1
                        data = smaller
                out_zip.writestr(entry, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
                if n == len(entries) or n % max(1, len(entries) // 20) == 0:
                    report(callback, 0.05 + 0.9 * n / len(entries), f"检查文件内容 {n}/{len(entries)}")
        with zipfile.ZipFile(temp) as test_zip:
            if test_zip.testzip() is not None:
                raise RuntimeError("无损优化后的文件校验失败。")
        chosen = temp if temp.stat().st_size < source.stat().st_size else source
        atomic_copy(chosen, destination)
    report(callback, 1.0, "无损优化完成")
    return Result(source.stat().st_size, destination.stat().st_size, slide_count, "lossless", optimized_pngs=optimized)


def atomic_copy(source: Path, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    partial = destination.with_name(destination.name + ".partial")
    try:
        shutil.copyfile(source, partial)
        os.replace(partial, destination)
    finally:
        partial.unlink(missing_ok=True)


WDP_ENCODER_SCRIPT = r"""
param([string]$SourceDir, [string]$OutputDir, [int]$Edge, [single]$Quality)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationCore
Add-Type -AssemblyName WindowsBase
New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
foreach ($file in Get-ChildItem -LiteralPath $SourceDir -File -Filter '*.wdp') {
    try {
        $stream = [System.IO.File]::OpenRead($file.FullName)
        try {
            $decoder = [System.Windows.Media.Imaging.BitmapDecoder]::Create($stream, [System.Windows.Media.Imaging.BitmapCreateOptions]::None, [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
            $frame = $decoder.Frames[0]
            $scale = [Math]::Min(1.0, $Edge / [Math]::Max($frame.PixelWidth, $frame.PixelHeight))
            if ($scale -lt 1) {
                $bitmap = New-Object System.Windows.Media.Imaging.TransformedBitmap($frame, (New-Object System.Windows.Media.ScaleTransform($scale, $scale)))
            } else { $bitmap = $frame }
            $encoder = New-Object System.Windows.Media.Imaging.WmpBitmapEncoder
            $encoder.Lossless = $false
            $encoder.ImageQualityLevel = $Quality
            $encoder.AlphaQualityLevel = 100
            $encoder.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
            $output = [System.IO.File]::Create((Join-Path $OutputDir $file.Name))
            try { $encoder.Save($output) } finally { $output.Close() }
        } finally { $stream.Close() }
    } catch {
        Write-Output ('WDP_SKIPPED=' + $file.Name + ': ' + $_.Exception.Message)
    }
    [System.GC]::Collect()
}
"""


def compress_embedded_videos(original: zipfile.ZipFile, video_entries: list[zipfile.ZipInfo], mode: str,
                             tempdir: Path, names: set[str], replacements: dict[str, Path],
                             renamed: dict[str, str], callback=None) -> tuple[int, int]:
    """Transcode embedded videos to PowerPoint-compatible MP4 when smaller."""
    if not video_entries:
        return 0, 0
    try:
        import imageio_ffmpeg
        ffmpeg = imageio_ffmpeg.get_ffmpeg_exe()
    except (ImportError, RuntimeError) as exc:
        raise RuntimeError("视频压缩组件不可用。请使用附带编码器的便携版 EXE，或安装 imageio-ffmpeg。") from exc

    video_dir = tempdir / "videos"
    video_dir.mkdir()
    settings = VIDEO_SETTINGS[mode]
    scale = (f"scale=w='min(iw,{settings['width']})':h='min(ih,{settings['height']})':"
             "force_original_aspect_ratio=decrease:force_divisible_by=2")
    compressed = saved = 0
    worker_threads = max(1, min(2, (os.cpu_count() or 2) // 2))
    creationflags = (getattr(subprocess, "CREATE_NO_WINDOW", 0)
                     | getattr(subprocess, "BELOW_NORMAL_PRIORITY_CLASS", 0))
    for index, entry in enumerate(video_entries, 1):
        ext = Path(entry.filename).suffix.lower()
        source_video = video_dir / f"input_{index:04d}{ext}"
        output_video = video_dir / f"output_{index:04d}.mp4"
        with original.open(entry) as src, source_video.open("wb") as dst:
            shutil.copyfileobj(src, dst, length=4 * 1024 * 1024)
        report(callback, 0.68 + 0.1 * (index - 1) / len(video_entries), f"压缩内嵌视频 {index}/{len(video_entries)}：{Path(entry.filename).name}")
        command = [ffmpeg, "-hide_banner", "-loglevel", "error", "-nostats",
                   "-filter_threads", str(worker_threads), "-threads:v", str(worker_threads),
                   "-y", "-i", str(source_video),
                   "-map", "0:v", "-map", "0:a?", "-map", "0:s?", "-map_metadata", "0", "-map_chapters", "0",
                   "-filter:v", scale, "-c:v", "libx264", "-preset", "medium", "-crf", str(settings["crf"]),
                   "-pix_fmt", "yuv420p", "-threads:v", str(worker_threads),
                   "-c:a", "aac", "-b:a", settings["audio_bitrate"],
                   "-c:s", "copy", "-movflags", "+faststart", str(output_video)]
        process = subprocess.run(command, capture_output=True, text=True, creationflags=creationflags)
        if process.returncode or not output_video.is_file():
            report(callback, 0.68 + 0.1 * index / len(video_entries), f"保留原视频：{Path(entry.filename).name}（无法转码）")
            source_video.unlink(missing_ok=True)
            output_video.unlink(missing_ok=True)
            continue
        candidate_size = output_video.stat().st_size
        with output_video.open("rb") as result_file:
            header = result_file.read(12)
        if candidate_size >= entry.file_size or header[4:8] != b"ftyp":
            report(callback, 0.68 + 0.1 * index / len(video_entries), f"保留原视频：{Path(entry.filename).name}（转码后未变小）")
            source_video.unlink(missing_ok=True)
            output_video.unlink(missing_ok=True)
            continue
        if ext != ".mp4":
            new_name = entry.filename.removesuffix(ext) + "_compressed.mp4"
            if new_name in names or new_name in renamed.values():
                raise RuntimeError(f"视频名称冲突：{new_name}")
            renamed[entry.filename] = new_name
        replacements[entry.filename] = output_video
        compressed += 1
        saved += entry.file_size - candidate_size
        source_video.unlink(missing_ok=True)
        report(callback, 0.68 + 0.1 * index / len(video_entries), f"已压缩视频 {index}/{len(video_entries)}")
    return compressed, saved


def native_compress(source: Path, destination: Path, mode: str, callback=None, compress_video=False) -> Result:
    """Re-encode embedded images while preserving slide content and animations."""
    if source.suffix.lower() != ".pptx":
        raise ValueError("源文件压缩仅支持 .pptx 文件。")
    if not zipfile.is_zipfile(source):
        raise ValueError("输入文件不是有效的 PPTX。")
    settings = NATIVE_SETTINGS[mode]
    replacements: dict[str, Path] = {}
    renamed: dict[str, str] = {}
    image_count = wdp_count = compressed_videos = video_bytes_saved = 0
    videos_found = 0
    with tempfile.TemporaryDirectory(prefix="ppt_native_") as td:
        tempdir = Path(td)
        wdp_input = tempdir / "wdp_input"
        wdp_output = tempdir / "wdp_output"
        wdp_input.mkdir()
        candidate_dir = tempdir / "candidates"
        candidate_dir.mkdir()
        temp_pptx = tempdir / "compressed.pptx"
        with zipfile.ZipFile(source) as original:
            entries = original.infolist()
            names = set(original.namelist())
            slides = count_slides(names)
            if slides == 0 or "[Content_Types].xml" not in names:
                raise ValueError("输入文件缺少 PPTX 必要内容。")
            types = ET.fromstring(original.read("[Content_Types].xml"))
            defaults = {node.get("Extension", "").lower() for node in types if node.tag.endswith("}Default")}
            new_jpeg_ext = ".jpeg" if "jpeg" in defaults else ".jpg" if "jpg" in defaults else ".jpeg"
            add_jpeg_type = new_jpeg_ext[1:] not in defaults
            media = [entry for entry in entries if entry.filename.startswith("ppt/media/") and not entry.is_dir()]
            video_entries = [entry for entry in media if Path(entry.filename).suffix.lower() in VIDEO_EXTENSIONS]
            videos_found = len(video_entries)
            wdp_names: list[str] = []
            for index, entry in enumerate(media, 1):
                old_name = entry.filename
                ext = Path(old_name).suffix.lower()
                if ext == ".wdp":
                    (wdp_input / Path(old_name).name).write_bytes(original.read(old_name))
                    wdp_names.append(old_name)
                    continue
                if ext not in (".png", ".jpg", ".jpeg"):
                    continue
                raw = original.read(old_name)
                try:
                    with Image.open(BytesIO(raw)) as original_image:
                        original_image.load()
                        image = original_image.copy()
                    if image.mode == "P" and "transparency" in image.info:
                        image = image.convert("RGBA")
                    scale = min(1.0, settings["edge"] / max(image.size))
                    if scale < 1:
                        image = image.resize((round(image.width * scale), round(image.height * scale)), Image.Resampling.LANCZOS)
                    has_alpha = "A" in image.getbands() and image.getchannel("A").getextrema()[0] < 255
                    buffer = BytesIO()
                    if has_alpha:
                        if settings["alpha_palette"]:
                            image.quantize(colors=settings["palette_colors"], method=Image.Quantize.FASTOCTREE, dither=Image.Dither.FLOYDSTEINBERG).save(buffer, "PNG", optimize=True, compress_level=9)
                        else:
                            image.save(buffer, "PNG", optimize=True, compress_level=9)
                        new_ext = ext
                    else:
                        image.convert("RGB").save(buffer, "JPEG", quality=settings["jpeg_quality"], subsampling=2, optimize=True)
                        new_ext = ext if ext in (".jpg", ".jpeg") else new_jpeg_ext
                    candidate = buffer.getvalue()
                except (OSError, ValueError) as exc:
                    report(callback, 0.03 + 0.48 * index / max(1, len(media)), f"跳过无法读取的图片：{Path(old_name).name} ({exc})")
                    continue
                if len(candidate) >= len(raw):
                    continue
                if new_ext != ext:
                    new_name = old_name.removesuffix(ext) + "_compressed" + new_ext
                    if new_name in names or new_name in renamed.values():
                        raise RuntimeError(f"图片名称冲突：{new_name}")
                    renamed[old_name] = new_name
                candidate_path = candidate_dir / f"image_{index:05d}{new_ext}"
                candidate_path.write_bytes(candidate)
                replacements[old_name] = candidate_path
                image_count += 1
                if index == len(media) or index % max(1, len(media) // 20) == 0:
                    report(callback, 0.03 + 0.48 * index / len(media), f"处理源文件图片 {index}/{len(media)}")

            if wdp_names:
                report(callback, 0.53, f"处理 WDP 图片 {len(wdp_names)} 张")
                script_path = tempdir / "encode_wdp.ps1"
                script_path.write_text(WDP_ENCODER_SCRIPT, encoding="utf-8")
                command = ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(script_path),
                           "-SourceDir", str(wdp_input), "-OutputDir", str(wdp_output), "-Edge", str(settings["edge"]),
                           "-Quality", str(settings["wdp_quality"])]
                try:
                    creationflags = (getattr(subprocess, "CREATE_NO_WINDOW", 0)
                                     | getattr(subprocess, "BELOW_NORMAL_PRIORITY_CLASS", 0))
                    process = subprocess.run(command, capture_output=True, text=True, creationflags=creationflags)
                except OSError as exc:
                    raise RuntimeError("无法启动 Windows 图片编码组件。") from exc
                if process.returncode:
                    raise RuntimeError("WDP 图片处理失败：" + (process.stderr or process.stdout).strip()[-500:])
                for old_name in wdp_names:
                    candidate_path = wdp_output / Path(old_name).name
                    if candidate_path.is_file() and candidate_path.stat().st_size < original.getinfo(old_name).file_size:
                        replacements[old_name] = candidate_path
                        wdp_count += 1
                report(callback, 0.67, f"WDP 图片压缩完成：{wdp_count}/{len(wdp_names)} 张")

            if compress_video and video_entries:
                compressed_videos, video_bytes_saved = compress_embedded_videos(
                    original, video_entries, mode, tempdir, names, replacements, renamed, callback)
            elif compress_video:
                report(callback, 0.78, "未发现内嵌视频")

            added_extensions = {Path(new_name).suffix.lower() for old_name, new_name in renamed.items()
                                if Path(old_name).suffix.lower() != Path(new_name).suffix.lower()}
            add_mp4_type = ".mp4" in added_extensions and "mp4" not in defaults

            with zipfile.ZipFile(temp_pptx, "w", allowZip64=True) as result:
                for index, entry in enumerate(entries, 1):
                    old_name = entry.filename
                    new_name = renamed.get(old_name, old_name)
                    if old_name in replacements:
                        data = replacements[old_name].read_bytes()
                    else:
                        data = original.read(old_name)
                        if old_name.endswith(".rels") and renamed:
                            for old_media, new_media in renamed.items():
                                data = data.replace(Path(old_media).name.encode(), Path(new_media).name.encode())
                        elif old_name == "[Content_Types].xml" and ((add_jpeg_type and new_jpeg_ext in added_extensions) or add_mp4_type):
                            namespace = "http://schemas.openxmlformats.org/package/2006/content-types"
                            ET.register_namespace("", namespace)
                            if add_jpeg_type and new_jpeg_ext in added_extensions:
                                ET.SubElement(types, f"{{{namespace}}}Default", Extension=new_jpeg_ext[1:], ContentType="image/jpeg")
                            if add_mp4_type:
                                ET.SubElement(types, f"{{{namespace}}}Default", Extension="mp4", ContentType="video/mp4")
                            data = ET.tostring(types, encoding="utf-8", xml_declaration=True)
                    info = copy(entry)
                    info.filename = new_name
                    result.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
                    if index == len(entries) or index % max(1, len(entries) // 10) == 0:
                        report(callback, 0.79 + 0.15 * index / len(entries), f"写入压缩文件 {index}/{len(entries)}")

        with zipfile.ZipFile(temp_pptx) as check:
            if check.testzip() is not None or count_slides(check.namelist()) != slides:
                raise RuntimeError("压缩后的 PPTX 校验失败。")
            output_names = set(check.namelist())
            for rels_name in (name for name in output_names if name.endswith(".rels")):
                owner = posixpath.join(posixpath.dirname(posixpath.dirname(rels_name)), posixpath.basename(rels_name)[:-5])
                for rel in ET.fromstring(check.read(rels_name)):
                    if rel.get("TargetMode") == "External":
                        continue
                    target = rel.get("Target", "")
                    resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(owner), target))
                    if resolved not in output_names:
                        raise RuntimeError(f"压缩后存在失效引用：{rels_name} -> {target}")
        chosen = temp_pptx if temp_pptx.stat().st_size < source.stat().st_size else source
        atomic_copy(chosen, destination)
        if chosen == source:
            image_count = wdp_count = compressed_videos = video_bytes_saved = 0
    report(callback, 1.0, "源文件压缩完成")
    return Result(source.stat().st_size, destination.stat().st_size, slides, mode,
                  optimized_images=image_count, optimized_wdps=wdp_count,
                  videos_found=videos_found, videos_compressed=compressed_videos,
                  video_bytes_saved=video_bytes_saved, video_requested=compress_video)


def encode_jpegs(png_paths: list[Path], jpg_dir: Path, base_width: int, width: int, quality: int, callback=None, progress_start=0.54, progress_end=0.85) -> tuple[list[Path], int]:
    jpg_dir.mkdir(parents=True, exist_ok=True)
    output_paths = []
    total_bytes = 0
    for n, png_path in enumerate(png_paths, 1):
        jpg_path = jpg_dir / f"slide_{n:04d}.jpg"
        with Image.open(png_path) as image:
            image = image.convert("RGB")
            if width < base_width:
                scale = width / max(image.size)
                image = image.resize((round(image.width * scale), round(image.height * scale)), Image.Resampling.LANCZOS)
            image.save(jpg_path, "JPEG", quality=quality, subsampling=2, optimize=True)
        output_paths.append(jpg_path)
        total_bytes += jpg_path.stat().st_size
        if n == len(png_paths) or n % max(1, len(png_paths) // 10) == 0:
            report(callback, progress_start + (progress_end - progress_start) * n / len(png_paths), f"编码图片 {n}/{len(png_paths)}")
    return output_paths, total_bytes


def variants_for(mode: str, target_bytes: int | None) -> list[tuple[int, int]]:
    _, base_width, base_quality = MODES[mode]
    if target_bytes is None:
        return [(base_width, base_quality)]
    widths = list(dict.fromkeys([base_width, max(1280, round(base_width * 0.85)), max(1280, round(base_width * 0.7))]))
    variants = []
    for width in widths:
        for quality in (base_quality, max(65, base_quality - 8), max(65, base_quality - 16)):
            pair = (width, quality)
            if pair not in variants:
                variants.append(pair)
    return variants


def imageize(source: Path, destination: Path, mode: str, target_bytes: int | None, callback=None) -> Result:
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("缺少 PowerPoint 自动化组件。请运行便携版 EXE，或在 Python 环境安装 pywin32。") from exc

    pythoncom.CoInitialize()
    app = src_deck = out_deck = None
    app_was_running = True
    slide_count = 0
    chosen_width = chosen_quality = None
    try:
        try:
            pythoncom.GetActiveObject("PowerPoint.Application")
        except pythoncom.com_error:
            app_was_running = False
        app = win32com.client.Dispatch("PowerPoint.Application")
        report(callback, 0.02, "打开 PowerPoint 文件")
        src_deck = app.Presentations.Open(str(source), -1, 0, 0)
        slide_count = int(src_deck.Slides.Count)
        if slide_count == 0:
            raise ValueError("PPT 没有幻灯片。")
        slide_width = float(src_deck.PageSetup.SlideWidth)
        slide_height = float(src_deck.PageSetup.SlideHeight)
        base_width = MODES[mode][1]
        scale = base_width / max(slide_width, slide_height)
        export_width = round(slide_width * scale)
        export_height = round(slide_height * scale)

        with tempfile.TemporaryDirectory(prefix="ppt_images_") as td:
            tempdir = Path(td)
            png_dir = tempdir / "rendered"
            jpg_dir = tempdir / "compressed"
            png_dir.mkdir()
            png_paths = []
            for n in range(1, slide_count + 1):
                png_path = png_dir / f"slide_{n:04d}.png"
                src_deck.Slides.Item(n).Export(str(png_path), "PNG", export_width, export_height)
                if not png_path.exists() or png_path.stat().st_size == 0:
                    raise RuntimeError(f"第 {n} 页导出失败。")
                png_paths.append(png_path)
                report(callback, 0.04 + 0.48 * n / slide_count, f"导出幻灯片 {n}/{slide_count}")
            src_deck.Close()
            src_deck = None

            if mode == "image_only":
                picture_paths = png_paths
                chosen_width = base_width
                report(callback, 0.85, "PNG 图片已准备完成")
            else:
                picture_paths = []
                variants = variants_for(mode, target_bytes)
                for attempt, (width, quality) in enumerate(variants, 1):
                    report(callback, 0.53, f"尝试画质设置 {attempt}/{len(variants)}：{width}px，质量 {quality}")
                    start = 0.54 + 0.31 * (attempt - 1) / len(variants)
                    end = 0.54 + 0.31 * attempt / len(variants)
                    picture_paths, image_bytes = encode_jpegs(png_paths, jpg_dir, base_width, width, quality, callback, start, end)
                    chosen_width, chosen_quality = width, quality
                    if target_bytes is None:
                        break
                    margin = min(400_000, int(target_bytes * 0.03))
                    if image_bytes <= max(0, target_bytes - margin):
                        break

            report(callback, 0.86, "生成新的 PPTX")
            out_deck = app.Presentations.Add(0)
            out_deck.PageSetup.SlideWidth = slide_width
            out_deck.PageSetup.SlideHeight = slide_height
            for n, picture_path in enumerate(picture_paths, 1):
                slide = out_deck.Slides.Add(n, 12)  # ppLayoutBlank
                slide.Shapes.AddPicture(str(picture_path), 0, -1, 0, 0, slide_width, slide_height)
                if n == slide_count or n % max(1, slide_count // 10) == 0:
                    report(callback, 0.86 + 0.1 * n / slide_count, f"写入图片页 {n}/{slide_count}")
            temp_pptx = tempdir / "result.pptx"
            out_deck.SaveAs(str(temp_pptx), 24)  # ppSaveAsOpenXMLPresentation
            out_deck.Close()
            out_deck = None
            with zipfile.ZipFile(temp_pptx) as z:
                if z.testzip() is not None or count_slides(z.namelist()) != slide_count:
                    raise RuntimeError("生成的 PPTX 校验失败。")
            atomic_copy(temp_pptx, destination)
    finally:
        if out_deck is not None:
            try:
                out_deck.Close()
            except Exception:
                pass
        if src_deck is not None:
            try:
                src_deck.Close()
            except Exception:
                pass
        if app is not None and not app_was_running:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
    report(callback, 1.0, "图片 PPT 转换完成" if mode == "image_only" else "图片化压缩完成")
    return Result(source.stat().st_size, destination.stat().st_size, slide_count, mode, chosen_width, chosen_quality, target_bytes)


def compress(source: str | Path, destination: str | Path, mode: str, target_mb: float | None = None,
             callback=None, overwrite=False, compress_video=False) -> Result:
    source = Path(source).expanduser().resolve()
    destination = Path(destination).expanduser().resolve()
    if mode not in MODES:
        raise ValueError(f"未知压缩档位：{mode}")
    if not source.is_file():
        raise FileNotFoundError(f"找不到输入文件：{source}")
    if source.suffix.lower() not in (".ppt", ".pptx", ".pptm"):
        raise ValueError("请选择 .ppt、.pptx 或 .pptm 文件。")
    if destination.suffix.lower() != ".pptx":
        raise ValueError("输出文件必须是 .pptx。")
    if source == destination:
        raise ValueError("输出文件不能覆盖原文件。")
    if destination.exists() and not overwrite:
        raise FileExistsError(f"输出文件已存在：{destination}")
    if target_mb is not None and not (1 <= target_mb <= 10000):
        raise ValueError("目标大小须在 1 到 10000 MB 之间。")
    if compress_video and mode not in VIDEO_SETTINGS:
        raise ValueError("视频压缩仅支持源文件 PPT 的高清、极限和超级极限档位。")
    if mode in NATIVE_MODES:
        if target_mb is not None:
            raise ValueError("源文件压缩不支持目标大小，请清空目标大小。")
        if mode == "lossless":
            return lossless_optimize(source, destination, callback)
        return native_compress(source, destination, mode, callback, compress_video)
    if mode == "image_only" and target_mb is not None:
        raise ValueError("仅转图片 PPT 不支持目标大小；请转换后再选压缩档位。")
    return imageize(source, destination, mode, round(target_mb * 1_000_000) if target_mb is not None else None, callback)


def default_output(source: str, mode: str, compress_video=False) -> str:
    path = Path(source)
    label = {
        "lossless": "源文件-严格无损", "native_high": "源文件-高清压缩",
        "native_extreme": "源文件-极限压缩", "native_ultra": "源文件-超级极限压缩",
        "image_only": "每页图片PPT-PNG", "light": "图片PPT-轻度压缩", "normal": "图片PPT-标准压缩", "extreme": "图片PPT-极限压缩",
    }[mode]
    video_suffix = "-视频压缩" if compress_video and mode in VIDEO_SETTINGS else ""
    return str(path.with_name(path.stem + "-" + label + video_suffix + ".pptx"))


def run_gui(smoke=False) -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title("PPT 压缩工具")
    root.geometry("850x720")
    root.minsize(760, 650)
    try:
        root.tk.call("tk", "scaling", 1.15)
    except Exception:
        pass
    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    events = queue.Queue()
    input_var = tk.StringVar()
    output_var = tk.StringVar()
    mode_var = tk.StringVar(value="native_extreme")
    target_var = tk.StringVar()
    video_var = tk.BooleanVar(value=False)
    note_var = tk.StringVar(value=MODE_NOTES["native_extreme"])
    status_var = tk.StringVar(value="选择 PPT 文件后开始")
    progress_var = tk.DoubleVar(value=0)
    busy = False
    converted_path: Path | None = None
    last_created_path: Path | None = None

    container = ttk.Frame(root, padding=20)
    container.pack(fill="both", expand=True)
    ttk.Label(container, text="PPT 压缩工具", font=("Microsoft YaHei UI", 18, "bold")).pack(anchor="w")
    ttk.Label(container, text="便携运行 · 输出 PPTX · 不修改原文件 · 图片化模式需安装 PowerPoint", foreground="#4b5563").pack(anchor="w", pady=(2, 18))

    def path_row(label, variable, button_text, action):
        ttk.Label(container, text=label).pack(anchor="w")
        row = ttk.Frame(container)
        row.pack(fill="x", pady=(5, 13))
        ttk.Entry(row, textvariable=variable).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text=button_text, command=action, width=10).pack(side="left", padx=(8, 0))

    def choose_input():
        selected = filedialog.askopenfilename(title="选择 PowerPoint 文件", filetypes=[("PowerPoint", "*.pptx *.ppt *.pptm"), ("所有文件", "*.*")])
        if selected:
            input_var.set(selected)
            output_var.set(default_output(selected, mode_var.get(), video_var.get()))

    def choose_output():
        selected = filedialog.asksaveasfilename(title="保存压缩后的 PPTX", defaultextension=".pptx", filetypes=[("PowerPoint", "*.pptx")], initialfile=Path(output_var.get()).name if output_var.get() else "output.pptx")
        if selected:
            output_var.set(selected)

    path_row("原始 PPT", input_var, "选择文件", choose_input)
    path_row("输出位置", output_var, "选择位置", choose_output)

    ttk.Label(container, text="压缩方式").pack(anchor="w")
    tabs = ttk.Notebook(container)
    native_tab = ttk.Frame(tabs, padding=(10, 12))
    image_tab = ttk.Frame(tabs, padding=(10, 12))
    tabs.add(native_tab, text="源文件 PPT 压缩")
    tabs.add(image_tab, text="图片 PPT 压缩")
    tabs.pack(fill="x", pady=(5, 3))

    def on_mode_changed():
        mode = mode_var.get()
        note_var.set(MODE_NOTES[mode])
        if mode not in VIDEO_SETTINGS:
            video_var.set(False)
        video_check.configure(state="normal" if mode in VIDEO_SETTINGS else "disabled")
        if input_var.get():
            output_var.set(default_output(input_var.get(), mode, video_var.get()))
        target_entry.configure(state="disabled" if mode in NATIVE_MODES or mode == "image_only" else "normal")
        if mode in NATIVE_MODES or mode == "image_only":
            target_var.set("")

    for key in NATIVE_MODES:
        ttk.Radiobutton(native_tab, text=MODES[key][0], value=key, variable=mode_var, command=on_mode_changed).pack(side="left", padx=(0, 16))
    for key in IMAGE_MODES:
        ttk.Radiobutton(image_tab, text=MODES[key][0], value=key, variable=mode_var, command=on_mode_changed).pack(side="left", padx=(0, 23))

    def on_tab_changed(_event=None):
        mode_var.set("native_extreme" if tabs.index(tabs.select()) == 0 else "normal")
        on_mode_changed()

    tabs.bind("<<NotebookTabChanged>>", on_tab_changed)
    ttk.Label(container, textvariable=note_var, foreground="#4b5563", wraplength=700).pack(anchor="w", pady=(4, 14))

    def on_video_changed():
        if input_var.get():
            output_var.set(default_output(input_var.get(), mode_var.get(), video_var.get()))

    video_row = ttk.Frame(container)
    video_row.pack(fill="x", pady=(0, 12))
    video_check = ttk.Checkbutton(video_row, text="压缩内嵌视频", variable=video_var, command=on_video_changed)
    video_check.pack(side="left")
    ttk.Label(video_row, text="默认关闭；勾选后按档位转为 MP4：高清 1080p / 极限 720p / 超级极限 480p",
              foreground="#4b5563", wraplength=640).pack(side="left", padx=(12, 0))

    target_row = ttk.Frame(container)
    target_row.pack(fill="x", pady=(0, 12))
    ttk.Label(target_row, text="目标大小（可选）").pack(side="left")
    target_entry = ttk.Entry(target_row, textvariable=target_var, width=12, state="disabled")
    target_entry.pack(side="left", padx=(10, 5))
    ttk.Label(target_row, text="MB；仅轻度/标准/极限图片压缩可用，目标值无法保证一定达到", foreground="#4b5563").pack(side="left")

    ttk.Separator(container).pack(fill="x", pady=(1, 12))
    controls = ttk.Frame(container)
    controls.pack(fill="x")
    start_button = ttk.Button(controls, text="开始处理", width=15)
    start_button.pack(side="left")

    def continue_compress():
        if converted_path is None or not converted_path.is_file():
            messagebox.showerror("文件不存在", "刚转换的图片 PPT 文件未找到。")
            return
        input_var.set(str(converted_path))
        tabs.select(image_tab)
        mode_var.set("normal")
        on_mode_changed()
        status_var.set("已载入图片 PPT；选择压缩档位后点击开始处理")
        append_log("已载入图片 PPT，可选择轻度、标准或极限压缩。")

    def open_file_location():
        if last_created_path is None or not last_created_path.is_file():
            messagebox.showerror("文件不存在", "尚未生成输出文件，或文件已被移动。")
            return
        subprocess.Popen(["explorer.exe", "/select,", str(last_created_path)])

    continue_button = ttk.Button(controls, text="继续压缩图片 PPT", command=continue_compress, state="disabled")
    continue_button.pack(side="left", padx=(10, 0))
    open_button = ttk.Button(controls, text="打开文件所在位置", command=open_file_location, state="disabled")
    open_button.pack(side="left", padx=(10, 0))
    ttk.Label(controls, textvariable=status_var).pack(side="right")
    ttk.Progressbar(container, variable=progress_var, maximum=100).pack(fill="x", pady=(12, 14))

    ttk.Label(container, text="处理记录").pack(anchor="w")
    log = tk.Text(container, height=8, wrap="word", state="disabled", font=("Microsoft YaHei UI", 9))
    log.pack(fill="both", expand=True, pady=(5, 0))

    def append_log(message):
        log.configure(state="normal")
        log.insert("end", message + "\n")
        log.see("end")
        log.configure(state="disabled")

    def start():
        nonlocal busy
        if busy:
            return
        source = input_var.get().strip()
        destination = output_var.get().strip()
        mode = mode_var.get()
        do_video = video_var.get()
        try:
            if not source or not destination:
                raise ValueError("请选择原始 PPT 和输出位置。")
            target = float(target_var.get()) if target_var.get().strip() else None
            if target is not None and not (1 <= target <= 10000):
                raise ValueError("目标大小须在 1 到 10000 MB 之间。")
            if Path(source).resolve() == Path(destination).resolve():
                raise ValueError("输出文件不能覆盖原文件。")
        except ValueError as exc:
            messagebox.showerror("输入有误", str(exc))
            return
        if Path(destination).exists() and not messagebox.askyesno("覆盖文件", "输出文件已存在，是否覆盖？"):
            return
        busy = True
        start_button.configure(state="disabled")
        continue_button.configure(state="disabled")
        progress_var.set(0)
        status_var.set("处理中…")
        append_log(f"开始：{Path(source).name} · {MODES[mode][0]}" + (" · 压缩内嵌视频" if do_video else ""))

        def callback(fraction, message):
            events.put(("progress", fraction, message))

        def worker():
            try:
                result = compress(source, destination, mode, target, callback, overwrite=True, compress_video=do_video)
                events.put(("done", result, destination))
            except Exception as exc:
                events.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    start_button.configure(command=start)

    def poll():
        nonlocal busy, converted_path, last_created_path
        try:
            while True:
                event = events.get_nowait()
                if event[0] == "progress":
                    _, fraction, message = event
                    progress_var.set(fraction * 100)
                    status_var.set(message)
                elif event[0] == "done":
                    result = event[1]
                    completed_path = Path(event[2])
                    last_created_path = completed_path
                    busy = False
                    start_button.configure(state="normal")
                    open_button.configure(state="normal")
                    status_var.set("完成")
                    change = (1 - result.output_bytes / result.source_bytes) * 100
                    change_text = f"缩小 {change:.1f}%" if change >= 0 else f"增大 {-change:.1f}%"
                    detail = f"完成：{mb(result.source_bytes)} → {mb(result.output_bytes)}，{change_text}，共 {result.slides} 页。"
                    if result.mode == "lossless":
                        detail += f" 优化 PNG：{result.optimized_pngs} 张。"
                    elif result.mode in NATIVE_MODES:
                        detail += f" 压缩图片：{result.optimized_images} 张；WDP 图片：{result.optimized_wdps} 张；保留原生内容。"
                        if result.video_requested:
                            detail += f" 内嵌视频压缩：{result.videos_compressed}/{result.videos_found} 条，视频节省 {mb(result.video_bytes_saved)}。"
                        elif result.videos_found:
                            detail += f" 内嵌视频 {result.videos_found} 条原样保留。"
                    elif result.mode == "image_only":
                        converted_path = completed_path
                        continue_button.configure(state="normal")
                        detail += f" 每页为一张 PNG 图片，长边最高 {result.width}px。可继续选择压缩档位。"
                    else:
                        detail += f" 图片长边：{result.width}px；JPEG 质量：{result.quality}。"
                    if not result.target_met:
                        detail += " 未达到目标体积，已使用该档允许的最小设置。"
                    append_log(detail)
                    messagebox.showinfo("处理完成", detail + "\n\n" + str(completed_path))
                elif event[0] == "error":
                    busy = False
                    start_button.configure(state="normal")
                    if converted_path is not None and converted_path.is_file():
                        continue_button.configure(state="normal")
                    status_var.set("处理失败")
                    append_log("错误：" + event[1])
                    messagebox.showerror("处理失败", event[1])
        except queue.Empty:
            pass
        root.after(100, poll)

    root.after(100, poll)
    if smoke:
        root.after(1000, root.destroy)
    root.mainloop()


def main() -> int:
    parser = argparse.ArgumentParser(description="PPT 压缩工具；无参数时打开图形界面。")
    parser.add_argument("--input", help="输入 PPT/PPTX 路径")
    parser.add_argument("--output", help="输出 PPTX 路径")
    parser.add_argument("--mode", choices=list(MODES), default="native_extreme", help="压缩档位")
    parser.add_argument("--target-mb", type=float, help="可选目标体积，单位 MB")
    parser.add_argument("--compress-video", action="store_true", help="压缩内嵌视频；仅源文件高清/极限/超级极限档位适用")
    parser.add_argument("--overwrite", action="store_true", help="允许覆盖输出文件")
    parser.add_argument("--smoke-gui", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.smoke_gui:
        run_gui(smoke=True)
        return 0
    if not args.input and not args.output:
        run_gui()
        return 0
    if not args.input or not args.output:
        parser.error("--input 和 --output 必须同时提供")
    try:
        result = compress(args.input, args.output, args.mode, args.target_mb,
                          lambda _, msg: print(msg, flush=True), args.overwrite, args.compress_video)
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    print(f"完成：{mb(result.source_bytes)} → {mb(result.output_bytes)}；{result.slides} 页；目标达成：{'是' if result.target_met else '否'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
