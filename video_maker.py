import asyncio
import json
import os
import re
import subprocess
import tempfile
from urllib.parse import quote

import aiohttp
import edge_tts
import imageio_ffmpeg
from google import genai
from google.genai import types
from PIL import Image, ImageDraw, ImageFont


def _load_font(size: int, bold: bool = False):
    candidates = (
        [
            r"C:\Windows\Fonts\arialbd.ttf",
            r"C:\Windows\Fonts\DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        ]
        if bold
        else [
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        ]
    )
    for path in candidates:
        if path and os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                pass
    return ImageFont.load_default()


def _wrap_text(draw: ImageDraw.ImageDraw, text: str, font, max_width: int) -> list[str]:
    words = (text or "").split()
    if not words:
        return []
    lines: list[str] = []
    cur = ""
    for w in words:
        trial = f"{cur} {w}".strip()
        bbox = draw.textbbox((0, 0), trial, font=font)
        if bbox[2] - bbox[0] <= max_width:
            cur = trial
        else:
            if cur:
                lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def _render_scene_frame(
    bg_image_path: str | None,
    subtitle_text: str,
    scene_index: int,
    out_png_path: str,
):
    width, height = 1080, 1920
    if bg_image_path and os.path.exists(bg_image_path):
        try:
            img = Image.open(bg_image_path).convert("RGB")
            img = img.resize((width, height), Image.Resampling.LANCZOS)
        except Exception:
            img = Image.new("RGB", (width, height), (18, 24, 38))
    else:
        palettes = [
            (18, 24, 38),
            (20, 36, 48),
            (32, 22, 46),
            (16, 38, 36),
        ]
        img = Image.new("RGB", (width, height), palettes[scene_index % len(palettes)])

    overlay = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    ov_draw = ImageDraw.Draw(overlay)
    ov_draw.rectangle([0, 0, width, height], fill=(8, 12, 20, 95))
    ov_draw.rectangle([60, 1180, width - 60, 1690], fill=(10, 14, 24, 185))
    img = Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")

    draw = ImageDraw.Draw(img)
    sub_font = _load_font(48, bold=True)
    badge_font = _load_font(30, bold=True)

    draw.rounded_rectangle([80, 1095, 290, 1155], radius=16, fill=(37, 99, 235))
    draw.text((102, 1108), f"SAHNA {scene_index + 1}", font=badge_font, fill=(255, 255, 255))

    wrapped = _wrap_text(draw, subtitle_text, sub_font, max_width=width - 180)
    line_h = 64
    total_h = len(wrapped) * line_h
    start_y = 1220 + max(0, (430 - total_h) // 2)

    for i, line in enumerate(wrapped[:6]):
        y = start_y + i * line_h
        bbox = draw.textbbox((0, 0), line, font=sub_font)
        x = max(90, (width - (bbox[2] - bbox[0])) // 2)
        for dx, dy in ((-2, 0), (2, 0), (0, -2), (0, 2)):
            draw.text((x + dx, y + dy), line, font=sub_font, fill=(0, 0, 0))
        draw.text((x, y), line, font=sub_font, fill=(255, 255, 255))

    img.save(out_png_path, format="PNG")


async def _generate_scene_image(
    session: aiohttp.ClientSession, visual_prompt: str, out_jpg_path: str
) -> str | None:
    clean_p = re.sub(r"\s+", " ", (visual_prompt or "").strip())[:240]
    if not clean_p:
        return None
    encoded = quote(f"{clean_p}, vertical 9:16, cinematic lighting, high detail")
    url = f"https://image.pollinations.ai/prompt/{encoded}?width=720&height=1280&nologo=true"
    try:
        async with session.get(url, timeout=aiohttp.ClientTimeout(total=25)) as resp:
            if resp.status == 200:
                data = await resp.read()
                if len(data) > 2000:
                    with open(out_jpg_path, "wb") as f:
                        f.write(data)
                    return out_jpg_path
    except Exception:
        pass
    return None


async def _generate_voice_mp3(text: str, voice: str, out_mp3_path: str) -> bool:
    clean = re.sub(r"[*_`#>-]", "", (text or "")).strip()
    if not clean:
        return False
    try:
        comm = edge_tts.Communicate(clean, voice, rate="+0%")
        await comm.save(out_mp3_path)
        return os.path.exists(out_mp3_path) and os.path.getsize(out_mp3_path) > 500
    except Exception:
        return False


def _probe_audio_duration(ffmpeg_exe: str, audio_path: str) -> float:
    try:
        proc = subprocess.run(
            [ffmpeg_exe, "-i", audio_path],
            capture_output=True,
            text=True,
            timeout=15,
        )
        m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", proc.stderr or "")
        if m:
            sec = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3))
            return max(2.5, min(sec + 0.5, 20.0))
    except Exception:
        pass
    return 5.0


def _build_scene_clip(
    ffmpeg_exe: str,
    png_path: str,
    audio_path: str | None,
    out_mp4_path: str,
):
    if audio_path and os.path.exists(audio_path):
        dur = _probe_audio_duration(ffmpeg_exe, audio_path)
        cmd = [
            ffmpeg_exe,
            "-y",
            "-loop",
            "1",
            "-i",
            png_path,
            "-i",
            audio_path,
            "-t",
            f"{dur:.2f}",
            "-c:v",
            "libx264",
            "-preset",
            "ultrafast",
            "-pix_fmt",
            "yuv420p",
            "-r",
            "24",
            "-c:a",
            "aac",
            "-b:a",
            "128k",
            "-shortest",
            out_mp4_path,
        ]
    else:
        cmd = [
            ffmpeg_exe,
            "-y",
            "-loop",
            "1",
            "-i",
            png_path,
            "-t",
            "5.0",
            "-c:v",
            "libx264",
            "-preset",
            "ultrafast",
            "-pix_fmt",
            "yuv420p",
            "-r",
            "24",
            "-an",
            out_mp4_path,
        ]

    res = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
    if res.returncode != 0:
        raise RuntimeError(f"FFmpeg sahna xatosi: {(res.stderr or '')[-250:]}")


def _concat_clips(ffmpeg_exe: str, clip_paths: list[str], out_final_mp4: str):
    with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False, encoding="utf-8") as tf:
        for p in clip_paths:
            abs_p = os.path.abspath(p).replace("\\", "/")
            tf.write(f"file '{abs_p}'\n")
        list_file = tf.name

    try:
        cmd = [
            ffmpeg_exe,
            "-y",
            "-f",
            "concat",
            "-safe",
            "0",
            "-i",
            list_file,
            "-c",
            "copy",
            out_final_mp4,
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
        if res.returncode != 0 or not os.path.exists(out_final_mp4):
            reenc_cmd = [
                ffmpeg_exe,
                "-y",
                "-f",
                "concat",
                "-safe",
                "0",
                "-i",
                list_file,
                "-c:v",
                "libx264",
                "-preset",
                "ultrafast",
                "-pix_fmt",
                "yuv420p",
                "-c:a",
                "aac",
                out_final_mp4,
            ]
            res2 = subprocess.run(reenc_cmd, capture_output=True, text=True, timeout=120)
            if res2.returncode != 0:
                raise RuntimeError(f"FFmpeg birlashtirish xatosi: {(res2.stderr or '')[-250:]}")
    finally:
        if os.path.exists(list_file):
            try:
                os.remove(list_file)
            except OSError:
                pass


def _plan_scenes_with_gemini(topic: str, api_keys: list[str], models: list[str]) -> list[dict]:
    prompt = (
        f"Mavzu: '{topic}'.\n"
        f"Shu mavzu asosida 4 ta qisqa sahnadan iborat video ssenariy tuz.\n"
        f"Faqat quyidagi JSON massiv formatida javob ber (ortiqcha matn yozma):\n"
        f'[{{"narration": "O\'zbekcha qisqa ovoz va subtitr matni (1-2 gap)", "visual_en": "English visual description for image"}}]'
    )

    for key in api_keys:
        client = genai.Client(api_key=key)
        for m_id in models[:5]:
            try:
                resp = client.models.generate_content(
                    model=m_id,
                    contents=prompt,
                    config=types.GenerateContentConfig(temperature=0.7),
                )
                raw = (resp.text or "").strip()
                raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw, flags=re.IGNORECASE).strip()
                data = json.loads(raw)
                if isinstance(data, list) and data:
                    cleaned = []
                    for item in data[:4]:
                        if isinstance(item, dict):
                            nar = str(item.get("narration") or "").strip()
                            vis = str(item.get("visual_en") or topic).strip()
                            if nar:
                                cleaned.append({"narration": nar, "visual_en": vis})
                    if cleaned:
                        return cleaned
            except Exception:
                continue

    return [
        {
            "narration": f"{topic} — eng muhim nuqtalar va amaliy yondashuv.",
            "visual_en": f"{topic}, modern editorial scene",
        },
        {
            "narration": "Haqiqiy natija muntazamlik va to'g'ri tanlovdan boshlanadi.",
            "visual_en": f"{topic}, inspiring moment in warm light",
        },
        {
            "narration": "Bugungi qadam ertangi katta muvaffaqiyat poydevoridir.",
            "visual_en": f"{topic}, forward progress and teamwork",
        },
    ]


async def create_ai_video_file(
    topic: str,
    api_keys: list[str],
    models: list[str],
    tts_voice: str,
    out_dir: str,
) -> tuple[str, str]:
    scenes = await asyncio.to_thread(_plan_scenes_with_gemini, topic, api_keys, models)
    ffmpeg_exe = await asyncio.to_thread(imageio_ffmpeg.get_ffmpeg_exe)

    clip_paths: list[str] = []
    script_lines: list[str] = [f"🎬 Mavzu: {topic}\n"]

    async with aiohttp.ClientSession() as session:
        for idx, sc in enumerate(scenes):
            nar = sc["narration"]
            vis = sc["visual_en"]
            script_lines.append(f"{idx + 1}-sahna: {nar}")

            img_path = os.path.join(out_dir, f"bg_{idx}.jpg")
            png_path = os.path.join(out_dir, f"frame_{idx}.png")
            mp3_path = os.path.join(out_dir, f"voice_{idx}.mp3")
            clip_path = os.path.join(out_dir, f"clip_{idx}.mp4")

            got_img = await _generate_scene_image(session, vis, img_path)
            await asyncio.to_thread(_render_scene_frame, got_img, nar, idx, png_path)
            got_audio = await _generate_voice_mp3(nar, tts_voice, mp3_path)
            await asyncio.to_thread(
                _build_scene_clip,
                ffmpeg_exe,
                png_path,
                mp3_path if got_audio else None,
                clip_path,
            )
            clip_paths.append(clip_path)

    final_mp4 = os.path.join(out_dir, "jarvis_ai_video.mp4")
    await asyncio.to_thread(_concat_clips, ffmpeg_exe, clip_paths, final_mp4)
    return final_mp4, "\n".join(script_lines)