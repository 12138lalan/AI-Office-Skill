"""Swarm Office command-line entry point. Run from any working directory."""

import argparse
import base64
import html
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile

from PIL import Image
from plan import compile_brief, read_brief, W
from office import export_office
from motion import plan_motion, frame

ROOT = Path(__file__).resolve().parents[1]


def video(model, schedules, out, width):
    import imageio_ffmpeg as ffmpeg

    movie = out / "swarm.mp4"
    fps = schedules[0]["fps"]
    stream = ffmpeg.write_frames(
        str(movie),
        (width, width * 9 // 16),
        fps=fps,
        codec="libx264",
        pix_fmt_in="rgb24",
        pix_fmt_out="yuv420p",
        quality=None,
        output_params=["-crf", "17", "-preset", "veryfast", "-movflags", "+faststart"],
        macro_block_size=1,
        ffmpeg_log_level="error",
    )
    stream.send(None)
    try:
        for i, schedule in enumerate(schedules):
            print(f"Rendering {i + 1}/{len(schedules)}", flush=True)
            for n in range(schedule["frames"]):
                im = frame(model, i, schedule, n)
                if width != W:
                    im = im.resize((width, width * 9 // 16), Image.Resampling.BILINEAR)
                stream.send(im.tobytes())
    finally:
        stream.close()
    expected = sum(s["frames"] for s in schedules)
    count, _ = ffmpeg.count_frames_and_secs(str(movie))
    if expected != count:
        raise RuntimeError(f"Encoded {count} of {expected} frames")
    return movie


def replay(model, schedules, out, movie):
    template = (ROOT / "scripts" / "player.html").read_text(encoding="utf8")
    seconds = schedules[0]["frames"] / schedules[0]["fps"]
    chapters = []
    for i, page in enumerate(model["deck"]["slides"]):
        title = html.escape(page["title"])
        chapters.append(
            f'<button data-time="{i * seconds:.6f}"><b>{i + 1:02}</b><span>{title}</span></button>'
        )
    before, after = template.split("VIDEO_BASE64")
    before = before.replace("{{count}}", str(len(schedules[0]["workers"])))
    after = after.replace("{{chapters}}", "".join(chapters))
    with (out / "replay.html").open("wb") as target, movie.open("rb") as source:
        target.write(before.encode())
        while chunk := source.read(3 * 256 * 1024):
            target.write(base64.b64encode(chunk))
        target.write(after.encode())


def make_gif(movie, out):
    import imageio_ffmpeg as ffmpeg

    filters = (
        "fps=10,scale=720:-2:flags=lanczos,split[a][b];"
        "[a]palettegen=max_colors=160:stats_mode=diff[p];"
        "[b][p]paletteuse=dither=bayer:bayer_scale=4:diff_mode=rectangle"
    )
    subprocess.run(
        [
            ffmpeg.get_ffmpeg_exe(),
            "-v",
            "error",
            "-t",
            "21",
            "-i",
            str(movie),
            "-filter_complex",
            filters,
            "-loop",
            "0",
            str(out / "preview.gif"),
        ],
        check=True,
    )


def build(args):
    source = args.input.resolve()
    out = args.output.resolve()
    if out.exists():
        raise ValueError(f"输出目录已存在，请换一个新路径：{out}")
    brief = read_brief(source)
    if args.theme:
        brief["theme"] = args.theme
    model = compile_brief(brief)
    schedules = plan_motion(model, args.cursors, args.seconds, args.fps)
    out.parent.mkdir(parents=True, exist_ok=True)
    temp = out.parent / f"swarm-{os.urandom(4).hex()}"
    temp.mkdir()
    try:
        stage = temp / "result"
        stage.mkdir()
        export_office(model, stage)
        (stage / "project.json").write_text(
            json.dumps({"model": model, "motion": schedules}, ensure_ascii=False, indent=2),
            encoding="utf8",
        )
        for i, s in enumerate(schedules):
            frame(model, i, s, s["frames"] - 1).save(stage / f"slide-{i + 1:02}.png")
        if not args.no_video:
            movie = video(model, schedules, stage, args.width)
            if args.gif:
                make_gif(movie, stage)
            if not args.no_html:
                replay(model, schedules, stage, movie)
        if out.exists():
            raise FileExistsError(out)
        stage.rename(out)
    finally:
        shutil.rmtree(temp, ignore_errors=True)
    print(f"Saved {len(schedules)} pages to {out}")


def main(argv=None):
    p = argparse.ArgumentParser(
        description="Swarm Office | Markdown / JSON → Office + multi-cursor video"
    )
    p.add_argument("input", nargs="?", type=Path, default=ROOT / "examples" / "wind.json")
    p.add_argument("-o", "--output", type=Path, default=Path("out"), help="new output directory")
    p.add_argument("--seconds", type=float, default=7, help="seconds per slide (3–30)")
    p.add_argument("--fps", type=int, choices=(12, 24, 25, 30, 60), default=30)
    p.add_argument("--width", type=int, choices=(960, 1280, 1600, 1920), default=1600)
    p.add_argument("--cursors", type=int, default=8, help="4–28 simulated pointers")
    p.add_argument("--theme", choices=("ocean", "forest", "ember"))
    p.add_argument(
        "--no-video", action="store_true", help="only Office files, page images and project data"
    )
    p.add_argument("--no-html", action="store_true", help="omit standalone player")
    p.add_argument("--gif", action="store_true", help="also export up to 21 seconds as a GIF")
    args = p.parse_args(argv)
    if not 4 <= args.cursors <= 28 or not 3 <= args.seconds <= 30:
        p.error("cursors must be 4–28 and seconds 3–30")
    if args.gif and args.no_video:
        p.error("--gif requires video")
    try:
        build(args)
    except (OSError, ValueError, RuntimeError, ImportError, subprocess.CalledProcessError) as error:
        p.exit(1, f"Swarm Office: {error}\n")


if __name__ == "__main__":
    main()
