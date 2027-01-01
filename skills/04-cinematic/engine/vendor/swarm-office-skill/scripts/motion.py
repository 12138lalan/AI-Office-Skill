"""Bind office elements to choreography. A seek to any frame is deterministic."""

from functools import lru_cache
import json
from math import cos, sin, pi
from pathlib import Path
from PIL import Image, ImageColor, ImageDraw

from art import artwork
from plan import W, H, font
from photos import picture
from vendor.panels import linked_clicks, panel_motion

CREW = json.loads(Path(__file__).with_name("vendor").joinpath("crew.json").read_text(encoding="utf8"))
ROLES = ("文案", "设计", "编辑", "排版", "校对", "数据", "标注", "对齐")
COLORS = ("#1B55E5", "#8F38C6", "#D73F28", "#007F70", "#CC3062", "#0073B1", "#6638DB", "#AE5700")


def ease(v):
    z = min(1, max(0, v))
    return z * z * (3 - 2 * z)


def assign(page, count, seconds, fps):
    frames = round(seconds * fps)
    jobs = []
    slots = {
        "title": (0, 0.155, 0.28),
        "art": (1, 0.16, 0.38),
        "body": (2, 0.345, 0.345),
        "rule": (3, 0.265, 0.24),
        "index": (4, 0.52, 0.16),
        "label": (5, 0.12, 0.21),
        "mark": (6, 0.105, 0.08),
        "unit": (7, 0.38, 0.12),
    }
    for el in page["elements"]:
        name = el["name"]
        if name in slots:
            owner, start, duration = slots[name]
        else:
            part, index = name.split("-")
            k = int(index)
            start, duration = {
                "rule": (0.19 + k * 0.086, 0.14),
                "no": (0.27 + k * 0.086, 0.08),
                "item": (0.32 + k * 0.088, 0.21),
                "bar": (0.215 + k * 0.047, 0.21),
                "value": (0.43 + k * 0.047, 0.075),
                "tick": (0.19 + k * 0.047, 0.075),
            }[part]
            owner = 3 + k % (count - 3)
        start = round(start * frames)
        jobs.append(dict(id=name, at=start, end=start + round(duration * frames), worker=owner % count))

    # Swarm Video's three-click relay now cues selection, alignment, then insertion.
    cues = linked_clicks(jobs, frames, fps)
    workers = []
    for i, spec in enumerate(CREW[:count]):
        role = ROLES[i] if i < len(ROLES) else f"{i + 1:02}"
        color = COLORS[i] if i < len(COLORS) else spec["color"]
        keyframes = [cue["controls" if i % 2 else "media"] for cue in cues]
        segs, actions = panel_motion(
            ("media", "controls", "inspector", "transport")[i % 4],
            i,
            frames,
            fps,
            keyframes if i < 2 else (),
        )
        workers.append(
            dict(
                label=role,
                color=color,
                phase=spec["phase"],
                size=spec["size"],
                beat=(spec["beats"] or [i])[0] % 17,
                events=[a["at"] for a in actions],
                path=[[s["from"], s["to"], s["bend"]] for s in segs if s["kind"] == "move"],
            )
        )
    return {"frames": frames, "fps": fps, "jobs": jobs, "relay": cues, "workers": workers}


def plan_motion(model, count, seconds, fps):
    return [assign(page, count, seconds, fps) for page in model["deck"]["slides"]]


def text_position(e, line, i):
    x, y, w, h = e["rect"]
    face = font(e["size"], e["bold"])
    step = e["size"] * 1.29
    width = face.getlength(line)
    shift = {"left": 0, "center": 0.5, "right": 1}[e["align"]] * (w - width)
    return x + shift, y + h / 2 + (i - (len(e["lines"]) - 1) / 2) * step


def draw_element(im, draw, model, e, amount):
    x, y, w, h = e["rect"]
    if e["type"] == "image":
        if e.get("src"):
            a = picture(e["src"], w, h)
        else:
            a = artwork(model["theme"], model["art"], w, h)
        cut = round(h * amount)
        im.paste(a.crop((0, 0, w, cut)), (x, y))
        return x + w * 0.63, y + cut
    if e["type"] == "shape":
        if e["name"].startswith("bar-"):
            cut = round(h * amount)
            if cut:
                draw.rectangle((x, y + h - cut, x + w - 1, y + h - 1), e["color"])
            return x + w / 2, y + h - cut
        end = round(w * amount)
        if end:
            draw.rectangle((x, y, x + end - 1, y + h - 1), e["color"])
        return x + end, y + h / 2
    face = font(e["size"], e["bold"])
    chars = int(sum(map(len, e["lines"])) * amount + 0.0001)
    end_x, end_y = x, y
    for i, line in enumerate(e["lines"]):
        a, b = text_position(e, line, i)
        visible = line[:chars]
        draw.text((a, b), visible, font=face, fill=e["color"], anchor="lm")
        end_x, end_y = a + face.getlength(visible), b
        chars -= len(line)
        if chars <= 0:
            break
    return end_x, end_y


def outline(d, e, color):
    x, y, w, h = e["rect"]
    if e["type"] == "text_box":
        pts = [text_position(e, s, i) for i, s in enumerate(e["lines"])]
        x = min(p[0] for p in pts)
        y = pts[0][1] - e["size"] * 0.62
        w = max(font(e["size"], e["bold"]).getlength(s) for s in e["lines"])
        h = len(pts) * e["size"] * 1.26
    left, top, right, bottom = (
        max(2, x - 5),
        max(2, y - 5),
        min(W - 3, x + w + 5),
        min(H - 3, y + h + 5),
    )
    d.rectangle((left, top, right, bottom), outline=color, width=2)
    for a in (left, right):
        for b in (top, bottom):
            d.rectangle((a - 5, b - 5, a + 5, b + 5), fill="white", outline=color, width=2)


@lru_cache(maxsize=112)
def badge(name, color, side, scale):
    s = 3
    icon = Image.new("RGBA", (s * 155, s * 90))
    d = ImageDraw.Draw(icon)
    fg = (
        "white"
        if sum(k * m for k, m in zip(ImageColor.getrgb(color), (0.299, 0.587, 0.114))) < 148
        else "#122038"
    )
    f = font(22 * s, True)
    size = round(f.getlength(name)) + 28 * s
    x = 10 * s if side > 0 else icon.width - 10 * s
    y = 10 * s
    pts = [
        (x + side * a * scale * s, y + b * scale * s)
        for a, b in ((0, 0), (11, 36), (17, 20), (34, 14), (0, 0))
    ]
    d.polygon(pts, fill=color)
    d.line(pts, fill="white", width=3 * s, joint="curve")
    u = x + 21 * s if side > 0 else x - 21 * s - size
    top = y + 28 * s
    d.rounded_rectangle(
        (u, top, u + size, top + 39 * s), radius=10 * s, fill=color, outline="white", width=s
    )
    d.text((u + size / 2, top + 18 * s), name, font=f, anchor="mm", fill=fg)
    return icon.resize((155, 90), Image.Resampling.LANCZOS)


def cursor(im, d, x, y, worker, pulse, used):
    x, y = round(max(12, min(W - 12, x))), round(max(12, min(H - 80, y)))
    side = -1 if x > W - 129 else 1
    if any(abs(x + side * 60 - a) < 86 and abs(y - b) < 46 for a, b in used) and 130 < x < W - 130:
        side = -side
    used.append((x + side * 60, y))
    if 0 <= pulse < 1:
        r = round(7 + 27 * ease(pulse))
        d.ellipse(
            (x - r, y - r, x + r, y + r), outline=worker["color"], width=max(1, round(4 - 3 * pulse))
        )
    icon = badge(worker["label"], worker["color"], side, worker["size"])
    im.paste(icon, (x - (10 if side > 0 else 145), y - 10), icon)


def home_position(i, worker, idx):
    # Distribute idle reviewers along an outer ring, then across the slide.
    phase = worker["phase"]
    a = 2 * pi * (i * 0.381966 + phase * 0.009 + idx * 0.117)
    return (W * (0.5 + 0.43 * cos(a)), H * (0.46 + 0.38 * sin(a)))


def between(p, q, z, bend=0):
    return (p[0] + (q[0] - p[0]) * z, p[1] + (q[1] - p[1]) * z + bend * sin(z * pi))


def frame(model, page_no, schedule, n):
    page = model["deck"]["slides"][page_no]
    im = Image.new("RGB", (W, H), page["bg"])
    d = ImageDraw.Draw(im)
    length = schedule["frames"]
    t = n / length
    workers = schedule["workers"]
    jobs = schedule["jobs"]
    points = {}
    elements = {e["name"]: e for e in page["elements"]}
    for j in jobs:
        e = elements[j["id"]]
        p = (n - j["at"]) / (j["end"] - j["at"])
        if p >= 0:
            points[j["id"]] = draw_element(
                im, d, model, e, ease(p) if e["type"] != "text_box" else min(p, 1)
            )
    if t >= 0.92:
        return im
    if 0.698 < t < 0.795:
        for a in (90, 1507):
            for b in range(0, H, 17):
                d.line((a, b, a, b + 9), fill="#E46547", width=2)
    for cue in schedule["relay"]:
        if cue["media"] <= n < cue["timeline"]:
            e = elements[cue["commit"]]
            outline(d, e, workers[0 if n < cue["controls"] else 1]["color"])

    positions = []
    for i, worker in enumerate(workers):
        owned = sorted([j for j in jobs if j["worker"] == i], key=lambda j: j["at"])
        phase = worker["phase"]
        start = home_position(i, worker, 0)
        end = home_position(i, worker, 1)
        last = 0
        position = start
        pulse_at = max((k for k in worker["events"] if k <= n), default=-999)
        for j in owned:
            e = elements[j["id"]]
            a, b = j["at"], j["end"]
            x, y, w, h = e["rect"]
            if n < a:
                if e["type"] == "text_box":
                    goal = text_position(e, e["lines"][0], 0)
                elif e["type"] == "image":
                    goal = x + 0.63 * w, y
                elif e["name"].startswith("bar-"):
                    goal = x + w / 2, y + h
                else:
                    goal = x, y + h / 2
                z = ease((n - last) / max(1, a - last))
                position = between(position, goal, z, 50 * sin(phase))
                break
            pulse_at = max(pulse_at, a)
            position = points[j["id"]]
            if n < b:
                if e["type"] == "text_box" and e["size"] >= 31:
                    px, py = position
                    d.line(
                        (px, py - e["size"] * 0.49, px, py + e["size"] * 0.49),
                        fill=worker["color"],
                        width=3,
                    )
                if e["type"] == "image" or (e["name"] == "title" and n - a < length * 0.04):
                    outline(d, e, worker["color"])
                break
            last = b
        else:
            if not owned:
                for begin, stop, bend in worker["path"]:
                    if n < begin:
                        break
                    goal = home_position(i, worker, begin // schedule["fps"] + 1)
                    position = between(
                        position, goal, ease((n - begin) / max(1, stop - begin)), bend * H
                    )
            else:
                position = between(
                    position, end, ease((n - last) / max(1, 0.82 * length - last)), 64 * cos(phase)
                )
        if t < 0.08:
            p = 2 * pi * i / len(workers) + 0.45 + t * 6
            orbit = (W * 0.5 + cos(p) * W * 0.22, H * 0.46 + sin(p) * H * 0.28)
            position = between(orbit, position, ease(t / 0.08))
        ox, oy = position
        z = ease((t - 0.82 + worker["beat"] * 0.001) / 0.094)
        if z < 1:
            positions.append((ox, oy, worker, (n - pulse_at) / (0.31 * schedule["fps"]), z))
    used = []
    for x, y, worker, pulse, z in reversed(positions):
        if z > 0:
            x, y = between((x, y), (W * 0.5, H * 0.47), z, 45 * sin(worker["phase"]))
            if z > 0.78:
                continue
        cursor(im, d, x, y, worker, pulse, used)
    return im
