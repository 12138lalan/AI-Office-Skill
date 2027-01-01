"""Deterministic, locally drawn illustrations for the cover and interlude pages."""

from functools import lru_cache
from math import sin, cos, pi
from random import Random

from PIL import Image, ImageDraw, ImageColor

SKIES = {
    "ocean": ["#1250AE", "#76BCEB", "#FFE0BA", "#F8976C", "#3263A1", "#092857"],
    "forest": ["#074D55", "#59BABB", "#FFF5C8", "#F8B767", "#197B76", "#082F3C"],
    "ember": ["#5C386E", "#DA7080", "#FFDA9D", "#F45743", "#883453", "#321B3E"],
    "cute_peach": ["#7F5B6E", "#E7A0B6", "#FFE6F0", "#F8C77E", "#C97F9A", "#5C3D4B"],
}


def blend(a, b, t):
    return tuple(round(x * (1 - t) + y * t) for x, y in zip(ImageColor.getrgb(a), ImageColor.getrgb(b)))


@lru_cache(maxsize=10)
def artwork(theme, kind, width, height):
    sky, mid, glow, sun, sea, deep = SKIES[theme]
    w, h = 2 * width, 2 * height
    rng = Random(781)
    image = Image.new("RGB", (w, h))
    d = ImageDraw.Draw(image)
    for y in range(h):
        t = y / h
        color = blend(sky, mid, t / 0.33) if t < 0.33 else blend(mid, glow, min(1, (t - 0.33) / 0.27))
        d.line((0, y, w, y), fill=color)
    x, y, r = 0.66 * w, 0.425 * h, 0.278 * w
    for v in range(-int(r), int(r) + 1):
        dx = (r * r - v * v) ** 0.5
        d.line((x - dx, y + v, x + dx, y + v), fill=blend("#FFF3BD", sun, (v / r + 1) / 2))
    for j in range(68):
        a, b = rng.uniform(-0.3, 1) * w, rng.uniform(0.29, 0.57) * h
        d.line(
            (a, b, a + w * rng.uniform(0.035, 0.29), b),
            fill=blend(glow, mid, rng.random() * 0.4),
            width=rng.randint(1, 4),
        )
    for n in range(4):
        edge = []
        for i in range(w + 1):
            t = i / w
            p = (
                0.515
                + n * 0.035
                + 0.023 * sin(11 * t + n)
                + 0.014 * sin(22 * t - n)
                + 0.006 * sin(45 * t + n)
            )
            edge.append((i, h * p + rng.random() * 1.8))
        d.polygon([(0, h), *edge, (w, h)], fill=blend(glow, sea, 0.27 + n * 0.22))
    for v in range(round(0.645 * h), h):
        d.line((0, v, w, v), fill=blend(sea, deep, min(1, (v / h - 0.644) / 0.356)))
    for i in range(2200):
        t = rng.random()
        a, b = rng.random(), (0.645 + 0.355 * t) * h
        base = blend(sea, deep, t)
        reflection = abs(a - 0.65) < (0.24 - 0.175 * t) * rng.random()
        color = (
            blend("#FFE094", sun, t)
            if reflection
            else tuple(min(255, v + rng.randint(0, 48)) for v in base)
        )
        d.line((a * w, b, (a + rng.uniform(0.004, 0.059)) * w, b), fill=color, width=rng.randint(1, 5))
    if kind == "wind":
        for px, py, rad, angle in [
            (0.874, 0.692, 0.125, 0.2),
            (0.624, 0.73, 0.19, 0.82),
            (0.29, 0.814, 0.321, -0.31),
        ]:
            a, b, R = px * w, py * h, rad * min(w, 0.79 * h)
            hub = b - 1.44 * R
            d.polygon(
                [(a - 0.037 * R, hub), (a + 0.031 * R, hub), (a + 0.059 * R, b), (a - 0.062 * R, b)],
                fill="#FFF7D9",
            )
            d.polygon(
                [(a, hub), (a + 0.031 * R, hub), (a + 0.059 * R, b), (a + 0.009 * R, b)], fill="#8BA8C6"
            )
            d.rectangle((a - 0.064 * R, b - 0.093 * R, a + 0.064 * R, b), fill="#F9B04A")
            d.rectangle((a - 0.1 * R, b, a + 0.1 * R, b + 0.028 * R), fill=deep)
            for k in range(3):
                theta = angle + 2 * k * pi / 3

                def turn(x, y):
                    return (
                        a + R * (x * cos(theta) - y * sin(theta)),
                        hub + R * (x * sin(theta) + y * cos(theta)),
                    )

                d.polygon(
                    [
                        turn(-0.02, 0),
                        turn(-0.052, -0.24),
                        turn(0.03, -1),
                        turn(0.041, -0.71),
                        turn(0.017, 0),
                    ],
                    fill="#FFFAE8",
                )
                d.polygon([turn(-0.024, -0.22), turn(0.03, -1), turn(0.017, -0.12)], fill="#C7D9E7")
            d.ellipse(
                (a - 0.057 * R, hub - 0.057 * R, a + 0.057 * R, hub + 0.057 * R),
                fill="#FFFFFF",
                outline="#A7BDCE",
                width=3,
            )
    for a, b, r in [
        (0.16, 0.145, 0.027),
        (0.24, 0.12, 0.019),
        (0.23, 0.177, 0.014),
        (0.31, 0.147, 0.014),
    ]:
        d.line(
            [
                (w * (a + r * i), h * b + w * r * j)
                for i, j in [(-1, -0.32), (-0.45, -0.24), (0, 0.1), (0.44, -0.36), (1, -0.52)]
            ],
            fill=deep,
            width=max(2, w // 390),
            joint="curve",
        )
    return image.resize((width, height), Image.Resampling.LANCZOS)
