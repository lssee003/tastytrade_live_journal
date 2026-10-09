"""QualityMeter — the journaling card's footer stage: label row + glowing bar.

Each frame is rendered into one image (numpy → PIL → Tk) so the bar can carry
real light: additive sparks with motion trails and halo, bloom around the
fill, a white-hot leading edge. CARD QUALITY / XP / grade are crisp canvas
text drawn on top.

  fill moves     → eased slide to done/total; the head sprays sparks that
                   bounce on the bar; reaching a new tick ignites it
  at rest        → the head smoulders and embers rise, more as the bar fills
  card complete  → shine sweep, spark fountain, emoji pop out of the bar

Runs at ~60 fps while things move, ~24 fps while only smouldering, and stops
when the bar is empty and still, or when the canvas is destroyed.
"""

import math
import random
import time
import tkinter as tk

import numpy as np
from PIL import Image, ImageDraw, ImageFont, ImageTk

_EMOJI = ("🔥", "💰", "🚀", "⚡", "💎", "🎯", "🏆", "✨")
_EMOJI_FONT = "/System/Library/Fonts/Apple Color Emoji.ttc"
_EMOJI_PX = 26

_FILL_MS = 560
_SHINE_MS = 750
_FLASH_MS = 260
_FAST_MS, _IDLE_MS = 16, 42

_BAR_H = 6
_BAR_BOTTOM_PAD = 10  # room under the bar for sparks to fall through
_GAP = 3
_WHITE = np.array([255, 250, 238], np.float32)

_K = np.array([1, 4, 9, 13, 9, 4, 1], np.float32)
_K /= _K.sum()


def _rgb(hex_color: str) -> np.ndarray:
    h = hex_color.lstrip("#")
    return np.array([int(h[i:i + 2], 16) for i in (0, 2, 4)], np.float32)


def _blur(a: np.ndarray) -> np.ndarray:
    """Separable 7-tap blur over the first two axes."""
    r = len(_K) // 2
    p = np.pad(a, ((r, r), (0, 0), (0, 0)))
    a = sum(_K[i] * p[i:i + a.shape[0]] for i in range(len(_K)))
    p = np.pad(a, ((0, 0), (r, r), (0, 0)))
    return sum(_K[i] * p[:, i:i + a.shape[1]] for i in range(len(_K)))


def _ease_out(t: float) -> float:
    return 1 - (1 - t) ** 3


def _ease_out_back(t: float) -> float:
    c = 1.9
    return 1 + (c + 1) * (t - 1) ** 3 + c * (t - 1) ** 2


def _radial(radius: int, sigma: float) -> np.ndarray:
    y, x = np.mgrid[-radius:radius + 1, -radius:radius + 1]
    return np.exp(-(x * x + y * y) / (2 * sigma * sigma)).astype(np.float32)


_HEAD_CORE = _radial(6, 2.2)
_HEAD_AURA = _radial(22, 8.0)
_GRADE_AURA = _radial(26, 10.0)


class _Emoji:
    """Colour-emoji sprites rendered once per process, cached per pixel size."""
    masters: dict[str, Image.Image] | None = None
    sized: dict[tuple[str, int], tuple[np.ndarray, np.ndarray]] = {}

    @classmethod
    def load(cls) -> bool:
        if cls.masters is None:
            cls.masters = {}
            try:
                font = ImageFont.truetype(_EMOJI_FONT, 160)
                for e in _EMOJI:
                    img = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
                    ImageDraw.Draw(img).text((10, 10), e, font=font, embedded_color=True)
                    cls.masters[e] = img.crop(img.getbbox())
            except Exception:
                cls.masters = {}  # no emoji font → celebrate without them
        return bool(cls.masters)

    @classmethod
    def sprite(cls, e: str, px: int):
        key = (e, px)
        if key not in cls.sized:
            img = cls.masters[e].resize((px, px), Image.LANCZOS)
            a = np.asarray(img, np.float32) / 255.0
            cls.sized[key] = (a[..., :3] * 255.0 * a[..., 3:4], a[..., 3:4])
        return cls.sized[key]


class QualityMeter(tk.Canvas):
    def __init__(self, parent, bg: str, track: str, muted: str, gold: str,
                 fonts: tuple, height: int = 76):
        super().__init__(parent, height=height, bg=bg, highlightthickness=0)
        self.bg_rgb, self.track_rgb, self.gold_rgb = _rgb(bg), _rgb(track), _rgb(gold)
        self.H = height
        self.bar_top = height - _BAR_BOTTOM_PAD - _BAR_H
        self.W = 0
        self.f_tiny, self.f_mid, self.f_big = fonts

        self.total, self.done = 1, 0
        self._set_color("#888888")
        self.shown = self.start = self.target = 0.0
        self.anim_t0 = None
        self.started = False
        self.shine_t0 = None
        self.flashes: list[tuple[int, float]] = []   # (segment index, t0)
        self.full_glow = 0.0
        self.emoji: list[dict] = []
        self.p = {k: np.zeros(0, np.float32) for k in
                  ("x", "y", "px", "py", "vx", "vy", "g", "life", "max", "b", "hot")}
        self.pending: list[dict] = []
        self.last = time.perf_counter()
        self.job = None

        self.photo = None
        self.img_item = self.create_image(0, 0, anchor="nw")
        self.t_label = self.create_text(0, 13, anchor="w", text="CARD QUALITY", font=self.f_tiny, fill=muted)
        self.t_grade = self.create_text(0, 14, anchor="e", text="", font=self.f_big)
        self.t_xp = self.create_text(0, 14, anchor="e", text="", font=self.f_mid, fill=gold)
        self.bind("<Configure>", self._on_resize)

    # ── public ──

    def set_labels(self, xp_text: str, grade: str, grade_color: str):
        self.itemconfigure(self.t_xp, text=xp_text)
        self.itemconfigure(self.t_grade, text=grade, fill=grade_color)

    def set(self, done: int, total: int, color: str, complete: bool = False):
        """Animate to done/total. `complete` = the card just became complete."""
        self.total, self.done = max(total, 1), done
        self._set_color(color)
        target = done / self.total
        if not self.started:
            self.started = True
            self.shown = self.start = self.target = target  # no animation on open
            self.full_glow = 1.0 if done == self.total else 0.0
        elif target != self.target:
            self.start, self.target, self.anim_t0 = self.shown, target, time.perf_counter()
        if complete:
            self._celebrate()
        if done < self.total:
            self.full_glow = 0.0
        self._wake()

    # ── setup ──

    def _set_color(self, color: str):
        self.color = _rgb(color)
        stops = [_WHITE, (self.color + _WHITE) / 2, self.color, self.color * 0.45, np.zeros(3, np.float32)]
        t = np.linspace(0, len(stops) - 1, 64)
        k = np.minimum(t.astype(int), len(stops) - 2)
        f = (t - k)[:, None]
        s = np.array(stops)
        self.lut = (s[k] * (1 - f) + s[k + 1] * f).astype(np.float32)  # hot → cold

    def _on_resize(self, event):
        if event.width <= 1 or event.width == self.W:
            return
        self.W = event.width
        W, H = self.W, self.H
        self.xs = np.arange(W, dtype=np.float32)
        seg = W / self.total
        self.seg_edges = [(round(i * seg + (_GAP if i else 0)), round((i + 1) * seg)) for i in range(self.total)]
        self.photo = ImageTk.PhotoImage(Image.new("RGB", (W, H)))
        self.itemconfigure(self.img_item, image=self.photo)
        self.coords(self.t_grade, W, 14)
        self.coords(self.t_xp, W - 30, 14)
        bar_mid = self.bar_top + _BAR_H / 2
        ys = np.arange(H, dtype=np.float32)
        self.gy = np.exp(-((ys - bar_mid) / 7.5) ** 2)[:, None, None]
        self._render(time.perf_counter())
        self._wake()

    def _segments(self):
        """Segment pixel spans; recomputed when the field count changes."""
        if len(self.seg_edges) != self.total:
            seg = self.W / self.total
            self.seg_edges = [(round(i * seg + (_GAP if i else 0)), round((i + 1) * seg))
                              for i in range(self.total)]
        return self.seg_edges

    # ── particles ──

    def _spawn(self, n, x, y, vx, vy, g, life, b, hot):
        """Queue n particles; each arg is a scalar or a (lo, hi) range."""
        def v(a):
            return np.random.uniform(a[0], a[1], n) if isinstance(a, tuple) else np.full(n, a)
        x, y = v(x), v(y)
        self.pending.append({"x": x, "y": y, "px": x.copy(), "py": y.copy(), "vx": v(vx), "vy": v(vy),
                             "g": v(g), "life": v(life), "max": None, "b": v(b), "hot": v(hot)})

    def _flush_pending(self):
        if not self.pending:
            return
        for batch in self.pending:
            batch["max"] = batch["life"].copy()
            for k in self.p:
                self.p[k] = np.concatenate([self.p[k], batch[k].astype(np.float32)])
        self.pending = []

    def _spray(self, x, n, push):
        y = self.bar_top + _BAR_H / 2
        self._spawn(n, (x - 1, x + 1), (y - 2, y + 2), (-2.4 + push, 3.0 + push), (-5.6, -1.2),
                    0.24, (16, 32), (0.5, 0.9), 0.08)

    def _burst(self, x0, x1, n, power=1.0):
        self._spawn(n, (x0, x1), (self.bar_top, self.bar_top + _BAR_H), (-2.6 * power, 2.6 * power),
                    (-6.0 * power, -2.0 * power), 0.24, (22, 42), (0.55, 0.95), 0.05)

    def _embers(self, n, fill_x):
        if n <= 0 or fill_x < 2:
            return
        self._spawn(n, (0, fill_x), (self.bar_top - 2, self.bar_top + 1), (-0.25, 0.25), (-0.9, -0.3),
                    -0.012, (30, 60), (0.35, 0.7), 0.35)

    def _celebrate(self):
        now = time.perf_counter()
        self.shine_t0 = now
        self.full_glow = 1.6
        if self.W:
            self._burst(0, self.W, 90, power=1.2)
        if _Emoji.load():
            picks = random.sample(_EMOJI, len(_EMOJI)) + random.sample(_EMOJI, 3)
            for i, e in enumerate(picks):
                x = (i + 0.5) / len(picks) * (self.W or 560) + random.uniform(-12, 12)
                self.emoji.append({"e": e, "x": x, "y": float(self.bar_top),
                                   "vx": random.uniform(-1.1, 1.1), "vy": random.uniform(-4.6, -3.4),
                                   "t0": now + i * 0.045, "life": random.uniform(1.1, 1.5)})

    # ── loop ──

    def _alive(self) -> bool:
        return bool(self.anim_t0 or self.shine_t0 or self.flashes or self.emoji
                    or self.pending or len(self.p["x"]) or self.target > 0)

    def _wake(self, delay=_FAST_MS):
        if self.job is None and self.W and self._alive():
            self.job = self.after(delay, self._tick)

    def _tick(self):
        self.job = None
        now = time.perf_counter()
        dt = min((now - self.last) * 60, 3.0)
        self.last = now
        try:
            busy = self._step(now, dt)
            self._render(now)
        except tk.TclError:
            return  # canvas destroyed (next card / window closed)
        self._wake(_FAST_MS if busy else _IDLE_MS)

    def _step(self, now, dt) -> bool:
        """Advance animation state. Returns True while anything is fast-moving."""
        W = self.W
        prev_x = self.shown * W
        if self.anim_t0 is not None:
            t = min((now - self.anim_t0) * 1000 / _FILL_MS, 1.0)
            self.shown = self.start + (self.target - self.start) * _ease_out(t)
            if t >= 1.0:
                self.anim_t0 = None
        fill_x = self.shown * W

        # Head moving forward: spray, and ignite any tick it just reached.
        speed = fill_x - prev_x
        if speed > 0.05:
            self._spray(fill_x, int(2 + speed * 0.8), push=min(speed * 0.35, 2.5))
            for i, (x0, x1) in enumerate(self._segments()):
                if prev_x < x1 - 1 <= fill_x:
                    self.flashes.append((i, now))
                    self._burst(x0, x1, 18)

        # Smoulder at rest, more as the bar fills.
        frac = self.target
        if fill_x > 1:
            rate = (0.08 + 0.9 * frac ** 2) * dt
            self._embers(int(rate) + (random.random() < rate % 1), fill_x)
            spit = (0.04 + 0.45 * frac ** 2) * dt
            if random.random() < spit:
                self._spray(fill_x, random.randint(1, 3), push=0.4)

        self._flush_pending()
        p = self.p
        if len(p["x"]):
            p["px"], p["py"] = p["x"].copy(), p["y"].copy()
            drag = 0.972 ** dt
            p["vx"] *= drag
            p["vy"] = p["vy"] * drag + p["g"] * dt
            p["x"] += p["vx"] * dt
            p["y"] += p["vy"] * dt
            # Sparks that land on the lit part of the bar skitter off it.
            hit = (p["g"] > 0) & (p["vy"] > 0) & (p["py"] < self.bar_top) & (p["y"] >= self.bar_top) & (p["x"] <= fill_x)
            p["y"][hit] = self.bar_top - (p["y"][hit] - self.bar_top) * 0.3
            p["vy"][hit] *= -0.36
            p["vx"][hit] *= 0.75
            p["life"] -= dt
            keep = (p["life"] > 0) & (p["y"] < self.H + 3) & (p["y"] > -4) & (p["x"] > -4) & (p["x"] < W + 4)
            for k in p:
                p[k] = p[k][keep]

        self.flashes = [(i, t0) for i, t0 in self.flashes if (now - t0) * 1000 < _FLASH_MS]
        if self.shine_t0 and (now - self.shine_t0) * 1000 > _SHINE_MS:
            self.shine_t0 = None
        if self.full_glow > 1.0:
            self.full_glow = max(1.0, self.full_glow - 0.02 * dt)
        for e in self.emoji:
            if now >= e["t0"]:
                e["vy"] += 0.2 * dt
                e["x"] += e["vx"] * dt
                e["y"] += e["vy"] * dt
        self.emoji = [e for e in self.emoji if now - e["t0"] < e["life"]]

        return bool(self.anim_t0 or self.shine_t0 or self.flashes or self.emoji or len(p["x"]) > 40)

    # ── render ──

    def _render(self, now):
        if not self.W or self.photo is None:
            return
        W, H, top = self.W, self.H, self.bar_top
        bot = top + _BAR_H
        fill_x = self.shown * W
        frac = self.target
        buf = np.empty((H, W, 3), np.float32)
        buf[:] = self.bg_rgb

        # Track + fill, segment by segment. Fill runs dark → grade colour → hot head.
        xs = self.xs
        ramp = np.clip(xs / max(fill_x, 1.0), 0, 1)[:, None]
        fill_col = self.color * (0.42 + 0.58 * ramp)
        head = np.exp(-np.maximum(fill_x - xs, 0) / 16.0)[:, None] * (0.55 if self.anim_t0 else 0.3)
        fill_col = fill_col + (_WHITE - fill_col) * head
        cover = np.clip(fill_x - xs, 0, 1)[:, None]  # anti-aliased end pixel
        flash_by_seg = {i: math.exp(-(now - t0) * 1000 / (_FLASH_MS / 3)) for i, t0 in self.flashes}
        for i, (x0, x1) in enumerate(self._segments()):
            seg = slice(x0, x1)
            col = self.track_rgb * (1 - cover[seg]) + fill_col[seg] * cover[seg]
            if i in flash_by_seg:
                col = col + (_WHITE - col) * (0.75 * flash_by_seg[i]) * cover[seg]
            buf[top:bot, seg] = col
            buf[top, seg] = col + (_WHITE - col) * 0.22   # top highlight
            buf[bot - 1, seg] = col * 0.78                 # bottom shade

        # Bloom around the lit bar, breathing slightly along its length.
        if fill_x > 0:
            shimmer = 1 + 0.12 * np.sin(xs * 0.085 - now * 3.2)
            gx = np.where(xs <= fill_x, shimmer, np.exp(-((xs - fill_x) / 9.0) ** 2))
            strength = 0.16 + 0.34 * frac + 0.25 * max(self.full_glow - 1.0, 0)
            for i, f in flash_by_seg.items():
                x0, x1 = self._segments()[i]
                gx = gx + f * 1.4 * np.exp(-((xs - (x0 + x1) / 2) / ((x1 - x0) / 2)) ** 4)
            buf += strength * self.gy * gx[None, :, None] * self.color

        # White-hot head.
        if 0 < fill_x < W + 2:
            heat = 1.0 if self.anim_t0 else 0.4 + 0.12 * math.sin(now * 9) + 0.06 * random.random()
            cy = top + _BAR_H // 2
            self._stamp(buf, _HEAD_AURA, fill_x, cy, self.color * (0.55 * heat))
            self._stamp(buf, _HEAD_CORE, fill_x, cy, _WHITE * (0.75 * heat))

        # Shine sweep on completion.
        if self.shine_t0:
            t = (now - self.shine_t0) * 1000 / _SHINE_MS
            cx = -40 + t * (fill_x + 80)
            band = np.exp(-((xs - cx) / 20.0) ** 2) * (xs <= fill_x)
            buf[top - 1:bot + 1] += 0.85 * band[None, :, None] * _WHITE
            buf += 0.35 * self.gy * band[None, :, None] * _WHITE

        # Grade glows gold once the card is full.
        if self.full_glow > 0:
            pulse = 0.28 + 0.06 * math.sin(now * 2.4) + 0.3 * (self.full_glow - 1.0)
            self._stamp(buf, _GRADE_AURA, W - 10, 14, self.gold_rgb * pulse)

        # Sparks + embers: motion-blurred streaks into an emission layer, then halo.
        p = self.p
        if len(p["x"]):
            emit = np.zeros((H, W, 3), np.float32)
            age = 1 - p["life"] / p["max"]
            idx = np.clip((p["hot"] + (1 - p["hot"]) * age) * 63, 0, 63).astype(int)
            fade = np.clip(p["life"] / 6, 0, 1)
            flick = np.where(p["g"] < 0, 0.7 + 0.3 * np.random.random(len(age)), 1.0)
            col = self.lut[idx] * (p["b"] * fade * flick)[:, None]
            for s, w in zip(np.linspace(0, 1, 6), (0.2, 0.35, 0.5, 0.65, 0.85, 1.0)):
                x = np.rint(p["px"] + (p["x"] - p["px"]) * s).astype(int)
                y = np.rint(p["py"] + (p["y"] - p["py"]) * s).astype(int)
                ok = (x >= 0) & (x < W) & (y >= 0) & (y < H)
                np.add.at(emit, (y[ok], x[ok]), col[ok] * w)
            buf += emit * 0.85 + _blur(emit) * 2.0

        # Emoji: pop in with overshoot, arc, fade.
        for e in self.emoji:
            age = now - e["t0"]
            if age < 0:
                continue
            scale = 0.35 + 0.65 * _ease_out_back(min(age / 0.22, 1.0))
            alpha = min(1.0, (e["life"] - age) / (e["life"] * 0.35))
            px = max(int(_EMOJI_PX * scale), 4)
            rgb, a = _Emoji.sprite(e["e"], px)
            self._over(buf, rgb, a, e["x"], e["y"], alpha)

        np.clip(buf, 0, 255, out=buf)
        self.photo.paste(Image.fromarray(buf.astype(np.uint8)))

    @staticmethod
    def _bounds(buf, h, w, cx, cy):
        H, W = buf.shape[:2]
        x0, y0 = int(round(cx)) - w // 2, int(round(cy)) - h // 2
        bx0, by0 = max(x0, 0), max(y0, 0)
        bx1, by1 = min(x0 + w, W), min(y0 + h, H)
        if bx1 <= bx0 or by1 <= by0:
            return None
        return (slice(by0, by1), slice(bx0, bx1)), (slice(by0 - y0, by1 - y0), slice(bx0 - x0, bx1 - x0))

    def _stamp(self, buf, sprite, cx, cy, color):
        """Additively stamp a grey sprite tinted by `color`."""
        b = self._bounds(buf, *sprite.shape, cx, cy)
        if b:
            dst, src = b
            buf[dst] += sprite[src][..., None] * color

    def _over(self, buf, rgb, a, cx, cy, alpha):
        """Alpha-composite a premultiplied RGBA sprite."""
        b = self._bounds(buf, *a.shape[:2], cx, cy)
        if b:
            dst, src = b
            k = a[src] * alpha
            buf[dst] = buf[dst] * (1 - k) + rgb[src] * alpha
