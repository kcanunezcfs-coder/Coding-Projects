import pygame
import math
import random
from functools import lru_cache

pygame.init()

# ==========================================
# CONFIG
# ==========================================

WIDTH = 1100
HEIGHT = 850
FPS = 30

CELL_W = 6
CELL_H = 9

COLS = WIDTH // CELL_W
ROWS = HEIGHT // CELL_H

screen = pygame.display.set_mode((WIDTH, HEIGHT))
pygame.display.set_caption("ASCII Stargazer Bouquet")

clock = pygame.time.Clock()
font = pygame.font.SysFont("Consolas", 10, bold=True)

ASCII = ".,:;-~=+*#%@"
random.seed(21)

BLOOM_DURATION = 18.0

# ==========================================
# COLORS
# ==========================================

BLACK = (0, 0, 0)

DARK_PINK = (145, 10, 62)
HOT_PINK = (255, 60, 145)
SOFT_PINK = (255, 150, 200)
WHITE_PINK = (255, 230, 242)
CRIMSON = (120, 8, 40)

GREEN = (45, 130, 65)
LIGHT_GREEN = (110, 205, 120)
DEEP_GREEN = (20, 85, 38)

GOLD = (245, 195, 65)
BROWN = (155, 105, 35)

WRAP_PINK = (255, 185, 215)
WRAP_PINK_DARK = (230, 130, 180)
WRAP_PINK_LIGHT = (255, 220, 235)
RIBBON_PINK = (255, 95, 165)

# ==========================================
# BUFFER RENDERER
# ==========================================

buffer = {}

@lru_cache(maxsize=20000)
def glyph(char, color):
    return font.render(char, True, color)

def clamp(x, lo=0.0, hi=1.0):
    return max(lo, min(hi, x))

def smoothstep(x):
    x = clamp(x)
    return x * x * (3 - 2 * x)

def mix(a, b, t):
    t = clamp(t)
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))

def shade(color, amt):
    return tuple(max(0, min(255, int(c * amt))) for c in color)

def quantize(color):
    return tuple(max(0, min(255, int(c / 8) * 8)) for c in color)

def put_char(px, py, z, char, color):
    gx = int(px / CELL_W)
    gy = int(py / CELL_H)

    if gx < 0 or gx >= COLS or gy < 0 or gy >= ROWS:
        return

    key = (gx, gy)
    if key in buffer and buffer[key][0] > z:
        return

    buffer[key] = (z, char, quantize(color))

def draw_buffer():
    for (gx, gy), (_, char, color) in buffer.items():
        screen.blit(glyph(char, color), (gx * CELL_W, gy * CELL_H))

# ==========================================
# PARTICLES
# ==========================================

particles = []
for _ in range(90):
    particles.append({
        "x": random.uniform(0, WIDTH),
        "y": random.uniform(0, HEIGHT),
        "speed": random.uniform(6, 20),
        "phase": random.uniform(0, math.tau),
        "char": random.choice([".", ".", ".", "+", "*"])
    })

def update_particles(dt, t):
    for p in particles:
        p["y"] -= p["speed"] * dt
        p["x"] += math.sin(t + p["phase"]) * dt * 5

        if p["y"] < 0:
            p["y"] = HEIGHT
            p["x"] = random.uniform(0, WIDTH)

        brightness = 0.25 + 0.25 * math.sin(t * 1.3 + p["phase"])
        color = shade((255, 120, 185), 0.35 + brightness)
        put_char(p["x"], p["y"], -1000, p["char"], color)

# ==========================================
# PRECOMPUTED PETAL SAMPLES
# ==========================================

PETAL_SAMPLES = []
for petal in range(6):
    samples = []
    for i in range(70):
        u = i / 69
        for j in range(36):
            v = j / 35 * 2 - 1
            noise = random.random()
            freckle = (
                random.random() < 0.07
                and 0.18 < u < 0.72
                and abs(v) < 0.75
            )
            samples.append((u, v, noise, freckle))
    PETAL_SAMPLES.append(samples)

# ==========================================
# HELPERS
# ==========================================

def petal_color(u, v, freckle, noise):
    edge = abs(v)

    color = mix(DARK_PINK, HOT_PINK, smoothstep(u * 3))
    color = mix(color, SOFT_PINK, smoothstep(u * 0.85))

    white_edge = smoothstep((edge - 0.60) / 0.40)
    color = mix(color, WHITE_PINK, white_edge)

    if abs(v) < 0.045:
        color = mix(color, WHITE_PINK, 0.35)

    if freckle:
        color = CRIMSON

    lighting = 0.78 + 0.22 * (1 - abs(v)) + noise * 0.10
    return shade(color, lighting)

def edge_char(noise):
    if noise < 0.33:
        return "+"
    elif noise < 0.66:
        return "*"
    return ":"

# ==========================================
# BOUQUET WRAP
# ==========================================

def draw_wrap(cx, cy, t):
    """
    Draws pink bouquet wrapper in front of stems.
    """
    top_y = cy + 40
    bottom_y = HEIGHT - 55

    # Left flap
    left_tri = [
        (cx - 20, top_y),
        (cx - 210, bottom_y - 40),
        (cx - 35, bottom_y)
    ]

    # Right flap
    right_tri = [
        (cx + 20, top_y),
        (cx + 35, bottom_y),
        (cx + 210, bottom_y - 40)
    ]

    # Inner center wrap
    center_tri = [
        (cx - 25, top_y + 30),
        (cx + 25, top_y + 30),
        (cx, bottom_y)
    ]

    fill_triangle_ascii(left_tri, WRAP_PINK_DARK, WRAP_PINK_LIGHT, z=35, flip=False)
    fill_triangle_ascii(right_tri, WRAP_PINK_DARK, WRAP_PINK_LIGHT, z=36, flip=True)
    fill_triangle_ascii(center_tri, WRAP_PINK, WRAP_PINK_LIGHT, z=37, flip=False)

    # Top folded edge
    for x in range(-35, 36, 6):
        put_char(cx + x, top_y + 28 + math.sin(x * 0.09 + t) * 2, 40, "~", WRAP_PINK_LIGHT)

    # Ribbon center
    ribbon_y = bottom_y - 65
    for x in range(-42, 43, 6):
        put_char(cx + x, ribbon_y, 45, "=", RIBBON_PINK)
        put_char(cx + x, ribbon_y + 10, 45, "=", shade(RIBBON_PINK, 0.85))

    # Ribbon bow
    bow_lines = [
        "  _   _  ",
        " / \\ / \\ ",
        "(   V   )",
        " \\     / ",
        "  \\___/  "
    ]
    for row, line in enumerate(bow_lines):
        for col, ch in enumerate(line):
            if ch != " ":
                put_char(cx + (col - 4) * 6, ribbon_y - 28 + row * 8, 47, ch, RIBBON_PINK)

    # Ribbon tails
    tail_left = [(cx - 18, ribbon_y + 10), (cx - 55, ribbon_y + 65)]
    tail_right = [(cx + 18, ribbon_y + 10), (cx + 55, ribbon_y + 65)]
    draw_ascii_line(*tail_left[0], *tail_left[1], 44, RIBBON_PINK)
    draw_ascii_line(*tail_right[0], *tail_right[1], 44, RIBBON_PINK)
    draw_ascii_line(tail_left[0][0] - 8, tail_left[0][1] + 8, tail_left[1][0] - 8, tail_left[1][1], 44, shade(RIBBON_PINK, 0.75))
    draw_ascii_line(tail_right[0][0] + 8, tail_right[0][1] + 8, tail_right[1][0] + 8, tail_right[1][1], 44, shade(RIBBON_PINK, 0.75))

def fill_triangle_ascii(points, base_color, hi_color, z=0, flip=False):
    xs = [p[0] for p in points]
    ys = [p[1] for p in points]

    min_x = int(min(xs))
    max_x = int(max(xs))
    min_y = int(min(ys))
    max_y = int(max(ys))

    p1, p2, p3 = points

    def sign(px, py, a, b):
        return (px - b[0]) * (a[1] - b[1]) - (a[0] - b[0]) * (py - b[1])

    def inside(px, py):
        d1 = sign(px, py, p1, p2)
        d2 = sign(px, py, p2, p3)
        d3 = sign(px, py, p3, p1)
        has_neg = (d1 < 0) or (d2 < 0) or (d3 < 0)
        has_pos = (d1 > 0) or (d2 > 0) or (d3 > 0)
        return not (has_neg and has_pos)

    for y in range(min_y, max_y, CELL_H):
        for x in range(min_x, max_x, CELL_W):
            if inside(x, y):
                t = (y - min_y) / max(1, (max_y - min_y))
                color = mix(hi_color, base_color, t)

                # Fold/texture
                wave = math.sin((x * 0.03) + (y * 0.02))
                color = shade(color, 0.85 + 0.15 * (wave + 1) / 2)

                if flip:
                    chars = ["/", "/", "#", "%", "=", ":"]
                else:
                    chars = ["\\", "\\", "#", "%", "=", ":"]
                ch = random.choice(chars)
                put_char(x, y, z + t * 2, ch, color)

def draw_ascii_line(x1, y1, x2, y2, z, color):
    steps = int(max(abs(x2 - x1), abs(y2 - y1)) / 6) + 1
    for i in range(steps + 1):
        t = i / max(1, steps)
        x = x1 + (x2 - x1) * t
        y = y1 + (y2 - y1) * t
        ch = "/" if x2 < x1 else "\\"
        put_char(x, y, z, ch, color)

# ==========================================
# STEMS + LEAVES
# ==========================================

def draw_stem(base_x, top_x, top_y):
    bottom_y = HEIGHT - 70
    for y in range(int(top_y), bottom_y, 4):
        u = (y - top_y) / max(1, (bottom_y - top_y))
        x = top_x + (base_x - top_x) * u + math.sin(u * 5) * 3
        width = 4 + 2 * u

        for off in range(-int(width), int(width) + 1, 3):
            lighting = 0.55 + 0.45 * (1 - abs(off) / max(1, width))
            put_char(x + off, y, -40, "|", shade(GREEN, lighting))

def draw_leaf(anchor_x, anchor_y, direction, length, width, sway):
    for i in range(60):
        u = i / 59
        leaf_w = (math.sin(math.pi * u) ** 0.9) * width
        bend = -length * 0.42 * u - math.sin(math.pi * u) * 18

        for j in range(16):
            v = j / 15 * 2 - 1
            x = anchor_x + direction * length * u + math.sin(sway + u) * 2
            y = anchor_y + bend + v * leaf_w

            if abs(v) < 0.12:
                ch = "-"
                color = LIGHT_GREEN
            else:
                ch = ASCII[min(len(ASCII)-1, 3 + int((1 - abs(v)) * 4))]
                color = shade(DEEP_GREEN, 0.8 + 0.3 * (1 - abs(v)))

            put_char(x, y, -35, ch, color)

# ==========================================
# FLOWER
# ==========================================

def draw_stamens(cx, cy, progress, rot=0.0, scale=1.0):
    vis = smoothstep((progress - 0.20) / 0.65)
    if vis <= 0:
        return

    for idx in range(6):
        angle = idx * math.tau / 6 + 0.25 + rot
        length = 70 * scale * vis + math.sin(idx * 3) * 5

        for i in range(50):
            u = i / 49
            x = cx + math.cos(angle) * length * u
            y = cy + math.sin(angle) * length * u - 14 * u
            z = 180 + u * 28
            color = mix(LIGHT_GREEN, GOLD, u)
            put_char(x, y, z, "+", color)

        tip_x = cx + math.cos(angle) * length
        tip_y = cy + math.sin(angle) * length - 14

        for a in range(-8, 9, 3):
            for b in range(-4, 5, 3):
                if (a / 8) ** 2 + (b / 4) ** 2 < 1:
                    color = mix(BROWN, GOLD, 0.6)
                    put_char(tip_x + a, tip_y + b, 250, "#", color)

def draw_petal(index, cx, cy, progress, t, rot=0.0, scale=1.0):
    angle = index * math.tau / 6 - math.pi / 2 + rot
    angle += math.sin(t * 0.4) * 0.04

    delay = index * 0.035
    opening = smoothstep((progress - delay) / (1 - delay))

    bloom_angle = 0.18 + opening * 1.45
    length = 165 * scale
    if index % 2 == 0:
        length *= 0.94

    cos_a = math.cos(angle)
    sin_a = math.sin(angle)

    for u, v, noise, freckle in PETAL_SAMPLES[index]:
        shape = (math.sin(math.pi * u) ** 0.88)
        width = shape * 46 * (0.22 + 0.78 * opening) * scale

        ruffle = math.sin(u * 25 + index) * (abs(v) ** 4) * 3
        radial = 6 + length * u * math.sin(bloom_angle)
        z = length * u * math.cos(bloom_angle)

        curl = smoothstep((u - 0.60) / 0.40) * opening * 58 * scale
        z -= curl
        z += abs(v) ** 2 * 16 * shape

        sideways = v * width + ruffle

        x = radial * cos_a - sideways * sin_a
        y = radial * sin_a + sideways * cos_a

        perspective = 1 + z * 0.0014
        px = cx + x * perspective
        py = cy + y * perspective - z * 0.24

        color = petal_color(u, v, freckle, noise)

        density = 0.35 + 0.40 * (1 - abs(v)) + noise * 0.20
        ch_idx = int(clamp(density) * (len(ASCII) - 1))
        ch = ASCII[ch_idx]

        if abs(v) > 0.95:
            ch = edge_char(noise)
        if freckle:
            ch = "."

        put_char(px, py, z, ch, color)

def draw_flower(cx, cy, progress, t, rot=0.0, scale=1.0):
    for idx in range(6):
        draw_petal(idx, cx, cy, progress, t, rot, scale)
    draw_stamens(cx, cy, progress, rot, scale)

# ==========================================
# MESSAGE
# ==========================================

SHOW_MESSAGE = True
MESSAGE = "I coded you flowers."

message_font = pygame.font.SysFont("Georgia", 22, italic=True)

def draw_message(t):
    if not SHOW_MESSAGE:
        return
    if t < BLOOM_DURATION + 2:
        return

    alpha = int(smoothstep((t - BLOOM_DURATION - 2) / 4) * 230)
    text = message_font.render(MESSAGE, True, (255, 185, 220))
    text.set_alpha(alpha)
    screen.blit(text, (WIDTH // 2 - text.get_width() // 2, HEIGHT - 35))

# ==========================================
# MAIN LOOP
# ==========================================

running = True
elapsed = 0.0

# Bouquet layout
bouquet_cx = WIDTH / 2 + 10
bouquet_cy = HEIGHT * 0.34

# Flower heads (3 lilies)
flowers = [
    {
        "x": bouquet_cx - 145,
        "y": bouquet_cy + 45,
        "rot": -0.62,
        "scale": 0.95,
        "delay": 0.00,
        "stem_base": bouquet_cx - 25
    },
    {
        "x": bouquet_cx,
        "y": bouquet_cy - 10,
        "rot": 0.00,
        "scale": 1.08,
        "delay": 0.10,
        "stem_base": bouquet_cx
    },
    {
        "x": bouquet_cx + 145,
        "y": bouquet_cy + 45,
        "rot": 0.62,
        "scale": 0.95,
        "delay": 0.20,
        "stem_base": bouquet_cx + 25
    }
]

while running:
    dt = min(clock.tick(FPS) / 1000.0, 0.1)
    elapsed += dt

    for event in pygame.event.get():
        if event.type == pygame.QUIT:
            running = False

        elif event.type == pygame.KEYDOWN:
            if event.key == pygame.K_ESCAPE:
                running = False
            elif event.key == pygame.K_SPACE:
                elapsed = 0.0
            elif event.key == pygame.K_f:
                pygame.display.toggle_fullscreen()

    screen.fill(BLACK)
    buffer.clear()

    base_progress = clamp(elapsed / BLOOM_DURATION)

    # Background particles
    update_particles(dt, elapsed)

    # Stems first (behind wrap)
    for f in flowers:
        draw_stem(
            base_x=f["stem_base"],
            top_x=f["x"],
            top_y=f["y"] + 70
        )

    # Leaves
    draw_leaf(bouquet_cx - 10, HEIGHT - 165, -1, 170, 25, elapsed)
    draw_leaf(bouquet_cx + 25, HEIGHT - 245, 1, 180, 28, elapsed)
    draw_leaf(bouquet_cx - 25, HEIGHT - 305, -1, 135, 20, elapsed)
    draw_leaf(bouquet_cx + 12, HEIGHT - 355, 1, 120, 18, elapsed)

    # Pink bouquet wrap in front of stems
    draw_wrap(bouquet_cx, bouquet_cy + 85, elapsed)

    # Flowers in front
    for f in flowers:
        prog = clamp((elapsed - f["delay"] * BLOOM_DURATION) / BLOOM_DURATION)
        draw_flower(f["x"], f["y"], prog, elapsed, f["rot"], f["scale"])

    draw_buffer()
    draw_message(elapsed)

    pygame.display.flip()

pygame.quit()