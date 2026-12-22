
import pygame
import random
import math
import numpy as np

pygame.init()

# ==========================================
# CONFIGURATION
# ==========================================

WIDTH = 1200
HEIGHT = 800
FPS = 30

FONT_SIZE = 12
CELL_W = 8
CELL_H = 13

COLS = WIDTH // CELL_W
ROWS = HEIGHT // CELL_H

CENTER = COLS // 2
GROUND = ROWS - 12

screen = pygame.display.set_mode((WIDTH, HEIGHT))
pygame.display.set_caption("Winter Night")

clock = pygame.time.Clock()

font = pygame.font.SysFont(
    "Consolas", FONT_SIZE, bold=True
)

scene = pygame.Surface((WIDTH, HEIGHT))
glow = pygame.Surface((WIDTH, HEIGHT))

random.seed(42)

glyph_cache = {}

# ==========================================
# COLOR PALETTES
# ==========================================

TREE_COLORS = [
    (8, 55, 30),
    (12, 90, 45),
    (20, 130, 65),
    (30, 170, 85),
    (50, 205, 115),
    (90, 245, 150),
    (140, 255, 190)
]

LIGHT_COLORS = [
    (255, 65, 80),
    (255, 210, 70),
    (80, 220, 255),
    (255, 100, 190),
    (220, 255, 240)
]

FIREWORK_COLORS = [
    (255, 140, 45),
    (255, 65, 90),
    (75, 160, 255),
    (180, 100, 255),
    (100, 255, 190),
    (230, 240, 255),
    (255, 220, 90)
]

ASCII = " .:-=+*#%@"

# ==========================================
# ASCII RENDERER
# ==========================================

def draw_char(surface, char, x, y, color):

    if x < 0 or x >= COLS:
        return

    if y < 0 or y >= ROWS:
        return

    color = tuple(
        int(max(0, min(255, c)))
        for c in color
    )

    key = (char, color)

    if key not in glyph_cache:
        glyph_cache[key] = font.render(
            char, True, color
        )

    surface.blit(
        glyph_cache[key],
        (int(x * CELL_W), int(y * CELL_H))
    )


def glowing_char(char, x, y, color, radius=8):

    draw_char(scene, char, x, y, color)

    px = int(x * CELL_W + CELL_W / 2)
    py = int(y * CELL_H + CELL_H / 2)

    dim = tuple(int(c * 0.17) for c in color)

    pygame.draw.circle(
        glow, dim, (px, py), radius
    )


def scale_color(color, brightness):

    return tuple(
        max(0, min(255, int(c * brightness)))
        for c in color
    )


# ==========================================
# BACKGROUND GENERATION
# ==========================================

background = pygame.Surface((WIDTH, HEIGHT))

# Dark blue gradient
for y in range(HEIGHT):

    ratio = y / HEIGHT

    color = (
        int(2 + ratio * 3),
        int(4 + ratio * 10),
        int(12 + ratio * 28)
    )

    pygame.draw.line(
        background, color,
        (0, y), (WIDTH, y)
    )


# ==========================================
# DISTANT FOREST
# ==========================================

def generate_forest(base, spacing, height_range,
                    color):

    for center in range(0, COLS, spacing):

        height = random.randint(
            height_range[0],
            height_range[1]
        )

        width = height * 0.35

        for row in range(height):

            ratio = row / height
            half = int(width * ratio)

            for x in range(-half, half + 1):

                char = random.choice(
                    [".", ":", "|", "#", "+"]
                )

                brightness = random.uniform(
                    0.45, 1.0
                )

                draw_char(
                    background,
                    char,
                    center + x,
                    base - height + row,
                    scale_color(color, brightness)
                )


generate_forest(
    GROUND - 7, 10, (12, 27),
    (15, 35, 75)
)

generate_forest(
    GROUND - 2, 14, (15, 25),
    (25, 65, 125)
)

# ==========================================
# SNOWY GROUND
# ==========================================

for y in range(GROUND - 2, ROWS):

    for x in range(COLS):

        wave = (
            math.sin(x * 0.14 + y * 0.7)
            + math.sin(x * 0.04 - y)
        )

        brightness = (
            0.5
            + random.random() * 0.6
            + wave * 0.15
        )

        char = random.choice(
            [".", ".", ":", "-", "_", "="]
        )

        draw_char(
            background,
            char,
            x, y,
            scale_color(
                (45, 100, 185),
                brightness
            )
        )


# ==========================================
# MOON
# ==========================================

MOON_X = 30
MOON_Y = 10

for y in range(MOON_Y - 6, MOON_Y + 7):

    for x in range(MOON_X - 12, MOON_X + 13):

        distance = math.sqrt(
            ((x - MOON_X) * 0.6) ** 2
            + (y - MOON_Y) ** 2
        )

        if distance < 5.5:

            brightness = 1 - distance * 0.035

            draw_char(
                background,
                random.choice(["=", "#", "%"]),
                x, y,
                scale_color(
                    (190, 220, 255),
                    brightness
                )
            )


# ==========================================
# TWINKLING STARS
# ==========================================

stars = []

for _ in range(320):

    stars.append({
        "x": random.randrange(COLS),
        "y": random.randrange(GROUND - 15),
        "phase": random.uniform(0, math.tau),
        "speed": random.uniform(0.5, 2.5),
        "char": random.choice([".", ".", "+", "*"])
    })


# ==========================================
# FALLING SNOW
# ==========================================

snow = []

for _ in range(270):

    snow.append({
        "x": random.uniform(0, COLS),
        "y": random.uniform(0, ROWS),
        "speed": random.uniform(1.5, 7),
        "size": random.choice([1, 1, 1, 2]),
        "phase": random.uniform(0, math.tau)
    })


# ==========================================
# CHRISTMAS TREE GENERATION
# ==========================================

tree = {}

TREE_TOP = 13
TREE_BOTTOM = GROUND - 4
TREE_HEIGHT = TREE_BOTTOM - TREE_TOP

# Overlapping layers create natural branches
for tier in range(8):

    top = TREE_TOP + tier * 5

    height = 15 + tier * 1.4
    max_width = 8 + tier * 4.1

    for row in range(int(height)):

        y = top + row

        if y > TREE_BOTTOM:
            continue

        ratio = row / height

        half = int(
            max_width * ratio
            + math.sin(row * 1.4) * 1.5
        )

        for x in range(-half, half + 1):

            nx = CENTER + x

            edge = abs(x) / max(half, 1)

            lighting = (
                0.75
                + 0.25 * math.cos(x * 0.12)
                - edge * 0.24
            )

            color = scale_color(
                random.choice(TREE_COLORS),
                lighting
            )

            char = random.choice(
                ["#", "%", "=", "-", "+", "*", "@"]
            )

            tree[(nx, y)] = (char, color)


# ==========================================
# CHRISTMAS LIGHTS
# ==========================================

lights = []

tree_positions = list(tree.keys())

for x, y in random.sample(tree_positions, 180):

    lights.append({
        "x": x,
        "y": y,
        "color": random.choice(LIGHT_COLORS),
        "phase": random.uniform(0, math.tau),
        "speed": random.uniform(1, 3)
    })


# ==========================================
# GOLDEN GARLANDS
# ==========================================

garlands = []

for level in range(7):

    base_y = TREE_TOP + 10 + level * 7

    for x in range(CENTER - 45, CENTER + 46):

        y = int(
            base_y
            + math.sin(
                (x - CENTER) * 0.12 + level
            ) * 3
        )

        if (x, y) in tree:
            garlands.append((x, y))


# ==========================================
# LARGE CHRISTMAS ORNAMENTS
# ==========================================

baubles = []

for x, y in random.sample(tree_positions, 35):

    if y < TREE_TOP + 5:
        continue

    if all(
        (x + dx, y + dy) in tree
        for dx in range(-2, 3)
        for dy in range(3)
    ):

        baubles.append(
            (x, y, random.choice(LIGHT_COLORS))
        )


def draw_bauble(x, y, color):

    pattern = [
        " .-. ",
        "(###)",
        " '=' "
    ]

    for row, line in enumerate(pattern):

        for col, char in enumerate(line):

            if char != " ":

                brightness = (
                    1.0 if row == 0 else 0.65
                )

                draw_char(
                    scene,
                    char,
                    x + col - 2,
                    y + row,
                    scale_color(color, brightness)
                )

    glowing_char(
        "*", x - 1, y + 1,
        (240, 250, 255), 5
    )


# ==========================================
# CHRISTMAS PRESENTS
# ==========================================

presents = [
    (CENTER - 77, 14, 12, (190, 65, 40)),
    (CENTER - 63, 17, 10, (195, 35, 60)),
    (CENTER - 44, 12, 7, (210, 110, 35)),
    (CENTER + 22, 13, 8, (180, 45, 75)),
    (CENTER + 37, 22, 12, (215, 40, 45)),
    (CENTER + 60, 13, 9, (150, 45, 65))
]


def draw_present(x, width, height, color):

    bottom = GROUND + 5
    top = bottom - height

    ribbon = random_ribbon_color(color)

    # Main body
    for row in range(height):

        for col in range(width):

            border = (
                col == 0
                or col == width - 1
                or row == height - 1
                or row == 0
            )

            ribbon_area = (
                abs(col - width // 2) <= 1
            )

            if ribbon_area:

                c = ribbon
                char = "="

            elif border:

                c = scale_color(color, 1.3)

                char = (
                    "|" if col in (0, width - 1)
                    else "-"
                )

            else:

                shade = 0.65 + (
                    0.3 * math.cos(
                        col / width * math.pi
                    )
                )

                c = scale_color(color, shade)
                char = "#" if row % 2 else "="

            draw_char(
                scene, char,
                x + col, top + row, c
            )

    # Lid
    for col in range(-1, width + 1):

        draw_char(
            scene, "=",
            x + col, top,
            scale_color(color, 1.4)
        )

    # Ribbon and bow
    bow = [
        " _   _ ",
        "( \\ / )",
        " \\ V / ",
        "  / \\  "
    ]

    for row, line in enumerate(bow):

        for col, char in enumerate(line):

            if char != " ":

                draw_char(
                    scene,
                    char,
                    x + width // 2 - 3 + col,
                    top - 4 + row,
                    ribbon
                )


def random_ribbon_color(color):

    if color[0] > 200:
        return (255, 215, 100)

    return (210, 230, 255)


# ==========================================
# FIREWORK PARTICLE SYSTEM
# ==========================================

rockets = []
firework_particles = []
explosion_flashes = []


def launch_firework(side=None):

    if side is None:
        side = random.choice([-1, 1])

    if side == -1:

        x = random.uniform(18, CENTER - 48)

    else:

        x = random.uniform(
            CENTER + 48, COLS - 18
        )

    rockets.append({
        "x": x,
        "y": float(GROUND),
        "target": random.uniform(10, 29),
        "color": random.choice(FIREWORK_COLORS),
        "speed": random.uniform(40, 55),
        "trail": []
    })


def explode_firework(x, y, color):

    pattern = random.choice([
        "sphere",
        "ring",
        "chrysanthemum",
        "double"
    ])

    explosion_flashes.append({
        "x": x,
        "y": y,
        "life": 0.25,
        "color": color
    })

    amount = 320

    for i in range(amount):

        angle = random.uniform(0, math.tau)

        if pattern == "ring":

            speed = random.uniform(17, 21)

        elif pattern == "double":

            speed = random.choice([
                random.uniform(7, 11),
                random.uniform(18, 23)
            ])

        elif pattern == "chrysanthemum":

            speed = random.uniform(10, 25)

        else:

            speed = (
                math.sqrt(random.random()) * 23
            )

        life = random.uniform(1.8, 3.0)

        firework_particles.append({
            "x": x,
            "y": y,
            "vx": math.cos(angle) * speed,
            "vy": math.sin(angle) * speed * 0.6,
            "color": color,
            "life": life,
            "max_life": life,
            "trail": [],
            "char": random.choice(
                ["=", "-", "*", "+", "#"]
            )
        })


def update_fireworks(dt, elapsed):

    # Rising rockets
    for rocket in rockets[:]:

        rocket["trail"].append(
            (rocket["x"], rocket["y"])
        )

        rocket["trail"] = rocket["trail"][-12:]

        rocket["y"] -= rocket["speed"] * dt

        for i, (x, y) in enumerate(
            rocket["trail"]
        ):

            brightness = (
                i / max(len(rocket["trail"]), 1)
            )

            draw_char(
                scene, "|", x, y,
                scale_color(
                    rocket["color"], brightness
                )
            )

        glowing_char(
            "*",
            rocket["x"],
            rocket["y"],
            (255, 240, 200),
            10
        )

        if rocket["y"] <= rocket["target"]:

            explode_firework(
                rocket["x"],
                rocket["y"],
                rocket["color"]
            )

            rockets.remove(rocket)

    # Expanding fireworks
    for particle in firework_particles[:]:

        particle["trail"].append(
            (particle["x"], particle["y"])
        )

        particle["trail"] = particle["trail"][-7:]

        particle["x"] += particle["vx"] * dt
        particle["y"] += particle["vy"] * dt

        # Gravity and air resistance
        particle["vy"] += 2.8 * dt

        particle["vx"] *= math.exp(-0.4 * dt)
        particle["vy"] *= math.exp(-0.12 * dt)

        particle["life"] -= dt

        if particle["life"] <= 0:

            firework_particles.remove(particle)
            continue

        ratio = (
            particle["life"]
            / particle["max_life"]
        )

        flicker = (
            0.8
            + 0.2 * math.sin(
                elapsed * 16 + particle["x"]
            )
        )

        brightness = min(1, ratio * 2) * flicker

        color = scale_color(
            particle["color"], brightness
        )

        # Firework trails
        for i, (x, y) in enumerate(
            particle["trail"]
        ):

            trail_brightness = (
                i / max(len(particle["trail"]), 1)
            ) * 0.45

            draw_char(
                scene,
                "-",
                x, y,
                scale_color(
                    color, trail_brightness
                )
            )

        glowing_char(
            particle["char"],
            particle["x"],
            particle["y"],
            color,
            5
        )

    # Bright flash when a firework explodes
    for flash in explosion_flashes[:]:

        flash["life"] -= dt

        if flash["life"] <= 0:

            explosion_flashes.remove(flash)
            continue

        radius = int(
            35 * flash["life"] / 0.25
        )

        pygame.draw.circle(
            glow,
            scale_color(flash["color"], 0.4),
            (
                int(flash["x"] * CELL_W),
                int(flash["y"] * CELL_H)
            ),
            max(radius, 1)
        )


# ==========================================
# TREE STAR
# ==========================================

def draw_star(elapsed):

    pattern = [
        "    *    ",
        "    |    ",
        " \\  |  / ",
        "  \\ | /  ",
        "---***---",
        "  / | \\  ",
        " /  |  \\ ",
        "    |    ",
        "    *    "
    ]

    brightness = (
        0.8 + 0.2 * math.sin(elapsed * 3)
    )

    color = scale_color(
        (255, 220, 110),
        brightness
    )

    for row, line in enumerate(pattern):

        for col, char in enumerate(line):

            if char != " ":

                glowing_char(
                    char,
                    CENTER + col - 4,
                    TREE_TOP - 9 + row,
                    color,
                    9
                )


# ==========================================
# MAIN ANIMATION LOOP
# ==========================================

running = True
elapsed = 0.0
launch_timer = 0.0

launch_firework(-1)
launch_firework(1)

while running:

    dt = min(
        clock.tick(FPS) / 1000.0,
        0.05
    )

    elapsed += dt
    launch_timer += dt

    # Prevent excessive glyph cache growth
    if len(glyph_cache) > 25000:
        glyph_cache.clear()

    # ======================================
    # EVENTS
    # ======================================

    for event in pygame.event.get():

        if event.type == pygame.QUIT:
            running = False

        elif event.type == pygame.KEYDOWN:

            if event.key == pygame.K_ESCAPE:
                running = False

            elif event.key == pygame.K_SPACE:

                launch_firework(-1)
                launch_firework(1)

            elif event.key == pygame.K_F11:

                pygame.display.toggle_fullscreen()

        elif event.type == pygame.MOUSEBUTTONDOWN:

            mx, my = pygame.mouse.get_pos()

            explode_firework(
                mx / CELL_W,
                my / CELL_H,
                random.choice(FIREWORK_COLORS)
            )

    # Reset frame
    scene.blit(background, (0, 0))
    glow.fill((0, 0, 0))

    # ======================================
    # STARS
    # ======================================

    for star in stars:

        brightness = (
            0.5
            + 0.5 * math.sin(
                elapsed * star["speed"]
                + star["phase"]
            )
        )

        draw_char(
            scene,
            star["char"],
            star["x"],
            star["y"],
            scale_color(
                (160, 190, 240),
                brightness
            )
        )

    # ======================================
    # FIREWORKS
    # ======================================

    if launch_timer >= 1.3:

        launch_firework()

        if random.random() < 0.45:
            launch_firework()

        launch_timer = 0

    update_fireworks(dt, elapsed)

    # ======================================
    # TREE TRUNK
    # ======================================

    for y in range(
        TREE_BOTTOM - 3,
        GROUND + 2
    ):

        for x in range(CENTER - 4, CENTER + 5):

            draw_char(
                scene,
                "#",
                x, y,
                (110, 65, 35)
            )

    # ======================================
    # TREE BODY
    # ======================================

    for (x, y), (char, color) in tree.items():

        draw_char(scene, char, x, y, color)

    # ======================================
    # GARLANDS
    # ======================================

    for x, y in garlands:

        brightness = (
            0.8
            + 0.2 * math.sin(
                elapsed * 2 + x * 0.1
            )
        )

        draw_char(
            scene,
            "~",
            x, y,
            scale_color(
                (255, 195, 75),
                brightness
            )
        )

    # ======================================
    # ORNAMENTS
    # ======================================

    for x, y, color in baubles:

        draw_bauble(x, y, color)

    # ======================================
    # BLINKING LIGHTS
    # ======================================

    for light in lights:

        brightness = (
            0.55
            + 0.45 * math.sin(
                elapsed * light["speed"]
                + light["phase"]
            )
        )

        color = scale_color(
            light["color"],
            brightness
        )

        glowing_char(
            "*",
            light["x"],
            light["y"],
            color,
            7
        )

    # Star
    draw_star(elapsed)

    # ======================================
    # PRESENTS
    # ======================================

    for present in presents:

        draw_present(*present)

    # ======================================
    # SNOWFALL
    # ======================================

    for flake in snow:

        flake["y"] += flake["speed"] * dt

        flake["x"] += math.sin(
            elapsed * 0.8 + flake["phase"]
        ) * dt * 1.7

        if flake["y"] >= ROWS:

            flake["y"] = 0
            flake["x"] = random.uniform(0, COLS)

        if flake["x"] >= COLS:
            flake["x"] = 0

        if flake["x"] < 0:
            flake["x"] = COLS - 1

        char = (
            "*" if flake["size"] == 2 else "."
        )

        color = (
            (245, 250, 255)
            if flake["size"] == 2
            else (155, 185, 225)
        )

        draw_char(
            scene,
            char,
            flake["x"],
            flake["y"],
            color
        )

    # ======================================
    # CINEMATIC BLOOM EFFECT
    # ======================================

    small_glow = pygame.transform.smoothscale(
        glow,
        (WIDTH // 8, HEIGHT // 8)
    )

    soft_glow = pygame.transform.smoothscale(
        small_glow,
        (WIDTH, HEIGHT)
    )

    screen.blit(scene, (0, 0))

    screen.blit(
        soft_glow,
        (0, 0),
        special_flags=pygame.BLEND_RGB_ADD
    )

    # ======================================
    # CRT SCANLINE EFFECT
    # ======================================

    for y in range(0, HEIGHT, 4):

        pygame.draw.line(
            screen,
            (2, 4, 9),
            (0, y),
            (WIDTH, y)
        )

    pygame.display.flip()

pygame.quit()
