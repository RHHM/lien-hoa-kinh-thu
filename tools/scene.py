"""Generate an animated Pure Land panorama SVG for each mock-up palette."""
import random, sys

W, H = 1440, 880
CX = 720


def lotus(x, y, s, petal, edge, glow=None, cls=""):
    out = []
    if glow:
        out.append(f'<circle class="pulse" cx="{x}" cy="{y-18*s:.1f}" r="{36*s:.1f}" fill="{glow}" opacity="0.18"/>')
    g = f'<g transform="translate({x} {y}) scale({s})" stroke="{edge}" stroke-width="{1.2/s:.2f}">'
    p = []
    # back row wide petals
    for a in (-62, -40, 40, 62):
        p.append(f'<path transform="rotate({a})" d="M0 0C-14-14-14-38 0-52C14-38 14-14 0 0z" fill="{petal}" opacity="0.85"/>')
    for a in (-20, 0, 20):
        p.append(f'<path transform="rotate({a})" d="M0 0C-16-18-16-46 0-62C16-46 16-18 0 0z" fill="{petal}"/>')
    p.append(f'<path d="M-40 0C-26 8 26 8 40 0" fill="none" stroke-width="{2/s:.2f}"/>')
    return "".join(out) + g + "".join(p) + "</g>"


def jewel_tree(x, base, h, canopy, trunk, jewels, rnd, scale=1.0):
    r = 46 * scale
    top = base - h
    o = [f'<path d="M{x} {base}C{x-4} {base-h*0.5} {x+4} {top+20} {x} {top}" stroke="{trunk}" stroke-width="{7*scale:.1f}" fill="none"/>']
    for dx, dy, rr in ((0, -r * 0.4, r), (-r * 0.75, 0, r * 0.75), (r * 0.75, 0, r * 0.75)):
        o.append(f'<circle cx="{x+dx:.1f}" cy="{top+dy:.1f}" r="{rr:.1f}" fill="{canopy}"/>')
    # pearl nets
    for k in (-0.6, 0, 0.6):
        px = x + k * r
        for j in range(5):
            o.append(f'<circle cx="{px:.1f}" cy="{top+r*0.55+j*7*scale:.1f}" r="{1.6*scale:.1f}" fill="#FFF6DD" opacity="0.9"/>')
    for _ in range(9):
        jx = x + rnd.uniform(-r * 1.2, r * 1.2)
        jy = top + rnd.uniform(-r * 1.1, r * 0.5)
        c = rnd.choice(jewels)
        d = rnd.uniform(0, 4)
        o.append(f'<circle class="twinkle" style="animation-delay:-{d:.1f}s" cx="{jx:.1f}" cy="{jy:.1f}" r="{rnd.uniform(3,5.5)*scale:.1f}" fill="{c}"/>')
    return "".join(o)


def pavilion(x, base, s, wall, roof, trim):
    o = [f'<g transform="translate({x} {base}) scale({s})">']
    # platform
    o.append(f'<rect x="-90" y="-14" width="180" height="14" fill="{trim}"/>')
    tiers = [(-14, 70, 46), (-78, 52, 34), (-130, 36, 26)]
    for (y, hw, hh) in tiers:
        o.append(f'<rect x="{-hw+10}" y="{y-hh}" width="{2*hw-20}" height="{hh}" fill="{wall}"/>')
        for cxp in range(-hw + 18, hw - 10, 16):
            o.append(f'<rect x="{cxp}" y="{y-hh}" width="4" height="{hh}" fill="{trim}" opacity="0.7"/>')
        ry = y - hh
        o.append(f'<path d="M{-hw-22} {ry+2}C{-hw} {ry-4} {-hw+6} {ry-18} {-hw+20} {ry-22}L{hw-20} {ry-22}C{hw-6} {ry-18} {hw} {ry-4} {hw+22} {ry+2}C{hw} {ry-6} {-hw} {ry-6} {-hw-22} {ry+2}z" fill="{roof}"/>')
    o.append(f'<path d="M0 -178L0 -210" stroke="{trim}" stroke-width="3"/><circle cx="0" cy="-214" r="6" fill="{trim}"/>')
    o.append("</g>")
    return "".join(o)


def cloud(x, y, s, fill, cls, delay):
    return (f'<g class="{cls}" style="animation-delay:-{delay}s"><g transform="translate({x} {y}) scale({s})" fill="{fill}">'
            '<path d="M-90 0C-100-18-80-34-60-28C-56-50-26-58-10-42C0-62 36-62 44-38C64-46 90-30 80-10C100-8 104 0 96 0z"/>'
            '<path d="M-40-14c10-12 28-12 34 0M20-20c8-10 24-8 28 4" fill="none" stroke="#FFFFFF" stroke-opacity="0.5" stroke-width="2"/>'
            '</g></g>')


def buddha(x, y, body, robe, halo, haloEdge, throne_petal, throne_edge):
    o = []
    # body halo and head halo
    o.append(f'<circle class="pulse" cx="{x}" cy="{y-95}" r="160" fill="{halo}" opacity="0.45"/>')
    o.append(f'<circle cx="{x}" cy="{y-95}" r="130" fill="{halo}" opacity="0.55" stroke="{haloEdge}" stroke-width="2"/>')
    o.append(f'<circle cx="{x}" cy="{y-95}" r="118" fill="none" stroke="{haloEdge}" stroke-width="1" stroke-dasharray="3 7"/>')
    import math
    for i in range(40):
        a = i * math.pi * 2 / 40
        o.append(f'<circle cx="{x+138*math.cos(a):.1f}" cy="{y-95+138*math.sin(a):.1f}" r="9" fill="{haloEdge}" opacity="0.55"/>')
    o.append(f'<circle cx="{x}" cy="{y-158}" r="44" fill="{halo}" stroke="{haloEdge}" stroke-width="2"/>')
    o.append(f'<circle cx="{x}" cy="{y-158}" r="36" fill="none" stroke="{haloEdge}" stroke-width="1" stroke-dasharray="2 5"/>')
    # lotus throne
    o.append(f'<g transform="translate({x} {y+30})" stroke="{throne_edge}" stroke-width="1.2">')
    for i, a in enumerate(range(-80, 81, 20)):
        o.append(f'<path transform="rotate({a})" d="M0 0C-16-14-16-40 0-54C16-40 16-14 0 0z" fill="{throne_petal}" opacity="{0.8 if abs(a)>40 else 1}"/>')
    o.append(f'<ellipse cx="0" cy="-6" rx="120" ry="16" fill="{throne_petal}"/>')
    o.append(f'<ellipse cx="0" cy="-10" rx="104" ry="10" fill="{robe}" opacity="0.6"/>')
    o.append('</g>')
    # seated figure
    o.append(f'<g transform="translate({x} {y+14})">')
    o.append(f'<path d="M-14-136C-34-132-62-122-70-98C-80-70-82-40-86-22C-104-16-116-4-110 8L110 8C116-4 104-16 86-22C82-40 80-70 70-98C62-122 34-132 14-136z" fill="{robe}"/>')
    o.append(f'<path d="M-70-98C-40-80-20-50-6-20M70-98C46-84 36-60 30-30M-86-22C-40-30 40-30 86-22M-100 0C-50-10 50-10 100 0" fill="none" stroke="{body}" stroke-opacity="0.55" stroke-width="2"/>')
    o.append(f'<path d="M-14-136C-10-110 10-110 14-136z" fill="{body}"/>')
    o.append(f'<path d="M-14-136C-30-100-36-60-40-26C-20-34 20-34 40-26C30-70 16-110 14-136" fill="#000000" opacity="0.08"/>')
    o.append(f'<path d="M14-136C30-118 44-90 50-60" fill="none" stroke="{body}" stroke-opacity="0.7" stroke-width="3"/>')
    o.append(f'<ellipse cx="0" cy="-30" rx="26" ry="12" fill="{body}"/>')
    o.append(f'<path d="M-14-32C-8-40 8-40 14-32" fill="none" stroke="{robe}" stroke-width="1.5"/>')
    o.append(f'<path d="M-9-150L-9-132L9-132L9-150z" fill="{body}"/>')
    o.append(f'<ellipse cx="0" cy="-172" rx="22" ry="26" fill="{body}"/>')
    o.append(f'<circle cx="0" cy="-200" r="10" fill="{body}"/>')
    o.append(f'<path d="M-22-176c-6 0-6 14 0 16M22-176c6 0 6 14 0 16" fill="{body}"/>')
    o.append(f'<path d="M-8-176q4 2 7 0M1-176q4 2 7 0" stroke="{robe}" stroke-width="1.5" fill="none"/>')
    o.append(f'<circle cx="0" cy="-184" r="1.8" fill="{robe}"/>')
    o.append('</g>')
    return "".join(o)


def crane(cls, delay, y, s, color):
    return (f'<g class="{cls}" style="animation-delay:-{delay}s"><g transform="translate(0 {y}) scale({s})" fill="{color}">'
            '<path d="M0 0C10-4 22-4 30 0C40-14 56-22 70-20C58-14 48-6 42 2C54 2 62 6 66 10C52 8 40 8 30 6C22 10 10 8 0 0z"/>'
            '<path d="M30 0C20-12 6-20-8-22C2-14 10-6 14 0" opacity="0.8"/></g></g>')


def railing(y, color, gap_l, gap_r):
    o = [f'<g stroke="{color}" fill="{color}">']
    for (a, b) in ((0, gap_l), (gap_r, W)):
        o.append(f'<path d="M{a} {y}H{b}M{a} {y+16}H{b}M{a} {y+30}H{b}" stroke-width="3" fill="none"/>')
        for px in range(a + 10, b, 34):
            o.append(f'<rect x="{px-3}" y="{y-6}" width="6" height="40" stroke="none"/><circle cx="{px}" cy="{y-10}" r="5" stroke="none"/>')
    o.append('</g>')
    return "".join(o)


def scene(p, seed=7):
    rnd = random.Random(seed)
    o = [f'<svg viewBox="0 0 {W} {H}" preserveAspectRatio="xMidYMax slice" role="img" aria-label="{p["label"]}" style="position: absolute; inset: 0; width: 100%; height: 100%; display: block">']
    o.append('<defs>'
             f'<linearGradient id="{p["id"]}sky" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="{p["sky0"]}"/><stop offset="0.55" stop-color="{p["sky1"]}"/><stop offset="1" stop-color="{p["sky2"]}"/></linearGradient>'
             f'<linearGradient id="{p["id"]}water" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="{p["water0"]}"/><stop offset="1" stop-color="{p["water1"]}"/></linearGradient>'
             f'<radialGradient id="{p["id"]}glow"><stop offset="0" stop-color="{p["glow"]}" stop-opacity="0.9"/><stop offset="1" stop-color="{p["glow"]}" stop-opacity="0"/></radialGradient>'
             '</defs>')
    o.append(f'<rect width="{W}" height="{H}" fill="url(#{p["id"]}sky)"/>')
    if p.get("stars"):
        for _ in range(60):
            o.append(f'<circle class="twinkle" style="animation-delay:-{rnd.uniform(0,4):.1f}s" cx="{rnd.uniform(0,W):.0f}" cy="{rnd.uniform(0,420):.0f}" r="{rnd.uniform(0.8,2):.1f}" fill="#FFF1C9"/>')
    # rotating rays from the Buddha
    by = 620
    o.append(f'<circle cx="{CX}" cy="{by-95}" r="520" fill="url(#{p["id"]}glow)"/>')
    rays = "".join(f'<path d="M{CX} {by-95}L{CX-14} -400L{CX+14} -400z" transform="rotate({a} {CX} {by-95})"/>' for a in range(0, 360, 12))
    o.append(f'<g class="rays" fill="{p["ray"]}" opacity="{p["rayop"]}">{rays}</g>')
    # clouds and pavilions
    o.append(cloud(170, 470, 1.4, p["cloud"], "drift", 0))
    o.append(cloud(1270, 450, 1.5, p["cloud"], "drift", 9))
    o.append(pavilion(190, 440, 1.25, p["wall"], p["roof"], p["trim"]))
    o.append(pavilion(1250, 430, 1.35, p["wall"], p["roof"], p["trim"]))
    o.append(pavilion(400, 470, 0.7, p["wall"], p["roof"], p["trim"]))
    o.append(pavilion(1040, 470, 0.7, p["wall"], p["roof"], p["trim"]))
    o.append(cloud(330, 220, 0.9, p["cloud"], "drift", 4))
    o.append(cloud(1130, 180, 0.8, p["cloud"], "drift", 14))
    # jewel trees, back row then front row
    for x in (40, 300, 520, 920, 1140, 1400):
        o.append(jewel_tree(x, 650, 120, p["canopy2"], p["trunk"], p["jewels"], rnd, 0.8))
    for x in (110, 450, 990, 1330):
        o.append(jewel_tree(x, 680, 150, p["canopy"], p["trunk"], p["jewels"], rnd, 1.05))
    # golden ground and railings
    o.append(f'<rect y="660" width="{W}" height="40" fill="{p["ground"]}"/>')
    o.append(railing(668, p["trim"], 560, 880))
    # pond
    o.append(f'<rect y="700" width="{W}" height="{H-700}" fill="url(#{p["id"]}water)"/>')
    o.append(f'<path d="M0 700H{W}" stroke="{p["trim"]}" stroke-width="3"/>')
    for (x, y, rx) in ((260, 780, 90), (1180, 800, 110), (720, 840, 160), (520, 820, 70), (930, 790, 80)):
        o.append(f'<ellipse class="ripple" style="animation-delay:-{rnd.uniform(0,6):.1f}s" cx="{x}" cy="{y}" rx="{rx}" ry="{rx/8:.0f}" fill="none" stroke="#FFFFFF" stroke-width="1.5"/>')
    # golden sand glints
    for _ in range(40):
        o.append(f'<circle class="twinkle" style="animation-delay:-{rnd.uniform(0,4):.1f}s" cx="{rnd.uniform(0,W):.0f}" cy="{rnd.uniform(730,H):.0f}" r="1.4" fill="{p["glint"]}"/>')
    # Amitabha on lotus throne rising from the pond
    o.append(buddha(CX, by, p["body"], p["robe"], p["halo"], p["haloEdge"], p["throneP"], p["throneE"]))
    # lotuses of four colours
    for (x, y, s, c) in ((150, 770, 1.1, "blue"), (380, 800, 0.9, "yellow"), (560, 760, 0.7, "white"),
                         (880, 760, 0.7, "red"), (1060, 805, 0.95, "blue"), (1290, 770, 1.15, "yellow"),
                         (60, 840, 0.8, "red"), (1400, 845, 0.8, "white"), (720, 860, 0.9, "red")):
        pet, edge = p["lotus"][c]
        o.append(lotus(x, y, s, pet, edge, glow=p["lotusGlow"]))
    # cranes
    o.append(crane("fly", 0, 300, 0.9, p["bird"]))
    o.append(crane("fly", 11, 250, 0.7, p["bird"]))
    o.append(crane("fly", 23, 340, 0.6, p["bird"]))
    # falling mandarava flowers
    for _ in range(26):
        x = rnd.uniform(20, W - 20)
        c = rnd.choice(p["petals"])
        dur = rnd.uniform(14, 24)
        o.append(f'<g transform="translate({x:.0f} 0)"><g class="fall" style="animation-duration:{dur:.1f}s;animation-delay:-{rnd.uniform(0,dur):.1f}s">'
                 f'<path d="M0 0C-5-4-5-12 0-16C5-12 5-4 0 0zM0 0C-12 0-14-8-10-12C-6-10-2-6 0 0zM0 0C12 0 14-8 10-12C6-10 2-6 0 0z" fill="{c}" opacity="0.9"/></g></g>')
    o.append('</svg>')
    return "".join(o)


LOTUS_LIGHT = {"blue": ("#9CC3EE", "#3E6EA6"), "yellow": ("#F7D774", "#A27A1C"),
               "red": ("#EE8FA6", "#A33A58"), "white": ("#FFFDF6", "#B59A6A")}

PALETTES = {
    "dawn": dict(id="dawn", label="The Western Pure Land at dawn: Amitabha Buddha on a lotus throne above the seven-jewel pond, jewel trees, palaces and falling flowers",
                 sky0="#FFF7E4", sky1="#FBE3B0", sky2="#F4C98A", water0="#9ED3D0", water1="#5FA7AE",
                 glow="#FFF3C4", ray="#E8B94F", rayop="0.16", cloud="#FFFFFF", wall="#F5E3B8", roof="#C9892E", trim="#B98A2E",
                 canopy="#3F8F7A", canopy2="#6CB09A", trunk="#8A5A22", jewels=["#F04E7A", "#3E86E0", "#FFD54A", "#FFFFFF", "#9B59D0"],
                 ground="#E8C46A", glint="#FFF4C0", body="#F2C45A", robe="#C9762E", halo="#FFE9A8", haloEdge="#D4A03E",
                 throneP="#F7B8C8", throneE="#B0506E", lotus=LOTUS_LIGHT, lotusGlow="#FFFFFF", bird="#FFFFFF",
                 petals=["#F6A6BB", "#FFFFFF", "#FFD970"]),
    "pond": dict(id="pond", label="The seven-jewel pond of the Pure Land: Amitabha Buddha on a lotus throne, lotuses of four colours, jewel trees, palaces and falling flowers",
                 sky0="#F3FAF6", sky1="#DCEFE6", sky2="#BFE2D4", water0="#7FC2B0", water1="#3E8C84",
                 glow="#FFFBEA", ray="#F4C7D4", rayop="0.22", cloud="#FFFFFF", wall="#FDF5EA", roof="#2F6B62", trim="#C69A45",
                 canopy="#2F7566", canopy2="#5FA593", trunk="#6E5230", jewels=["#F04E7A", "#3E86E0", "#FFD54A", "#FFFFFF", "#9B59D0"],
                 ground="#E9D49A", glint="#FFF8DA", body="#F4CE6B", robe="#C2577A", halo="#FFF1D2", haloEdge="#D9A24A",
                 throneP="#F2B8CB", throneE="#8F3B5D", lotus=LOTUS_LIGHT, lotusGlow="#FFFFFF", bird="#FFFFFF",
                 petals=["#F2B8CB", "#FFFFFF", "#F7D774"]),
    "night": dict(id="night", label="The Pure Land under a lapis sky: Amitabha Buddha radiating golden light on a lotus throne, jewel trees, palaces and falling flowers",
                  sky0="#0B1330", sky1="#16244D", sky2="#2A3C78", water0="#1E4F78", water1="#0E2546",
                  glow="#F7D98A", ray="#F2D27E", rayop="0.14", cloud="#3A4C86", wall="#2A3A6E", roof="#C9A55A", trim="#D9B566",
                  canopy="#1E5E57", canopy2="#244A7A", trunk="#8E7238", jewels=["#F48FB1", "#7FB7E8", "#FFE08A", "#FFFFFF", "#C59BEA"],
                  ground="#8E7238", glint="#FFE7A0", body="#F4D27A", robe="#B8862E", halo="#2B3566", haloEdge="#E9CC86",
                  throneP="#E9CC86", throneE="#8E6A22", lotus={"blue": ("#7FB7E8", "#C9DDF4"), "yellow": ("#F2D27E", "#FFF0C0"), "red": ("#E88AA3", "#FFD3DE"), "white": ("#F6F0E2", "#FFFFFF")},
                  lotusGlow="#F7D98A", bird="#F3EBD8", petals=["#F48FB1", "#FFF4DA", "#F2D27E"], stars=True),
}

if __name__ == "__main__":
    print(scene(PALETTES[sys.argv[1]]))
