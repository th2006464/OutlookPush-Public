# -*- coding: utf-8 -*-
"""生成 OutlookPush 托盘图标 app.ico (32x32 + 16x16, 32bpp BGRA)
一次性工具，产物提交到仓库 Assets/app.ico，程序以嵌入资源方式加载，保证单文件 EXE。
"""
import struct

SS = 4  # 超采样倍数


def render(size, ss=SS):
    n = size * ss
    buf = [[(0, 0, 0, 0) for _ in range(n)] for _ in range(n)]

    def blend(x, y, r, g, b, a):
        if x < 0 or y < 0 or x >= n or y >= n or a <= 0:
            return
        or_, og, ob, oa = buf[y][x]
        na = oa + a * (255 - oa) / 255.0
        if na <= 0:
            return
        nr = (r * a + or_ * oa * (255 - a) / 255.0) / na
        ng = (g * a + og * oa * (255 - a) / 255.0) / na
        nb = (b * a + ob * oa * (255 - a) / 255.0) / na
        buf[y][x] = (nr, ng, nb, na)

    def in_round(x, y, x0, y0, x1, y1, r):
        if x < x0 or x >= x1 or y < y0 or y >= y1:
            return False
        cx = min(max(x, x0 + r), x1 - 1 - r)
        cy = min(max(y, y0 + r), y1 - 1 - r)
        return (x - cx) ** 2 + (y - cy) ** 2 <= r * r

    def sign(p1x, p1y, p2x, p2y, p3x, p3y):
        return (p1x - p3x) * (p2y - p3y) - (p2x - p3x) * (p1y - p3y)

    def in_tri(x, y, ax, ay, bx, by, cx, cy):
        d1 = sign(x, y, ax, ay, bx, by)
        d2 = sign(x, y, bx, by, cx, cy)
        d3 = sign(x, y, cx, cy, ax, ay)
        neg = d1 < 0 or d2 < 0 or d3 < 0
        pos = d1 > 0 or d2 > 0 or d3 > 0
        return not (neg and pos)

    def line_dist(x, y, x0, y0, x1, y1):
        dx, dy = x1 - x0, y1 - y0
        t = 0.0 if dx == 0 and dy == 0 else max(0.0, min(1.0, ((x - x0) * dx + (y - y0) * dy) / float(dx * dx + dy * dy)))
        px, py = x0 + t * dx, y0 + t * dy
        return ((x - px) ** 2 + (y - py) ** 2) ** 0.5

    BLUE = (0, 120, 212)      # Outlook 蓝 #0078D4
    WHITE = (255, 255, 255)

    # 归一化坐标 -> 像素
    def P(v):
        return v * n

    x0, y0, x1, y1 = P(0.09), P(0.22), P(0.91), P(0.80)
    r = P(0.08)

    for py in range(n):
        for px in range(n):
            # 信封主体（白色圆角矩形 + 蓝色描边）
            inside = in_round(px, py, x0, y0, x1, y1, r)
            if not inside:
                continue
            edge = min(px - x0, x1 - 1 - px, py - y0, y1 - 1 - py)
            # 外描边 1.5px(超采样后)
            border = P(0.055)
            if edge < border or abs(((px - min(max(px, x0 + r), x1 - 1 - r)) ** 2 + (py - min(max(py, y0 + r), y1 - 1 - r)) ** 2) ** 0.5 - r) < border:
                blend(px, py, BLUE[0], BLUE[1], BLUE[2], 255)
            else:
                # 信封翻盖：三角形
                ax, ay = x0, y0
                bx, by = (x0 + x1) / 2.0, P(0.55)
                cx, cy = x1 - 1, y0
                if in_tri(px, py, ax, ay, bx, by, cx, cy):
                    d = min(line_dist(px, py, ax, ay, bx, by), line_dist(px, py, bx, by, cx, cy))
                    if d < P(0.03):
                        blend(px, py, BLUE[0], BLUE[1], BLUE[2], 255)
                    else:
                        blend(px, py, BLUE[0], BLUE[1], BLUE[2], 235)
                else:
                    blend(px, py, WHITE[0], WHITE[1], WHITE[2], 255)

    # 降采样
    out = [[(0, 0, 0, 0) for _ in range(size)] for _ in range(size)]
    for oy in range(size):
        for ox in range(size):
            ar = ag = ab = aa = 0.0
            for sy in range(ss):
                for sx in range(ss):
                    pr, pg, pb, pa = buf[oy * ss + sy][ox * ss + sx]
                    f = pa / 255.0
                    ar += pr * f
                    ag += pg * f
                    ab += pb * f
                    aa += pa
            if aa > 0:
                out[oy][ox] = (ar / aa, ag / aa, ab / aa, min(255.0, aa / (ss * ss)))
    return out


def pack_ico(sizes):
    entries = []
    images = []
    offset = 6 + 16 * len(sizes)
    for size in sizes:
        pix = render(size)
        # XOR: BGRA, 自下而上
        xor = bytearray()
        for y in range(size - 1, -1, -1):
            for x in range(size):
                r, g, b, a = pix[y][x]
                xor += bytes((int(b) & 255, int(g) & 255, int(r) & 255, int(round(a)) & 255))
        # AND mask: 1bpp, 每行补齐到 4 字节
        row_bytes = ((size + 31) // 32) * 4
        andm = bytearray()
        for y in range(size - 1, -1, -1):
            rb = bytearray(row_bytes)
            for x in range(size):
                if pix[y][x][3] < 8:
                    rb[x >> 3] |= 0x80 >> (x & 7)
            andm += rb
        dib = bytearray()
        dib += struct.pack('<IiiHHIIiiII', 40, size, size * 2, 1, 32, 0, len(xor) + len(andm), 0, 0, 0, 0)
        dib += xor
        dib += andm
        entries.append(struct.pack('<BBBBHHII', size, size, 0, 0, 1, 32, len(dib), offset))
        images.append(bytes(dib))
        offset += len(dib)
    return struct.pack('<HHH', 0, 1, len(sizes)) + b''.join(entries) + b''.join(images)


if __name__ == '__main__':
    import os
    here = os.path.dirname(os.path.abspath(__file__))
    out_dir = os.path.join(os.path.dirname(here), 'OutlookPush', 'Assets')
    os.makedirs(out_dir, exist_ok=True)
    data = pack_ico([32, 16])
    with open(os.path.join(out_dir, 'app.ico'), 'wb') as f:
        f.write(data)
    print('written', len(data), 'bytes ->', os.path.join(out_dir, 'app.ico'))
