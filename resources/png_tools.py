#!/usr/bin/env python3
"""Small, strict PNG reader for render audits (standard library only).

This is deliberately an audit decoder, not a general imaging library.  Poppler PNGs
are normally 8-bit RGB/RGBA/gray; palette and gray-alpha are supported as well.
Interlaced files and uncommon bit depths are rejected rather than silently guessed.
"""
from __future__ import annotations

import binascii
import struct
import zlib
from pathlib import Path

PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"


class PNGError(ValueError):
    pass


def _paeth(a, b, c):
    p = a + b - c
    pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
    return a if pa <= pb and pa <= pc else b if pb <= pc else c


def read_png(path):
    """Return {width,height,mode,pixels}; pixels are tightly packed 8-bit channels."""
    raw = Path(path).read_bytes()
    if not raw.startswith(PNG_SIGNATURE):
        raise PNGError("Not a PNG file: %s" % path)
    offset, chunks, compressed = len(PNG_SIGNATURE), [], bytearray()
    width = height = depth = color = interlace = None
    palette = b""
    transparency = b""
    seen_iend = False
    while offset + 12 <= len(raw):
        length = struct.unpack(">I", raw[offset:offset + 4])[0]
        kind = raw[offset + 4:offset + 8]
        start, end = offset + 8, offset + 8 + length
        if end + 4 > len(raw):
            raise PNGError("Truncated PNG chunk")
        data = raw[start:end]
        expected = struct.unpack(">I", raw[end:end + 4])[0]
        if binascii.crc32(kind + data) & 0xFFFFFFFF != expected:
            raise PNGError("PNG chunk CRC mismatch")
        chunks.append(kind)
        if kind == b"IHDR":
            if length != 13:
                raise PNGError("Invalid IHDR")
            width, height, depth, color, compression, filtering, interlace = struct.unpack(">IIBBBBB", data)
            if compression != 0 or filtering != 0:
                raise PNGError("Unsupported PNG compression/filter method")
        elif kind == b"PLTE":
            palette = bytes(data)
        elif kind == b"tRNS":
            transparency = bytes(data)
        elif kind == b"IDAT":
            compressed.extend(data)
        elif kind == b"IEND":
            seen_iend = True
            break
        offset = end + 4
    if chunks[:1] != [b"IHDR"] or not seen_iend or not compressed:
        raise PNGError("Incomplete PNG")
    if not width or not height or width > 20000 or height > 20000:
        raise PNGError("Invalid or excessive PNG dimensions")
    if depth != 8 or interlace != 0 or color not in (0, 2, 3, 4, 6):
        raise PNGError("Audit decoder supports only noninterlaced 8-bit gray/RGB/palette/alpha PNGs")
    channels = {0: 1, 2: 3, 3: 1, 4: 2, 6: 4}[color]
    stride = width * channels
    try:
        decoded = zlib.decompress(bytes(compressed))
    except zlib.error as exc:
        raise PNGError("Invalid PNG deflate stream: %s" % exc)
    if len(decoded) != height * (stride + 1):
        raise PNGError("Unexpected PNG scanline length")
    rows, previous = [], bytearray(stride)
    pos = 0
    for _ in range(height):
        filter_type = decoded[pos]
        source = decoded[pos + 1:pos + 1 + stride]
        pos += stride + 1
        row = bytearray(stride)
        for i, value in enumerate(source):
            left = row[i - channels] if i >= channels else 0
            up = previous[i]
            upper_left = previous[i - channels] if i >= channels else 0
            if filter_type == 0:
                predictor = 0
            elif filter_type == 1:
                predictor = left
            elif filter_type == 2:
                predictor = up
            elif filter_type == 3:
                predictor = (left + up) // 2
            elif filter_type == 4:
                predictor = _paeth(left, up, upper_left)
            else:
                raise PNGError("Unknown PNG scanline filter %s" % filter_type)
            row[i] = (value + predictor) & 255
        rows.append(bytes(row))
        previous = row
    pixels = b"".join(rows)
    if color == 3:
        if not palette or len(palette) % 3:
            raise PNGError("Palette PNG has no valid PLTE")
        rgb = bytearray()
        for index in pixels:
            if index * 3 + 2 >= len(palette):
                raise PNGError("Palette index outside PLTE")
            rgb.extend(palette[index * 3:index * 3 + 3])
        return {"width": width, "height": height, "mode": "RGB", "pixels": bytes(rgb),
                "source_mode": "P", "transparency_bytes": len(transparency)}
    return {"width": width, "height": height,
            "mode": {0: "L", 2: "RGB", 4: "LA", 6: "RGBA"}[color], "pixels": pixels}


def rgb_pixels(image):
    """Convert an audited image to RGB without dropping non-white evidence."""
    mode, data = image["mode"], image["pixels"]
    if mode == "RGB":
        return data
    result = bytearray()
    step = len(data) // (image["width"] * image["height"])
    for i in range(0, len(data), step):
        if mode in ("L", "LA"):
            value = data[i]
            result.extend((value, value, value))
        elif mode == "RGBA":
            # Composite against white for blank-page comparison.
            alpha = data[i + 3]
            for c in data[i:i + 3]:
                result.append((c * alpha + 255 * (255 - alpha) + 127) // 255)
        else:
            raise PNGError("Cannot convert PNG mode " + mode)
    return bytes(result)


def image_metrics(image):
    rgb = rgb_pixels(image)
    count = len(rgb) // 3
    colors = set()
    nonwhite = nontransparent_dark = 0
    channel_min, channel_max = 255, 0
    # Cap the color set work; exact extrema/nonwhite counts still cover every pixel.
    for i in range(0, len(rgb), 3):
        pixel = rgb[i:i + 3]
        if len(colors) < 4096:
            colors.add(pixel)
        if pixel != b"\xff\xff\xff":
            nonwhite += 1
        if min(pixel) < 250:
            nontransparent_dark += 1
        channel_min = min(channel_min, pixel[0], pixel[1], pixel[2])
        channel_max = max(channel_max, pixel[0], pixel[1], pixel[2])
    return {"pixel_count": count, "nonwhite_pixels": nonwhite,
            "non_near_white_pixels": nontransparent_dark,
            "sampled_distinct_rgb_count": len(colors), "channel_min": channel_min,
            "channel_max": channel_max, "blank_by_pixels": nonwhite == 0,
            "degenerate_by_pixels": channel_min == channel_max}


def pixel_difference(first, second):
    if (first["width"], first["height"]) != (second["width"], second["height"]):
        return {"same_dimensions": False, "different_pixels": None, "max_channel_difference": None}
    a, b = rgb_pixels(first), rgb_pixels(second)
    changed, maximum = 0, 0
    for i in range(0, len(a), 3):
        delta = max(abs(a[i] - b[i]), abs(a[i + 1] - b[i + 1]), abs(a[i + 2] - b[i + 2]))
        maximum = max(maximum, delta)
        if delta:
            changed += 1
    return {"same_dimensions": True, "different_pixels": changed,
            "max_channel_difference": maximum, "identical": changed == 0}
