# Makes the pictures in this folder: each as Pillow writes it, carrying an ICC profile that LittleCMS 2 wrote, and
# prints the colour LittleCMS draws each picture in (sRGB, the whole picture's mean, perceptual and relative
# colorimetric) beside the colour of its values read without the profile. deck-facts.test.ts holds the relative
# colorimetric colours. Run where Pillow and LittleCMS 2 are installed: python3 make.py <out folder>
import ctypes
import ctypes.util
import io
import json
import sys

from PIL import Image, ImageCms

OUT = sys.argv[1]
lcms = ctypes.CDLL(ctypes.util.find_library("lcms2"))
P, D, U32, U16 = ctypes.c_void_p, ctypes.c_double, ctypes.c_uint32, ctypes.c_uint16


class XyY(ctypes.Structure):
    _fields_ = [("x", D), ("y", D), ("Y", D)]


class Triple(ctypes.Structure):
    _fields_ = [("red", XyY), ("green", XyY), ("blue", XyY)]


def fn(name, res, *args):
    f = getattr(lcms, name)
    f.restype, f.argtypes = res, list(args)
    return f


gamma = fn("cmsBuildGamma", P, P, D)
para = fn("cmsBuildParametricToneCurve", P, P, ctypes.c_int32, ctypes.POINTER(D))
tabulated = fn("cmsBuildTabulatedToneCurve16", P, P, U32, ctypes.POINTER(U16))
rgb_profile = fn("cmsCreateRGBProfile", P, ctypes.POINTER(XyY), ctypes.POINTER(Triple), ctypes.POINTER(P))
gray_profile = fn("cmsCreateGrayProfile", P, ctypes.POINTER(XyY), P)
placeholder = fn("cmsCreateProfilePlaceholder", P, P)
set_version = fn("cmsSetProfileVersion", None, P, D)
set_class = fn("cmsSetDeviceClass", None, P, U32)
set_space = fn("cmsSetColorSpace", None, P, U32)
set_pcs = fn("cmsSetPCS", None, P, U32)
read_tag = fn("cmsReadTag", P, P, U32)
write_tag = fn("cmsWriteTag", ctypes.c_int, P, U32, P)
pipeline = fn("cmsPipelineAlloc", P, P, U32, U32)
curves_stage = fn("cmsStageAllocToneCurves", P, P, U32, ctypes.POINTER(P))
grid_stage = fn("cmsStageAllocCLut16bitGranular", P, P, ctypes.POINTER(U32), U32, U32, ctypes.POINTER(U16))
matrix_stage = fn("cmsStageAllocMatrix", P, P, U32, U32, ctypes.POINTER(D), ctypes.POINTER(D))
insert = fn("cmsPipelineInsertStage", ctypes.c_int, P, ctypes.c_int, P)
as_8_bits = fn("cmsPipelineSetSaveAs8bitsFlag", ctypes.c_int, P, ctypes.c_int)
mlu = fn("cmsMLUalloc", P, P, U32)
mlu_text = fn("cmsMLUsetASCII", ctypes.c_int, P, ctypes.c_char_p, ctypes.c_char_p, ctypes.c_char_p)
d50 = fn("cmsD50_XYZ", P)
save = fn("cmsSaveProfileToMem", ctypes.c_int, P, P, ctypes.POINTER(U32))
close = fn("cmsCloseProfile", ctypes.c_int, P)


def sig(s):
    return int.from_bytes(s.encode("latin1"), "big")


def doubles(*v):
    return (D * len(v))(*v)


def saved(h, name):
    m = mlu(None, 1)
    mlu_text(m, b"en", b"US", name.encode())
    write_tag(h, sig("desc"), m)
    n = U32(0)
    save(h, None, ctypes.byref(n))
    buf = ctypes.create_string_buffer(n.value)
    save(h, buf, ctypes.byref(n))
    close(h)
    return buf.raw[: n.value]


D50_XYY = XyY(0.3457, 0.3585, 1.0)
D65_XYY = XyY(0.3127, 0.3290, 1.0)


def adobe_rgb_v2():
    """Adobe RGB (1998)'s primaries, white and gamma 563/256 as a version 2 matrix and curves profile."""
    primaries = Triple(XyY(0.64, 0.33, 1), XyY(0.21, 0.71, 1), XyY(0.15, 0.06, 1))
    curve = gamma(None, 563 / 256)
    v4 = rgb_profile(ctypes.byref(D65_XYY), ctypes.byref(primaries), (P * 3)(curve, curve, curve))
    h = placeholder(None)
    set_version(h, 2.1)
    set_class(h, sig("mntr"))
    set_space(h, sig("RGB "))
    set_pcs(h, sig("XYZ "))
    for t in ["rXYZ", "gXYZ", "bXYZ"]:
        write_tag(h, sig(t), read_tag(v4, sig(t)))
    for t in ["rTRC", "gTRC", "bTRC"]:
        # A version 2 profile writes a gamma as a curve of one entry.
        write_tag(h, sig(t), curve)
    write_tag(h, sig("wtpt"), d50())
    close(v4)
    return saved(h, "Adobe RGB (1998) primaries, gamma 2.2, version 2")


def romm_rgb_v4():
    """ROMM RGB's primaries and curve (gamma 1.8, linear below 1/32) as a version 4 profile, the curves parametric."""
    primaries = Triple(XyY(0.7347, 0.2653, 1), XyY(0.1596, 0.8404, 1), XyY(0.0366, 0.0001, 1))
    curve = para(None, 4, doubles(1.8, 1, 0, 1 / 16, 1 / 32))
    h = rgb_profile(ctypes.byref(D50_XYY), ctypes.byref(primaries), (P * 3)(curve, curve, curve))
    return saved(h, "ROMM RGB primaries and curve, version 4")


def grey_dot_gain():
    """A grey profile whose curve is a table: 50% ink prints as 70%, as a press with 20% dot gain prints it."""
    ink = [1 - k / 255 for k in range(256)]
    table = [round(65535 * (1 - (a + 0.8 * a * (1 - a)))) for a in ink]
    curve = tabulated(None, 256, (U16 * 256)(*table))
    return saved(gray_profile(ctypes.byref(D50_XYY), curve), "Grey, 20% dot gain")


def cmyk_lab(c, m, y, k):
    """Lab D50 of a press's inks: each ink absorbs some of each primary's light."""
    absorb = [(0.95, 0.35, 0.15), (0.10, 0.90, 0.50), (0.02, 0.08, 0.92), (0.92, 0.92, 0.92)]
    rgb = [1.0, 1.0, 1.0]
    for amount, a in zip([c, m, y, k], absorb):
        rgb = [v * (1 - amount * a[i]) for i, v in enumerate(rgb)]
    # Linear sRGB to XYZ under D50 (Bradford), then XYZ to Lab.
    to_xyz = [
        (0.4360747, 0.3850649, 0.1430804),
        (0.2225045, 0.7168786, 0.0606169),
        (0.0139322, 0.0971045, 0.7141733),
    ]
    t = [sum(row[i] * rgb[i] for i in range(3)) / w for row, w in zip(to_xyz, [0.9642, 1, 0.8249])]
    f = [v ** (1 / 3) if v > (6 / 29) ** 3 else v / (3 * (6 / 29) ** 2) + 4 / 29 for v in t]
    return 116 * f[1] - 16, 500 * (f[0] - f[1]), 200 * (f[1] - f[2])


def cmyk_v4(grids, eight_bits, name):
    """A version 4 CMYK printer profile whose A2B0 is a lutAtoB: A curves, a grid of `grids` nodes, B curves."""
    nodes = []
    for i in range(grids[0]):
        for j in range(grids[1]):
            for k in range(grids[2]):
                for n in range(grids[3]):
                    lab = cmyk_lab(i / (grids[0] - 1), j / (grids[1] - 1), k / (grids[2] - 1), n / (grids[3] - 1))
                    enc = [lab[0] / 100, (lab[1] + 128) / 255, (lab[2] + 128) / 255]
                    nodes += [max(0, min(65535, round(65535 * v))) for v in enc]
    lut = pipeline(None, 4, 3)
    a = [
        gamma(None, 1.3),
        tabulated(None, 256, (U16 * 256)(*[round(65535 * (k / 255) ** 0.85) for k in range(256)])),
        # (0.9 x + 0.1) ^ 1.2 from 0.1, a straight line below it that meets it there.
        para(None, 4, doubles(1.2, 0.9, 0.1, 0.19**1.2 / 0.1, 0.1)),
        tabulated(None, 2, (U16 * 2)(0, 65535)),
    ]
    insert(lut, 1, curves_stage(None, 4, (P * 4)(*a)))
    insert(lut, 1, grid_stage(None, (U32 * 4)(*grids), 4, 3, (U16 * len(nodes))(*nodes)))
    one = gamma(None, 1.0)
    insert(lut, 1, curves_stage(None, 3, (P * 3)(one, one, one)))
    if eight_bits:
        as_8_bits(lut, 1)
    h = placeholder(None)
    set_version(h, 4.3)
    set_class(h, sig("prtr"))
    set_space(h, sig("CMYK"))
    set_pcs(h, sig("Lab "))
    write_tag(h, sig("A2B0"), lut)
    write_tag(h, sig("wtpt"), d50())
    return saved(h, name)


def rgb_lut_v4():
    """A version 4 RGB profile whose A2B0 is a lutAtoB of M curves, a matrix with offsets and B curves, to XYZ."""
    # The matrix gives XYZ in the PCS encoding, 1 at 0x8000 of 0xFFFF.
    s = 32768 / 65535
    cols = [(0.6097559, 0.3111242, 0.0194811), (0.2052401, 0.6256560, 0.0608902), (0.1492240, 0.0632197, 0.7448387)]
    matrix = doubles(*[s * cols[c][r] * 0.95 for r in range(3) for c in range(3)])
    lut = pipeline(None, 3, 3)
    m = gamma(None, 2.2)
    insert(lut, 1, curves_stage(None, 3, (P * 3)(m, m, m)))
    insert(lut, 1, matrix_stage(None, 3, 3, matrix, doubles(0.01 * s, 0.01 * s, 0.01 * s)))
    b = gamma(None, 1.0)
    insert(lut, 1, curves_stage(None, 3, (P * 3)(b, b, b)))
    h = placeholder(None)
    set_version(h, 4.3)
    set_class(h, sig("mntr"))
    set_space(h, sig("RGB "))
    set_pcs(h, sig("XYZ "))
    write_tag(h, sig("A2B0"), lut)
    write_tag(h, sig("wtpt"), d50())
    return saved(h, "RGB to XYZ by lutAtoB: curves, matrix and offsets, version 4")


SRGB = ImageCms.createProfile("sRGB")
PICTURES = [
    # name, mode, the value of every pixel, the profile
    ("adobe-rgb.jpg", "RGB", (60, 170, 90), adobe_rgb_v2()),
    ("romm-rgb.png", "RGB", (150, 100, 60), romm_rgb_v4()),
    ("cmyk-v4.jpg", "CMYK", (204, 51, 128, 26), cmyk_v4([5, 5, 5, 5], False, "CMYK lutAtoB, 16-bit grid")),
    ("cmyk-v4-8-bit.jpg", "CMYK", (26, 179, 77, 51), cmyk_v4([5, 4, 6, 3], True, "CMYK lutAtoB, 8-bit grid")),
    ("grey-dot-gain.jpg", "L", 128, grey_dot_gain()),
    ("rgb-lut.png", "RGB", (180, 80, 120), rgb_lut_v4()),
    ("srgb.png", "RGB", (31, 78, 121), ImageCms.ImageCmsProfile(SRGB).tobytes()),
]


def hexof(px):
    return "".join("%02X" % round(v) for v in px)


def mean(im):
    px = list(im.get_flattened_data())
    return [sum(p[k] for p in px) / len(px) for k in range(3)]


def plain(im):
    """The picture's values read without a profile: grey, RGB, or inks as plain RGB."""
    if im.mode == "L":
        g = sum(im.get_flattened_data()) / (im.size[0] * im.size[1])
        return [g, g, g]
    if im.mode == "RGB":
        return mean(im)
    c, m, y, k = [sum(p[i] for p in im.get_flattened_data()) / (im.size[0] * im.size[1]) / 255 for i in range(4)]
    return [255 * (1 - v) * (1 - k) for v in (c, m, y)]


out = {}
for name, mode, value, icc in PICTURES:
    open(f"{OUT}/{name.rsplit('.', 1)[0]}.icc", "wb").write(icc)
    buf = io.BytesIO()
    im = Image.new(mode, (64, 32), value)
    if name.endswith(".png"):
        im.save(buf, "PNG", icc_profile=icc)
    else:
        im.save(buf, "JPEG", quality=100, subsampling=0, icc_profile=icc)
    open(f"{OUT}/{name}", "wb").write(buf.getvalue())
    read = Image.open(io.BytesIO(buf.getvalue()))
    read.load()
    src = ImageCms.ImageCmsProfile(io.BytesIO(icc))
    drawn = {}
    intents = [("perceptual", ImageCms.Intent.PERCEPTUAL), ("relative", ImageCms.Intent.RELATIVE_COLORIMETRIC)]
    for label, intent in intents:
        drawn[label] = hexof(mean(ImageCms.profileToProfile(read, src, SRGB, renderingIntent=intent, outputMode="RGB")))
    out[name] = {"profile bytes": len(icc), **drawn, "plain": hexof(plain(read))}
    print(name, json.dumps(out[name]))
print("profiles by LittleCMS", lcms.cmsGetEncodedCMMversion(), "colours by LittleCMS", ImageCms.core.littlecms_version)
print("Pillow", Image.__version__)
