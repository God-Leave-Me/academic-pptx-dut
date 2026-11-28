# -*- coding: utf-8 -*-
"""把 TTF/OTF 原始字体字节包装成 EOT（Embedded OpenType）数据。

PPTX 的 `ppt/fonts/*.fntdata` **不是**原始 TTF：PowerPoint / WPS / LibreOffice 25.8+
都按 EOT 容器解析。直接塞原始 TTF 会被静默忽略——这正是「以为嵌了、换台电脑
还是掉字体」的根因。

本实现逐字节对齐 **LibreOffice 25.8 的 `vcl/source/font/EOTConverter.cxx`**
（同时与 Apache POI `test-data/slideshow/font.fntdata` 真实样本一致）：
  · 80 字节 EOTHeader（到 Reserved4 为止，Padding1 由第一个名字串前的 padding 提供）
  · Version = 0x00020002，Flags = 0（不压缩、不 XOR），Charset = 0，Magic = 0x504C
  · fsType / Panose / Weight / UnicodeRange / CodePageRange / CheckSumAdjustment 取字体表
  · 4 个名字串：Family / Subfamily / Version / FullName
    每个 = 2 字节 padding + uint16 长度(含 null) + UTF-16LE 数据 + 2 字节 null
  · 尾部固定字段：Padding5 / RootStringSize / RootStringCheckSum("BSGP") /
    EUDC CodePage / Padding6 / SignatureSize / EUDC Flags / EUDC FontSize
  · 原始字体数据原样追加；EOTSize = 整个文件长度

参考：MS-OI29500 §2.1.32 Font Part、W3C EOT submission、LO commit d0ee08cf。
"""
import struct
from io import BytesIO

from fontTools.ttLib import TTFont

EOT_VERSION = 0x00020002
EOT_MAGIC = 0x504C
HEADER_LEN = 80           # sizeof(EOTHeader)，不含 Padding1


def _english_name(font, name_id, default=''):
    """取 name 表里 platform 3 / encoding 1 / lang 0x409 的英文值。"""
    for r in font['name'].names:
        if (r.platformID == 3 and r.platEncID == 1
                and r.langID == 0x409 and r.nameID == name_id):
            try:
                return r.toUnicode()
            except Exception:
                pass
    return default


def _name_block(s):
    """2 字节 padding + uint16 长度(含 null) + UTF-16LE 数据 + null terminator。"""
    b = s.encode('utf-16-le')
    return (b'\x00\x00' + struct.pack('<H', len(b) + 2) + b + b'\x00\x00')


def _tail():
    """LO EOTConverter 在 4 个名字串之后写的固定尾部字段。"""
    return (b'\x00\x00'              # Padding5
            + b'\x00\x00'            # RootStringSize = 0
            + b'\x42\x53\x47\x50'    # RootString CheckSum (for size 0) = "BSGP"
            + b'\xe4\x04\x00\x00'    # EUDC CodePage
            + b'\x00\x00'            # Padding6
            + b'\x00\x00'            # Signature Size = 0
            + b'\x00\x00\x00\x00'    # EUDC Flags
            + b'\x00\x00\x00\x00')   # EUDC Font Size = 0


def make_eot(font_bytes, family_override=None):
    """返回 (EOT bytes, FamilyName, FullName)。"""
    data = bytes(font_bytes)
    ft = TTFont(BytesIO(data), lazy=True)
    os2 = ft['OS/2']
    head = ft['head']

    p = getattr(os2, 'panose', None)
    panose = (bytes([getattr(p, k, 0) for k in (
        'bFamilyType', 'bSerifStyle', 'bWeight', 'bProportion', 'bContrast',
        'bStrokeVariation', 'bArmStyle', 'bLetterForm', 'bMidline', 'bXHeight')])
        if p is not None else b'\x00' * 10)

    family = family_override or _english_name(ft, 1, '')
    style = _english_name(ft, 2, 'Regular')
    version = _english_name(ft, 5, 'Version 1.0')
    full = _english_name(ft, 4, family)

    h = bytearray(HEADER_LEN)
    # offset 0 稍后写 EOTSize
    struct.pack_into('<I', h, 4, len(data))             # FontDataSize
    struct.pack_into('<I', h, 8, EOT_VERSION)           # Version = 0x00020002
    # offset 12: Flags = 0
    h[16:26] = panose                                  # FontPANOSE[10]
    h[26] = 0                                          # Charset = 0 (LO 写法)
    h[27] = 1 if (os2.fsSelection & 0x01) else 0       # Italic
    struct.pack_into('<I', h, 28, int(os2.usWeightClass))   # Weight
    struct.pack_into('<H', h, 32, int(os2.fsType) & 0xFFFF)  # fsType
    struct.pack_into('<H', h, 34, EOT_MAGIC)           # MagicNumber
    for i in range(4):
        struct.pack_into('<I', h, 36 + 4 * i,
                         int(getattr(os2, f'ulUnicodeRange{i+1}', 0)) & 0xFFFFFFFF)
    for i in range(2):
        struct.pack_into('<I', h, 52 + 4 * i,
                         int(getattr(os2, f'ulCodePageRange{i+1}', 0)) & 0xFFFFFFFF)
    struct.pack_into('<I', h, 60, int(head.checkSumAdjustment) & 0xFFFFFFFF)
    # 64..79 Reserved1..4 = 0

    names = (_name_block(family) + _name_block(style)
             + _name_block(version) + _name_block(full))
    eot = bytearray(bytes(h) + names + _tail() + data)
    struct.pack_into('<I', eot, 0, len(eot))           # EOTSize
    return bytes(eot), family, full


def eot_info(eot_bytes):
    """自检：读回 EOT 头关键字段，并验证字体数据偏移与名字串。"""
    b = bytes(eot_bytes)
    size, font_size, version, flags = struct.unpack_from('<IIII', b, 0)
    magic = struct.unpack_from('<H', b, 34)[0]
    charset = b[26]
    # 解析 4 个名字串
    off, names = 80, []
    for _ in range(4):
        n = struct.unpack_from('<H', b, off + 2)[0]     # 跳过 2 字节 padding
        raw = b[off + 4: off + 2 + n]
        names.append(raw.decode('utf-16-le', errors='replace').rstrip('\x00'))
        off += 2 + 2 + n
    off += len(_tail())
    return {
        'EOTSize': size, 'FontDataSize': font_size,
        'Version': hex(version), 'Flags': flags, 'Charset': charset,
        'Magic': hex(magic), 'total': len(b),
        'FamilyName': names[0], 'names': names,
        'font_offset': off,
        'valid': (size == len(b) and font_size == len(b) - off
                  and magic == EOT_MAGIC and flags == 0
                  and version == EOT_VERSION and b[off:off+4] in
                  (b'\x00\x01\x00\x00', b'OTTO', b'true', b'ttcf')),
    }


def extract_font(eot_bytes):
    """从 EOT 中解出原始字体字节（等价于 libeot 的 EOT2ttf_buffer）。"""
    info = eot_info(eot_bytes)
    if not info['valid']:
        raise ValueError('不是合法的未压缩 EOT：' + str(info))
    return bytes(eot_bytes)[info['font_offset']:]
