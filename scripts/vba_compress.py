"""Compression of VBA source, from Microsoft's MS-OVBA specification, section 2.4.1.

ms-ovba 0.0.1 has its own version, but it corrupts text after about 1,200 characters.
"""
CHUNK = 4096


def token_bits(position):
    """How the 16 bits of a copy token split between offset and length, `position` bytes into a chunk."""
    offset_bits = max((position - 1).bit_length(), 4)
    return offset_bits, 16 - offset_bits


def compress_chunk(chunk):
    out, position = bytearray(), 0
    while position < len(chunk):
        flags, tokens = 0, bytearray()
        for bit in range(8):
            if position >= len(chunk):
                break
            length = offset = 0
            if position:
                _, length_bits = token_bits(position)
                longest = min((1 << length_bits) + 2, len(chunk) - position)
                for start in range(position - 1, -1, -1):
                    n = 0
                    while n < longest and chunk[start + n] == chunk[position + n]:
                        n += 1
                    if n > length:
                        length, offset = n, position - start
            if length >= 3:
                flags |= 1 << bit
                tokens += (((offset - 1) << length_bits) | (length - 3)).to_bytes(2, "little")
                position += length
            else:
                tokens.append(chunk[position])
                position += 1
        out.append(flags)
        out += tokens
    if len(out) > CHUNK:
        raise ValueError("this text doesn't compress, and raw chunks aren't supported")
    # 0xB000: the fixed signature and the "compressed" flag. The size field is the chunk's size less 3.
    return (0xB000 | (len(out) + 2 - 3)).to_bytes(2, "little") + out


def compress(data):
    return b"\x01" + b"".join(compress_chunk(data[i:i + CHUNK]) for i in range(0, len(data), CHUNK))


def decompress(data):
    out, position = bytearray(), 1
    while position < len(data):
        end = position + (int.from_bytes(data[position:position + 2], "little") & 0xFFF) + 3
        position, start = position + 2, len(out)
        while position < end:
            flags = data[position]
            position += 1
            for bit in range(8):
                if position >= end:
                    break
                if flags >> bit & 1:
                    token = int.from_bytes(data[position:position + 2], "little")
                    _, length_bits = token_bits(len(out) - start)
                    for _ in range((token & ((1 << length_bits) - 1)) + 3):
                        out.append(out[-(token >> length_bits) - 1])
                    position += 2
                else:
                    out.append(data[position])
                    position += 1
    return bytes(out)
