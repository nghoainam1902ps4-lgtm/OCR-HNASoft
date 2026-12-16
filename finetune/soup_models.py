"""Cộng trọng số nhiều model Tesseract CÙNG kiến trúc (cùng gốc fine-tune):  out = cu + sum(l_i * (m_i - cu)).

Dùng để giữ chữ in của model cũ mà vẫn lấy phần học thêm (vd chữ viết tay) của model mới. Với một model và l<1 là
"WiSE-FT" (nội suy), nhiều model là "task arithmetic". Chỉ trộn 18 ma trận trọng số LSTM; phần khác lấy từ model cũ.

  python soup_models.py <cu.traineddata> <ra.traineddata> <m1.traineddata> <l1> [<m2.traineddata> <l2> ...]

vie_agri_canbang (2026-11-17) = vie_agri 6k + 0.7*(vie_cb_4k - cu) + 0.5*(vie_agri_lowdpi_12k - cu)."""
import struct, sys
import numpy as np
A = open(sys.argv[1], "rb").read()
pairs = [(open(sys.argv[i], "rb").read(), float(sys.argv[i + 1])) for i in range(3, len(sys.argv), 2)]
cnt = struct.unpack("<i", A[:4])[0]
offs = struct.unpack("<%dq" % cnt, A[4:4 + 8 * cnt])
start = offs[17]; end = min(o for o in offs if o > start)
mats = []; p = start
while p < end - 17:
    m = A[p]
    if m & 128 and not m & 1:
        d1, d2 = struct.unpack("<II", A[p + 1:p + 9])
        if 1 <= d1 <= 20000 and 1 <= d2 <= 20000 and d1 * d2 >= 8 and struct.unpack("<d", A[p + 9:p + 17])[0] == 0.0:
            q = p + 17; n = d1 * d2
            if q + 8 * n <= end:
                x = np.frombuffer(A, "<f8", n, q)
                if np.all(np.isfinite(x)) and np.abs(x).max() < 1000:
                    mats.append((q, n)); p = q + 8 * n; continue
    p += 1
assert len(mats) == 18, len(mats)
out = bytearray(A)
for q, n in mats:
    x = np.frombuffer(A, "<f8", n, q).copy()
    acc = x.copy()
    for B, l in pairs:
        acc += l * (np.frombuffer(B, "<f8", n, q) - x)
    out[q:q + 8 * n] = acc.astype("<f8").tobytes()
open(sys.argv[2], "wb").write(out)
print("ghi", sys.argv[2])
