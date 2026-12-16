"""Đổi tốc độ học LƯU TRONG model Tesseract (.traineddata).

lstmtraining --continue_from <model.lstm> BỎ QUA --learning_rate: nó dùng tốc độ học lưu trong model —
learning_rate_ của LSTMRecognizer và các bảng tốc độ học riêng từng lớp (cờ NF_LAYER_SPECIFIC_LR) của MỌI lớp bọc
(Series, Reversed, XYTranspose...: bảng có thể chỉ 1 giá trị). Với tessdata_best vie các giá trị là 0,001 / 0,000177 —
cao, làm model trôi (lùi chữ in) ngay cả khi chỉ học thêm vài nghìn vòng.

  python set_lr.py <vao.traineddata> <ra.traineddata> <he_so>      (vd 0.1: giảm 10 lần; 0: đóng băng để thử)
"""
import struct
import sys

import numpy as np

A = bytearray(open(sys.argv[1], "rb").read())
scale = float(sys.argv[3])
cnt = struct.unpack("<i", A[:4])[0]
offs = struct.unpack("<%dq" % cnt, A[4:4 + 8 * cnt])
s = offs[17]
e = min(o for o in offs if o > s)

# Vùng dữ liệu ma trận trọng số (byte mode có cờ double, dim1, dim2, giá trị empty, rồi dim1*dim2 số double): bỏ qua
cover = np.zeros(len(A), bool)
p = s
while p < e - 17:
    m = A[p]
    if m & 128 and not m & 1:
        d1, d2 = struct.unpack("<II", A[p + 1:p + 9])
        if 1 <= d1 <= 20000 and 1 <= d2 <= 20000 and d1 * d2 >= 8 and struct.unpack("<d", A[p + 9:p + 17])[0] == 0.0:
            q, n = p + 17, d1 * d2
            if q + 8 * n <= e:
                x = np.frombuffer(bytes(A[q:q + 8 * n]), "<f8")
                if np.all(np.isfinite(x)) and np.abs(x).max() < 1000:
                    cover[q:q + 8 * n] = True
                    p = q + 8 * n
                    continue
    p += 1

L = bytes(A[s:e])
i = L.find(b"[1,")                                   # chuỗi mô tả mạng (network_str_)
n = struct.unpack("<I", L[i - 4:i])[0]
j = s + i + n + 16                                   # bỏ qua training_flags_, training_iteration_, sample_iteration_, null_char_
adam, lr, mom = struct.unpack("<fff", A[j:j + 12])
A[j + 4:j + 8] = struct.pack("<f", lr * scale)
print(f"learning_rate_ {lr:.3e} -> {lr * scale:.3e} (adam_beta {adam:.4f}, momentum {mom})")
k = s
while k < j - 8:                                      # bảng tốc độ học: uint32 n + n số float nhỏ, ngoài vùng ma trận
    c = struct.unpack("<I", A[k:k + 4])[0]
    if 1 <= c <= 12 and not cover[k:k + 4 + 4 * c].any():
        fs = struct.unpack("<%df" % c, A[k + 4:k + 4 + 4 * c])
        if all(1e-7 < f < 0.1 for f in fs):
            A[k + 4:k + 4 + 4 * c] = struct.pack("<%df" % c, *[f * scale for f in fs])
            print(f"  bang toc do hoc tai {k}: {['%.2e' % f for f in fs]} -> x{scale}")
            k += 4 + 4 * c
            continue
    k += 1
open(sys.argv[2], "wb").write(A)
