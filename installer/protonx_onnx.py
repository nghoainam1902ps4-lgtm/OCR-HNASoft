"""Chuyển mô hình sửa câu ProtonX (Hugging Face) sang ONNX nén 4/8-bit cho bản .NET.

Kết quả: models/protonx/ gồm encoder_model.onnx, decoder_model_merged.onnx (bộ giải mã gộp: bước đầu và các bước có bộ
nhớ đệm khoá/giá trị), tokenizer.json, phrase_rules.json, LICENSE.md. Bản .NET đọc thư mục này bằng ONNX Runtime, không
cần Python khi chạy. Chỉ chạy kịch bản này khi muốn dựng lại mô hình (cần mạng để tải ~250 MB từ Hugging Face).

Môi trường (riêng, chỉ để chuyển đổi; các phiên bản này đã thử và chạy được với nhau):

    python -m venv .venv_onnx
    .venv_onnx\\Scripts\\pip install torch==2.5.1 --index-url https://download.pytorch.org/whl/cpu
    .venv_onnx\\Scripts\\pip install transformers==4.46.3 optimum[exporters]==1.23.3 onnx onnxruntime==1.20.1 sentencepiece "numpy<2.3"
    .venv_onnx\\Scripts\\python installer\\protonx_onnx.py

Lượng tử hoá: các lớp MatMul 4-bit (MatMulNBits, khối 32, đối xứng), riêng lớp ra lm_head và bảng nhúng Gather giữ
int8 theo từng kênh. Bảng nhúng 36.096 × 512 của encoder và decoder giống hệt nhau nên chỉ lưu một lần, ở
embed_tokens.bin (dữ liệu ngoài – external data – của ONNX, cả hai file .onnx cùng trỏ tới): tổng ~66 MB.
Trên 29 trang có đáp án (ảnh mẫu + văn bản Agribank), so với bản int8 toàn bộ (83 MB): 888 / 923 dòng giống bản float32
(int8: 886), số từ sai sau sửa chính tả 251 (int8: 249); chậm hơn ~50% (khoảng 1 giây / trang). Lượng tử 4-bit cả
lm_head thì nhỏ hơn nữa (60 MB) nhưng kém rõ (259).

Giấy phép mô hình: ProtonX Text Correction Model License v1.4-NC – chỉ dùng phi thương mại (xem LICENSE.md đi kèm).
"""
from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REPO = 'protonx-models/protonx-tc-v1.4'
EMBED_FILE = 'embed_tokens.bin'


def share_embeddings(out: Path) -> int:
    """Bảng nhúng (Gather) của encoder và decoder giống hệt từng byte: ghi một lần ra EMBED_FILE, hai model trỏ tới đó.
    Trả về số byte bớt được (0 nếu hai bảng khác nhau – khi đó để nguyên)."""
    import onnx
    from onnx import numpy_helper
    from onnx.external_data_helper import set_external_data

    paths = [out / 'encoder_model.onnx', out / 'decoder_model_merged.onnx']
    models = [onnx.load(str(p)) for p in paths]
    tables = []
    for m in models:
        found = [t for t in m.graph.initializer if list(t.dims) == [36096, 512] and t.data_type == onnx.TensorProto.UINT8]
        if len(found) != 1:
            return 0
        tables.append(found[0])
    arrays = [numpy_helper.to_array(t) for t in tables]
    if not (arrays[0] == arrays[1]).all():
        return 0
    data = arrays[0].tobytes()
    (out / EMBED_FILE).write_bytes(data)
    for m, t, p in zip(models, tables, paths):
        set_external_data(t, EMBED_FILE, offset=0, length=len(data))
        t.ClearField('raw_data')
        t.data_location = onnx.TensorProto.EXTERNAL
        onnx.save(m, str(p))
    return len(data)


FILES = ['config.json', 'generation_config.json', 'model.safetensors', 'tokenizer.json', 'tokenizer_config.json',
         'special_tokens_map.json', 'spiece.model', 'phrase_rules.json', 'LICENSE.md', 'README.md']


def main() -> int:
    sys.stdout.reconfigure(encoding='utf-8')
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--src', type=Path, help='thư mục mô hình đã tải sẵn (mặc định: tải từ Hugging Face)')
    ap.add_argument('--out', type=Path, default=ROOT / 'models' / 'protonx')
    ap.add_argument('--share-only', action='store_true', help='chỉ gộp bảng nhúng của thư mục --out đã có')
    args = ap.parse_args()
    if args.share_only:
        print('dung chung bang nhung:', share_embeddings(args.out) // 1024, 'KB')
        return 0

    import onnx
    from huggingface_hub import hf_hub_download
    from onnxruntime.quantization import QuantType, quantize_dynamic
    from onnxruntime.quantization.matmul_4bits_quantizer import MatMul4BitsQuantizer
    from optimum.exporters.onnx import main_export
    from optimum.onnx.graph_transformations import merge_decoders

    work = Path(tempfile.mkdtemp(prefix='protonx_'))
    try:
        src = args.src
        if src is None:
            src = work / 'hf'
            src.mkdir()
            for f in FILES:
                shutil.copy(hf_hub_download(REPO, f), src / f)
                print('tải', f, flush=True)
        fp32, q = work / 'fp32', work / 'int8'
        main_export(str(src), output=str(fp32), task='text2text-generation-with-past', do_validation=False,
                    no_post_process=True, device='cpu')
        q.mkdir()
        for name in ('encoder_model', 'decoder_model', 'decoder_with_past_model'):
            m = onnx.load(str(fp32 / f'{name}.onnx'))
            lm_head = [n.name for n in m.graph.node if n.op_type == 'MatMul' and 'lm_head' in n.name]
            q4 = MatMul4BitsQuantizer(m, block_size=32, is_symmetric=True, accuracy_level=4, nodes_to_exclude=lm_head)
            q4.process()
            q4.model.save_model_to_file(str(q / f'{name}_4bit.onnx'), use_external_data_format=False)
            quantize_dynamic(str(q / f'{name}_4bit.onnx'), str(q / f'{name}.onnx'), weight_type=QuantType.QInt8,
                             per_channel=True, op_types_to_quantize=['MatMul', 'Gather'])
            print('4/8-bit', name, flush=True)
        args.out.mkdir(parents=True, exist_ok=True)
        merged = merge_decoders(str(q / 'decoder_model.onnx'), str(q / 'decoder_with_past_model.onnx'), strict=False)
        onnx.save(merged, str(args.out / 'decoder_model_merged.onnx'))
        shutil.copy(q / 'encoder_model.onnx', args.out / 'encoder_model.onnx')
        for f in ('tokenizer.json', 'phrase_rules.json', 'LICENSE.md'):
            shutil.copy(src / f, args.out / f)
        print('dung chung bang nhung:', share_embeddings(args.out) // 1024, 'KB')
        for f in sorted(os.listdir(args.out)):
            print(f, os.path.getsize(args.out / f) // 1024, 'KB')
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
