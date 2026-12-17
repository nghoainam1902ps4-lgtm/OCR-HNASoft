"""Chuyển mô hình sửa câu ProtonX (Hugging Face) sang ONNX int8 cho bản .NET.

Kết quả: models/protonx/ gồm encoder_model.onnx, decoder_model_merged.onnx (bộ giải mã gộp: bước đầu và các bước có bộ
nhớ đệm khoá/giá trị), tokenizer.json, phrase_rules.json, LICENSE.md. Bản .NET đọc thư mục này bằng ONNX Runtime, không
cần Python khi chạy. Chỉ chạy kịch bản này khi muốn dựng lại mô hình (cần mạng để tải ~250 MB từ Hugging Face).

Môi trường (riêng, chỉ để chuyển đổi; các phiên bản này đã thử và chạy được với nhau):

    python -m venv .venv_onnx
    .venv_onnx\\Scripts\\pip install torch==2.5.1 --index-url https://download.pytorch.org/whl/cpu
    .venv_onnx\\Scripts\\pip install transformers==4.46.3 optimum[exporters]==1.23.3 onnx onnxruntime==1.20.1 sentencepiece "numpy<2.3"
    .venv_onnx\\Scripts\\python installer\\protonx_onnx.py

Lượng tử hoá: int8 động theo từng kênh (MatMul và bảng nhúng Gather), ~95 MB. Trên 29 trang có đáp án (ảnh mẫu + văn bản
Agribank) cho kết quả sửa chính tả ngang bản float32 (~400 MB) và nhanh gấp đôi.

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
FILES = ['config.json', 'generation_config.json', 'model.safetensors', 'tokenizer.json', 'tokenizer_config.json',
         'special_tokens_map.json', 'spiece.model', 'phrase_rules.json', 'LICENSE.md', 'README.md']


def main() -> int:
    sys.stdout.reconfigure(encoding='utf-8')
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--src', type=Path, help='thư mục mô hình đã tải sẵn (mặc định: tải từ Hugging Face)')
    ap.add_argument('--out', type=Path, default=ROOT / 'models' / 'protonx')
    args = ap.parse_args()

    import onnx
    from huggingface_hub import hf_hub_download
    from onnxruntime.quantization import QuantType, quantize_dynamic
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
            quantize_dynamic(str(fp32 / f'{name}.onnx'), str(q / f'{name}.onnx'), weight_type=QuantType.QInt8,
                             per_channel=True, op_types_to_quantize=['MatMul', 'Gather'])
            print('int8', name, flush=True)
        args.out.mkdir(parents=True, exist_ok=True)
        merged = merge_decoders(str(q / 'decoder_model.onnx'), str(q / 'decoder_with_past_model.onnx'), strict=False)
        onnx.save(merged, str(args.out / 'decoder_model_merged.onnx'))
        shutil.copy(q / 'encoder_model.onnx', args.out / 'encoder_model.onnx')
        for f in ('tokenizer.json', 'phrase_rules.json', 'LICENSE.md'):
            shutil.copy(src / f, args.out / f)
        for f in sorted(os.listdir(args.out)):
            print(f, os.path.getsize(args.out / f) // 1024, 'KB')
    finally:
        shutil.rmtree(work, ignore_errors=True)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
