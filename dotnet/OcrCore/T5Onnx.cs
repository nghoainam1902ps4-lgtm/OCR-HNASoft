using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.ML.OnnxRuntime;

namespace OcrTiengViet
{
    /// <summary>Chạy mô hình T5 đã xuất sang ONNX (encoder_model.onnx và decoder_model_merged.onnx của Optimum: một
    /// bộ giải mã gộp, nhánh use_cache_branch=false cho bước đầu, true cho các bước sau có bộ nhớ đệm khoá/giá trị).
    /// Giải mã tham lam (greedy, như beam_size=1), theo lô nhiều dòng một lúc. Kết quả của bước trước (OrtValue) được
    /// đưa thẳng vào bước sau, không chép qua bộ nhớ .NET.</summary>
    public sealed class T5Onnx : IDisposable
    {
        readonly InferenceSession encoder, decoder;
        readonly int decoderStart, eos, heads, headDim;
        readonly string[] pastInputs, outputNames;
        readonly Dictionary<string, string> presentToPast = new Dictionary<string, string>();

        public T5Onnx(string dir, int decoderStartId, int eosId, int threads = 0)
        {
            var opt = new SessionOptions { GraphOptimizationLevel = GraphOptimizationLevel.ORT_ENABLE_ALL };
            int envThreads;
            if (threads <= 0 && int.TryParse(Environment.GetEnvironmentVariable("PROTONX_THREADS"), out envThreads)) threads = envThreads;
            if (threads > 0) opt.IntraOpNumThreads = threads;
            encoder = new InferenceSession(Path.Combine(dir, "encoder_model.onnx"), opt);
            decoder = new InferenceSession(Path.Combine(dir, "decoder_model_merged.onnx"), opt);
            pastInputs = decoder.InputMetadata.Keys.Where(k => k.StartsWith("past_key_values.")).ToArray();
            outputNames = decoder.OutputMetadata.Keys.ToArray();
            foreach (string o in outputNames)
                if (o.StartsWith("present.")) presentToPast[o] = "past_key_values." + o.Substring("present.".Length);
            var dims = decoder.InputMetadata[pastInputs[0]].Dimensions;   // [batch, heads, seq, head_dim]
            heads = dims[1];
            headDim = dims[3];
            decoderStart = decoderStartId;
            eos = eosId;
        }

        static int ArgMax(ReadOnlySpan<float> logits, int offset, int vocab)
        {
            int best = 0;
            float bv = float.NegativeInfinity;
            for (int v = 0; v < vocab; v++)
            {
                float x = logits[offset + v];
                if (x > bv) { bv = x; best = v; }
            }
            return best;
        }

        /// <summary>Sinh câu cho từng dòng (danh sách id đã mã hoá, có &lt;/s&gt;), tối đa maxNewTokens token mỗi dòng.
        /// Trả về id sinh ra (không gồm token bắt đầu, dừng trước &lt;/s&gt;).</summary>
        public List<List<int>> Generate(IList<List<int>> inputs, int maxNewTokens = 128, int pad = 0)
        {
            int n = inputs.Count;
            var result = Enumerable.Range(0, n).Select(_ => new List<int>()).ToList();
            if (n == 0) return result;
            int width = inputs.Max(r => r.Count);
            var ids = new long[n * width];
            var mask = new long[n * width];
            for (int r = 0; r < n; r++)
                for (int c = 0; c < width; c++)
                {
                    bool inside = c < inputs[r].Count;
                    ids[r * width + c] = inside ? inputs[r][c] : pad;
                    mask[r * width + c] = inside ? 1 : 0;
                }
            var shape = new long[] { n, width };
            var disposables = new List<IDisposable>();
            try
            {
                var idsV = OrtValue.CreateTensorValueFromMemory(ids, shape); disposables.Add(idsV);
                var maskV = OrtValue.CreateTensorValueFromMemory(mask, shape); disposables.Add(maskV);
                var runOpts = new RunOptions(); disposables.Add(runOpts);
                var enc = encoder.Run(runOpts, new[] { "input_ids", "attention_mask" }, new[] { idsV, maskV }, new[] { "last_hidden_state" });
                disposables.Add(enc);
                OrtValue hidden = enc[0];

                var past = new Dictionary<string, OrtValue>();
                var dummy = OrtValue.CreateTensorValueFromMemory(new float[n * heads * headDim], new long[] { n, heads, 1, headDim });
                disposables.Add(dummy);
                foreach (string name in pastInputs) past[name] = dummy;
                var done = new bool[n];
                var step = new long[n];
                for (int r = 0; r < n; r++) step[r] = decoderStart;
                IDisposableReadOnlyCollection<OrtValue> previous = null;
                var inputNames = new List<string> { "input_ids", "encoder_attention_mask", "encoder_hidden_states", "use_cache_branch" };
                inputNames.AddRange(pastInputs);
                for (int t = 0; t < maxNewTokens; t++)
                {
                    using (var stepV = OrtValue.CreateTensorValueFromMemory(step, new long[] { n, 1 }))
                    using (var cacheV = OrtValue.CreateTensorValueFromMemory(new[] { t > 0 }, new long[] { 1 }))
                    {
                        var values = new List<OrtValue> { stepV, maskV, hidden, cacheV };
                        values.AddRange(pastInputs.Select(p => past[p]));
                        var outs = decoder.Run(runOpts, inputNames, values, outputNames);
                        if (t == 0) disposables.Add(outs);   // giữ khoá/giá trị của encoder đến hết
                        else if (previous != null) previous.Dispose();
                        if (t > 0) previous = outs;
                        ReadOnlySpan<float> logits = default(ReadOnlySpan<float>);
                        int vocab = 0, seq = 1;
                        for (int k = 0; k < outputNames.Length; k++)
                        {
                            string name = outputNames[k];
                            if (name == "logits")
                            {
                                var sh = outs[k].GetTensorTypeAndShape().Shape;
                                seq = (int)sh[1]; vocab = (int)sh[2];
                                logits = outs[k].GetTensorDataAsSpan<float>();
                                continue;
                            }
                            string p;
                            if (!presentToPast.TryGetValue(name, out p)) continue;
                            // Khoá/giá trị của encoder chỉ tính ở bước đầu; các bước sau nhánh có bộ đệm trả về tensor rỗng.
                            if (t > 0 && name.Contains(".encoder.")) continue;
                            past[p] = outs[k];
                        }
                        step = new long[n];
                        bool all = true;
                        for (int r = 0; r < n; r++)
                        {
                            if (!done[r])
                            {
                                int tok = ArgMax(logits, (r * seq + seq - 1) * vocab, vocab);
                                if (tok == eos) done[r] = true;
                                else result[r].Add(tok);
                                step[r] = done[r] ? pad : tok;
                            }
                            else step[r] = pad;
                            all &= done[r];
                        }
                        if (all) break;
                    }
                }
                if (previous != null) previous.Dispose();
            }
            finally
            {
                for (int i = disposables.Count - 1; i >= 0; i--) disposables[i].Dispose();
            }
            return result;
        }

        public void Dispose()
        {
            encoder.Dispose();
            decoder.Dispose();
        }
    }
}
