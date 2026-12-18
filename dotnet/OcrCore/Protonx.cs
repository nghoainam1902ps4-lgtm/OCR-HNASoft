using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OcrTiengViet
{
    /// <summary>Mô hình sửa câu tiếng Việt ProtonX (protonx-models/protonx-tc-v1.4, T5 62,5 triệu tham số, giấy phép
    /// ProtonX v1.4-NC: chỉ dùng phi thương mại) chạy bằng ONNX Runtime, không cần Python.
    /// Làm như text_correction_pipeline.py của ProtonX: mỗi dòng không rỗng được sửa riêng ("sửa câu: " + dòng, tối đa
    /// 256 token vào, 128 token ra), rồi keep_source và luật cụm cố định (PhraseRules).
    /// Thư mục mô hình: models\protonx (encoder_model.onnx, decoder_model_merged.onnx, tokenizer.json, phrase_rules.json).</summary>
    public sealed class Protonx : IDisposable
    {
        public const string Prefix = "sửa câu: ";
        public const int MaxSourceTokens = 256, MaxNewTokens = 128, BatchSize = 8;

        readonly T5Tokenizer tokenizer;
        readonly T5Onnx model;
        readonly PhraseRules rules;
        readonly object runLock = new object();

        public static string ModelDir
        {
            get
            {
                string env = Environment.GetEnvironmentVariable("PROTONX_DIR");
                if (!string.IsNullOrEmpty(env)) return env;
                return Path.Combine(Path.Combine(TesseractEngine.BaseDir, "models"), "protonx");
            }
        }

        public static bool Available(out string note)
        {
            string dir = ModelDir;
            foreach (string f in new[] { "encoder_model.onnx", "decoder_model_merged.onnx", "tokenizer.json", "phrase_rules.json" })
                if (!File.Exists(Path.Combine(dir, f))) { note = "Thiếu mô hình sửa chính tả: " + Path.Combine(dir, f); return false; }
            if (!File.Exists(NativeLibs.PathOf("onnxruntime.dll"))) { note = "Thiếu onnxruntime.dll"; return false; }
            NativeLibs.Ensure();
            note = "";
            return true;
        }

        public Protonx(string dir = null, int threads = 0)
        {
            NativeLibs.Ensure();                          // onnxruntime.dll trong Thu_vien
            dir = dir ?? ModelDir;
            var sw = System.Diagnostics.Stopwatch.StartNew();
            bool debug = Environment.GetEnvironmentVariable("OCR_DEBUG") == "1";
            tokenizer = new T5Tokenizer(Path.Combine(dir, "tokenizer.json"));
            if (debug) Console.Error.WriteLine("tokenizer " + sw.ElapsedMilliseconds + " ms");
            model = new T5Onnx(dir, tokenizer.PadId, tokenizer.EosId, threads);
            if (debug) Console.Error.WriteLine("onnx " + sw.ElapsedMilliseconds + " ms");
            rules = new PhraseRules(Path.Combine(dir, "phrase_rules.json"));
            if (debug) Console.Error.WriteLine("rules " + sw.ElapsedMilliseconds + " ms");
        }

        public T5Tokenizer Tokenizer { get { return tokenizer; } }

        /// <summary>Kết quả của mô hình cho từng dòng (chưa qua luật), cùng thứ tự; dòng rỗng cho chuỗi rỗng.</summary>
        public List<string> Raw(IList<string> lines)
        {
            var outp = lines.Select(_ => "").ToList();
            var todo = Enumerable.Range(0, lines.Count).Where(i => lines[i].Trim().Length > 0).ToList();
            var enc = todo.ToDictionary(i => i, i => tokenizer.Encode(Prefix + lines[i].Trim(), MaxSourceTokens));
            // Gom các dòng dài gần bằng nhau vào cùng lô để ít phần đệm.
            var order = todo.OrderBy(i => enc[i].Count).ToList();
            lock (runLock)
                for (int s = 0; s < order.Count; s += BatchSize)
                {
                    var batch = order.Skip(s).Take(BatchSize).ToList();
                    var gen = model.Generate(batch.Select(i => enc[i]).ToList(), MaxNewTokens, tokenizer.PadId);
                    for (int k = 0; k < batch.Count; k++) outp[batch[k]] = tokenizer.Decode(gen[k]).Trim();
                }
            return outp;
        }

        /// <summary>Sửa từng dòng như pipeline của ProtonX: mô hình, keep_source, luật cụm cố định.</summary>
        public List<string> Correct(IList<string> lines, List<string> raw = null)
        {
            var r = Raw(lines);
            if (raw != null) raw.AddRange(r);
            var outp = new List<string>();
            for (int i = 0; i < lines.Count; i++)
            {
                string src = lines[i].Trim();
                outp.Add(src.Length == 0 ? "" : rules.Apply(PhraseRules.KeepSource(src, r[i])));
            }
            return outp;
        }

        public string ApplyRules(string source, string modelOutput) { return rules.Apply(PhraseRules.KeepSource(source, modelOutput)); }

        public void Dispose() { model.Dispose(); }
    }
}
