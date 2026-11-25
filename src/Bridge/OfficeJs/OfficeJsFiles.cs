using System;
using System.IO;
using System.Text;

namespace AgentOffice.Bridge.OfficeJs
{
    internal static class OfficeJsFiles
    {
        internal const int MaxBytes = 8 * 1024 * 1024;
        internal static byte[] Decode(string value)
        {
            if (value == null) throw new ArgumentException("Missing file data.");
            if (value.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
            {
                var comma = value.IndexOf(',');
                if (comma < 0 || comma > 128 || !value.Substring(0, comma).EndsWith(";base64", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("Invalid image data URL.");
                value = value.Substring(comma + 1);
            }
            if (value.Length > ((MaxBytes + 2) / 3) * 4) throw new ArgumentException("File exceeds the 8 MB transfer limit.");
            var bytes = Convert.FromBase64String(value);
            if (bytes.Length > MaxBytes) throw new ArgumentException("File exceeds the 8 MB transfer limit.");
            return bytes;
        }
        internal static byte[] ReadImage(string path)
        {
            using (var source = File.OpenRead(path))
            using (var buffer = new MemoryStream())
            {
                var chunk = new byte[65536];
                int read;
                while ((read = source.Read(chunk, 0, chunk.Length)) != 0)
                {
                    if (buffer.Length + read > MaxBytes) throw new ArgumentException("Picture exceeds the 8 MB transfer limit.");
                    buffer.Write(chunk, 0, read);
                }
                var bytes = buffer.ToArray();
                using (var imageStream = new MemoryStream(bytes))
                using (var image = System.Drawing.Image.FromStream(imageStream, false, true))
                    if ((long)image.Width * image.Height > 100000000) throw new ArgumentException("Picture dimensions are too large.");
                return bytes;
            }
        }
        internal static string PdfPath(string path)
        {
            path = Path.GetFullPath(path);
            if (!string.Equals(Path.GetExtension(path), ".pdf", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("PDF output path must end with .pdf");
            return path;
        }
        internal static void SavePdf(string path, string base64)
        {
            path = PdfPath(path);
            var bytes = Decode(base64);
            if (bytes.Length < 5 || Encoding.ASCII.GetString(bytes, 0, 5) != "%PDF-") throw new ArgumentException("Office returned invalid PDF data.");
            // A failed write must not truncate an existing export. No temporary PPTX is created.
            var temporary = Path.Combine(Path.GetDirectoryName(path), ".dna-export-" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    file.Write(bytes, 0, bytes.Length);
                    file.Flush(true);
                }
                if (File.Exists(path)) File.Replace(temporary, path, null);
                else File.Move(temporary, path);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }
    }
}
