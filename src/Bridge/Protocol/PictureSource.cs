using System;
using System.Collections.Generic;
using System.IO;

namespace AgentOffice.Bridge
{
    internal static class PictureSource
    {
        internal static Dictionary<string, object> Use(
            BridgeRequest req, Func<string, Dictionary<string, object>> insert)
        {
            var data = Protocol.GetString(req.Params, "imageData");
            if (string.IsNullOrEmpty(data))
            {
                var path = Protocol.GetString(req.Params, "path");
                return File.Exists(path) ? insert(Path.GetFullPath(path)) :
                    Protocol.Fail(req.Id, "Provide an existing picture file or generate one first.", "INVALID_PARAMS");
            }

            var comma = data.IndexOf(',');
            var header = comma < 0 ? "" : data.Substring(0, comma).ToLowerInvariant();
            string extension;
            switch (header)
            {
                case "data:image/png;base64": extension = ".png"; break;
                case "data:image/jpeg;base64":
                case "data:image/jpg;base64": extension = ".jpg"; break;
                case "data:image/gif;base64": extension = ".gif"; break;
                case "data:image/webp;base64": extension = ".webp"; break;
                case "data:image/bmp;base64": extension = ".bmp"; break;
                default: return Protocol.Fail(req.Id, "Unsupported image data format.", "INVALID_PARAMS");
            }

            byte[] bytes;
            try { bytes = Convert.FromBase64String(data.Substring(comma + 1)); }
            catch (FormatException)
            {
                return Protocol.Fail(req.Id, "Invalid image data.", "INVALID_PARAMS");
            }

            var temporary = Path.Combine(Path.GetTempPath(), "DnAOffice-" + Guid.NewGuid().ToString("N") + extension);
            try
            {
                File.WriteAllBytes(temporary, bytes);
                return insert(temporary);
            }
            finally
            {
                try { File.Delete(temporary); }
                catch (IOException ex) { Log.Error("Picture cleanup failed", ex); }
                catch (UnauthorizedAccessException ex) { Log.Error("Picture cleanup failed", ex); }
            }
        }
    }
}
