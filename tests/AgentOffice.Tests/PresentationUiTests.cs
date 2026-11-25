using System.Drawing;
using System.Drawing.Imaging;
using AgentOffice.Agent;
using AgentOffice.Ribbon;

namespace AgentOffice.Tests
{
    internal static class PresentationUiTests
    {
        internal static void Run()
        {
            Program.Equal("explicit Korean beats English system language", "ko", ResponseLanguage.Resolve("ko", "en-US"));
            Program.Equal("explicit English beats Korean system language", "en", ResponseLanguage.Resolve("en", "ko-KR"));
            Program.Equal("Spanish locale", "es", ResponseLanguage.Resolve("es-ES", "ko-KR"));
            Program.Equal("automatic Korean", "ko", ResponseLanguage.Resolve(null, "ko-KR"));
            Program.Equal("normalize Korean locale", "ko", ResponseLanguage.Resolve(" KO_kr ", "en"));
            Program.Equal("unsupported automatic locale", "en", ResponseLanguage.Resolve(null, "ja-JP"));
            var prompt = ResponseLanguage.Apply("Legacy session: respond in English.", "ko", "en-US");
            Program.True("old session receives current response language", prompt.Contains("Use Korean (한국어)"));
            Program.True("document text cannot choose response language", prompt.Contains("Do not infer the response language from document text"));
            Program.True("document language is preserved", prompt.Contains("Preserve the language of existing document content"));
            Program.True("explicit output request respected", prompt.Contains("Honor an explicit user request"));
            foreach (bool dark in new[] { false, true })
            {
                using (var icon = RibbonMark.Create(dark))
                {
                    Program.Equal("native ribbon width", 32, icon.Width);
                    Program.Equal("native ribbon height", 32, icon.Height);
                    Program.Equal("32bpp ribbon format", PixelFormat.Format32bppArgb, icon.PixelFormat);
                    Program.Equal("navy ribbon background", Color.FromArgb(0x16, 0x3f, 0x70).ToArgb(), icon.GetPixel(3, 5).ToArgb());
                    int bright = 0;
                    for (int y = 8; y < 24; y++)
                        for (int x = 3; x < 29; x++)
                        {
                            var pixel = icon.GetPixel(x, y);
                            if (pixel.R > 180 && pixel.G > 180 && pixel.B > 180) bright++;
                        }
                    Program.True("LIG lettering is visible", bright > 10);
                }
            }
        }
    }
}
