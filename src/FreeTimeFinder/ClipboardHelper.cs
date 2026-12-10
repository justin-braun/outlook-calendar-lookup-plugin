using System.Text;
using System.Windows.Forms;

namespace FreeTimeFinder
{
    internal static class ClipboardHelper
    {
        /// <summary>Puts both plain text and HTML on the clipboard so a mail body keeps its formatting.</summary>
        public static void SetTextAndHtml(string text, string html)
        {
            var data = new DataObject();
            data.SetData(DataFormats.UnicodeText, text);
            data.SetData(DataFormats.Html, BuildCfHtml(html));
            Clipboard.SetDataObject(data, true);
        }

        private static string BuildCfHtml(string fragment)
        {
            const string header = "Version:0.9\r\nStartHTML:{0:D10}\r\nEndHTML:{1:D10}\r\nStartFragment:{2:D10}\r\nEndFragment:{3:D10}\r\n";
            const string pre = "<html><body>\r\n<!--StartFragment-->";
            const string post = "<!--EndFragment-->\r\n</body></html>";
            int headerLen = string.Format(header, 0, 0, 0, 0).Length;
            int startHtml = headerLen;
            int startFragment = startHtml + Encoding.UTF8.GetByteCount(pre);
            int endFragment = startFragment + Encoding.UTF8.GetByteCount(fragment);
            int endHtml = endFragment + Encoding.UTF8.GetByteCount(post);
            return string.Format(header, startHtml, endHtml, startFragment, endFragment) + pre + fragment + post;
        }
    }
}
