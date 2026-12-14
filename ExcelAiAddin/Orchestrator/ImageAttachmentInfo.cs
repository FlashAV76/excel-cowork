using System.Windows.Media.Imaging;

namespace ExcelAiAddin.Orchestrator
{
    public class ImageAttachmentInfo
    {
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public string MimeType { get; set; }
        public string Base64 { get; set; }
        public BitmapSource Thumbnail { get; set; }
        public BitmapSource FullImage { get; set; }
    }
}
