namespace CrystalReportService.Models
{
    /// <summary>Result of a successful render: the bytes plus their content metadata.</summary>
    public sealed class RenderResult
    {
        public RenderResult(byte[] content, string contentType, string fileName)
        {
            Content = content;
            ContentType = contentType;
            FileName = fileName;
        }

        public byte[] Content { get; }

        public string ContentType { get; }

        public string FileName { get; }
    }
}
