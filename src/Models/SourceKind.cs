namespace LiveWebPresenter.Models
{
    /// <summary>Where the content of a web page object comes from.</summary>
    public enum SourceKind
    {
        /// <summary>An http(s) address: public site, intranet or localhost.</summary>
        Url = 0,
        /// <summary>A folder on disk containing a website (index.html plus assets).</summary>
        LocalFolder = 1,
        /// <summary>A single HTML file on disk; its folder is mapped so relative paths work.</summary>
        LocalFile = 2,
    }
}
