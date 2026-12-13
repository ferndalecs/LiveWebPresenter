using System;
using System.Runtime.Serialization;

namespace LiveWebPresenter.Models
{
    /// <summary>
    /// Settings of one web page object. Serialised to JSON and stored in the PowerPoint
    /// shape's tags, so every object carries its own configuration. Never contains
    /// passwords, cookies or session tokens: those live only in the user's browser profile.
    /// </summary>
    [DataContract(Name = "WebPage", Namespace = "")]
    public sealed class WebPageConfig
    {
        public const int CurrentSchemaVersion = 1;
        public const int MinZoom = 25;
        public const int MaxZoom = 500;
        public const int MinTimeoutSeconds = 5;
        public const int MaxTimeoutSeconds = 300;

        public WebPageConfig() { ApplyDefaults(); }

        [DataMember(Name = "schema", Order = 0)] public int SchemaVersion { get; set; }
        [DataMember(Name = "id", Order = 1)] public string Id { get; set; }
        [DataMember(Name = "kind", Order = 2)] public SourceKind Kind { get; set; }
        /// <summary>The address for <see cref="SourceKind.Url"/>.</summary>
        [DataMember(Name = "url", Order = 3)] public string Url { get; set; }
        /// <summary>Folder (LocalFolder) or file (LocalFile) path on the authoring computer.</summary>
        [DataMember(Name = "localPath", Order = 4)] public string LocalPath { get; set; }
        /// <summary>Entry document relative to the site folder, e.g. "index.html".</summary>
        [DataMember(Name = "entry", Order = 5)] public string LocalEntry { get; set; }
        /// <summary>When the local site is embedded in the presentation: the package id.</summary>
        [DataMember(Name = "packageId", Order = 6)] public string PackageId { get; set; }
        [DataMember(Name = "name", Order = 7)] public string DisplayName { get; set; }

        [DataMember(Name = "zoom", Order = 10)] public int ZoomPercent { get; set; }
        /// <summary>Scale the page with the slide, so it looks the same at every screen size.</summary>
        [DataMember(Name = "scaleWithSlide", Order = 11)] public bool ScaleWithSlide { get; set; }
        [DataMember(Name = "autoStart", Order = 12)] public bool AutoStart { get; set; }
        [DataMember(Name = "startMuted", Order = 13)] public bool StartMuted { get; set; }
        [DataMember(Name = "allowAudio", Order = 14)] public bool AllowAudio { get; set; }
        [DataMember(Name = "refreshOnEnter", Order = 15)] public bool RefreshOnSlideEnter { get; set; }
        [DataMember(Name = "rememberState", Order = 16)] public bool RememberState { get; set; }
        [DataMember(Name = "showNav", Order = 17)] public bool ShowNavigationControls { get; set; }
        [DataMember(Name = "allowScroll", Order = 18)] public bool AllowScrolling { get; set; }
        [DataMember(Name = "interactive", Order = 19)] public bool EnableInteraction { get; set; }
        [DataMember(Name = "fitToSlide", Order = 20)] public bool FitToSlide { get; set; }
        [DataMember(Name = "timeout", Order = 21)] public int LoadTimeoutSeconds { get; set; }
        [DataMember(Name = "usePreview", Order = 22)] public bool UsePreviewWhenInactive { get; set; }
        [DataMember(Name = "stopAudioOnLeave", Order = 23)] public bool StopAudioOnLeave { get; set; }

        [OnDeserializing]
        private void OnDeserializing(StreamingContext context) { ApplyDefaults(); }

        private void ApplyDefaults()
        {
            SchemaVersion = CurrentSchemaVersion;
            Kind = SourceKind.Url;
            ZoomPercent = 100;
            ScaleWithSlide = true;
            AutoStart = true;
            StartMuted = false;
            AllowAudio = true;
            RefreshOnSlideEnter = false;
            RememberState = true;
            ShowNavigationControls = false;
            AllowScrolling = true;
            EnableInteraction = true;
            FitToSlide = false;
            LoadTimeoutSeconds = 30;
            UsePreviewWhenInactive = true;
            StopAudioOnLeave = true;
        }

        /// <summary>Clamps out-of-range values (e.g. from a hand-edited or newer file).</summary>
        public WebPageConfig Normalize()
        {
            if (ZoomPercent < MinZoom) ZoomPercent = MinZoom;
            if (ZoomPercent > MaxZoom) ZoomPercent = MaxZoom;
            if (LoadTimeoutSeconds < MinTimeoutSeconds) LoadTimeoutSeconds = MinTimeoutSeconds;
            if (LoadTimeoutSeconds > MaxTimeoutSeconds) LoadTimeoutSeconds = MaxTimeoutSeconds;
            if (!Enum.IsDefined(typeof(SourceKind), Kind)) Kind = SourceKind.Url;
            if (SchemaVersion <= 0) SchemaVersion = CurrentSchemaVersion;
            return this;
        }

        public bool IsLocal => Kind == SourceKind.LocalFolder || Kind == SourceKind.LocalFile;

        /// <summary>A short human-readable description of the source (no query string).</summary>
        public string Describe()
        {
            if (!string.IsNullOrEmpty(DisplayName)) return DisplayName;
            if (IsLocal) return string.IsNullOrEmpty(LocalPath) ? "Local website" : System.IO.Path.GetFileName(LocalPath.TrimEnd('\\', '/'));
            Uri u;
            return Uri.TryCreate(Url ?? "", UriKind.Absolute, out u) ? u.Host : (Url ?? "");
        }

        public WebPageConfig Clone()
        {
            return (WebPageConfig)MemberwiseClone();
        }
    }
}
