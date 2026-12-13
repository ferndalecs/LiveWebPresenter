using System.Collections.Generic;
using System.Runtime.Serialization;

namespace LiveWebPresenter.Models
{
    /// <summary>What happens when a page opens a new window (window.open / target=_blank).</summary>
    public enum PopupBehavior
    {
        /// <summary>Sign-in style popups (with a requested size) open in a small window; other links open in the same view.</summary>
        Automatic = 0,
        /// <summary>Always open in the same view.</summary>
        SameView = 1,
        /// <summary>Open in the default external browser.</summary>
        ExternalBrowser = 2,
        /// <summary>Block new windows.</summary>
        Block = 3,
    }

    /// <summary>Per-user settings, stored in %LOCALAPPDATA%\LiveWebPresenter\settings.json.</summary>
    [DataContract(Name = "Settings", Namespace = "")]
    public sealed class GlobalSettings
    {
        public GlobalSettings() { ApplyDefaults(); }

        [DataMember(Order = 0)] public bool DiagnosticLogging { get; set; }
        /// <summary>Lets pages play sound without a click first. Applies after PowerPoint restarts.</summary>
        [DataMember(Order = 1)] public bool AllowAutoplayWithSound { get; set; }
        [DataMember(Order = 2)] public bool PreloadNextSlide { get; set; }
        /// <summary>First Escape inside a page hands the keyboard back to PowerPoint.</summary>
        [DataMember(Order = 3)] public bool EscapeReturnsFocus { get; set; }
        [DataMember(Order = 4)] public bool AllowDownloads { get; set; }
        [DataMember(Order = 5)] public PopupBehavior Popups { get; set; }
        /// <summary>Upper bound of live browser views kept in memory during a slide show.</summary>
        [DataMember(Order = 6)] public int MaxLiveBrowsers { get; set; }
        /// <summary>Origins / local sources the user has allowed to load automatically.</summary>
        [DataMember(Order = 7)] public List<string> TrustedSources { get; set; }
        [DataMember(Order = 8)] public bool ShowSoundHint { get; set; }
        [DataMember(Order = 9)] public bool AskBeforeLoadingUnfamiliarContent { get; set; }
        /// <summary>Auto-hiding Previous / Next / End show bar over live pages during slide shows.</summary>
        [DataMember(Order = 10)] public bool ShowSlideShowControls { get; set; }
        /// <summary>Page Down / Page Up (presentation clickers) change slides even while a page has the keyboard.</summary>
        [DataMember(Order = 11)] public bool ClickerKeysControlSlideShow { get; set; }

        [OnDeserializing]
        private void OnDeserializing(StreamingContext c) { ApplyDefaults(); }

        private void ApplyDefaults()
        {
            DiagnosticLogging = false;
            AllowAutoplayWithSound = true;
            PreloadNextSlide = true;
            EscapeReturnsFocus = true;
            AllowDownloads = false;
            Popups = PopupBehavior.Automatic;
            MaxLiveBrowsers = 8;
            TrustedSources = new List<string>();
            ShowSoundHint = true;
            AskBeforeLoadingUnfamiliarContent = true;
            ShowSlideShowControls = true;
            ClickerKeysControlSlideShow = true;
        }

        public GlobalSettings Normalize()
        {
            if (TrustedSources == null) TrustedSources = new List<string>();
            if (MaxLiveBrowsers < 2) MaxLiveBrowsers = 2;
            if (MaxLiveBrowsers > 32) MaxLiveBrowsers = 32;
            return this;
        }
    }
}
