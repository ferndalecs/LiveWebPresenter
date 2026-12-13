using LiveWebPresenter.Models;

namespace LiveWebPresenter.Services
{
    /// <summary>Converts web page settings to and from the JSON kept in shape tags.</summary>
    public static class ConfigSerializer
    {
        public static string ToJson(WebPageConfig cfg) => JsonUtil.Serialize(cfg.Clone().Normalize());

        /// <summary>Returns null for missing or damaged data instead of throwing.</summary>
        public static WebPageConfig FromJson(string json)
        {
            WebPageConfig cfg;
            return JsonUtil.TryDeserialize(json, out cfg) ? cfg.Normalize() : null;
        }
    }
}
