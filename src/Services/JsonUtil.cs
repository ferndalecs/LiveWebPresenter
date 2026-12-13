using System;
using System.IO;
using System.Runtime.Serialization.Json;
using System.Text;

namespace LiveWebPresenter.Services
{
    /// <summary>Small JSON helper over the in-box DataContractJsonSerializer (no extra dependencies in the Office process).</summary>
    public static class JsonUtil
    {
        public static string Serialize<T>(T value)
        {
            var ser = new DataContractJsonSerializer(typeof(T), new DataContractJsonSerializerSettings { UseSimpleDictionaryFormat = true });
            using (var ms = new MemoryStream())
            {
                ser.WriteObject(ms, value);
                return Encoding.UTF8.GetString(ms.ToArray());
            }
        }

        public static T Deserialize<T>(string json) where T : class
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            var ser = new DataContractJsonSerializer(typeof(T), new DataContractJsonSerializerSettings { UseSimpleDictionaryFormat = true });
            using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                return (T)ser.ReadObject(ms);
        }

        public static bool TryDeserialize<T>(string json, out T value) where T : class
        {
            try { value = Deserialize<T>(json); return value != null; }
            catch (Exception) { value = null; return false; }
        }
    }
}
