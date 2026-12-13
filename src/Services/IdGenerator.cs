using System;
using System.Collections.Generic;

namespace LiveWebPresenter.Services
{
    /// <summary>Identifiers for web page objects, and duplicate detection after copy/paste.</summary>
    public static class IdGenerator
    {
        public static string NewId() => "lwp-" + Guid.NewGuid().ToString("N").Substring(0, 20);

        public static bool IsValid(string id) =>
            !string.IsNullOrEmpty(id) && id.StartsWith("lwp-", StringComparison.Ordinal) && id.Length >= 8 && id.Length <= 64;

        /// <summary>
        /// Given ids in document order, returns the positions that need a fresh id: missing/invalid
        /// ids and every repeat after the first occurrence (copies made by paste or duplicate slide).
        /// </summary>
        public static IList<int> PositionsNeedingNewId(IList<string> idsInOrder)
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            var result = new List<int>();
            for (int i = 0; i < idsInOrder.Count; i++)
            {
                string id = idsInOrder[i];
                if (!IsValid(id) || !seen.Add(id)) result.Add(i);
            }
            return result;
        }
    }
}
