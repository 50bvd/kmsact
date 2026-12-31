using System;
using System.Collections.Generic;
using System.Net;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace KmsActivator.Services
{
    public sealed class UpdateResult
    {
        public bool UpdateAvailable;
        public string LatestTag;
        public string Url;
    }

    /// <summary>Checks GitHub Releases for a newer version, ported from Updater.ps1.</summary>
    public static class UpdateChecker
    {
        public static async Task<UpdateResult> CheckAsync()
        {
            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; } catch { }

            var url = "https://api.github.com/repos/" + AppConfig.AppRepo + "/releases?per_page=20";

            string json;
            using (var wc = new WebClient())
            {
                wc.Encoding = System.Text.Encoding.UTF8;
                wc.Headers.Add("User-Agent", "KMS-Activator-UpdateCheck");
                wc.Headers.Add("Accept", "application/vnd.github+json");
                json = await wc.DownloadStringTaskAsync(new Uri(url)).ConfigureAwait(false);
            }

            var releases = new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Deserialize<object[]>(json);
            if (releases == null) return new UpdateResult { UpdateAvailable = false };

            string bestTag = null, bestUrl = null;
            foreach (var item in releases)
            {
                var r = item as Dictionary<string, object>;
                if (r == null) continue;
                if (r.ContainsKey("draft") && r["draft"] is bool && (bool)r["draft"]) continue;
                var tag = r.ContainsKey("tag_name") ? r["tag_name"] as string : null;
                if (string.IsNullOrEmpty(tag)) continue;
                var htmlUrl = r.ContainsKey("html_url") ? r["html_url"] as string : null;

                if (bestTag == null || CompareVersions(tag, bestTag) > 0)
                {
                    bestTag = tag;
                    bestUrl = htmlUrl;
                }
            }

            if (bestTag != null && CompareVersions(bestTag, AppConfig.AppVersion) > 0)
                return new UpdateResult { UpdateAvailable = true, LatestTag = bestTag, Url = bestUrl };

            return new UpdateResult { UpdateAvailable = false, LatestTag = bestTag };
        }

        /// <summary>&gt;0 if a newer than b; a final release outranks a prerelease of the same base.</summary>
        public static int CompareVersions(string a, string b)
        {
            var pa = Parse(a);
            var pb = Parse(b);
            int len = Math.Max(pa.Item1.Length, pb.Item1.Length);
            for (int i = 0; i < len; i++)
            {
                int na = i < pa.Item1.Length ? pa.Item1[i] : 0;
                int nb = i < pb.Item1.Length ? pb.Item1[i] : 0;
                if (na != nb) return na > nb ? 1 : -1;
            }
            bool preA = !string.IsNullOrEmpty(pa.Item2);
            bool preB = !string.IsNullOrEmpty(pb.Item2);
            if (!preA && preB) return 1;
            if (preA && !preB) return -1;
            if (pa.Item2 == pb.Item2) return 0;
            return string.CompareOrdinal(pa.Item2, pb.Item2) > 0 ? 1 : -1;
        }

        private static Tuple<int[], string> Parse(string tag)
        {
            var t = (tag ?? "").Trim();
            if (t.StartsWith("v", StringComparison.OrdinalIgnoreCase)) t = t.Substring(1);
            var dash = t.IndexOf('-');
            var pre = "";
            if (dash >= 0) { pre = t.Substring(dash + 1); t = t.Substring(0, dash); }
            var parts = t.Split('.');
            var nums = new List<int>();
            foreach (var p in parts)
            {
                int v;
                nums.Add(int.TryParse(p, out v) ? v : 0);
            }
            while (nums.Count < 3) nums.Add(0);
            return Tuple.Create(nums.ToArray(), pre);
        }
    }
}
