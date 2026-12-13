using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace WordAsk {
    sealed class Level {
        public string effort {get;set;}
    }
    sealed class Model {
        public string slug {get;set;}
        public string display_name {get;set;}
        public string visibility {get;set;}
        public string[] additional_speed_tiers {get;set;}
        public Level[] supported_reasoning_levels {get;set;}
        public bool Fast {
            get { return additional_speed_tiers != null && additional_speed_tiers.Contains("fast"); }
        }
        public bool Allows(string value) {
            return supported_reasoning_levels != null &&
                supported_reasoning_levels.Any(x => x != null && x.effort == value);
        }
    }
    sealed class Catalog {
        public Model[] models {get;set;}
        internal static List<Model> Load() {
            string dir = Environment.GetEnvironmentVariable("CODEX_HOME");
            if (String.IsNullOrWhiteSpace(dir)) dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),".codex");
            try {
                var json = new JavaScriptSerializer { MaxJsonLength = 16000000 };
                var catalog = json.Deserialize<Catalog>(File.ReadAllText(Path.Combine(dir,"models_cache.json")));
                return catalog.models.Where(m => m.visibility == "list" && Preferences.Valid(m.slug)).ToList();
            } catch { return new List<Model>(); }
        }
    }
    sealed class Preferences {
        internal string ModelId = "", Effort = "";
        internal bool Fast, ShowNotices, WebSearch;
        internal bool DesktopSave=true;
        internal static readonly string PathName = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"WordAsk","settings.ini");
        internal static bool Valid(string s) {
            return s != null && Regex.IsMatch(s, @"\A[a-zA-Z0-9][a-zA-Z0-9._-]{0,79}\z");
        }
        internal void Select(Model model) {
            ModelId = model == null ? "" : model.slug;
            if (model == null || !model.Allows(Effort)) Effort = "";
            if (model != null && !model.Fast) Fast = false;
        }
        internal Preferences Snapshot() { return (Preferences)MemberwiseClone(); }
        internal string Signature() { return ModelId+"|"+Effort+"|"+Fast+"|"+WebSearch+"|"+DesktopSave; }
        internal void Save(string path) {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllLines(path, new [] { "model=" + ModelId, "effort=" + Effort,
                "fast=" + Fast, "notices=" + ShowNotices, "web_search=" + WebSearch,"desktop_save="+DesktopSave });
        }
        internal static Preferences Load(string path, List<Model> models) {
            var prefs = new Preferences();
            if (!File.Exists(path)) return prefs;
            foreach (string line in File.ReadAllLines(path)) {
                string[] pair = line.Split('=');
                if (pair.Length != 2) continue;
                switch (pair[0]) {
                    case "model": prefs.ModelId = pair[1]; break;
                    case "effort": prefs.Effort = pair[1]; break;
                    case "fast": prefs.Fast = pair[1] == "True"; break;
                    case "notices": prefs.ShowNotices = pair[1] == "True"; break;
                    case "web_search": prefs.WebSearch = pair[1] == "True"; break;
                    case "desktop_save": prefs.DesktopSave = pair[1] == "True"; break;
                }
            }
            Model model = models.Find(m => m.slug == prefs.ModelId);
            if (model == null && prefs.ModelId != "") prefs.Fast = false;
            prefs.Select(model);
            return prefs;
        }
    }
}
