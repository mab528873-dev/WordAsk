using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace WordAsk {
    static class Backend {
        internal static string Find() {
            string npm = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                @"npm\node_modules\@openai\codex");
            foreach (string platform in new [] { "x86_64-pc-windows-msvc", "aarch64-pc-windows-msvc" }) {
                string arch = platform.StartsWith("x86") ? "x64" : "arm64";
                foreach (string root in new [] {Path.Combine(npm, @"node_modules\@openai\codex-win32-" + arch), npm}) {
                    foreach (string sub in new [] { "bin", "codex" }) {
                        string path = Path.Combine(root,"vendor",platform,sub,"codex.exe");
                        if (File.Exists(path)) return path;
                    }
                }
            }
            foreach(string dir in (Environment.GetEnvironmentVariable("PATH") ?? "").Split(';')) {
                string folder = dir.Trim().Trim('"');
                if (folder.Length < 3 || folder[1] != ':' || folder[2] != '\\') continue;
                string path = Path.Combine(folder, "codex.exe");
                if (File.Exists(path)) return path;
            }
            throw new InvalidOperationException("没有找到 codex.exe，请检查 Codex CLI 安装。");
        }

        // Inherit explicit proxy variables first. Otherwise follow Windows' local proxy.
        internal static void Proxy(ProcessStartInfo info) {
            if (!String.IsNullOrWhiteSpace(info.EnvironmentVariables["HTTPS_PROXY"]) ||
                !String.IsNullOrWhiteSpace(info.EnvironmentVariables["ALL_PROXY"])) return;
            try {
                Uri url = new Uri("https://chatgpt.com");
                Uri proxy = WebRequest.GetSystemWebProxy().GetProxy(url);
                if (proxy != null && proxy != url && proxy.IsLoopback && proxy.Scheme == "http") {
                    info.EnvironmentVariables["HTTPS_PROXY"] = proxy.GetLeftPart(UriPartial.Authority);
                    if (String.IsNullOrWhiteSpace(info.EnvironmentVariables["HTTP_PROXY"]))
                        info.EnvironmentVariables["HTTP_PROXY"] = info.EnvironmentVariables["HTTPS_PROXY"];
                }
            } catch { /* Keep CLI defaults when Windows has no available proxy. */ }
        }
    }
}
