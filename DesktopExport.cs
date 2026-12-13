using System;
using System.IO;
using System.Text.RegularExpressions;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace WordAsk {
    // Expose only a create-new copy, never grant shell access to the Desktop.
    internal sealed class DesktopExport {
        internal readonly string Root;
        internal DesktopExport(string root) { Root=Path.GetFullPath(root).TrimEnd('\\'); }
        internal object Spec() {
            return new {
                type="function", name="wordask_save_new", deferLoading=false,
                description="Copy a completed document from the current workspace to a NEW file on this user's Desktop or an existing subfolder. Only for outputs requested by the user. No overwrites. Returns the actual full path.",
                inputSchema=new {
                    type="object",additionalProperties=false,
                    properties=new {
                        source=new {type="string",description="File name directly in the working directory (no folders)."},
                        destination=new {type="string",description="Path relative to the Desktop, including the file name. Use / between directories."}
                    },required=new []{"source","destination"}
                }
            };
        }
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern SafeFileHandle CreateFile(string path,uint access,uint share,IntPtr security,uint mode,uint flags,IntPtr template);
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode,SetLastError=true)]
        static extern uint GetFinalPathNameByHandle(SafeFileHandle f,StringBuilder buf,uint length,uint flags);
        static string Resolved(SafeFileHandle handle) {
            var buf=new StringBuilder(32768);
            uint n=GetFinalPathNameByHandle(handle,buf,(uint)buf.Capacity,0);
            if(n==0 || n>=buf.Capacity) throw new IOException();
            return buf.ToString().TrimEnd('\\');
        }
        static string Folder(string path) {
            using(var h=CreateFile(path,0,7,IntPtr.Zero,3,0x02000000,IntPtr.Zero)) {
                if(h.IsInvalid) throw new IOException();
                return Resolved(h);
            }
        }
        static void Validate(string part) {
            if (String.IsNullOrWhiteSpace(part) || part.StartsWith(".") || part.EndsWith(".") ||
                part.Trim()!=part || part.IndexOfAny(Path.GetInvalidFileNameChars())>=0 ||
                Regex.IsMatch(part,@"[\p{Cf}]|^(con|nul|prn|aux|com\d|lpt\d)(\.|$)",RegexOptions.IgnoreCase))
                throw new InvalidOperationException("请使用普通文件名及桌面相对路径。");
        }
        internal string CopyNew(string cwd,string source,string dest) {
            Validate(source);
            dest=dest.Replace('/','\\');
            if(dest.StartsWith(Root+"\\",StringComparison.OrdinalIgnoreCase)) dest=dest.Substring(Root.Length+1);
            foreach(string part in dest.Split('\\')) Validate(part);
            string ext=Path.GetExtension(source);
            if(!Regex.IsMatch(ext,@"^\.(pdf|docx|xlsx|pptx|txt|md|csv|tsv|png|jpg|jpeg|webp|bmp|gif|tif|tiff|odt|ods|odp|rtf|zip|mp3|mp4|wav)$",RegexOptions.IgnoreCase)
                || !String.Equals(ext,Path.GetExtension(dest),StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("仅允许导出同格式的常用文档、图片、音视频或 ZIP。");
            string target=Path.Combine(Root,dest);
            string parent=Path.GetDirectoryName(target);
            if(!Directory.Exists(parent)) throw new InvalidOperationException("目标子文件夹不存在。");
            string rootPath=Folder(Root);
            string actual=Folder(parent);
            if(!actual.Equals(rootPath,StringComparison.OrdinalIgnoreCase) &&
                !actual.StartsWith(rootPath+"\\",StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("目标超出桌面范围。");
            using(var input=new FileStream(Path.Combine(cwd,source),FileMode.Open,FileAccess.Read,FileShare.Read)) {
                if(!Resolved(input.SafeFileHandle).Equals(Folder(cwd)+"\\"+source,StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("源文件必须直接位于当前工作目录。");
                string stem=Path.GetFileNameWithoutExtension(target);
                for(int i=0;i<1000;i++) {
                    string name=i==0 ? target : Path.Combine(parent,stem+" ("+i+")"+ext);
                    FileStream output;
                    try { output=new FileStream(name,FileMode.CreateNew,FileAccess.Write,FileShare.None); }
                    catch(IOException) { if(File.Exists(name)) continue; throw; }
                    using(output) {
                        if(!Resolved(output.SafeFileHandle).Equals(actual+"\\"+Path.GetFileName(name),StringComparison.OrdinalIgnoreCase))
                            throw new IOException();
                        input.CopyTo(output);
                        output.Flush(true);
                        if(output.Length!=input.Length) throw new IOException();
                    }
                    return name;
                }
            }
            throw new IOException();
        }
    }
}
