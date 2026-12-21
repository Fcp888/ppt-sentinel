using Microsoft.Win32;
using System.Linq;
namespace Sentinel {
    internal static class ShellMenu {
        static readonly string[] keys=".pptx .ppsx .pptm .ppsm .ppt .pps Directory".Split(' ')
            .Select(x=>@"Software\Classes\"+(x=="Directory"?x:@"SystemFileAssociations\"+x)+@"\shell\PPTSentinel").ToArray();
        internal static bool IsRegistered() {
            return keys.All(path=>Registry.GetValue(@"HKEY_CURRENT_USER\"+path+@"\command","",null)!=null);
        }
        internal static void Register(string exePath) {
            string quoted="\""+System.IO.Path.GetFullPath(exePath)+"\"";
            foreach(string path in keys)using(var key=Registry.CurrentUser.CreateSubKey(path)) {
                key.SetValue("",Lang.T("用 PPT Sentinel 预检","Inspect with PPT Sentinel"));
                key.SetValue("Icon",quoted+",0");
                using(var command=key.CreateSubKey("command"))command.SetValue("",quoted+" \"%1\"");
            }
        }
        internal static void Unregister() {
            foreach(string path in keys)Registry.CurrentUser.DeleteSubKeyTree(path,false);
        }
    }
}
