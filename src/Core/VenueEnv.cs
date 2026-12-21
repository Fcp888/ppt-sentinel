#if CROSS_PLATFORM
namespace Sentinel {
    internal static class VenueEnv {
        internal static string Status(bool media) {
            return Lang.T("显示器与音量检查需在 Windows 桌面版运行。","Display and volume check runs on Windows desktop");
        }
    }
}
#else
using System;
using System.Runtime.InteropServices;
namespace Sentinel {
    internal static class VenueEnv {
        [ComImport,Guid("A95664D2-9614-4F35-A746-DE8DB63617E6"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface Enumerator { void Skip(); void Default(int flow,int role,out Device device); }
        [ComImport,Guid("D666063F-1587-4E43-81F1-B948E807363F"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface Device { void Activate(ref Guid iid,int context,IntPtr parameters,[MarshalAs(UnmanagedType.IUnknown)]out object endpoint); }
        [ComImport,Guid("5CDF2C82-841E-4546-9722-0CF74078229A"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface Volume {
            void Register();void Unregister();void Channels();void SetDb();void SetScalar();void GetDb();
            void Scalar(out float value);void SetChannel();void SetChannelScalar();void GetChannel();void GetChannelScalar();void SetMute();
            void Muted([MarshalAs(UnmanagedType.Bool)]out bool mute);
        }
        public static string Status(bool media){
            string msg="显示器状态未知";
            try{
                int n=System.Windows.Forms.Screen.AllScreens.Length;
                msg=n+" 个显示区域 · "+(n>1?"确认演讲者视图未投向观众":"请核对投影或复制模式");
                if(media){
                    Enumerator e=null;Device dev=null;object endpoint=null;
                    try{
                        e=(Enumerator)Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid("BCDE0395-E52F-467C-8E3D-C4579291692E")));
                        e.Default(0,1,out dev);
                        var id=typeof(Volume).GUID;dev.Activate(ref id,23,IntPtr.Zero,out endpoint);
                        float level;bool mute;((Volume)endpoint).Muted(out mute);((Volume)endpoint).Scalar(out level);
                        msg+=mute||level<.05?" · 本机 Windows 系统声音当前已静音或低于 5%":" · 系统音量 "+level.ToString("P0");
                    }finally{
                        if(endpoint!=null&&Marshal.IsComObject(endpoint))try{Marshal.FinalReleaseComObject(endpoint);}catch{}
                        if(dev!=null&&Marshal.IsComObject(dev))try{Marshal.FinalReleaseComObject(dev);}catch{}
                        if(e!=null&&Marshal.IsComObject(e))try{Marshal.FinalReleaseComObject(e);}catch{}
                    }
                }
            }catch{msg+=" · 音量需手动确认";}
            return msg;
        }
    }
}

#endif
