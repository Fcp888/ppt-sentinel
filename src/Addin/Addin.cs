using System;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using System.Runtime.InteropServices;
[assembly:AssemblyVersion("0.6.0.0")]
[assembly:ComVisible(false)]
namespace Sentinel {
    [ComImport,Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2 {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object app,int mode,[MarshalAs(UnmanagedType.IDispatch)] object addin,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int mode,[In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In,MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    }
    [ComImport,Guid("000C0396-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility {
        [DispId(1)] string GetCustomUI(string id);
    }
    [ComVisible(true),Guid("084C6E2A-85E0-45D0-A85D-F64015C44699"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICallbacks {
        [DispId(10)] void OnCheck(object ribbonControl);
    }
    [ComVisible(true),Guid("DBC766F0-EAC3-4804-9506-904B1903D70B"),ProgId("PPTSentinel.Addin"),
     ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(ICallbacks))]
    public sealed class Addin : ICallbacks, IDTExtensibility2, IRibbonExtensibility {
        object host;
        public void OnConnection(object app,int mode,object addin,ref Array custom) {host=app;}
        public void OnDisconnection(int mode,ref Array custom) {host=null;}
        public void OnAddInsUpdate(ref Array custom) {}
        public void OnStartupComplete(ref Array custom) {}
        public void OnBeginShutdown(ref Array custom) {host=null;}
        public string GetCustomUI(string id) {
            return "<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'><ribbon><tabs><tab idMso='TabHome'><group id='SentinelGroup' label='Sentinel'><button id='SentinelCheck' label='PPT Sentinel' imageMso='FilePrintPreview' size='large' onAction='OnCheck'/></group></tab></tabs></ribbon></customUI>";
        }
        public void OnCheck(object ribbonControl) {
            try {
                dynamic deck=((dynamic)host).ActivePresentation;
                if(deck==null || String.IsNullOrEmpty((string)deck.Path) || (int)deck.Saved==0 || !File.Exists((string)deck.FullName)) {
                    MessageBox.Show("请先保存到本机 (Ctrl+S) / Save locally first (Ctrl+S).","PPT Sentinel");return;
                }
                string dir=Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                string exe=Path.Combine(dir,"PPT Sentinel.exe");
                if(!File.Exists(exe))exe=Path.GetFullPath(Path.Combine(dir,"..","PPT Sentinel.exe"));
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(exe,"\""+(string)deck.FullName+"\""){UseShellExecute=false});
            } catch(Exception e) {MessageBox.Show(e.Message,"PPT Sentinel");}
        }
    }
}
