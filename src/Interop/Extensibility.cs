using System;
using System.Runtime.InteropServices;

namespace LiveWebPresenter.Interop
{
    // The Office add-in entry interface, declared here instead of referencing Extensibility.dll
    // (which ships only with Visual Studio). IID and layout are identical to the original.

    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3,
        ext_cm_Solution = 4,
        ext_cm_UISetup = 5,
    }

    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1,
        ext_dm_UISetupComplete = 2,
        ext_dm_SolutionClosed = 3,
    }

    // Matches Microsoft's Extensibility.dll and the type library (MSADDNDR.OLB, _IDTExtensibility2).
    // 'custom' MUST be [MarshalAs(SafeArray, VT_VARIANT)] ref Array:
    //  - without the MarshalAs, the CLR failed fatally (0x80131506) when PowerPoint called OnConnection;
    //  - as object[] it fails because PowerPoint passes a 1-based SAFEARRAY (System.Array allows that).
    // Verified in PowerPoint 2021 LTSC x64.
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual), TypeLibType((short)4176)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] ext_ConnectMode connectMode,
                          [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst,
                          [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)]
        void OnDisconnection([In] ext_DisconnectMode removeMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }
}
