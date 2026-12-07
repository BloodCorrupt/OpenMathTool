using System.Runtime.InteropServices;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Connection mode passed to IDTExtensibility2.OnConnection.
/// </summary>
[ComVisible(true)]
[Guid("289E9AF1-4973-11D1-AE81-00A0C90F26F4")]
public enum ext_ConnectMode
{
    ext_cm_AfterStartup = 0,
    ext_cm_Startup = 1,
    ext_cm_External = 2,
    ext_cm_CommandLine = 3,
    ext_cm_Solution = 4,
    ext_cm_UISetup = 5
}

/// <summary>
/// Disconnection mode passed to IDTExtensibility2.OnDisconnection.
/// </summary>
[ComVisible(true)]
[Guid("289E9AF2-4973-11D1-AE81-00A0C90F26F4")]
public enum ext_DisconnectMode
{
    ext_dm_HostShutdown = 0,
    ext_dm_UserClosed = 1,
    ext_dm_UISetupComplete = 2,
    ext_dm_SolutionClosed = 3
}

/// <summary>
/// Standard Office/Visual Studio extensibility COM interface (no PIA required).
/// </summary>
[ComImport]
[Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IDTExtensibility2
{
    [DispId(1)]
    void OnConnection(
        [In, MarshalAs(UnmanagedType.IDispatch)] object application,
        [In] ext_ConnectMode connectMode,
        [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst,
        [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    [DispId(2)]
    void OnDisconnection(
        [In] ext_DisconnectMode removeMode,
        [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    [DispId(3)]
    void OnAddInsUpdate(
        [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    [DispId(4)]
    void OnStartupComplete(
        [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    [DispId(5)]
    void OnBeginShutdown(
        [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
}

/// <summary>
/// Office 2007+ RibbonX extensibility COM interface (no Office PIA required).
/// </summary>
[ComImport]
[Guid("000C0396-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IRibbonExtensibility
{
    [DispId(1)]
    [return: MarshalAs(UnmanagedType.BStr)]
    string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonID);
}

/// <summary>
/// Represents a Ribbon control passed to RibbonX callbacks.
/// </summary>
[ComImport]
[Guid("000C0395-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IRibbonControl
{
    [DispId(1)]
    string Id { [return: MarshalAs(UnmanagedType.BStr)] get; }

    [DispId(2)]
    object Context { [return: MarshalAs(UnmanagedType.IDispatch)] get; }

    [DispId(3)]
    string Tag { [return: MarshalAs(UnmanagedType.BStr)] get; }
}
