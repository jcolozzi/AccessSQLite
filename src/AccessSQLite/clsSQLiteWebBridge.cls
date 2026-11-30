Attribute VB_Name = "clsSQLiteWebBridge"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Compare Database
Option Explicit

' =============================================================================
' clsSQLiteWebBridge
' AccessWebview (WebView2Loader.dll + DispCallFunc) <-> JavaScript JSON bridge
' for AxLite.
'   - Exposes DispatchJson() via chrome.webview.hostObjects.axlite for zero-
'     polling, full UTF-16, unlimited-size async RPC calls from JavaScript.
'   - Pushes VBA -> JS events via ICoreWebView2::PostWebMessageAsString.
'   - Resolves frmWv2Surface dynamically on each call so WebView2 survives
'     Access Subform (OFormChild) recreation on grow/maximize resizes.
' =============================================================================

Private Const DEFAULT_VIRTUAL_HOST As String = "axlite.access.local"
Private Const DEFAULT_ENTRY_FILE As String = "axlite/index.html"

Private m_objHost As clsAxLiteHost
Private m_frmHost As Access.Form
Private m_strSubformName As String
Private m_hostHwnd As LongPtr
Private m_blnReady As Boolean

Public Sub InitBridge( _
    ByVal objHost As clsAxLiteHost, _
    ByVal frmHost As Access.Form, _
    Optional ByVal strSubformControlName As String = "subWebView")

    Set m_objHost = objHost
    Set m_frmHost = frmHost
    m_strSubformName = strSubformControlName
    m_hostHwnd = 0
    m_blnReady = False
End Sub

Public Property Get IsReady() As Boolean
    IsReady = m_blnReady And (Not Me.Pane Is Nothing)
End Property

Public Property Get Pane() As Wv2Pane
    Dim surf As Form_frmWv2Surface
    Dim h As clsWv2Host

    Set surf = GetSurface()
    If Not (surf Is Nothing) Then
        Set Pane = surf.pane
        If Not (Pane Is Nothing) Then Exit Property
    End If

    If m_hostHwnd <> 0 Then
        Set h = GetRegisteredAccessHost(m_hostHwnd)
        If Not (h Is Nothing) Then Set Pane = h.pane
    End If
End Property

' Exposed to JavaScript as: await window.chrome.webview.hostObjects.axlite.Ping("hi")
Public Function Ping(ByVal strEcho As String) As String
    Ping = "AxLite Pong: " & strEcho
End Function

' Exposed to JavaScript as: await window.chrome.webview.hostObjects.axlite.DispatchJson(json)
Public Function DispatchJson(ByVal strEnvelopeJson As String) As String
    If m_objHost Is Nothing Then
        DispatchJson = "{""id"":null,""ok"":false,""error"":{""code"":""HostClosed"",""message"":""AxLite host is closed.""}}"
        Exit Function
    End If
    DispatchJson = m_objHost.DispatchJson(strEnvelopeJson)
End Function

Public Function LoadSpa( _
    ByVal strWebRootFolder As String, _
    Optional ByVal strEntryFile As String = DEFAULT_ENTRY_FILE, _
    Optional ByVal strVirtualHost As String = DEFAULT_VIRTUAL_HOST) As Boolean

    Dim surf As Form_frmWv2Surface
    Dim p As Wv2Pane

    m_blnReady = False
    Set surf = GetSurface()
    If surf Is Nothing Then Exit Function

    m_hostHwnd = GetAccessFormCanvasHwnd(surf)
    If Not surf.InitSpa( _
        virtualHostName:=strVirtualHost, _
        localFolderPath:=strWebRootFolder, _
        entryFile:=strEntryFile, _
        hostObject:=Me, _
        hostObjectName:="axlite", _
        userDataFolder:=GetAxLiteUserDataFolder()) Then
        Exit Function
    End If

    Set p = surf.pane
    If Not (p Is Nothing) Then
        On Error Resume Next
        p.Settings_PutAreDevToolsEnabled True
        On Error GoTo 0
    End If

    surf.ResizeViewport
    m_blnReady = True
    LoadSpa = True
End Function

Public Sub ResizeViewport()
    Dim surf As Form_frmWv2Surface
    Set surf = GetSurface()
    If Not (surf Is Nothing) Then surf.ResizeViewport
End Sub

Public Sub EmitEvent(ByVal strEventName As String, ByVal varData As Variant)
    Dim p As Wv2Pane
    Dim dicMsg As New Scripting.Dictionary

    Set p = Me.Pane
    If p Is Nothing Then Exit Sub

    dicMsg("event") = strEventName
    If IsObject(varData) Then Set dicMsg("data") = varData Else dicMsg("data") = varData

    On Error Resume Next
    p.View_PostWebMessageAsString LibJSON.Serialize(dicMsg)
    On Error GoTo 0
End Sub

Public Function EvalJs(ByVal strScript As String, Optional ByVal sngTimeoutSec As Single = 5!) As String
    Dim p As Wv2Pane
    Set p = Me.Pane
    If p Is Nothing Then Exit Function
    EvalJs = p.EvalSync(strScript, sngTimeoutSec)
End Function

Public Sub OpenDevTools()
    Dim p As Wv2Pane
    Set p = Me.Pane
    If p Is Nothing Then Exit Sub
    On Error Resume Next
    p.Settings_PutAreDevToolsEnabled True
    p.View_OpenDevToolsWindow
    On Error GoTo 0
End Sub

Public Sub Shutdown()
    Dim surf As Form_frmWv2Surface
    m_blnReady = False
    On Error Resume Next
    Set surf = GetSurface()
    If Not (surf Is Nothing) Then surf.ShutdownWebView
    If Not (m_frmHost Is Nothing) Then ShutdownAccessFormWebViews m_frmHost
    Set m_objHost = Nothing
    Set m_frmHost = Nothing
    m_hostHwnd = 0
    On Error GoTo 0
End Sub

Private Function GetSurface() As Form_frmWv2Surface
    If m_frmHost Is Nothing Then Exit Function
    On Error Resume Next
    Set GetSurface = m_frmHost.Controls(m_strSubformName).Form
    On Error GoTo 0
End Function

Private Function GetAxLiteUserDataFolder() As String
    Dim strBase As String
    strBase = Environ$("LOCALAPPDATA")
    If Len(strBase) = 0 Then strBase = Environ$("TEMP")
    GetAxLiteUserDataFolder = strBase & "\AccessSQLite\AxLiteWebView2"
End Function
