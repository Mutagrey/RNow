Attribute VB_Name = "RN_Core_WebViewAbi"
Option Explicit

' Native WebView2 interface identities and ZERO-BASED vtable slots.
' Independently checked against original Microsoft SDK C vtables.
' Base APIs: 1.0.864.35. Download/Core4: 1.0.902.49.
' Windows VBA7 x86/x64. A byte offset equals slot * NV_PTR_BYTES.
' qa/expected_api.json records provenance and complete used signatures.

' ICoreWebView2Environment
Public Const WV_IID_ENV As String = "{b96d755e-0319-4e92-a296-23436f46a1fc}"
Public Const WV_ENV_CREATE_CONTROLLER As Long = 3
Public Const WV_ENV_GET_BROWSER_VERSION As Long = 5
' ICoreWebView2Controller
Public Const WV_IID_CONTROLLER As String = "{4d00c0d1-9434-4eb6-8078-8697a560334f}"
Public Const WV_CONTROLLER_GET_IS_VISIBLE As Long = 3
Public Const WV_CONTROLLER_PUT_IS_VISIBLE As Long = 4
Public Const WV_CONTROLLER_GET_BOUNDS As Long = 5
Public Const WV_CONTROLLER_PUT_BOUNDS As Long = 6
Public Const WV_CONTROLLER_MOVE_FOCUS As Long = 12
Public Const WV_CONTROLLER_NOTIFY_PARENT_POSITION As Long = 23
Public Const WV_CONTROLLER_CLOSE As Long = 24
Public Const WV_CONTROLLER_GET_CORE As Long = 25
' ICoreWebView2
Public Const WV_IID_CORE As String = "{76eceacb-0462-4d94-ac83-423a6793775e}"
Public Const WV_CORE_GET_SETTINGS As Long = 3
Public Const WV_CORE_GET_SOURCE As Long = 4
Public Const WV_CORE_NAVIGATE As Long = 5
Public Const WV_CORE_ADD_NAV_START As Long = 7
Public Const WV_CORE_REMOVE_NAV_START As Long = 8
Public Const WV_CORE_ADD_FRAME_NAV_START As Long = 17
Public Const WV_CORE_REMOVE_FRAME_NAV_START As Long = 18
Public Const WV_CORE_ADD_NAV_COMPLETE As Long = 15
Public Const WV_CORE_REMOVE_NAV_COMPLETE As Long = 16
Public Const WV_CORE_ADD_PERMISSION As Long = 23
Public Const WV_CORE_REMOVE_PERMISSION As Long = 24
Public Const WV_CORE_ADD_PROCESS_FAILED As Long = 25
Public Const WV_CORE_REMOVE_PROCESS_FAILED As Long = 26
Public Const WV_CORE_POST_JSON As Long = 32
Public Const WV_CORE_POST_STRING As Long = 33
Public Const WV_CORE_ADD_WEB_MESSAGE As Long = 34
Public Const WV_CORE_REMOVE_WEB_MESSAGE As Long = 35
Public Const WV_CORE_STOP As Long = 43
Public Const WV_CORE_ADD_NEW_WINDOW As Long = 44
Public Const WV_CORE_REMOVE_NEW_WINDOW As Long = 45
Public Const WV_CORE_ADD_WINDOW_CLOSE As Long = 59
Public Const WV_CORE_REMOVE_WINDOW_CLOSE As Long = 60
' ICoreWebView2_3
Public Const WV_IID_CORE3 As String = "{a0d6df20-3b92-416d-aa0c-437a9c727857}"
Public Const WV_CORE3_SET_FOLDER_MAPPING As Long = 71
Public Const WV_CORE3_CLEAR_FOLDER_MAPPING As Long = 72
' ICoreWebView2_4
Public Const WV_IID_CORE4 As String = "{20d02d59-6df2-42dc-bd06-f98a694b1302}"
Public Const WV_CORE4_ADD_DOWNLOAD As Long = 75
Public Const WV_CORE4_REMOVE_DOWNLOAD As Long = 76
' ICoreWebView2Settings
Public Const WV_IID_SETTINGS As String = "{e562e4f0-d7fa-43ac-8d71-c05150499f00}"
Public Const WV_SETTINGS_PUT_SCRIPT_ENABLED As Long = 4
Public Const WV_SETTINGS_PUT_WEB_MESSAGE_ENABLED As Long = 6
Public Const WV_SETTINGS_PUT_DEFAULT_DIALOGS As Long = 8
Public Const WV_SETTINGS_PUT_STATUS_BAR As Long = 10
Public Const WV_SETTINGS_PUT_DEVTOOLS As Long = 12
Public Const WV_SETTINGS_PUT_CONTEXT_MENUS As Long = 14
Public Const WV_SETTINGS_PUT_HOST_OBJECTS As Long = 16
Public Const WV_SETTINGS_PUT_ZOOM_CONTROL As Long = 18
Public Const WV_SETTINGS_PUT_ERROR_PAGE As Long = 20
' ICoreWebView2NavigationStartingEventArgs
Public Const WV_IID_NAV_START_ARGS As String = "{5b495469-e119-438a-9b18-7604f25f2e49}"
Public Const WV_NAV_START_ARGS_GET_URI As Long = 3
Public Const WV_NAV_START_ARGS_PUT_CANCEL As Long = 8
' ICoreWebView2WebMessageReceivedEventArgs
Public Const WV_IID_WEB_MESSAGE_ARGS As String = "{0f99a40c-e962-4207-9e92-e3d542eff849}"
Public Const WV_WEB_MESSAGE_ARGS_GET_SOURCE As Long = 3
Public Const WV_WEB_MESSAGE_ARGS_GET_JSON As Long = 4
Public Const WV_WEB_MESSAGE_ARGS_GET_STRING As Long = 5
' ICoreWebView2NewWindowRequestedEventArgs
Public Const WV_IID_NEW_WINDOW_ARGS As String = "{34acb11c-fc37-4418-9132-f9c21d1eafb9}"
Public Const WV_NEW_WINDOW_ARGS_GET_URI As Long = 3
Public Const WV_NEW_WINDOW_ARGS_PUT_HANDLED As Long = 6
' ICoreWebView2PermissionRequestedEventArgs
Public Const WV_IID_PERMISSION_ARGS As String = "{973ae2ef-ff18-4894-8fb2-3c758f046810}"
Public Const WV_PERMISSION_ARGS_GET_URI As Long = 3
Public Const WV_PERMISSION_ARGS_PUT_STATE As Long = 7
' ICoreWebView2NavigationCompletedEventArgs
Public Const WV_IID_NAV_COMPLETE_ARGS As String = "{30d68b7d-20d9-4752-a9ca-ec8448fbb5c1}"
Public Const WV_NAV_COMPLETE_ARGS_GET_SUCCESS As Long = 3
Public Const WV_NAV_COMPLETE_ARGS_GET_ERROR_STATUS As Long = 4
' ICoreWebView2DownloadStartingEventArgs
Public Const WV_IID_DOWNLOAD_ARGS As String = "{e99bbe21-43e9-4544-a732-282764eafa60}"
Public Const WV_DOWNLOAD_ARGS_PUT_CANCEL As Long = 5
Public Const WV_DOWNLOAD_ARGS_PUT_HANDLED As Long = 9
' ICoreWebView2ProcessFailedEventArgs
Public Const WV_IID_PROCESS_FAILED_ARGS As String = "{8155a9a4-1474-4a86-8cae-151b0fa6b8ca}"
Public Const WV_PROCESS_FAILED_ARGS_GET_KIND As Long = 3
' ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler
Public Const WV_IID_HANDLER_ENV As String = "{4e8a3389-c9d8-4bd2-b6b5-124fee6cc14d}"
' ICoreWebView2CreateCoreWebView2ControllerCompletedHandler
Public Const WV_IID_HANDLER_CONTROLLER As String = "{6c4819f3-c9b7-4260-8127-c9f5bde7f68c}"
' ICoreWebView2WebMessageReceivedEventHandler
Public Const WV_IID_HANDLER_WEB_MESSAGE As String = "{57213f19-00e6-49fa-8e07-898ea01ecbd2}"
' ICoreWebView2NavigationStartingEventHandler
Public Const WV_IID_HANDLER_NAV_START As String = "{9adbe429-f36d-432b-9ddc-f8881fbd76e3}"
' ICoreWebView2NavigationCompletedEventHandler
Public Const WV_IID_HANDLER_NAV_COMPLETE As String = "{d33a35bf-1c49-4f98-93ab-006e0533fe1c}"
' ICoreWebView2NewWindowRequestedEventHandler
Public Const WV_IID_HANDLER_NEW_WINDOW As String = "{d4c185fe-c81c-4989-97af-2d3fa7ab5651}"
' ICoreWebView2PermissionRequestedEventHandler
Public Const WV_IID_HANDLER_PERMISSION As String = "{15e1c6a3-c72a-4df3-91d7-d097fbec6bfd}"
' ICoreWebView2ProcessFailedEventHandler
Public Const WV_IID_HANDLER_PROCESS_FAILED As String = "{79e0aea4-990b-42d9-aa1d-0fcc2e5bc7f1}"
' ICoreWebView2DownloadStartingEventHandler
Public Const WV_IID_HANDLER_DOWNLOAD As String = "{efedc989-c396-41ca-83f7-07f845a55724}"
' ICoreWebView2WindowCloseRequestedEventHandler
Public Const WV_IID_HANDLER_WINDOW_CLOSE As String = "{5c19e9e0-092f-486b-affa-ca8231913039}"
' enum
Public Const WV_PERMISSION_DENY As Long = 2
Public Const WV_RESOURCE_ACCESS_DENY As Long = 0
Public Const WV_MOVE_FOCUS_PROGRAMMATIC As Long = 0
' ICoreWebView2
Public Const WV_IUNKNOWN_QUERY_INTERFACE As Long = 0
Public Const WV_IUNKNOWN_ADD_REF As Long = 1
Public Const WV_IUNKNOWN_RELEASE As Long = 2
' ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler
Public Const WV_CALLBACK_INVOKE As Long = 3
' literal
Public Const WV_IID_IUNKNOWN As String = "{00000000-0000-0000-c000-000000000046}"

Public Const WV_NAV_START_ARGS_GET_ID As Long = 9

Public Const WV_NAV_COMPLETE_ARGS_GET_ID As Long = 5

Public Const WV_CORE_RESOURCE_FILTER As Long = 57
Public Const WV_CORE_ADD_RESOURCE As Long = 55
Public Const WV_CORE_REMOVE_RESOURCE As Long = 56
Public Const WV_CORE_EXECUTE_SCRIPT As Long = 29
Public Const WV_ENV_CREATE_RESPONSE As Long = 4
Public Const WV_RESOURCE_GET_REQUEST As Long = 3
Public Const WV_RESOURCE_PUT_RESPONSE As Long = 5
Public Const WV_REQUEST_GET_URI As Long = 3
Public Const WV_REQUEST_GET_METHOD As Long = 5
Public Const WV_REQUEST_GET_CONTENT As Long = 7
Public Const WV_IID_HANDLER_RESOURCE As String = "{ab00b74c-15f1-4646-80e8-e76341d25d71}"
Public Const WV_IID_HANDLER_SCRIPT As String = "{49511172-cc67-4bca-9923-137112f4c4cc}"
