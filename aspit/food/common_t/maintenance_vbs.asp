<!-- Rev 14.10.16 maintenance_vbs.asp -->
<%
'************************************************************************
'*  モジュール名    : メンテナンス機能VBScript
'*  機能概要        : 
'*  備考            : 保守用
'*  更新履歴        : Rev 14.10.16 新規作成・以下の関数を実装 by 吉村
'*                  :     ○モニターログ出力用関数
'*                  :       ・csMonitorLog
'*                  :       ・csSQLMonitorLog
'*                  :       ・cfIsInitializeMonitorLog
'*                  :       ・csOutputTextFileCommon
'************************************************************************



'******
'*----- モニターログ出力用関数
'******
Const G_CON_MONITOR_LOG_MONITOR_TYPE_NONE       = 0 '未判定
Const G_CON_MONITOR_LOG_MONITOR_TYPE_DISABLED   = 1 '出力無し
Const G_CON_MONITOR_LOG_MONITOR_TYPE_ENABLED    = 2 '出力対象
Dim agintMonitorLog_MonitorType    '0:未判定、1:出力無し、2:出力対象
Dim agstrMonitorLog_MonitorLogFilePath
Dim agstrMonitorLog_SQLMonitorLogFilePath
Dim agsinMonitorLog_TimerBackUp
Dim agstrMonitorLog_MonitorPROCID
    agintMonitorLog_MonitorType = G_CON_MONITOR_LOG_MONITOR_TYPE_NONE

Sub csMonitorLog(ByVal vAspFileName, ByVal vPointName)
'************************************************************************
'*  関数名      : Sub csMonitorLog
'*  機能概要    : モニターログ出力
'*  引数        : ByVal vAspFileName   : ASPファイル名(IN)
'*              : ByVal vPointName     : 出力ポイント名(IN)
'*  備考        : 出力内容は以下のイメージです
'*              : [yyyy/MM/dd HH:mm:ss:SSS](Tab)前回からの差分秒数(Tab)プログラムID(Tab)ASPファイル名(Tab)出力ポイント名
'*  更新履歴    : Rev 14.10.16 新規作成 by 吉村
'************************************************************************
Dim xText
Dim xMonitorTime
Dim xDiff
    
On Error Resume Next    '共通部品内のためあらゆるエラーは無視
    
    If Not(cfIsInitializeMonitorLog()) Then
        Exit Sub
    End If
    '出力テキスト構築
    xMonitorTime = Timer
    If xMonitorTime >= agsinMonitorLog_TimerBackUp Then
        xDiff = xMonitorTime - agsinMonitorLog_TimerBackUp
    Else
        xDiff = xMonitorTime - agsinMonitorLog_TimerBackUp + 86400
    End If
    xText = "[" & cfFormatDateTime(Now) & "]" & vbTab & FormatNumber(xDiff, 3, -1, 0, 0) & vbTab & agstrMonitorLog_MonitorPROCID & vbTab & vAspFileName & vbTab & vPointName
    'ファイル出力
    Call csOutputTextFileCommon(agstrMonitorLog_MonitorLogFilePath, xText)
    agsinMonitorLog_TimerBackUp = xMonitorTime
End Sub

Sub csSQLMonitorLog(ByVal vAspFileName, ByVal vPointName, ByVal vSql, ByVal vParameterList)
'************************************************************************
'*  関数名      : Sub csMonitorLog
'*  機能概要    : ＳＱＬモニターログ出力
'*  引数        : ByVal vAspFileName   : ASPファイル名(IN)
'*              : ByVal vPointName     : 出力ポイント名(IN)
'*              : ByVal vSql           : SQL(IN)
'*              : ByVal vParameterList : ParameterListオブジェクト(IN)
'*  備考        : 出力内容は以下のイメージです
'*              : [yyyy/MM/dd HH:mm:ss:SSS] [プログラムID] [ASPファイル名] [出力ポイント名]
'*              : ＳＱＬ（パラメータ展開する）
'*  更新履歴    : Rev 14.10.16 新規作成 by 吉村
'************************************************************************
Dim xText
Dim xSql
Dim xPos
Dim xIdx
    
On Error Resume Next    '共通部品内のためあらゆるエラーは無視
    
    If Not(cfIsInitializeMonitorLog()) Then
        Exit Sub
    End If
    '出力テキスト構築
    xSql = vSql
    If Not(vParameterList Is Nothing) Then
        If vParameterList.Count > 0 Then
            For xIdx = 0 To vParameterList.Count - 1
                xPos = InStr(xSql, "?")
                If xPos = 0 Then
                    Exit For
                End If
                xSql = Left(xSql, xPos - 1) & vParameterList.GetValue(xIdx) & Mid(xSql, xPos + 1)
            Next
        End If
    End If
    xText = vbCrLf & "[" & cfFormatDateTime(Now) & "] [" & agstrMonitorLog_MonitorPROCID & "] [" & vAspFileName & "] [" & vPointName & "]" & vbCrLf
    xText = xText & xSql
    'ファイル出力
    Call csOutputTextFileCommon(agstrMonitorLog_SQLMonitorLogFilePath, xText)
End Sub

Function cfIsInitializeMonitorLog()
'************************************************************************
'*  関数名      : Sub cfIsInitializeMonitorLog
'*  機能概要    : モニターログ初期化処理
'*  引数        : なし
'*  戻り値      : True:モニターログを出力、False:モニターログを出力しない
'*  備考        : 
'*  更新履歴    : Rev 14.10.16 新規作成 by 吉村
'************************************************************************
Dim xErrIngore
Dim xLogonUserId
Dim xUserId
Dim xFolderPath
Dim xobjFSO
    If agintMonitorLog_MonitorType > G_CON_MONITOR_LOG_MONITOR_TYPE_NONE Then
        '初期化済
        If agintMonitorLog_MonitorType = G_CON_MONITOR_LOG_MONITOR_TYPE_ENABLED Then
            cfIsInitializeMonitorLog = True
        Else
            cfIsInitializeMonitorLog = False
        End If
        Exit Function
    End If
    
On Error Resume Next    '共通部品内のためあらゆるエラーは無視
    
    agintMonitorLog_MonitorType = G_CON_MONITOR_LOG_MONITOR_TYPE_DISABLED
    If CStr(Session("ComType")) <> CON_ASPIT Then
        '管理者以外ならば、ユーザIDに依らず出力無し
        cfIsInitializeMonitorLog = False
        Exit Function
    End If
    xLogonUserId = Trim(Session("LogonId"))
    For Each xUserId In MONITOR_USERS
        If xUserId = xLogonUserId Then
            agintMonitorLog_MonitorType = G_CON_MONITOR_LOG_MONITOR_TYPE_ENABLED
            Exit For
        End If
    Next
    If agintMonitorLog_MonitorType = G_CON_MONITOR_LOG_MONITOR_TYPE_DISABLED Then
        '出力無し
        cfIsInitializeMonitorLog = False
        Exit Function
    End If
    'ログファイルパス取得
    xFolderPath = Server.MapPath("/errlog/")
    If Right(strFilePath, 1) = "\" Then
        xFolderPath = xFolderPath & "\monitorlog\"
    Else
        xFolderPath = xFolderPath & "monitorlog\"
    End If
    Set xobjFSO  = Server.CreateObject("Scripting.FileSystemObject")
    If Not(xobjFSO.FolderExists(xFolderPath)) Then
        xobjFSO.CreateFolder(xFolderPath)
    End If
    Set xobjFSO = Nothing
    agstrMonitorLog_MonitorLogFilePath = xFolderPath & Session("LogonID") & ".log"
    agstrMonitorLog_SQLMonitorLogFilePath = xFolderPath & Session("LogonID") & "_sql.log"
    'その他の変数初期化
    agsinMonitorLog_TimerBackUp = Timer
    agstrMonitorLog_MonitorPROCID = SESSION("PROCID")
    xErrIngore = Err
    cfIsInitializeMonitorLog = True
End Function

Sub csOutputTextFileCommon(ByVal vFilePath, ByVal vText)
'************************************************************************
'*  関数名      : Sub csOutputTextFileCommon
'*  機能概要    : ファイル出力
'*  引数        : ByVal vFilePath : ファイルパス(IN)
'*              : ByVal vText     : 出力テキスト(IN)
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.16 新規作成 by 吉村
'************************************************************************
Dim xErrIngore
Dim xobjFSO
Dim xobjTS
    
On Error Resume Next
    Application.Lock
    Set xobjFSO = Server.CreateObject("Scripting.FileSystemObject")
    Set xobjTS = xobjFSO.OpenTextFile(vFilePath, 8, True, 0)
    xobjTS.WriteLine vText
    Application.Unlock
    xobjTS.Close
    Set xobjTS = Nothing
    Set xobjFSO = Nothing
    xErrIngore = Err
End Sub
%>
