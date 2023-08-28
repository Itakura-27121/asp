<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/maintenance_vbs.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgr240/const.asp"-->
<!--#INCLUDE FILE="../tgr240/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tgr240/WorkCreate_funcion_vbs.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : ajax_kick_zaikoTankaBatch.asp
'*  機能概要    : 在庫単価計算共通バッチを実行する。待ち合わせも担う。
'*  備考        : 以下の流れで処理する。
'*              : 【バッチ実行時】
'*              :   ①W_在庫単価計算対象 に登録
'*              :   ②W_バッチ実行経過 に登録
'*              :   ③在庫単価計算共通バッチ を実行
'*              : 【バッチ待ち合わせ時】
'*              :   ①W_バッチ実行経過 の処理ステータスを取得
'*              :   ②処理ステータスを返却
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "START")

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                = apRequestDataMap.GetStr("strLogName")
    apintFcMode                 = apRequestDataMap.GetInt("idSelect_Common_Mode",G_CON_FC_MODE_NORMAL)
    apstrKitenDay               = apRequestDataMap.GetStr("idSelect_Common_KitenDay")
    aplngSelKigyo               = apRequestDataMap.GetLng("idKigyoSelector", 0)
    apintTenpoIndex             = apRequestDataMap.GetInt("idTenpoSelector", 0)
    apintHeaderKey_1            = apRequestDataMap.GetInt("intHeaderKey1", P_CON_HEADER_KEY_TENPO)
    apintHeaderKey_2            = apRequestDataMap.GetInt("intHeaderKey2", P_CON_HEADER_KEY_NONE)
    apintHeaderKey_3            = apRequestDataMap.GetInt("intHeaderKey3", P_CON_HEADER_KEY_NONE)
    apintKikanShiteiKubun       = apRequestDataMap.GetInt("intKikanShiteiKubun", P_CON_KIKANSHITEI_KUBUN_GATSUDO)
    apstrTaishoMonth            = Left(apRequestDataMap.GetStr("idTaishoGatsudo"),7)
    apdatePrevTanaoroshiDate    = apRequestDataMap.GetStr("datePrevTanaoroshiDate")
    apdateThisTanaoroshiDate    = apRequestDataMap.GetStr("dateThisTanaoroshiDate")
    apintNotInputDisplay        = apRequestDataMap.GetInt("intNotInputDisplay", P_CON_NOTINPUT_IGNORE)
    apintOutputFormat           = apRequestDataMap.GetInt("intOutputFormat", P_CON_OUTPUT_FORMAT_YOKO)
    apblnIsKaiPage              = apRequestDataMap.GetBool("blnIsKaiPage")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("strWorkCreateDate", cfSetDatetime())
    apstrExeKickDateTime        = apRequestDataMap.GetStrNullToDefault("strExeKickDateTime", cfSetDatetimeMilliSec())
    apstrSourceId               = apRequestDataMap.GetStr("strSourceId")
    aplngMeisaiSelKigyo         = apRequestDataMap.GetLng("hidMeisaiSelKigyo", P_CON_MEISAI_NO_SELECT)
    apstrSelKeyCD               = apRequestDataMap.GetStrNullToDefault("hidMeisaiSelHeaderKey", CStr(P_CON_MEISAI_NO_SELECT))
    
    
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL


    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    'DB接続
    If cfConnectDatabase Then

        'メイン処理呼び出し
        Call asAjaxMain()
        
        'DB接続解除
        Call cfCloseDatabase
    Else
        'DB接続エラー
        apintResultCode = G_CON_RESULT_CODE_NG
    End If

    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
    Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "END" & vbCrLf)

Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xCount          'W_在庫単価計算対象 登録件数
    
    '・引継パラメータ
    Dim xblnIsKick     'true：バッチ実行、false：待ち合わせ
    
    '--------------------------------------------------------
    ' 初期値
    '--------------------------------------------------------
    xCount = 0

    '--------------------------------------------------------
    ' 引継値取得
    '--------------------------------------------------------
    xblnIsKick         = apRequestDataMap.GetBool("blnIsKick")


    If xblnIsKick Then
        'バッチ実行

        '--------------------------------------------------------
        ' W_在庫単価計算対象 登録
        '--------------------------------------------------------
        If Not afMake_ZaikoTankaWorkData(xCount) Then
            Exit Sub
        End If
        
        Call csMonitorLog("ajax_kick_zaikoTankaBatch.asp", "W_在庫単価計算対象 登録件数 -> " & xCount)

        If xCount > 0  Then
            '--------------------------------------------------------
            ' W_バッチ実行経過 登録
            '--------------------------------------------------------
            If Not afInsertWBatchExecutionProgress() Then
                Exit Sub
            End If
        
            '--------------------------------------------------------
            ' バッチ起動
            '--------------------------------------------------------
            If Not afKickZaikoTankaBatch() Then
                Exit Sub
            End If
        
            apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
    
        End If
    Else
        '待ち合わせ
    
        '--------------------------------------------------------
        ' W_バッチ実行経過 取得
        '--------------------------------------------------------
        If Not afGetShoriStatus() Then
            Exit Sub
        End If

    End If

End Sub


Function afMake_ZaikoTankaWorkData(ByRef rWorkCount)
'************************************************************************
'*  関数名      : Function afMake_ZaikoTankaWorkData
'*  機能概要    : 検索結果を[W_在庫単価計算対象]に登録
'*  引数        : ByRef rWorkCount [W_在庫単価計算対象]登録件数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ★ コピー元：afMake_WorkData
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    
    afMake_ZaikoTankaWorkData = False

    'TODO：後で
    rWorkCount = 1
    
    afMake_ZaikoTankaWorkData = True
    
End Function


Function afDeleteWZaikoTankaCalculateTarget()
'************************************************************************
'*  関数名      : Function afDeleteWZaikoTankaCalculateTarget()
'*  機能概要    : [W_在庫単価計算対象]事前削除処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWZaikoTankaCalculateTarget = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [W_在庫単価計算対象]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWZaikoTankaCalculateTarget(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afDeleteWZaikoTankaCalculateTarget = True

End Function


' TODO : [W_在庫単価計算対象]登録 メインロジック 記述予定地


Function afDeleteWBatchExecutionProgress()
'************************************************************************
'*  関数名      : Function afDeleteWBatchExecutionProgress()
'*  機能概要    : [W_バッチ実行経過]事前削除処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWBatchExecutionProgress = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [W_バッチ実行経過]"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & " AND [AspitID] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWBatchExecutionProgress(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afDeleteWBatchExecutionProgress = True

End Function


Function afInsertWBatchExecutionProgress()
'************************************************************************
'*  関数名      : Function afInsertWBatchExecutionProgress()
'*  機能概要    : [W_バッチ実行経過]登録処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWBatchExecutionProgress = False

    ' ワーク事前削除
    If Not afDeleteWBatchExecutionProgress() Then
        Exit Function
    End If

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [W_バッチ実行経過] ("
    xSql = xSql & "  [作成日時]"
    xSql = xSql & " ,[AspitId]"
    xSql = xSql & " ,[実行ユーザID]"
    xSql = xSql & " ,[ログオン利用者区分]"
    xSql = xSql & " ,[作業ユーザ企業CD]"
    xSql = xSql & " ,[作業ユーザ店舗CD]"
    xSql = xSql & ") VALUES ( "
    xSql = xSql & "   ? "
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID, varchar(60)
    xSql = xSql & " , ? "
    Call xParameterList.AddVarchar(SESSION("LogonId"), 8)       '実行ユーザID, varchar(8)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("ComType"), 1, 0)    'ログオン利用者区分, numeric(1,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_ComCD"), 8, 0)   '作業ユーザ企業CD, numeric(8,0)
    xSql = xSql & " , ? "
    Call xParameterList.AddNumeric(SESSION("WK_BrcCD"), 4, 0)   '作業ユーザ店舗CD, numeric(4,0)
    xSql = xSql & " )"
        
    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWBatchExecutionProgress(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afInsertWBatchExecutionProgress = True

End Function


Function afGetShoriStatus()
'************************************************************************
'*  関数名      : Function afGetShoriStatus()
'*  機能概要    : W_バッチ実行経過の[処理ステータス]を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xlngShoriStatus
    
    afGetShoriStatus = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & "SELECT 処理ステータス "
    xSql = xSql & " FROM [W_バッチ実行経過] WITH(NOLOCK)"
    xSql = xSql & " WHERE [作成日時] = ?"
    xSql = xSql & "   AND [AspitId] = ?"
    Call xParameterList.AddVarchar(apstrExeKickDateTime, 26)    '作成日時, varchar(26)
    Call xParameterList.AddVarchar(SESSION("AspitID"), 60)      'AspitID , varchar(60)
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetShoriStatus(ajax_kick_zaikoTankaBatch.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '[バッチ処理進捗率]よりメッセージの判断を行う
        xlngShoriStatus = CLng(xDBResult.FirstData)
        If xlngShoriStatus < 100 Then
            apintResultCode = P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        ElseIf xlngShoriStatus = 100 Then
            apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShoriStatus = True
    
End Function


Function afKickZaikoTankaBatch()
'************************************************************************
'*  関数名      : Sub afKickZaikoTankaBatch()
'*  機能概要    : 在庫単価計算共通バッチ起動処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xExe        '実行するバッチコマンドのフルパス＋引数
    Dim xWshShell   'WScript.Shellオブジェクト
    
    afKickZaikoTankaBatch = False

    'ZaikoTanka_Batch.exe (作成日時) (AspitId)
    xExe = ""
    xExe = xExe & SERVER_EXEPATH & "\BATCH\ZaikoTanka_Batch\ZaikoTanka_Batch.exe"
    xExe = xExe & " """ & apstrExeKickDateTime & """"
    xExe = xExe & " """ & SESSION("AspitID") & """"
    If agblnDebugMode Then
        Call csWriteDebugLog("afKickZaikoTankaBatch(ajax_kick_zaikoTankaBatch.asp)", "xExe=" & xExe)
    End If
    
On Error Resume Next 'Require For ExecuteBatch : バッチ起動の為に必要
    
    'EXE実行
    Set xWshShell = Server.CreateObject("WScript.Shell")
    xWshShell.Run xExe
    Set xWshShell = Nothing
    If err <> 0 Then
        Call csWriteErrorLog("afKickZaikoTankaBatch(ajax_kick_zaikoTankaBatch.asp)", "バッチ起動エラー:" & err.Description)
        Exit Function
    End If

On Error GoTo 0

    afKickZaikoTankaBatch = True

End Function 


Sub asCreateJSON()
'************************************************************************
'*  関数名      : Sub asCreateJSON()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL , P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT
        xMessage = ""
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"データの取得に失敗しました。<br>再度実行してください。<br>問題が解決しない場合は、お手数ですがアスピットまでお問い合わせください。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"      : <% cwStr(apintResultCode) %>
,"strResultMessage"   : "<% Response.Write xMessage %>"
,"strExeKickDateTime" : "<% cwStr(apstrExeKickDateTime) %>"
}
<%
End Sub
%>