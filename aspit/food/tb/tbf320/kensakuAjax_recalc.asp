<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf320/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_recalc.asp
'*  機能概要    : 再計算処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim aplngReCalcMode '再計算モード
    Dim aplngID         'ID
    Dim aplngStatus     '処理ステータス
    Dim aplngPhase      '0:再計算処理、1:処理ステータスチェックのみ

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngFcMode                 = apRequestDataMap.GetLng("hidFcMode", G_CON_FC_MODE_NORMAL)
    aplngPhase                  = apRequestDataMap.GetLng("lngPhase",0)
    aplngID                     = apRequestDataMap.GetLng("lngID",0)
    apstrWorkCreateDate         = apRequestDataMap.GetStr("strWorkCreateDate")
    aplngReCalcMode             = apRequestDataMap.GetLng("lngReCalcMode",0)
    apstrGatsudo                = apRequestDataMap.GetStr("hidGatsudo")
    aplngKessanDay              = apRequestDataMap.GetLng("hidShimebi",0)
    aplngGatsudoFlg             = apRequestDataMap.GetLng("hidGatsudoFlg",0)
    aplngSelKigyoCd             = apRequestDataMap.GetLng("hidKigyoCd",0)
    aplngStatus                 = P_CON_STATUS_PROCESSED
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL    
    
    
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
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  関数名      : Sub asAjaxMain()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

    'トランザクション前処理
    If Not afPreTransLogic() Then
        Exit Sub
    End If
    
    'トランザクション主処理 ※トランザクション範囲は仕様に合わせて実装を調整すること
    objConn.BeginTrans
    If afMainTransLogic() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
        Exit Sub
    End If
    
    'トランザクション後処理
    If Not afPostTransLogic() Then
        Exit Sub
    End If

    '処理ステータスチェック
    If Not afCheckStatus() Then
        Exit Sub
    End If
    
End Sub

Function afPreTransLogic()
'************************************************************************
'*  関数名      : Function afPreTransLogic()
'*  機能概要    : トランザクション前処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    afPreTransLogic = False
    
    '--------------------------------------------------------
    ' 画面の内容をワークテーブルに反映
    '--------------------------------------------------------
    If Not afUpdateWork_Input() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 処理対象存在チェック
    '--------------------------------------------------------
    If Not afCheckExistReCalcData() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 再計算の同時実行チェック
    '--------------------------------------------------------
    If Not afCheckMultiExecute() Then
        Exit Function
    End If


    Select Case aplngReCalcMode
    Case P_CON_MODE_RECALC_JINKENHI
        Call csCollectOperationLog("人件費のみ再計算")
    Case P_CON_MODE_RECALC_KOUTSUHI
        Call csCollectOperationLog("交通費のみ再計算")
    Case P_CON_MODE_RECALC_ALL
        Call csCollectOperationLog("全て再計算")
    End Select
    
    afPreTransLogic = True
    
End Function

Function afMainTransLogic()
'************************************************************************
'*  関数名      : Function afMainTransLogic()
'*  機能概要    : トランザクション主処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    afMainTransLogic = False
    
    '--------------------------------------------------------
    ' 『L_違算人件費再計算』の登録
    '--------------------------------------------------------
    If Not afInsertReCalc() Then
        Exit Function
    End If
    
    '--------------------------------------------------------
    ' ID取得
    '--------------------------------------------------------
    If Not afGetCurrentId() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 『L_違算人件費再計算_社員』の登録
    '--------------------------------------------------------
    If Not afInsertReCalc_Staff() Then
        Exit Function
    End If
    
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    afMainTransLogic = True
    
End Function

Function afPostTransLogic()
'************************************************************************
'*  関数名      : Function afPostTransLogic()
'*  機能概要    : トランザクション後処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    afPostTransLogic = False
    
    'バッチ処理を起動
    If Not afExecuteBatch() Then
        Exit Function
    End If 

    afPostTransLogic = True
    
End Function


Function afCheckExistReCalcData()
'************************************************************************
'*  関数名      : Function afCheckExistReCalcData
'*  機能概要    : 再計算処理対象存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xParameterList 
    Dim xResultCode

    afCheckExistReCalcData = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [社員CD]"
    xSql = xSql & " FROM [WTB_違算人件費再計算対象]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND [選択フラグ] = 1"

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, apMeisaiCnt, apMeisaiTbl, "afCheckExistReCalcData(kensakuAjax_recalc.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG 
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afCheckExistReCalcData = True
    
End Function

Function afCheckMultiExecute()
'************************************************************************
'*  関数名      : Function afCheckMultiExecute
'*  機能概要    : 再計算の同時実行チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************    
    Dim xSql
    Dim xResultCode
    Dim xTemp
    Dim xParameterList
    Dim xIdx

    afCheckMultiExecute = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & " [社員CD]"
    xSql = xSql & " FROM [WTB_違算人件費再計算対象]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " AND [選択フラグ] = 1"
    xSql = xSql & " AND EXISTS ("
    xSql = xSql & " SELECT"
    xSql = xSql & " *"
    xSql = xSql & " FROM [L_違算人件費再計算]"
    xSql = xSql & " LEFT JOIN [L_違算人件費再計算_社員]"
    xSql = xSql & " ON [L_違算人件費再計算].[ID] = [L_違算人件費再計算_社員].[ID]"
    xSql = xSql & " WHERE [L_違算人件費再計算].[対象企業CD] = ?"
    If aplngFcMode = G_CON_FC_MODE_NORMAL Then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) 'ﾛｸﾞｵﾝ企業CD
    Else
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0) '対象企業CD
    End If
    xSql = xSql & " AND [L_違算人件費再計算_社員].[対象社員CD] IN ("
    For xIdx = 0 To apMeisaiCnt - 1
        If xIdx > 0 Then
            xSql = xSql & ","
        End If
        xSql = xSql & "?"
        Call xParameterList.AddNumeric(apMeisaiTbl(0 ,xIdx), 8, 0) '対象社員CD
    Next
    xSql = xSql & ")"
    xSql = xSql & " AND [L_違算人件費再計算].[対象月度] = ?"
    Call xParameterList.AddVarchar(apstrGatsudo, 7) '対象月度
    xSql = xSql & " AND [社員別処理ｽﾃｰﾀｽ] = 0"
    xSql = xSql & " AND CONVERT(DATETIME,[開始日時]) >= CONVERT(DATETIME,?)"
    Call xParameterList.AddVarchar(CStr(DateAdd("h", -1, apstrWorkCreateDate)), 19) '作成日時の一時間前
    xSql = xSql & " )"


    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afCheckMultiExecute(kensakuAjax_recalc.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngStatus = P_CON_RESULT_MULTI_EXECUTE
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE

    Case Else
        'SQL_NG
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing

    afCheckMultiExecute = True

End Function


Function afInsertReCalc()
'************************************************************************
'*  関数名      : Function afInsertReCalc
'*  機能概要    : 『L_違算人件費再計算』登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xResultCode
    Dim xTempCnt

    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrGatsudoFrom, apstrGatsudoTo) 

    afInsertReCalc = False
    
    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " INSERT INTO [L_違算人件費再計算] ("
    xSql = xSql & "  [実行ﾕｰｻﾞ企業CD]"
    xSql = xSql & " ,[実行ﾕｰｻﾞ店舗CD]"
    xSql = xSql & " ,[実行ﾕｰｻﾞID]"
    xSql = xSql & " ,[対象月度]"
    xSql = xSql & " ,[対象期間_開始]"
    xSql = xSql & " ,[対象期間_終了]"
    xSql = xSql & " ,[対象企業CD]"
    xSql = xSql & " ,[再計算実行対象]"
    xSql = xSql & " ,[SESSIONID]"
    xSql = xSql & ")"
    xSql = xSql & " SELECT "
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) '実行企業CD
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)  '実行店舗CD
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrLogonUserId, 8) '実行ﾕｰｻﾞID
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrGatsudo, 7) '対象月度
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrGatsudoFrom, 10) '対象期間_開始
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrGatsudoTo, 10) '対象期間_終了
    xSql = xSql & ",?"
    If aplngFcMode = G_CON_FC_MODE_NORMAL Then
        Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0) 'ﾛｸﾞｵﾝ企業CD
    Else
        Call xParameterList.AddNumeric(aplngSelKigyoCd, 8, 0) '対象企業CD
    End If
    xSql = xSql & ",?"
    Call xParameterList.AddNumeric(aplngReCalcMode, 3, 0) '再計算実行対象
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)

    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertReCalc(kensakuAjax_recalc.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afInsertReCalc = True
    Case Else
        'SQL_NG
        afInsertReCalc = False
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function


Function afGetCurrentId()
'************************************************************************
'*  関数名      : Function afGetCurrentId
'*  機能概要    : 『L_違算人件費再計算』の登録ID取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xTemp
    Dim xParameterList 
    Dim xResultCode

    afGetCurrentId = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & ";SELECT @@IDENTITY"

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afGetCurrentId(kensakuAjax_recalc.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aplngID = CLng(xTemp)
        afGetCurrentId = True
    Case Else
        'SQL_NG & SQL_DATA_NONE
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)

        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afInsertReCalc_Staff()
'************************************************************************
'*  関数名      : Function afInsertReCalc
'*  機能概要    : 『L_違算人件費再計算_社員』登録処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xParameterList
    Dim xTempCnt

    afInsertReCalc_Staff = False

    Set xParameterList = New ParameterList
    xSql = ""
    xSql = xSql & " INSERT INTO [L_違算人件費再計算_社員] ("
    xSql = xSql & " [ID]"
    xSql = xSql & ",[対象社員CD]"
    xSql = xSql & ",[対象社員区分]"
    xSql = xSql & ",[対象店舗CD]"
    xSql = xSql & ",[対象部署CD]"
    xSql = xSql & ")"
    xSql = xSql & " SELECT"
    xSql = xSql & " ?"
    Call xParameterList.AddNumeric(aplngID, 32, 0)   'ID, numeric(32,0)
    xSql = xSql & ",[社員CD]"
    xSql = xSql & ",[社員区分]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[部署CD]"
    xSql = xSql & " FROM [WTB_違算人件費再計算対象]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [サーバー名] = ?"
    xSql = xSql & " AND [選択フラグ] = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)

    'INSERT実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xTempCnt, "afInsertReCalc_Staff(kensakuAjax_recalc.asp)", agstrLogName, agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afInsertReCalc_Staff = True
    Case Else
        'SQL_NG
        afInsertReCalc_Staff = False
        aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
    End Select

    Set xParameterList = Nothing

End Function

Function afExecuteBatch()
'************************************************************************
'*  関数名      : Function afExecuteBatch()
'*  機能概要    : バッチ起動処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
	Dim xExe
	Dim xWshShell

On Error Resume Next

    afExecuteBatch = False
	' バッチ処理EXEを実行
	xExe = ""
	xExe = xExe & SERVER_EXEPATH & "\BATCH\TBP320\TBP320.exe"
	xExe = xExe & " """ & "1" & """"
	xExe = xExe & " """ & aplngID & """"


	'EXE実行
	Set xWshShell = Server.CreateObject("WScript.Shell")
	xWshShell.Run xExe
	Set xWshShell = Nothing
	If err <> 0 Then
		aplngResultCode = G_CON_RESULT_CODE_NG
        Call csOutputLogTxt(err.number, "afExecuteBatch(kensakuAjax_recalc.asp):" & err.Description, "Error", Session("PROCID"))
		Exit Function
	End If

    afExecuteBatch = True 
End Function

Function afCheckStatus() 
'************************************************************************
'*  関数名      : Function afCheckStatus()
'*  機能概要    : 処理ステータスチェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xIdx
    Dim xResultCode
    Dim xParameterList
    Dim xTemp
    Dim objBASP
    
    afCheckStatus = False

    Set objBASP = Server.CreateObject("BASP21")

    Set xParameterList = New ParameterList
    For xIdx = 1 To 15
        xSql = ""
        xSql = xSql & " SELECT [処理ｽﾃｰﾀｽ]"
        xSql = xSql & " FROM [L_違算人件費再計算]"
        xSql = xSql & " WHERE [ID] = ?"
        Call xParameterList.AddNumeric(aplngID, 32, 0)   'ID, numeric(32,0)
        xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, xTemp, "afCheckStatus(kensakuAjax_recalc.asp)", agstrLogName, agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            aplngStatus = CLng(xTemp)
            Select Case aplngStatus
            Case P_CON_STATUS_SHOIRI_NONE '未処理
                
            Case Else
                afCheckStatus = True
                Set objBASP = Nothing
                Exit Function
            End Select
        Case Else
            'SQL_NG & SQL_DATA_NONE
            aplngResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
            Set objBASP = Nothing
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
        objBASP.Sleep 1
    Next
    aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
    Set objBASP = Nothing
    Set xParameterList = Nothing

End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    Dim xMessage
    Select Case aplngResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        Select Case aplngStatus
        Case P_CON_STATUS_PROCESSED '処理中
            xMessage = "再計算処理を開始しました。<br>" & _
                       "再計算処理の結果詳細(処理の状況を含む)は「実行履歴」から確認してください。"
        Case P_CON_STATUS_SHORI_END '正常終了
            xMessage = "再計算処理が終了しました。<br>" & _
                       "再計算処理の結果詳細(処理の状況を含む)は「実行履歴」から確認してください。"
        Case P_CON_STATUS_DATA_NONE '処理対象なし
            xMessage = "処理対象がありませんでした。"
        Case P_CON_STATUS_DATA_ERROR 'エラーデータあり
            xMessage = "再計算処理に失敗した従業員がいます。<br>" & _
                       "詳細は「実行履歴」から確認してください。" & _
                       "再処理は時間をおいて行ってください。"
        Case P_CON_STATUS_SHORI_ERROR '異常終了
            xMessage = MSG_ERR057
        Case P_CON_RESULT_MULTI_EXECUTE '同時実行エラー
            xMessage = "現在、再計算中の従業員が選択されています。<br>" & _
                       "時間をおいてから再計算を行ってください。"
        End Select
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"サーバーエラーです。"
        xMessage = MSG_ERR057
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% = xMessage %>"
,"lngStatus"        : <% cwStr(aplngStatus) %>
,"lngID"            : <% cwStr(aplngID) %>
}
<%
End Sub
%>
