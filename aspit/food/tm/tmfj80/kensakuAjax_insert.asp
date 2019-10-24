<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj80/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_insert.asp
'*  機能概要    : 登録(更新)処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.1.28  新規作成 by 田中
'*              : Rev 16.9.12  仕入実績DLの定期出力にてエラーとなるバグ対応 by 高木
'************************************************************************

    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName         = apRequestDataMap.GetStr("strLogName")
    apstrKigyoCode       = apRequestDataMap.GetStr("hidKigyoCode_Layer")
    apstrConnectCode     = apRequestDataMap.GetStr("selectGaibu_Layer")
    apintResultCode      = G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    afMain_Insert()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Call asCreateJSON_MeisaiUpdate()
    Set apRequestDataMap = Nothing
    
Function afMain_Insert()
'************************************************************************
'*  関数名      : Function afMain_Insert()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'*              : Rev 16.9.12  仕入実績DLの定期出力にてエラーとなるバグ対応 by 高木
'************************************************************************
    
    afMain_Insert = False
    
    '--------------------------------------------------------
    ' 設定可否チェック
    '--------------------------------------------------------
    If Not afSettingPropriety_Check() Then
        Exit Function
    End If

    '--------------------------------------------------------
    ' 重複チェック
    '--------------------------------------------------------
    Select Case afValidate_Exist_ForInsert()
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case SQL_DATA_NONE
        'OK
    Case Else
        '重複あり
        apintResultCode = G_CON_RESULT_CODE_DUPLICATE
    End Select
    
    '--------------------------------------------------------
    ' 更新処理
    '--------------------------------------------------------
    If apintResultCode = G_CON_RESULT_CODE_DUPLICATE Then
        asUpdateTable()
        Exit Function
    End If

    '--------------------------------------------------------
    ' 登録処理
    '--------------------------------------------------------
    asInsertTable()    
    
    afMain_Insert = True
    
End Function


Function afSettingPropriety_Check()
'************************************************************************
'*  関数名      : Function afSettingPropriety_Check
'*  機能概要    : 設定可否チェック
'*  引数        : 無し
'*  戻り値      : True:重複なし(OK)、False:何らかの異常時
'*  備考        : 仕入実績DLの定期出力設定でファイル作成区分が「追記」の場合、設定不可
'*  更新履歴    : Rev 16.9.12  新規作成 by 高木
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afSettingPropriety_Check = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " *"
    xSql = xSql & " FROM [M_仕入実績DLﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xSql = xSql & " WHERE EXISTS ( "
    xSql = xSql & "     SELECT * FROM [M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定] WITH(NOLOCK)"
    xSql = xSql & "     WHERE [M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[ファイル作成区分] = 1 "
    xSql = xSql & "     AND [M_仕入実績DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_仕入実績DLﾊﾟﾀｰﾝ定期出力設定].[ﾊﾟﾀｰﾝCD] )"
    xSql = xSql & " AND [M_仕入実績DLﾊﾟﾀｰﾝ].[企業CD] = ?"
    Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)     '企業CD, numeric(8, 0)
    
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afValidate_Exist_ForInsert(kensakuAjax_insert.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        '設定不可
        apintResultCode = P_CON_SETTING_NG
    Case SQL_DATA_NONE
        '設定可
        afSettingPropriety_Check = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afValidate_Exist_ForInsert()
'************************************************************************
'*  関数名      : Function afValidate_Exist_ForInsert
'*  機能概要    : 重複チェック
'*  引数        : 無し
'*  戻り値      : SQL_NG        異常終了
'*              : SQL_DATA_NONE データ無し
'*              : SQL_SUCCESS   データあり
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xlngKigyoCode
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = "SELECT"
    xSql = xSql & " *"
    xSql = xSql & " FROM [M_外部ｻｰﾊﾞｰ連携]"
    xSql = xSql & " WHERE [企業CD] = ?"
    Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)
    
    afValidate_Exist_ForInsert = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_ForInsert(kensakuAjax_insert.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    
End Function


Sub asInsertTable()
'************************************************************************
'*  関数名      : Sub asInsertTable
'*  機能概要    : 実テーブルへの登録
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
	Dim xstrSysDate
    
	'システム日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()

	Set xParameterList = New ParameterList

   	xSql = ""
   	xSql = xSql & "INSERT INTO M_外部ｻｰﾊﾞｰ連携( "
   	xSql = xSql & "					 企業CD "
   	xSql = xSql & "					,接続先CD "
   	xSql = xSql & "					,ユーザID " 
   	xSql = xSql & "					,更新日付) " 
   	xSql = xSql & "VALUES( "
   	xSql = xSql & "					 ? "
	Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)
   	xSql = xSql & "					,? " 
	Call xParameterList.AddNumeric(apstrConnectCode, 8, 0)
   	xSql = xSql & "					,? " 
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
   	xSql = xSql & "					,?) " 
   	Call xParameterList.AddVarchar(xstrSysDate, 19)

	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "asInsertTable(kensakuAjax_insert.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
		    apintResultCode = SQL_NG
		Exit sub
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	Set xParameterList = Nothing    
    
End Sub


Sub asUpdateTable()
'************************************************************************
'*  関数名      : Sub asUpdateTable
'*  機能概要    : 実テーブルの更新
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xstrSysDate
    
	'システム日付取得(yyyy/mm/dd)
    xstrSysDate = cfSetDatetime()

	Set xParameterList = New ParameterList

   	xSql = ""
   	xSql = xSql & "UPDATE M_外部ｻｰﾊﾞｰ連携 SET "
   	xSql = xSql & "  接続先CD = ? "
	Call xParameterList.AddNumeric(apstrConnectCode, 2, 0)
   	xSql = xSql & "	,更新日付 = ? " 
   	Call xParameterList.AddVarchar(xstrSysDate, 19)
    xSql = xSql & "WHERE [M_外部ｻｰﾊﾞｰ連携].[企業CD] = ?"
	Call xParameterList.AddNumeric(apstrKigyoCode, 8, 0)

	If Not(cfExecSql_Param(xSql, xParameterList, xRcdCount, "asUpdateTable(kensakuAjax_insert.asp)", apstrLogName, apblnConst_DebugMode)) Then
		'DBアクセスエラー
		call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,0)
		Set xParameterList = Nothing   
		    apintResultCode = SQL_NG
		Exit Sub
	End If
	
	call csInsLog_Param(P_CON_INS_UPD_DEL,xSql,xParameterList,xRcdCount)
	Set xParameterList = Nothing    
    
End Sub


Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.28 新規作成 by 田中
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録が終了しました。"
        xMessage = MSG_INF001
    Case G_CON_RESULT_CODE_DUPLICATE
        '"更新が終了しました。"
        xMessage = MSG_INF003
    Case P_CON_SETTING_NG
        xMessage = "外部FTP連携では、ファイルの追記処理ができません。<br><br>仕入実績ダウンロードパターン設定<br>ステップ4：定期出力設定<br>ファイル作成区分を　【別ファイル】　にしてくだささい。"
    Case Else
        '"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
        xMessage = MSG_ERR001
    End Select
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "intResultCode"    : <% cwStr(apintResultCode) %>
,"strResultMessage" : "<% Response.Write xMessage %>"
}
<%
End Sub
%>
