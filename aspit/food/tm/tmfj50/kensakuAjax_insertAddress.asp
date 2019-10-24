<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_insertAddress.asp
'*  機能概要    : 登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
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
    apstrLogName				= apRequestDataMap.GetStr("strLogName")
    apstrMailAddress			= apRequestDataMap.GetStr("strMailAddress_Insert")
	apstrJushinConfigName		= apRequestDataMap.GetStr("strJushinConfigName_Insert")
	aplngMailAddressID			= apRequestDataMap.GetLng("lngMailAddressId_Insert",0)
	apblnSendMailFlg			= (apRequestDataMap.GetInt("chkSendMail",0) = 1)
	apstrWorkCreateDate			= cfFormatDateTime(Now)
	apintMailAddressUpdateKbn	= apRequestDataMap.GetInt("intMailAddressUpdateKbn",0)
    apintResultCode				= G_CON_RESULT_CODE_SUCCESSFUL
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    objConn.BeginTrans
    If afMain_Insert() Then
        objConn.CommitTrans
    Else
        objConn.RollbackTrans
    End If
    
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
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    
    afMain_Insert = False
    
	If apintMailAddressUpdateKbn = P_CON_KBN_MASTER_INSERT Or apintMailAddressUpdateKbn = P_CON_KBN_MASTER_UPDATE Then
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
			afMain_Insert = True
			Exit Function
		End Select        
	End If
    '--------------------------------------------------------
    ' 実テーブルへの登録
    '--------------------------------------------------------
    Select Case apintMailAddressUpdateKbn
    Case P_CON_KBN_MASTER_INSERT	
		'新規登録
	    If Not afInsertMailAddress() Then
			Exit Function
		End If

	Case P_CON_KBN_MASTER_UPDATE
		'修正
	    If Not afUpdateMailAddress() Then
			Exit Function
		End If
	Case P_CON_KBN_MASTER_COPY
		'複写登録
	    If Not afDeleteMailAddressConfig() Then
			Exit Function
		End If
	    If Not afInsertMailAddress() Then
			Exit Function
		End If
		If Not afInsertMailConfig() Then
			Exit Function
		End If
	Case P_CON_KBN_MASTER_DELETE
		'削除
	    If Not afDeleteMailAddress(aplngMailAddressID) Then
			Exit Function
		End If
	End Select	    
	
	If apintMailAddressUpdateKbn <> P_CON_KBN_MASTER_DELETE And apblnSendMailFlg Then
		'L_ﾒｰﾙF登録
		If Not afInsertLMail() Then
			Exit Function
		End If
	End If
    afMain_Insert = True
    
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
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
	'重複チェック
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理] WITH(NOLOCK)"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽ] = ?"
	Call xParameterList.AddVarchar(apstrMailAddress, 50)			'ﾒｰﾙｱﾄﾞﾚｽ…Varchar(50)
	If apstrWkComType = CON_SIIRE Then	
		xSql = xSql & " AND [ﾛｸﾞｲﾝ仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	Else
		xSql = xSql & " AND [ﾛｸﾞｲﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ企業CD, numeric(4,0)
	End If	
	If apintMailAddressUpdateKbn <> P_CON_KBN_MASTER_COPY Then
		xSql = xSql & " AND [ﾒｰﾙｱﾄﾞﾚｽID] <> ?"
		Call xParameterList.AddNumeric(aplngMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	
    End If
    afValidate_Exist_ForInsert = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_ForInsert(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    
End Function


Function afInsertMailAddress() 
'************************************************************************
'*  関数名      : Function afInsertMailAddress()
'*  機能概要    : メールアドレス登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertMailAddress = False
	
	Set xParameterList = New ParameterList

	
	'ﾒｰﾙｱﾄﾞﾚｽ登録
	xSql = ""
	xSql = xSql & " INSERT"
	xSql = xSql & " INTO [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理]"
	xSql = xSql & " ("
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",[受信設定名称]"
	xSql = xSql & ",[ﾛｸﾞｲﾝ企業CD]"
	xSql = xSql & ",[ﾛｸﾞｲﾝ仕入先CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") VALUES ("
	xSql = xSql & " ?"
	Call xParameterList.AddVarchar(apstrMailAddress, 50)			'ﾒｰﾙｱﾄﾞﾚｽ…Varchar(50)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrJushinConfigName, 50)		'受信設定名称…Varchar(50)
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & ",0"
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(8,0)
	Else
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ企業CD, numeric(8,0)
		xSql = xSql & ",0"
	End If
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)
	xSql = xSql & " )"

	
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailAddress(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    afInsertMailAddress = True
    
End Function

Function afUpdateMailAddress()
'************************************************************************
'*  関数名      : Function afUpdateMailAddress()
'*  機能概要    : メールアドレス更新処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount

    '履歴を登録
	If Not afInsertMailAddress_History(aplngMailAddressID) Then
		Exit Function
	End If
		
	afUpdateMailAddress = False
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " UPDATE [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理] SET"
	xSql = xSql & " ﾒｰﾙｱﾄﾞﾚｽ = ?"
	Call xParameterList.AddVarchar(apstrMailAddress, 50)			'ﾒｰﾙｱﾄﾞﾚｽ…Varchar(50)
	xSql = xSql & ",受信設定名称 = ?"
	Call xParameterList.AddVarchar(apstrJushinConfigName, 50)		'受信設定名称…Varchar(50)	
	xSql = xSql & ",ﾕｰｻﾞID = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & ",更新日付 = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)	
	xSql = xSql & " WHERE ﾒｰﾙｱﾄﾞﾚｽID = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateMailAddress(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
    
	afUpdateMailAddress = True
	
End Function

Function afDeleteMailAddress(ByVal vMailAddressID)
'************************************************************************
'*  関数名      : Function afDeleteMailAddress()
'*  機能概要    : メールアドレス削除処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteMailAddress = False
	
    '履歴を登録
	If Not afInsertMailAddress_History(vMailAddressID) Then
		Exit Function
	End If
	If Not afInsertMailConfig_History(vMailAddressID) Then
		Exit Function
	End If    

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " DELETE"
	xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(vMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	
	
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMailAddress(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    xParameterList.Clear()

	xSql = ""
	xSql = xSql & " DELETE"
	xSql = xSql & " FROM [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(vMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)		
	
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMailAddress(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If    

    xParameterList.Clear()

	xSql = ""
	xSql = xSql & " DELETE"
	xSql = xSql & " FROM [M_承認却下ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(vMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)		
	
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMailAddress(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If    
	    
    Set xParameterList = Nothing	
	
	afDeleteMailAddress = True
	
End Function


Function afInsertMailAddress_History(ByVal vMailAddressID)
'************************************************************************
'*  関数名      : Function afInsertMailAddress()
'*  機能概要    : M_履歴_送信ﾒｰﾙｱﾄﾞﾚｽ管理 登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertMailAddress_History = False
	
	Set xParameterList = New ParameterList
    'M_履歴_送信ﾒｰﾙｱﾄﾞﾚｽ管理を登録
	xSql = ""
	xSql = xSql & " INSERT INTO [M_履歴_送信ﾒｰﾙｱﾄﾞﾚｽ管理] ("
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",[受信設定名称]"
	xSql = xSql & ",[ﾛｸﾞｲﾝ企業CD]"
	xSql = xSql & ",[ﾛｸﾞｲﾝ仕入先CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",[変更日付]"
	xSql = xSql & ",[操作ﾕｰｻﾞID]"
	xSql = xSql & ") SELECT "
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽ]"
	xSql = xSql & ",[受信設定名称]"
	xSql = xSql & ",[ﾛｸﾞｲﾝ企業CD]"
	xSql = xSql & ",[ﾛｸﾞｲﾝ仕入先CD]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"    
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'変更日付…Varchar(19)	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'操作ﾕｰｻﾞID…Varchar(8)	
    xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(vMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailAddress_History(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
    afInsertMailAddress_History = True
    
End Function

Function afInsertMailConfig()
'************************************************************************
'*  関数名      : Function afInsertMailConfig()
'*  機能概要    : M_送信ﾒｰﾙ管理 登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xNewMailAddressId
	Dim xTempCount
	Dim xTempTbl()
		
	afInsertMailConfig = False
	
	Set xParameterList = New ParameterList

	'複写先ﾒｰﾙｱﾄﾞﾚｽIDを取得
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理] WITH(NOLOCK)"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽ] = ?"
	Call xParameterList.AddVarchar(apstrMailAddress, 50)			'ﾒｰﾙｱﾄﾞﾚｽ…Varchar(50)
	xSql = xSql & " AND [受信設定名称] = ?"
	Call xParameterList.AddVarchar(apstrJushinConfigName, 50)		'受信設定名称…Varchar(50)	
	xSql = xSql & " AND [ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & " AND [更新日付] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)

    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCount, xTempTbl, "afInsertMailConfig(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
		apintResultCode = G_CON_RESULT_CODE_NO_DATA
		Exit Function
    Case Else
        'SQL_SUCCESS
        xNewMailAddressId = CStr(xTempTbl(0,0))
    End Select
    
    Call xParameterList.Clear()

	'M_送信ﾒｰﾙ管理の複写登録
	xSql = ""
	xSql = xSql & " INSERT"
	xSql = xSql & " INTO [M_送信ﾒｰﾙ管理] ("
	xSql = xSql & " [業務区分]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注お知らせ前回送信日時]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & " )"
	xSql = xSql & " SELECT"
	xSql = xSql & " [業務区分]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xNewMailAddressId, 12,0)		'複写先ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",CASE WHEN [業務区分] = 0 THEN ? ELSE '' END AS 受注お知らせ前回送信日時"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'受注お知らせ前回送信日時…Varchar(19)
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)
	xSql = xSql & " FROM [M_送信ﾒｰﾙ管理]"	
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	
	
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If	
    
    xParameterList.Clear()
    
    'M_承認却下ﾒｰﾙ管理の複写登録
    xSql = ""
    xSql = xSql & " INSERT"
    xSql = xSql & " INTO [M_承認却下ﾒｰﾙ管理] ("
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[仕入先CD]"	
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[食材明細表示区分]"
	xSql = xSql & ",[通知時刻_00]"
	xSql = xSql & ",[通知時刻_01]"
	xSql = xSql & ",[通知時刻_02]"
	xSql = xSql & ",[通知時刻_03]"
	xSql = xSql & ",[通知時刻_04]"
	xSql = xSql & ",[通知時刻_05]"
	xSql = xSql & ",[通知時刻_06]"
	xSql = xSql & ",[通知時刻_07]"
	xSql = xSql & ",[通知時刻_08]"
	xSql = xSql & ",[通知時刻_09]"
	xSql = xSql & ",[通知時刻_10]"
	xSql = xSql & ",[通知時刻_11]"
	xSql = xSql & ",[通知時刻_12]"
	xSql = xSql & ",[通知時刻_13]"
	xSql = xSql & ",[通知時刻_14]"
	xSql = xSql & ",[通知時刻_15]"
	xSql = xSql & ",[通知時刻_16]"
	xSql = xSql & ",[通知時刻_17]"
	xSql = xSql & ",[通知時刻_18]"
	xSql = xSql & ",[通知時刻_19]"
	xSql = xSql & ",[通知時刻_20]"
	xSql = xSql & ",[通知時刻_21]"
	xSql = xSql & ",[通知時刻_22]"
	xSql = xSql & ",[通知時刻_23]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & " )"
	xSql = xSql & " SELECT"
	xSql = xSql & " ?"
	Call xParameterList.AddNumeric(xNewMailAddressId, 12,0)		'複写先ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	
	xSql = xSql & ",[仕入先CD]"	
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[食材明細表示区分]"
	xSql = xSql & ",[通知時刻_00]"
	xSql = xSql & ",[通知時刻_01]"
	xSql = xSql & ",[通知時刻_02]"
	xSql = xSql & ",[通知時刻_03]"
	xSql = xSql & ",[通知時刻_04]"
	xSql = xSql & ",[通知時刻_05]"
	xSql = xSql & ",[通知時刻_06]"
	xSql = xSql & ",[通知時刻_07]"
	xSql = xSql & ",[通知時刻_08]"
	xSql = xSql & ",[通知時刻_09]"
	xSql = xSql & ",[通知時刻_10]"
	xSql = xSql & ",[通知時刻_11]"
	xSql = xSql & ",[通知時刻_12]"
	xSql = xSql & ",[通知時刻_13]"
	xSql = xSql & ",[通知時刻_14]"
	xSql = xSql & ",[通知時刻_15]"
	xSql = xSql & ",[通知時刻_16]"
	xSql = xSql & ",[通知時刻_17]"
	xSql = xSql & ",[通知時刻_18]"
	xSql = xSql & ",[通知時刻_19]"
	xSql = xSql & ",[通知時刻_20]"
	xSql = xSql & ",[通知時刻_21]"
	xSql = xSql & ",[通知時刻_22]"
	xSql = xSql & ",[通知時刻_23]"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate,19)			'前回起動日時…Varchar(19,0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)
	xSql = xSql & " FROM [M_承認却下ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12)	

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If		
		
    Set xParameterList = Nothing
	
	afInsertMailConfig = True

End Function

Function afInsertMailConfig_History(ByVal vMailAddressID)
'************************************************************************
'*  関数名      : Function afInsertMailConfig_History()
'*  機能概要    : M_履歴_送信ﾒｰﾙ管理・M_履歴_承認却下ﾒｰﾙ管理 登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertMailConfig_History = False
	
	Set xParameterList = New ParameterList
    'M_履歴_送信ﾒｰﾙ管理を登録
	xSql = ""
	xSql = xSql & " INSERT INTO [M_履歴_送信ﾒｰﾙ管理] ("
	xSql = xSql & "	[業務区分]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注お知らせ前回送信日時]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",[変更日付]"
	xSql = xSql & ",[操作ﾕｰｻﾞID]"
	xSql = xSql & ") SELECT "
	xSql = xSql & "	[業務区分]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注お知らせ前回送信日時]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'変更日付…Varchar(19)	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'操作ﾕｰｻﾞID…Varchar(8)	
    xSql = xSql & " FROM [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(vMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12,0)	

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig_History(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If

	xParameterList.Clear()

    'M_履歴_承認却下ﾒｰﾙ管理を登録
	xSql = ""
	xSql = xSql & " INSERT INTO [M_履歴_承認却下ﾒｰﾙ管理] ("
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[食材明細表示区分]"
	xSql = xSql & ",[通知時刻_00]"
	xSql = xSql & ",[通知時刻_01]"
	xSql = xSql & ",[通知時刻_02]"
	xSql = xSql & ",[通知時刻_03]"
	xSql = xSql & ",[通知時刻_04]"
	xSql = xSql & ",[通知時刻_05]"
	xSql = xSql & ",[通知時刻_06]"
	xSql = xSql & ",[通知時刻_07]"
	xSql = xSql & ",[通知時刻_08]"
	xSql = xSql & ",[通知時刻_09]"
	xSql = xSql & ",[通知時刻_10]"
	xSql = xSql & ",[通知時刻_11]"
	xSql = xSql & ",[通知時刻_12]"
	xSql = xSql & ",[通知時刻_13]"
	xSql = xSql & ",[通知時刻_14]"
	xSql = xSql & ",[通知時刻_15]"
	xSql = xSql & ",[通知時刻_16]"
	xSql = xSql & ",[通知時刻_17]"
	xSql = xSql & ",[通知時刻_18]"
	xSql = xSql & ",[通知時刻_19]"
	xSql = xSql & ",[通知時刻_20]"
	xSql = xSql & ",[通知時刻_21]"
	xSql = xSql & ",[通知時刻_22]"
	xSql = xSql & ",[通知時刻_23]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",[変更日付]"
	xSql = xSql & ",[操作ﾕｰｻﾞID]"
	xSql = xSql & ") SELECT "
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[食材明細表示区分]"
	xSql = xSql & ",[通知時刻_00]"
	xSql = xSql & ",[通知時刻_01]"
	xSql = xSql & ",[通知時刻_02]"
	xSql = xSql & ",[通知時刻_03]"
	xSql = xSql & ",[通知時刻_04]"
	xSql = xSql & ",[通知時刻_05]"
	xSql = xSql & ",[通知時刻_06]"
	xSql = xSql & ",[通知時刻_07]"
	xSql = xSql & ",[通知時刻_08]"
	xSql = xSql & ",[通知時刻_09]"
	xSql = xSql & ",[通知時刻_10]"
	xSql = xSql & ",[通知時刻_11]"
	xSql = xSql & ",[通知時刻_12]"
	xSql = xSql & ",[通知時刻_13]"
	xSql = xSql & ",[通知時刻_14]"
	xSql = xSql & ",[通知時刻_15]"
	xSql = xSql & ",[通知時刻_16]"
	xSql = xSql & ",[通知時刻_17]"
	xSql = xSql & ",[通知時刻_18]"
	xSql = xSql & ",[通知時刻_19]"
	xSql = xSql & ",[通知時刻_20]"
	xSql = xSql & ",[通知時刻_21]"
	xSql = xSql & ",[通知時刻_22]"
	xSql = xSql & ",[通知時刻_23]"
	xSql = xSql & ",[前回起動日時]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'変更日付…Varchar(19)	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'操作ﾕｰｻﾞID…Varchar(8)	
    xSql = xSql & " FROM [M_承認却下ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(vMailAddressID, 12,0)		'ﾒｰﾙｱﾄﾞﾚｽID…Numeric(12,0)	

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig_History(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afInsertMailConfig_History = True
        
End Function


Function afDeleteMailAddressConfig()
'************************************************************************
'*  関数名      : Function afDeleteMailAddressConfig()
'*  機能概要    : 複写先削除処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************

	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xTemp
	Dim xMailAddressID
	
	afDeleteMailAddressConfig = False
	
	Set xParameterList = New ParameterList
	'複写先ﾒｰﾙｱﾄﾞﾚｽIDを取得

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & " FROM [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理]"
	xSql = xSql & " WHERE [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾒｰﾙｱﾄﾞﾚｽ] = ?"
	Call xParameterList.AddVarchar(apstrMailAddress, 50)		'ﾒｰﾙｱﾄﾞﾚｽ…Varchar(50)	
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & " AND [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾛｸﾞｲﾝ仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0) 'ﾛｸﾞｲﾝ仕入先CD, numeric(8,0)
    Else
		xSql = xSql & " AND [M_送信ﾒｰﾙｱﾄﾞﾚｽ管理].[ﾛｸﾞｲﾝ企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)   'ﾛｸﾞｲﾝ企業CD, Numeric(8,0)
	End If

    Select Case cfGetSearchData_Param(xSql, xParameterList, xTemp, "afDeleteMailAddressConfig(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode)
    Case SQL_NG
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        xMailAddressID = CLng(xTemp)
    End Select


	If Not afDeleteMailAddress(xMailAddressID) Then
		Exit Function
	End If



    Set xParameterList = Nothing	
	
	afDeleteMailAddressConfig = True

End Function

Function afInsertLMail()
'************************************************************************
'*  関数名      : Function afInsertLMail()
'*  機能概要    : L_ﾒｰﾙF 登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 15.9.15 L_ﾒｰﾙFの最終行番号登録を9999→99999に修正 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	Dim xMessageTbl(4)
	
	afInsertLMail = False	
	
	xMessageTbl(0) = "～メール受信設定マスタ空メール送信～"
	xMessageTbl(1) = ""
	xMessageTbl(2) = ""
	xMessageTbl(3) = ""
	xMessageTbl(4) = ""
	
	Set xParameterList = New ParameterList
	xSql = ""
	For xIdx = 0 To 4
		xSql = xSql & " INSERT"
		xSql = xSql & " INTO [L_ﾒｰﾙF] ("
		xSql = xSql & " [ﾒｰﾙｱﾄﾞﾚｽ]"
		xSql = xSql & ",[ProgramID]"
		xSql = xSql & ",[ﾌｧｲﾙ名]"
		xSql = xSql & ",[行番号]"
		xSql = xSql & ",[企業名]"
		xSql = xSql & ",[ﾒｯｾｰｼﾞ]"
		xSql = xSql & ") VALUES ("
		xSql = xSql & " ?"
		Call xParameterList.AddVarchar(apstrMailAddress,50)	'ﾒｰﾙｱﾄﾞﾚｽ…Varchar(50)	
		xSql = xSql & ",'tmfj50'"
		xSql = xSql & ",''"
		xSql = xSql & ",?"
		If xIdx = 4 Then
			Call xParameterList.AddNumeric(99999,5,0)		'ﾒｰﾙｱﾄﾞﾚｽ…Numeric(5,0)	
		Else
			Call xParameterList.AddNumeric(xIdx,5,0)	'ﾒｰﾙｱﾄﾞﾚｽ…Numeric(5,0)	
		End If
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(Session("wk_ComName"),50)	'ﾛｸﾞｲﾝ仕入先名…Varchar(50)	
		
		xSql = xSql & ",?"
		Call xParameterList.AddVarchar(xMessageTbl(xIdx),2500)	'ﾒｯｾｰｼﾞ…Varchar(2500)	
		xSql = xSql & ")"
		

    Next
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig_History(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If    
	Set xParameterList = Nothing
	
	afInsertLMail = True	
	
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録・更新・削除が終了しました。"
		Select Case apintMailAddressUpdateKbn
		Case P_CON_KBN_MASTER_INSERT,P_CON_KBN_MASTER_COPY
	        xMessage = "メールアドレスの登録が完了しました。"
            xMessage = xMessage & "<BR>「検索実行」後の画面で、お知らせメールの受信設定が可能です。"
		Case P_CON_KBN_MASTER_UPDATE
	        xMessage = MSG_INF003
		Case P_CON_KBN_MASTER_DELETE
	        xMessage = MSG_INF002
		End Select
    Case G_CON_RESULT_CODE_DUPLICATE
        '"既に登録済みの設定です。"
        xMessage = "既に登録済みの設定です。"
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
