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
'*  ファイル名  : kensakuAjax_insertConfig.asp
'*  機能概要    : メール受信設定登録処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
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
    apstrMailAddress			= apRequestDataMap.GetStr("strMailAddress_Config")
	apstrJushinConfigName		= apRequestDataMap.GetStr("strJushinConfigName_Config")
	aplngMailAddressID			= apRequestDataMap.GetLng("lngMailAddressId_Config",0)
	apstrWorkCreateDate			= cfFormatDateTime(Now)
	apintMailConfigUpdateKbn	= apRequestDataMap.GetInt("intMailConfigUpdateKbn",0)
	apintSelectKbn				= apRequestDataMap.GetInt("rdoSelectKbn",0)
	apintSendingKbn				= apRequestDataMap.GetInt("rdoSendingKbn",0)
	apintShokuzaiMeisaiDispKbn	= apRequestDataMap.GetInt("rdoShokuzaiMeisaiDispKbn",0)
	apintJuchuMeisaiDispKbn		= apRequestDataMap.GetInt("rdoJuchuMeisaiDispKbn",0)
	apstrSendingTime			= apRequestDataMap.GetStr("strSendingTime")
	apintGyomuNaiyo				= apRequestDataMap.GetInt("intGyomuNaiyo",0)
	If apintMailConfigUpdateKbn = P_CON_KBN_MASTER_INSERT Then
		If apintSelectKbn = P_CON_KBN_SELECT_EIGYOSHO Then
			apintEigyoshoCd = apRequestDataMap.GetInt("intEigyosho_Config",0)
		Else
			apintEigyoshoCd = 9999
		End If
		If apintGyomuNaiyo = P_CON_KBN_GYOMU_SHOKUZAI_SHONIN Then
			apintEigyoshoCd = 0
		End If
		If apstrWkComType = CON_SIIRE Then
			aplngKigyoCd	= apRequestDataMap.GetLng("lngKigyo_Config",0)
			If aplngKigyoCd = 0 Or apintSelectKbn = P_CON_KBN_SELECT_EIGYOSHO Then
				apintTenpoCd	= 0
			Else
				apintTenpoCd	= apRequestDataMap.GetInt("intTenpo_Config",0)
			End If
		Else
			aplngShiiresakiCd = apRequestDataMap.GetLng("lngShiiresaki_Config",0)
			If apintSelectKbn = P_CON_KBN_SELECT_EIGYOSHO Then
				apintTenpoCd	= 0
			Else
				apintTenpoCd	= apRequestDataMap.GetInt("intTenpo_Config",0)
			End If
		End If
	Else
		If apstrWkComType = CON_SIIRE Then
			aplngKigyoCd	= apRequestDataMap.GetLng("lngKigyoCd_Config",0)
		Else
			aplngShiiresakiCd = apRequestDataMap.GetLng("lngShiiresakiCd_Config",0)
		End If
		apintEigyoshoCd = apRequestDataMap.GetInt("intEigyoshoCd_Config",0)
		apintTenpoCd	= apRequestDataMap.GetInt("intTenpoCd_Config",0)
	End If

    apintResultCode				= G_CON_RESULT_CODE_SUCCESSFUL

    apintTenpogotoTankaUseKbn				= apRequestDataMap.GetInt("intTenpogotoTankaUseKbn_Config",0)
    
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
    If afMain_Config() Then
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
    
Function afMain_Config()
'************************************************************************
'*  関数名      : Function afMain_Config()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
    
    afMain_Config = False

	If apstrWkComType <> CON_SIIRE And apintMailConfigUpdateKbn = P_CON_KBN_MASTER_INSERT Then '企業ユーザーかつ登録時は「apintTenpoCd」が「表示順」で来るため
		apintTenpoCd = cfGetTenpoCd_Param(apintFcMode, aplngLogonShiiresakiCd, apstrLogonUserId, apintTenpoKbn, apintKessanDay, aplngLogonShiiresakiCd, apintTenpoCd, apblnConst_DebugMode)		
	End If

    
	If apintMailConfigUpdateKbn = P_CON_KBN_MASTER_INSERT Then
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
			afMain_Config = True
			Exit Function
		End Select        
	End If
    '--------------------------------------------------------
    ' 実テーブルへの登録
    '--------------------------------------------------------
    Select Case apintMailConfigUpdateKbn
    Case P_CON_KBN_MASTER_INSERT	
		'新規登録
	    If Not afInsertMailConfig() Then
			Exit Function
		End If
	Case P_CON_KBN_MASTER_UPDATE
		'修正
	    If Not afUpdateMailConfig() Then
			Exit Function
		End If
	Case P_CON_KBN_MASTER_DELETE
		'削除
	    If Not afDeleteMailConfig() Then
			Exit Function
		End If			
	End Select	    
    afMain_Config = True
    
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
	xSql = xSql & " FROM [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [業務区分] = ?"
	Call xParameterList.AddNumeric(apintGyomuNaiyo, 1, 0)			'業務区分…numeric(1,0)

	xSql = xSql & " AND [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & " AND [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
		xSql = xSql & " AND [仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(8,0)
	Else
		xSql = xSql & " AND [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)			'ﾛｸﾞｲﾝ企業CD…numeric(8,0)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
		xSql = xSql & " AND [仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngShiiresakiCd, 8,0)			'仕入先CD, numeric(8,0)
	End If
	xSql = xSql & " AND [営業所CD] = ?"
	Call xParameterList.AddNumeric(apintEigyoshoCd, 4,0)			'営業所CD, numeric(4,0)       
    afValidate_Exist_ForInsert = cfIsExistData_Param(xSql, xParameterList, "afValidate_Exist_ForInsert(kensakuAjax_insertAddress.asp)", apstrLogName, apblnConst_DebugMode)
    Set xParameterList = Nothing
    
End Function


Function afInsertMailConfig() 
'************************************************************************
'*  関数名      : Function afInsertMailConfig()
'*  機能概要    : メール受信設定登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertMailConfig = False
	
	Set xParameterList = New ParameterList

	
	'ﾒｰﾙ受信設定ﾏｽﾀ登録
	xSql = ""
	xSql = xSql & " INSERT"
	xSql = xSql & " INTO [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " ("
	xSql = xSql & " [業務区分]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[仕入先CD]"
	xSql = xSql & ",[営業所CD]"
	xSql = xSql & ",[送信区分]"
	xSql = xSql & ",[ﾒｰﾙｱﾄﾞﾚｽID]"
	xSql = xSql & ",[送信時刻]"
	xSql = xSql & ",[受注お知らせ前回送信日時]"
	xSql = xSql & ",[受注明細表示区分]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ") VALUES ("
	xSql = xSql & " ?"
	Call xParameterList.AddNumeric(apintGyomuNaiyo, 1, 0)			'業務区分…numeric(1,0)
	
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
		xSql = xSql & ",?"
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	Else
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)			'ﾛｸﾞｲﾝ企業CD…numeric(8,0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
		xSql = xSql & ",?"
		Call xParameterList.AddNumeric(aplngShiiresakiCd, 8,0)			'仕入先CD, numeric(8,0)		
	End If
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintEigyoshoCd, 4,0)			'営業所CD, numeric(4,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintSendingKbn,1,0)				'送信区分, numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrSendingTime,5)				'送信時刻, Varchar(5)
	xSql = xSql & ",?"
	If apintGyomuNaiyo = P_CON_KBN_GYOMU_JUCHU_OSHIRASE Then
		Call xParameterList.AddVarchar(apstrWorkCreateDate,19)		'受注お知らせ前回送信日時, Varchar(19)
	Else
		Call xParameterList.AddVarchar("",19)						'受注お知らせ前回送信日時, Varchar(19)
	End If
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintJuchuMeisaiDispKbn,1,0)		'受注明細表示区分, numeric(1,0)
	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)
	xSql = xSql & " )"

	
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    Set xParameterList = Nothing
    
    
    '受信設定の詳細を登録
    Select Case apintGyomuNaiyo
    Case P_CON_KBN_GYOMU_SHOKUZAI_SHONIN
		If Not afInsertMailConfig_ShokuzaiShonin() Then
			Exit Function
		End If
    End Select
    
    afInsertMailConfig = True
    
End Function

Function afUpdateMailConfig()
'************************************************************************
'*  関数名      : Function afUpdateMailConfig()
'*  機能概要    : メール受信設定更新処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateMailConfig = False

	If apintGyomuNaiyo <> P_CON_KBN_GYOMU_SHOKUZAI_SHONIN Then
		'履歴を登録
		If Not afInsertMailConfig_History() Then
			Exit Function
		End If
		
		Set xParameterList = New ParameterList
	
		xSql = ""
		xSql = xSql & " UPDATE [M_送信ﾒｰﾙ管理] SET"
		xSql = xSql & " 送信区分 = ?"
		Call xParameterList.AddNumeric(apintSendingKbn, 1,0)			'送信区分…numeric(1,0)
		xSql = xSql & ",送信時刻 = ?"
		Call xParameterList.AddVarchar(apstrSendingTime, 5)				'送信時刻…numeric(5,0)	
		xSql = xSql & ",受注明細表示区分 = ?"
		Call xParameterList.AddNumeric(apintJuchuMeisaiDispKbn, 1,0)	'受注明細表示区分…numerc(1,0)
		xSql = xSql & ",ﾕｰｻﾞID = ?"
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)
		xSql = xSql & ",更新日付 = ?"
		Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)	
		xSql = xSql & " WHERE [業務区分] = ?"
		Call xParameterList.AddNumeric(apintGyomuNaiyo, 1, 0)			'業務区分…numeric(1,0)
		If apstrWkComType = CON_SIIRE Then
			xSql = xSql & " AND [企業CD] = ?"
			Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)
			xSql = xSql & " AND [店舗CD] = ?"
			Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
			xSql = xSql & " AND [仕入先CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
		Else
			xSql = xSql & " AND [企業CD] = ?"
			Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)			'ﾛｸﾞｲﾝ企業CD…numeric(8,0)
			xSql = xSql & " AND [店舗CD] = ?"
			Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
			xSql = xSql & " AND [仕入先CD] = ?"
			Call xParameterList.AddNumeric(aplngShiiresakiCd, 8,0)			'仕入先CD, numeric(8,0)
		End If
		xSql = xSql & " AND [営業所CD] = ?"
		Call xParameterList.AddNumeric(apintEigyoshoCd, 4,0)			'営業所CD, numeric(4,0)
		xSql = xSql & " AND [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
		Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
	
		'UPDATE実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateMailConfig(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
			apintResultCode = G_CON_RESULT_CODE_NG
			Set xParameterList = Nothing
			Exit Function
		End If
	
		Set xParameterList = Nothing
    
	End If
	
    '受信設定の詳細を更新
    Select Case apintGyomuNaiyo
    Case P_CON_KBN_GYOMU_SHOKUZAI_SHONIN
		If Not afUpdateMailConfig_ShokuzaiShonin() Then
			Exit Function
		End If
    End Select
    	
	afUpdateMailConfig = True
	
End Function

Function afDeleteMailConfig()
'************************************************************************
'*  関数名      : Function afDeleteMailConfig()
'*  機能概要    : メール受信設定削除処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afDeleteMailConfig = False

    '履歴を登録
	If Not afInsertMailConfig_History() Then
		Exit Function
	End If    
		
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " DELETE"
	xSql = xSql & " FROM [M_送信ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [業務区分] = ?"
	Call xParameterList.AddNumeric(apintGyomuNaiyo, 1, 0)			'業務区分…numeric(1,0)
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & " AND [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
		xSql = xSql & " AND [仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	Else
		xSql = xSql & " AND [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)			'ﾛｸﾞｲﾝ企業CD…numeric(8,0)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)			'ﾛｸﾞｲﾝ店舗CD…numeric(4,0)
		xSql = xSql & " AND [仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngShiiresakiCd, 8,0)			'仕入先CD, numeric(8,0)
	End If
	xSql = xSql & " AND [営業所CD] = ?"
	Call xParameterList.AddNumeric(apintEigyoshoCd, 4,0)			'営業所CD, numeric(4,0)
	xSql = xSql & " AND [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
		
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMailConfig(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    

	
    '受信設定の詳細を削除
    Select Case apintGyomuNaiyo
    Case P_CON_KBN_GYOMU_SHOKUZAI_SHONIN
		If Not afDeleteMailConfig_ShokuzaiShonin() Then
			Exit Function
		End If
    End Select
    	
	afDeleteMailConfig = True
	
End Function

Function afInsertMailConfig_ShokuzaiShonin()
'************************************************************************
'*  関数名      : Function afInsertMailConfig_ShokuzaiShonin()
'*  機能概要    : M_承認却下ﾒｰﾙ管理 登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql 
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	Dim xTimeTbl(23)
	afInsertMailConfig_ShokuzaiShonin = False
	
    For xIdx = 0 To 23
		xTimeTbl(xIdx) = apRequestDataMap.GetInt("chkTimeList_" & xIdx,0)
    Next
        	
	Set xParameterList = New ParameterList
	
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
	xSql = xSql & ") VALUES ("
	xSql = xSql & " ?"
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(8,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(aplngKigyoCd,8,0)				'企業CD…numeric(8,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(apintShokuzaiMeisaiDispKbn,1,0)	'食材明細表示区分…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(0),1,0)					'通知時刻_0030…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(1),1,0)					'通知時刻_0130…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(2),1,0)					'通知時刻_0230…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(3),1,0)					'通知時刻_0330…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(4),1,0)					'通知時刻_0430…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(5),1,0)					'通知時刻_0530…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(6),1,0)					'通知時刻_0630…numeric(1,0)	
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(7),1,0)					'通知時刻_0730…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(8),1,0)					'通知時刻_0830…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(9),1,0)					'通知時刻_0930…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(10),1,0)				'通知時刻_1030…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(11),1,0)				'通知時刻_1130…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(12),1,0)				'通知時刻_1230…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(13),1,0)				'通知時刻_1330…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(14),1,0)				'通知時刻_1430…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(15),1,0)				'通知時刻_1530…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(16),1,0)				'通知時刻_1630…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(17),1,0)				'通知時刻_1730…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(18),1,0)				'通知時刻_1830…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(19),1,0)				'通知時刻_1930…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(20),1,0)				'通知時刻_2030…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(21),1,0)				'通知時刻_2130…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(22),1,0)				'通知時刻_2230…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddNumeric(xTimeTbl(23),1,0)				'通知時刻_2330…numeric(1,0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate,19)			'前回起動日時…Varchar(19,0)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)	
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)	
	xSql = xSql & ")"
	
    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig_ShokuzaiShonin(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    		
	afInsertMailConfig_ShokuzaiShonin = True
	
End Function

Function afUpdateMailConfig_ShokuzaiShonin()
'************************************************************************
'*  関数名      : Function afInsertMailConfig_ShokuzaiShonin()
'*  機能概要    : M_承認却下ﾒｰﾙ管理 更新処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************

	Dim xSql 
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	Dim xTimeTbl(23)
	afUpdateMailConfig_ShokuzaiShonin = False

	'履歴を登録
	If Not afInsertMailConfig_ShokuzaiShonin_History() Then
		Exit Function
	End If    
		
    For xIdx = 0 To 23
		xTimeTbl(xIdx) = apRequestDataMap.GetInt("chkTimeList_" & xIdx,0)
    Next
    
	Set xParameterList = New ParameterList
	
	xSql = ""	
	xSql = xSql & " UPDATE [M_承認却下ﾒｰﾙ管理]"
	xSql = xSql & " SET [食材明細表示区分] = ?"
	Call xParameterList.AddNumeric(apintShokuzaiMeisaiDispKbn,1,0)	'食材明細表示区分…numeric(1,0)
	xSql = xSql & ",[通知時刻_00] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(0),1,0)					'通知時刻_00…numeric(1,0)
	xSql = xSql & ",[通知時刻_01] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(1),1,0)					'通知時刻_01…numeric(1,0)
	xSql = xSql & ",[通知時刻_02] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(2),1,0)					'通知時刻_02…numeric(1,0)
	xSql = xSql & ",[通知時刻_03] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(3),1,0)					'通知時刻_03…numeric(1,0)
	xSql = xSql & ",[通知時刻_04] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(4),1,0)					'通知時刻_04…numeric(1,0)
	xSql = xSql & ",[通知時刻_05] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(5),1,0)					'通知時刻_05…numeric(1,0)
	xSql = xSql & ",[通知時刻_06] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(6),1,0)					'通知時刻_06…numeric(1,0)
	xSql = xSql & ",[通知時刻_07] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(7),1,0)					'通知時刻_07…numeric(1,0)
	xSql = xSql & ",[通知時刻_08] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(8),1,0)					'通知時刻_08…numeric(1,0)
	xSql = xSql & ",[通知時刻_09] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(9),1,0)					'通知時刻_09…numeric(1,0)
	xSql = xSql & ",[通知時刻_10] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(10),1,0)				'通知時刻_10…numeric(1,0)
	xSql = xSql & ",[通知時刻_11] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(11),1,0)				'通知時刻_11…numeric(1,0)
	xSql = xSql & ",[通知時刻_12] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(12),1,0)				'通知時刻_12…numeric(1,0)
	xSql = xSql & ",[通知時刻_13] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(13),1,0)				'通知時刻_13…numeric(1,0)
	xSql = xSql & ",[通知時刻_14] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(14),1,0)				'通知時刻_14…numeric(1,0)
	xSql = xSql & ",[通知時刻_15] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(15),1,0)				'通知時刻_15…numeric(1,0)
	xSql = xSql & ",[通知時刻_16] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(16),1,0)				'通知時刻_16…numeric(1,0)
	xSql = xSql & ",[通知時刻_17] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(17),1,0)				'通知時刻_17…numeric(1,0)
	xSql = xSql & ",[通知時刻_18] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(18),1,0)				'通知時刻_18…numeric(1,0)
	xSql = xSql & ",[通知時刻_19] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(19),1,0)				'通知時刻_19…numeric(1,0)
	xSql = xSql & ",[通知時刻_20] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(20),1,0)				'通知時刻_20…numeric(1,0)
	xSql = xSql & ",[通知時刻_21] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(21),1,0)				'通知時刻_21…numeric(1,0)
	xSql = xSql & ",[通知時刻_22] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(22),1,0)				'通知時刻_22…numeric(1,0)
	xSql = xSql & ",[通知時刻_23] = ?"
	Call xParameterList.AddNumeric(xTimeTbl(23),1,0)				'通知時刻_23…numeric(1,0)
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'ﾕｰｻﾞID…Varchar(8)	
	xSql = xSql & ",[更新日付] = ?" 
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'更新日付…Varchar(19)	
	
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
	xSql = xSql & " AND [仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)

    'UPDATE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateMailConfig_ShokuzaiShonin(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    

	    
    afUpdateMailConfig_ShokuzaiShonin = True
        
End Function

Function afDeleteMailConfig_ShokuzaiShonin()
'************************************************************************
'*  関数名      : Function afDeleteMailConfig_ShokuzaiShonin()
'*  機能概要    : M_承認却下ﾒｰﾙ管理 削除処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql 
	Dim xParameterList
	Dim xRcdCount

	afDeleteMailConfig_ShokuzaiShonin = False

	'履歴を登録
	If Not afInsertMailConfig_ShokuzaiShonin_History() Then
		Exit Function
	End If 	

	Set xParameterList = New ParameterList
	
	xSql = ""	
	xSql = xSql & " DELETE"
	xSql = xSql & " FROM [M_承認却下ﾒｰﾙ管理]"
	xSql = xSql & " WHERE [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
	xSql = xSql & " AND [仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)

	
    'DELETE実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afDeleteMailConfig_ShokuzaiShonin(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
   
    afDeleteMailConfig_ShokuzaiShonin = True
    
End Function


Function afInsertMailConfig_History()
'************************************************************************
'*  関数名      : Function afInsertMailAddress()
'*  機能概要    : M_履歴_送信ﾒｰﾙ管理 登録処理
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
	xSql = xSql & " WHERE [業務区分] = ?"
	Call xParameterList.AddNumeric(apintGyomuNaiyo, 1, 0)			'業務区分…numeric(1,0)
	If apstrWkComType = CON_SIIRE Then
		xSql = xSql & " AND [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)				'店舗CD…numeric(4,0)
		xSql = xSql & " AND [仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	Else 
		xSql = xSql & " AND [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)			'ﾛｸﾞｲﾝ企業CD…numeric(8,0)
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(apintTenpoCd, 4,0)					'店舗CD…numeric(4,0)
		xSql = xSql & " AND [仕入先CD] = ?"
		Call xParameterList.AddNumeric(aplngShiiresakiCd, 8,0)				'仕入先CD, numeric(8,0)		
	End If
	xSql = xSql & " AND [営業所CD] = ?"
	Call xParameterList.AddNumeric(apintEigyoshoCd, 4,0)			'営業所CD, numeric(4,0)
	xSql = xSql & " AND [ﾒｰﾙｱﾄﾞﾚｽID] = ?"
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
		

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig_History(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If

    Set xParameterList = Nothing
    
    afInsertMailConfig_History = True
        
End Function

Function afInsertMailConfig_ShokuzaiShonin_History()
'************************************************************************
'*  関数名      : Function afInsertMailConfig_ShokuzaiShonin_History()
'*  機能概要    : M_履歴_承認却下ﾒｰﾙ管理 登録処理
'*  引数        : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertMailConfig_ShokuzaiShonin_History = False
	
	Set xParameterList = New ParameterList
    'M_履歴_承認却下ﾒｰﾙ管理を登録
	xSql = ""
	xSql = xSql & " INSERT"
	xSql = xSql & " INTO [M_履歴_承認却下ﾒｰﾙ管理] ("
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
	xSql = xSql & ") SELECT"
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
	Call xParameterList.AddNumeric(aplngMailAddressID,12,0)			'ﾒｰﾙｱﾄﾞﾚｽID, numeric(12,0)
	xSql = xSql & " AND [仕入先CD] = ?"
    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd, 8,0)		'ﾛｸﾞｲﾝ仕入先CD, numeric(4,0)
	xSql = xSql & " AND [企業CD] = ?"
	Call xParameterList.AddNumeric(aplngKigyoCd, 8,0)				'企業CD…numeric(8,0)    	

    'INSERT実行
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertMailConfig_ShokuzaiShonin_History(kensakuAjax_insertConfig.asp)", apstrLogName, apblnConst_DebugMode) Then
        apintResultCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    End If
    
    Set xParameterList = Nothing
    
	afInsertMailConfig_ShokuzaiShonin_History = True
	
End Function

Sub asCreateJSON_MeisaiUpdate()
'************************************************************************
'*  関数名      : Sub asCreateJSON_MeisaiUpdate()
'*  機能概要    : 結果JSON返却処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
    Dim xMessage
    Select Case apintResultCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        '"登録・更新・削除が終了しました。"
		Select Case apintMailConfigUpdateKbn
		Case P_CON_KBN_MASTER_INSERT
	        xMessage = MSG_INF001
		Case P_CON_KBN_MASTER_UPDATE
	        xMessage = MSG_INF003
		Case P_CON_KBN_MASTER_DELETE
	        xMessage = MSG_INF002
		End Select
	Case G_CON_RESULT_CODE_DUPLICATE
        '"このメールアドレスは既に同じ内容のメール受信設定があるため、設定できません。"
        xMessage = "このメールアドレスは既に同じ内容のメール受信設定があるため、設定できません。"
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
