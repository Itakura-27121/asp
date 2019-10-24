<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../tmfe00/const.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/search_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/obPattern_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名	: obPatternDetail_layer_ajax_update.asp
'*  機能概要	: ＯＢ登録パターン設定レイヤの更新ajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim objBASP
	Dim xstrResult
	Dim xstrResultMessage
	
	
	'共用変数初期化
	apstrComType		= Trim(Session("ComType"))
	apintFcMode			= G_CON_FC_MODE_NORMAL
	aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
	apstrLogonUserId	= Trim(Session("LogonId"))
	apintTenpoKbn		= G_CON_TENPO_KBN_ALL
	
	'POSTされた値を取得
	Set objBASP = Server.CreateObject("BASP21")
	apstrLogName							= cfRequestToCStr("strLogName")
	apintObPatternDetail_Idx				= cfRequestToCInt("intIdx", 0)
	apstrObPatternDetail_PatternId			= cfRequestToCStr("strPatternId")
	apstrObPatternDetail_HacchuBunruiTani	= cfRequestToCInt("intHacchuBunruiTani", P_CON_HACCHU_BUNRUI_TANI_GYOTAI)
	apintObPatternDetail_GyotaiTenpoCd		= cfRequestToCInt("intGyotaiTenpoCd", 0)
	apintObPatternDetail_HacchuBunruiCd		= cfRequestToCInt("intHacchuBunruiCd", 0)
	apintObPatternDetail_SupportTani		= cfRequestToCInt("intSupportTani", P_CON_SUPPORT_TANI_INDIVIDUAL)
	apintObPatternDetail_SupportPattern		= cfRequestToCInt("intSupportPattern", P_CON_SUPPORT_PATTERN_NYUSHUKKO)
	apintObPatternDetail_RegistMethod		= cfRequestToCInt("intRegistMethod", P_CON_REGIST_METHOD_ADD)
	If apintObPatternDetail_SupportTani = P_CON_SUPPORT_TANI_COMMON Then
		apintObPatternDetail_GyotaiTenpoCd = 0
	End If
	apintObPatternDetail_MenuCodeShiteiMethod	= cfRequestToCInt("intMenuCodeShiteiMethod", P_CON_SHITEI_METHOD_VALUE)
	apstrObPatternDetail_MenuCodeFrom			= cfRequestToCStr("strMenuCodeFrom")
	apstrObPatternDetail_MenuCodeTo				= cfRequestToCStr("strMenuCodeTo")
	apstrObPatternDetail_MenuName				= cfRequestToCStrWithBASP("strMenuName", objBASP)
	apintObPatternDetail_RecipeUpdDateShitei	= cfRequestToCInt("intRecipeUpdDateShitei", P_CON_RECIPE_UPDDATE_SHITEI_NONE)
	apintObPatternDetail_AvailableMenu			= cfRequestToCInt("intAvailableMenu", P_CON_AVAILABLE_MENU_NONE)
	apintObPatternDetail_DeleteJyoken			= cfRequestToCInt("intDeleteJyoken", P_CON_DELETE_JYOKEN_NONE)
	apstrObPatternDetail_DeleteJyokenKikan		= cfNullToDefault(cfRequestToCStr("strDeleteJyokenKikan"), "0")
	apstrObPatternDetail_TaishoKikan			= cfNullToDefault(cfRequestToCStr("strTaishoKikan"), P_CON_TAISHO_KIKAN_DEFAULT)
	apstrObPatternDetail_MenuCode				= cfRequestToCStr("strMenuCode")
	apstrObPatternDetail_MenuGroup				= cfNullToDefault(cfRequestToCStr("strMenuGroup"), "0")
	apstrObPatternDetail_MenuBumon				= cfNullToDefault(cfRequestToCStr("strMenuBumon"), "0")
	apstrObPatternDetail_MenuBunrui1			= cfNullToDefault(cfRequestToCStr("strMenuBunrui1"), "0")
	apstrObPatternDetail_MenuBunrui2			= cfNullToDefault(cfRequestToCStr("strMenuBunrui2"), "0")
	apstrObPatternDetail_Bumon					= cfNullToDefault(cfRequestToCStr("strBumon"), "0")
	apstrObPatternDetail_Shiiresaki				= cfNullToDefault(cfRequestToCStr("strShiiresaki"), "0")
	apstrObPatternDetail_DaiBunrui				= cfNullToDefault(cfRequestToCStr("strDaiBunrui"), "0")
	apstrObPatternDetail_ChuBunrui				= cfNullToDefault(cfRequestToCStr("strChuBunrui"), "0")
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	If afObPatternDetail_layer_ajax_updateMain(apstrObPatternDetail_PatternId = "0") Then
		xstrResult = SQL_SUCCESS
	Else
		xstrResult = SQL_NG
		xstrResultMessage = MSG_ERR001
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
%>
<input type="hidden" id="hidObPatternDetail_layer_ajax_update_Result"		value="<% = xstrResult %>" />
<input type="hidden" id="hidObPatternDetail_layer_ajax_update_Message"		value="<% = xstrResultMessage %>" />
<input type="hidden" id="hidObPatternDetail_layer_ajax_update_Idx"			value="<% = apintObPatternDetail_Idx %>" />
<input type="hidden" id="hidObPatternDetail_layer_ajax_update_PatternId"	value="<% = apstrObPatternDetail_PatternId %>" />
<%
Function afObPatternDetail_layer_ajax_updateMain(ByVal vIsRegist)
Dim xstrUpdateDate
	
	afObPatternDetail_layer_ajax_updateMain = False
	
	'値の整理
	If apintObPatternDetail_SupportPattern = P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI Then
		Select Case apintObPatternDetail_MenuCodeShiteiMethod
		Case P_CON_SHITEI_METHOD_VALUE
			apstrObPatternDetail_MenuCodeTo = ""
			apstrObPatternDetail_MenuCode = ""
		Case P_CON_SHITEI_METHOD_MULTIPLE
			apstrObPatternDetail_MenuCodeFrom = ""
			apstrObPatternDetail_MenuCodeTo = ""
		Case P_CON_SHITEI_METHOD_PREFIX_SEARCH
			apstrObPatternDetail_MenuCodeTo = ""
			apstrObPatternDetail_MenuCode = ""
		Case P_CON_SHITEI_METHOD_RANGE
			apstrObPatternDetail_MenuCode = ""
		End Select
	Else
		apstrObPatternDetail_MenuCodeFrom = ""
		apstrObPatternDetail_MenuCodeTo = ""
		apstrObPatternDetail_MenuCode = ""
		apstrObPatternDetail_MenuName = ""
	End If
	
	objConn.BeginTrans
	
	xstrUpdateDate = cfSetDatetime()
	
	If vIsRegist Then
		'パターンの登録
		If Not afInsertPattern_ObMeisai(xstrUpdateDate) Then
			objConn.RollbackTrans
			Exit Function
		End If
		'パターンIDの取得
		If Not afSelectPatternId_ObMeisai(apstrObPatternDetail_HacchuBunruiTani, apintObPatternDetail_GyotaiTenpoCd, apintObPatternDetail_HacchuBunruiCd, apstrObPatternDetail_PatternId) Then
			objConn.RollbackTrans
			Exit Function
		End If
	Else
		'リストの削除
		If Not afDeleteJyokenList_ObMeisai(apstrObPatternDetail_PatternId) Then
			objConn.RollbackTrans
			Exit Function
		End If
		'パターンの更新
		If Not afUpdatePattern_ObMeisai(xstrUpdateDate) Then
			objConn.RollbackTrans
			Exit Function
		End If
	End If
	'リストの登録
	If Not afInsertJyokenList_ObMeisai(xstrUpdateDate) Then
		objConn.RollbackTrans
		Exit Function
	End If
	
	objConn.CommitTrans
	If vIsRegist Then
		xstrResultMessage = MSG_INF001
	Else
		xstrResultMessage = MSG_INF003
	End If
	
	afObPatternDetail_layer_ajax_updateMain = True
	
End Function

Function afInsertPattern_ObMeisai(ByVal vstrUpdateDate)
'************************************************************************
'*  関数名      : Function afInsertPattern_ObMeisai()
'*  機能概要    : パターンの登録
'*  引数        : ByVal vstrUpdateDate : 更新日付(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afInsertPattern_ObMeisai = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ] "
	xSql = xSql & "([企業CD]"
	xSql = xSql & ",[発注分類設定単位]"
	xSql = xSql & ",[支援単位]"
	xSql = xSql & ",[業態店舗CD]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[支援ﾊﾟﾀｰﾝ]"
	xSql = xSql & ",[登録方法]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ",?"
	xSql = xSql & ")"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)						'企業CD:Numeric(8, 0)
	Call xParameterList.AddNumeric(apstrObPatternDetail_HacchuBunruiTani, 1, 0)	'発注分類設定単位:Numeric(1, 0)
	Call xParameterList.AddNumeric(apintObPatternDetail_SupportTani, 1, 0)		'支援単位:Numeric(1, 0)
	Call xParameterList.AddNumeric(apintObPatternDetail_GyotaiTenpoCd, 4, 0)	'業態店舗CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(apintObPatternDetail_HacchuBunruiCd, 4, 0)	'発注分類CD:Numeric(4, 0)
	Call xParameterList.AddNumeric(apintObPatternDetail_SupportPattern, 1, 0)	'支援ﾊﾟﾀｰﾝ:Numeric(1, 0)
	Call xParameterList.AddNumeric(apintObPatternDetail_RegistMethod, 1, 0)		'登録方法:Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)							'ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(vstrUpdateDate, 19)							'更新日付…Varchar(19)
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertPattern_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afInsertPattern_ObMeisai = True
	
End Function

Function afUpdatePattern_ObMeisai(ByVal vstrUpdateDate)
'************************************************************************
'*  関数名      : Function afUpdatePattern_ObMeisai()
'*  機能概要    : パターンの更新
'*  引数        : ByVal vstrUpdateDate : 更新日付(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdatePattern_ObMeisai = False
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "UPDATE [M_OB作成支援登録ﾊﾟﾀｰﾝ] SET"
	xSql = xSql & " [支援ﾊﾟﾀｰﾝ] = ?"
	xSql = xSql & ",[登録方法] = ?"
	xSql = xSql & ",[ﾕｰｻﾞID] = ?"
	xSql = xSql & ",[更新日付] = ?"
	xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(apintObPatternDetail_SupportPattern, 1, 0)	'支援ﾊﾟﾀｰﾝ:Numeric(1, 0)
	Call xParameterList.AddNumeric(apintObPatternDetail_RegistMethod, 1, 0)		'登録方法:Numeric(1, 0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)							'ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(vstrUpdateDate, 19)							'更新日付…Varchar(19)
	Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)		'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdatePattern_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	Set xParameterList = Nothing
	
	afUpdatePattern_ObMeisai = True
	
End Function

Function afInsertJyokenList_ObMeisai(ByVal vstrUpdateDate)
'************************************************************************
'*  関数名      : Function afInsertJyokenList_ObMeisai()
'*  機能概要    : リストの登録
'*  引数        : ByVal vstrUpdateDate : 更新日付(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	Dim xFlg
	
	afInsertJyokenList_ObMeisai = False
	
	If apstrObPatternDetail_MenuCode <> "" Then
		xArray = Split(apstrObPatternDetail_MenuCode, vbLf)
		xFlg = True
		For xIdx = 0 To UBound(xArray)
			If Trim(xArray(xIdx)) <> "" Then
				xFlg = False
			End If
		Next
		If xFlg Then
			apstrObPatternDetail_MenuCode = ""
		End If
	End If
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_MenuCode=" & apstrObPatternDetail_MenuCode, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_MenuGroup=" & apstrObPatternDetail_MenuGroup, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_MenuBumon=" & apstrObPatternDetail_MenuBumon, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_MenuBunrui1=" & apstrObPatternDetail_MenuBunrui1, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_MenuBunrui2=" & apstrObPatternDetail_MenuBunrui2, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_Bumon=" & apstrObPatternDetail_Bumon, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_Shiiresaki=" & apstrObPatternDetail_Shiiresaki, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_DaiBunrui=" & apstrObPatternDetail_DaiBunrui, apblnConst_DebugMode)
	Call csOutputLogDebug("afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", "apstrObPatternDetail_ChuBunrui=" & apstrObPatternDetail_ChuBunrui, apblnConst_DebugMode)
	
	Set xParameterList = New ParameterList
	
	'SQL文
	xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件] "
	xSql = xSql & "([ﾊﾟﾀｰﾝID]"
	xSql = xSql & ",[削除条件]"
	xSql = xSql & ",[実績ﾃﾞｰﾀ対象期間]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞ指定条件]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞFROM]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞTO]"
	xSql = xSql & ",[ﾒﾆｭｰ名称]"
	xSql = xSql & ",[ﾚｼﾋﾟ更新日]"
	xSql = xSql & ",[利用可能ﾒﾆｭｰ]"
	xSql = xSql & ",[ﾒﾆｭｰｺｰﾄﾞ入力有無]"
	xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択有無]"
	xSql = xSql & ",[ﾒﾆｭｰ部門選択有無]"
	xSql = xSql & ",[ﾒﾆｭｰ分類1選択有無]"
	xSql = xSql & ",[ﾒﾆｭｰ分類2選択有無]"
	xSql = xSql & ",[部門選択有無]"
	xSql = xSql & ",[仕入先選択有無]"
	xSql = xSql & ",[大分類選択有無]"
	xSql = xSql & ",[中分類選択有無]"
	xSql = xSql & ",[ﾕｰｻﾞID]"
	xSql = xSql & ",[更新日付]"
	xSql = xSql & ")"
	xSql = xSql & " VALUES "
	xSql = xSql & "(?"	'<ﾊﾟﾀｰﾝID, numeric(32,0),>
	Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)
	xSql = xSql & ",?"	'<削除条件, numeric(2,0),>
	Call xParameterList.AddNumeric(cfIIf(apintObPatternDetail_DeleteJyoken = P_CON_DELETE_JYOKEN_NONE, 0, CInt(apstrObPatternDetail_DeleteJyokenKikan)), 2, 0)
	xSql = xSql & ",?"	'<実績ﾃﾞｰﾀ対象期間, numeric(2,0),>
	Call xParameterList.AddNumeric(CInt(apstrObPatternDetail_TaishoKikan), 2, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞ指定条件, numeric(1,0),>
	Call xParameterList.AddNumeric(apintObPatternDetail_MenuCodeShiteiMethod, 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞFROM, varchar(20),>
	Call xParameterList.AddVarchar(apstrObPatternDetail_MenuCodeFrom, 20)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞTO, varchar(20),>
	Call xParameterList.AddVarchar(apstrObPatternDetail_MenuCodeTo, 20)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ名称, varchar(50),>
	Call xParameterList.AddVarchar(apstrObPatternDetail_MenuName, 50)
	xSql = xSql & ",?"	'<ﾚｼﾋﾟ更新日, numeric(1,0),>
	Call xParameterList.AddNumeric(apintObPatternDetail_RecipeUpdDateShitei, 1, 0)
	xSql = xSql & ",?"	'<利用可能ﾒﾆｭｰ, numeric(1,0),>
	Call xParameterList.AddNumeric(apintObPatternDetail_AvailableMenu, 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｺｰﾄﾞ入力有無, numeric(1,0),>
	Call xParameterList.AddNumeric(cfIIf(apstrObPatternDetail_MenuCode = "", 0, 1), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_MenuGroup), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ部門選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_MenuBumon), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ分類1選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_MenuBunrui1), 1, 0)
	xSql = xSql & ",?"	'<ﾒﾆｭｰ分類2選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_MenuBunrui2), 1, 0)
	xSql = xSql & ",?"	'<部門選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_Bumon), 1, 0)
	xSql = xSql & ",?"	'<仕入先選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_Shiiresaki), 1, 0)
	xSql = xSql & ",?"	'<大分類選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_DaiBunrui), 1, 0)
	xSql = xSql & ",?"	'<中分類選択有無, numeric(1,0),>
	Call xParameterList.AddNumeric(afIsExistSelect(apstrObPatternDetail_ChuBunrui), 1, 0)
	xSql = xSql & ",?"	'<ﾕｰｻﾞID, varchar(8),>
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)
	xSql = xSql & ",?"	'<更新日付, varchar(19),>
	Call xParameterList.AddVarchar(vstrUpdateDate, 19)
	xSql = xSql & ")"
	Dim xTempValue
	xTempValue = 0
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	xParameterList.Clear()
	
	If apstrObPatternDetail_MenuCode <> "" Then
		xArray = Split(apstrObPatternDetail_MenuCode, vbLf)
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｺｰﾄﾞ]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[ﾒﾆｭｰCD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",[ﾒﾆｭｰCD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM "
		xSql = xSql & "("
		xFlg = False
		For xIdx = 0 To UBound(xArray)
			If Trim(xArray(xIdx)) <> "" Then
				If xFlg Then
					xSql = xSql & "UNION SELECT ? AS [ﾒﾆｭｰCD]"
				Else
					xSql = xSql & "SELECT ? AS [ﾒﾆｭｰCD]"
					xFlg = True
				End If
				Call xParameterList.AddVarchar(Trim(xArray(xIdx)), 20)	'ﾒﾆｭｰCD…Varchar(20)
			End If
		Next
		xSql = xSql & ") AS TMP"
		If xFlg Then
			'INSERT実行
			If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
				Set xParameterList = Nothing
				Exit Function
			End If
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_MenuGroup) = 1 Then
		xArray = Split(apstrObPatternDetail_MenuGroup, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM [M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_MenuBumon) = 1 Then
		xArray = Split(apstrObPatternDetail_MenuBumon, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ部門]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM "
		xSql = xSql & "(SELECT [企業CD], [ﾒﾆｭｰ部門CD] FROM [M_ﾒﾆｭｰ部門] WITH(NOLOCK)"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT [企業CD], [ﾒﾆｭｰ部門CD] FROM [M_店舗ﾒﾆｭｰ部門] WITH(NOLOCK)"
		xSql = xSql & ") AS メニュー部門"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰ部門CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰ部門CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_MenuBunrui1) = 1 Then
		xArray = Split(apstrObPatternDetail_MenuBunrui1, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[ﾒﾆｭｰ分類区分]"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",1 AS ﾒﾆｭｰ分類区分"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM [M_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 1"
		xSql = xSql & " AND [ﾒﾆｭｰ分類CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰ分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_MenuBunrui2) = 1 Then
		xArray = Split(apstrObPatternDetail_MenuBunrui2, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[ﾒﾆｭｰ分類区分]"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",2 AS ﾒﾆｭｰ分類区分"
		xSql = xSql & ",[ﾒﾆｭｰ分類CD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM [M_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 2"
		xSql = xSql & " AND [ﾒﾆｭｰ分類CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'ﾒﾆｭｰ分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_Bumon) = 1 Then
		xArray = Split(apstrObPatternDetail_Bumon, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_部門]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[部門CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",[部門CD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM "
		xSql = xSql & "("
		xFlg = False
		For xIdx = 0 To UBound(xArray)
			If Trim(xArray(xIdx)) <> "" Then
				If xFlg Then
					xSql = xSql & " UNION SELECT ? AS [部門CD]"
				Else
					xSql = xSql & "SELECT ? AS [部門CD]"
					xFlg = True
				End If
				Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'部門CD…Numeric(4, 0)
			End If
		Next
		xSql = xSql & ") AS TMP"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_Shiiresaki) = 1 Then
		xArray = Split(apstrObPatternDetail_Shiiresaki, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_仕入先]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[仕入先CD]"
		xSql = xSql & ",[配送部門CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",[仕入先CD]"
		xSql = xSql & ",[配送部門CD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM "
		xSql = xSql & "(SELECT [企業CD],[仕入先CD],0 AS 配送部門CD FROM [M_企業仕入先] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [仕入先CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(CLng(Left(Trim(xArray(xIdx)), 8)), 8, 0)	'仕入先CD…Numeric(8, 0)
		Next
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "UNION"
		xSql = xSql & " "
		xSql = xSql & "SELECT [企業CD],0 AS [仕入先CD],[店舗CD] AS 配送部門CD FROM [M_店舗] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [店舗区分] = 2"
		xSql = xSql & " AND [店舗CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(CLng(Right(Trim(xArray(xIdx)), 4)), 4, 0)	'店舗CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		xSql = xSql & ") AS WK仕入先"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_DaiBunrui) = 1 Then
		xArray = Split(apstrObPatternDetail_DaiBunrui, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_大分類]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM [M_大分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'企業CD…Numeric(8, 0)
		xSql = xSql & " AND [大分類CD] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 4, 0)	'大分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	If afIsExistSelect(apstrObPatternDetail_ChuBunrui) = 1 Then
		xArray = Split(apstrObPatternDetail_ChuBunrui, ",")
		xParameterList.Clear()
		'SQL文
		xSql = "INSERT INTO [M_OB作成支援登録ﾊﾟﾀｰﾝ_中分類]"
		xSql = xSql & "([ﾊﾟﾀｰﾝID]"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & ",[中分類CD]"
		xSql = xSql & ",[ﾕｰｻﾞID]"
		xSql = xSql & ",[更新日付]"
		xSql = xSql & ")"
		xSql = xSql & " "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & " ? AS ﾊﾟﾀｰﾝID"
		xSql = xSql & ",[大分類CD]"
		xSql = xSql & ",[中分類CD]"
		xSql = xSql & ",? AS ﾕｰｻﾞID"
		xSql = xSql & ",? AS 更新日付"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Call xParameterList.AddVarchar(apstrLogonUserId, 8)						'ﾕｰｻﾞID…Varchar(8)
		Call xParameterList.AddVarchar(vstrUpdateDate, 19)						'更新日付…Varchar(19)
		xSql = xSql & " FROM [M_中分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [企業CD] = ?"
		Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)							'企業CD…Numeric(8, 0)
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & " AND (([大分類CD] = ? AND [中分類CD] = ?)"
			Else
				xSql = xSql & " OR ([大分類CD] = ? AND [中分類CD] = ?)"
			End If
			Call xParameterList.AddNumeric(CInt(Left(Trim(xArray(xIdx)), 4)), 4, 0)		'大分類CD…Numeric(4, 0)
			Call xParameterList.AddNumeric(CInt(Right(Trim(xArray(xIdx)), 4)), 4, 0)	'中分類CD…Numeric(4, 0)
		Next
		xSql = xSql & ")"
		'INSERT実行
		If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertJyokenList_ObMeisai(obPatternDetail_layer_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
			Set xParameterList = Nothing
			Exit Function
		End If
		xParameterList.Clear()
	End If
	Set xParameterList = Nothing
	
	afInsertJyokenList_ObMeisai = True
	
End Function
%>
