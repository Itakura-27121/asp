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
<!--#INCLUDE FILE="../tmfe00/obPatternDetail_layer_ajax_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: obPatternDetail_layer_ajax.asp
'*  機能概要	: ＯＢ登録パターン設定レイヤのajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	Dim objBASP
	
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
	apstrObPatternDetail_GyotaiTenpoName	= cfRequestToCStrWithBASP("strGyotaiTenpoName", objBASP)
	apintObPatternDetail_HacchuBunruiCd		= cfRequestToCInt("intHacchuBunruiCd", 0)
	apstrObPatternDetail_HacchuBunruiName	= cfRequestToCStrWithBASP("strHacchuBunruiName", objBASP)
	apintObPatternDetail_SupportTani		= cfRequestToCInt("intSupportTani", P_CON_SUPPORT_TANI_INDIVIDUAL)
	apintObPatternDetail_SupportPattern		= cfRequestToCInt("intSupportPattern", P_CON_SUPPORT_PATTERN_NYUSHUKKO)
	apintObPatternDetail_RegistMethod		= cfRequestToCInt("intRegistMethod", P_CON_REGIST_METHOD_ADD)
	apstrObPatternDetail_DeleteJyokenKikan	= cfNullToDefault(cfRequestToCStr("strDeleteJyokenKikan"), P_CON_DELETE_JYOKEN_KIKAN_DEFAULT)
	Set objBASP = Nothing
	apstrObPatternDetail_HacchuBunruiTaniName	= afGetHacchuBunruiTaniName(apstrObPatternDetail_HacchuBunruiTani)
	apstrObPatternDetail_SupportPatternName		= afGetSupportPatternName(apintObPatternDetail_SupportPattern, apintObPatternDetail_RegistMethod)
	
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
	If Not afObPatternDetail_layer_ajaxMain() Then
		apintObMeisai_ErrorMessage = MSG_ERR001
	End If
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	
	If apintObMeisai_ErrorMessage <> "" Then
		Call asCreateHtml_CreateMessageHtml(apintObMeisai_ErrorMessage)
	Else
		Call asCreateHtml_ObPatternDetail_layer()
	End If
	
Function afObPatternDetail_layer_ajaxMain()
	Dim xTmpSupportTani
	Dim xTmpSupportPattern
	Dim xTmpRegistMethod
	Dim xTmpSupportPatternName
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xListTbl()
	Dim xIdx
	
	afObPatternDetail_layer_ajaxMain = False
	
	apintObPatternDetail_MenuCodeShiteiMethod	= P_CON_SHITEI_METHOD_VALUE
	apstrObPatternDetail_MenuCodeFrom	= ""
	apstrObPatternDetail_MenuCodeTo		= ""
	apstrObPatternDetail_MenuName		= ""
	apintObPatternDetail_RecipeUpdDateShitei	= P_CON_RECIPE_UPDDATE_SHITEI_NONE
	apintObPatternDetail_AvailableMenu			= P_CON_AVAILABLE_MENU_NONE
	apintObPatternDetail_DeleteJyoken			= P_CON_DELETE_JYOKEN_NONE
	apstrObPatternDetail_TaishoKikan			= P_CON_TAISHO_KIKAN_DEFAULT
	apstrObPatternDetail_MenuCode		= ""
	apstrObPatternDetail_MenuGroup		= "0"
	apstrObPatternDetail_MenuBumon		= "0"
	apstrObPatternDetail_MenuBunrui1	= "0"
	apstrObPatternDetail_MenuBunrui2	= "0"
	apstrObPatternDetail_Bumon			= "0"
	apstrObPatternDetail_Shiiresaki		= "0"
	apstrObPatternDetail_DaiBunrui		= "0"
	apstrObPatternDetail_ChuBunrui		= "0"
	If apstrObPatternDetail_PatternId = "0" Then
		apstrObPatternDetail_UpdateConfirmMessage = "登録します。よろしいですか？"
		afObPatternDetail_layer_ajaxMain = True
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	
	'抽出条件データ
	xSql = "SELECT"
	xSql = xSql & " パターン.[支援単位]"
	xSql = xSql & ",パターン.[支援ﾊﾟﾀｰﾝ]"
	xSql = xSql & ",パターン.[登録方法]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰｺｰﾄﾞ指定条件]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰｺｰﾄﾞFROM]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰｺｰﾄﾞTO]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰ名称]"
	xSql = xSql & ",抽出条件.[ﾚｼﾋﾟ更新日]"
	xSql = xSql & ",抽出条件.[利用可能ﾒﾆｭｰ]"
	xSql = xSql & ",抽出条件.[削除条件]"
	xSql = xSql & ",抽出条件.[実績ﾃﾞｰﾀ対象期間]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰｺｰﾄﾞ入力有無]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰｸﾞﾙｰﾌﾟ選択有無]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰ部門選択有無]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰ分類1選択有無]"
	xSql = xSql & ",抽出条件.[ﾒﾆｭｰ分類2選択有無]"
	xSql = xSql & ",抽出条件.[部門選択有無]"
	xSql = xSql & ",抽出条件.[仕入先選択有無]"
	xSql = xSql & ",抽出条件.[大分類選択有無]"
	xSql = xSql & ",抽出条件.[中分類選択有無]"
	xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ] AS パターン  WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN [M_OB作成支援登録ﾊﾟﾀｰﾝ_抽出条件] AS 抽出条件 WITH(NOLOCK)"
	xSql = xSql & " ON 抽出条件.[ﾊﾟﾀｰﾝID] = パターン.[ﾊﾟﾀｰﾝID]"
	xSql = xSql & " WHERE パターン.[ﾊﾟﾀｰﾝID] = ?"
	Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Call csOutputSqlLogError_Param("afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp):SQL_DATA_NONE", xSql, xParameterList)
		Set xParameterList = Nothing
		Exit Function
	Case Else
		'SQL_SUCCESS
		xTmpSupportTani				= cfTryCInt(xTempTbl(0,0), apintObPatternDetail_SupportTani)
		xTmpSupportPattern			= cfTryCInt(xTempTbl(1,0), apintObPatternDetail_SupportPattern)
		xTmpRegistMethod			= cfTryCInt(xTempTbl(2,0), apintObPatternDetail_RegistMethod)
		apintObPatternDetail_MenuCodeShiteiMethod	= cfTryCInt(xTempTbl(3,0), P_CON_SHITEI_METHOD_VALUE)
		apstrObPatternDetail_MenuCodeFrom			= CStr(cfNullToDefault(xTempTbl(4,0), ""))
		apstrObPatternDetail_MenuCodeTo				= CStr(cfNullToDefault(xTempTbl(5,0), ""))
		apstrObPatternDetail_MenuName				= CStr(cfNullToDefault(xTempTbl(6,0), ""))
		apintObPatternDetail_RecipeUpdDateShitei	= cfTryCInt(xTempTbl(7,0), P_CON_RECIPE_UPDDATE_SHITEI_NONE)
		apintObPatternDetail_AvailableMenu			= cfTryCInt(xTempTbl(8,0), P_CON_AVAILABLE_MENU_NONE)
		If CInt(xTempTbl(9,0)) = P_CON_DELETE_JYOKEN_NONE Then
			apintObPatternDetail_DeleteJyoken = P_CON_DELETE_JYOKEN_NONE
		Else
			apintObPatternDetail_DeleteJyoken = P_CON_DELETE_JYOKEN_AFTER
			apstrObPatternDetail_DeleteJyokenKikan = Right("00" & xTempTbl(9,0), 2)
		End If
		apstrObPatternDetail_TaishoKikan			= Right("00" & xTempTbl(10,0), 2)
		If (xTmpSupportPattern = apintObPatternDetail_SupportPattern) And (xTmpRegistMethod = apintObPatternDetail_RegistMethod) Then
			apstrObPatternDetail_UpdateConfirmMessage = "設定内容を変更します。よろしいですか？"
		Else
			xTmpSupportPatternName = afGetSupportPatternName(xTmpSupportPattern, xTmpRegistMethod)
			apstrObPatternDetail_SupportPatternName = apstrObPatternDetail_SupportPatternName & "<br>（前回・" & xTmpSupportPatternName & "）"
			apstrObPatternDetail_UpdateConfirmMessage = "前回は" & xTmpSupportPatternName & "で登録されていましたが、設定内容を変更してもよろしいですか？"
		End If
	End Select
	xParameterList.Clear()
	
	If CInt(xTempTbl(11,0)) = 1 Then
		'メニューコード(複数)
		xSql = "SELECT"
		xSql = xSql & " [ﾒﾆｭｰCD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｺｰﾄﾞ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_MenuCode = apstrObPatternDetail_MenuCode & vbCrLf
				End If
				apstrObPatternDetail_MenuCode = apstrObPatternDetail_MenuCode & xListTbl(0, xIdx)
			Next
		End Select
		xParameterList.Clear()
	End If
	
	If CInt(xTempTbl(12,0)) = 1 Then
		'メニューグループ
		xSql = "SELECT"
		xSql = xSql & " [ﾒﾆｭｰｸﾞﾙｰﾌﾟCD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_MenuGroup = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_MenuGroup = apstrObPatternDetail_MenuGroup & ", "
				End If
				apstrObPatternDetail_MenuGroup = apstrObPatternDetail_MenuGroup & xListTbl(0, xIdx)
			Next
		End Select
		xParameterList.Clear()
	End If
	If CInt(xTempTbl(13,0)) = 1 Then
		'メニュー部門
		xSql = "SELECT"
		xSql = xSql & " [ﾒﾆｭｰ部門CD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ部門] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_MenuBumon = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_MenuBumon = apstrObPatternDetail_MenuBumon & ", "
				End If
				apstrObPatternDetail_MenuBumon = apstrObPatternDetail_MenuBumon & xListTbl(0, xIdx)
			Next
		End Select
		xParameterList.Clear()
	End If
	If CInt(xTempTbl(14,0)) = 1 Then
		'メニュー分類１
		xSql = "SELECT"
		xSql = xSql & " [ﾒﾆｭｰ分類CD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 1"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_MenuBunrui1 = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_MenuBunrui1 = apstrObPatternDetail_MenuBunrui1 & ", "
				End If
				apstrObPatternDetail_MenuBunrui1 = apstrObPatternDetail_MenuBunrui1 & xListTbl(0, xIdx)
			Next
		End Select
		xParameterList.Clear()
	End If
	If CInt(xTempTbl(15,0)) = 1 Then
		'メニュー分類２
		xSql = "SELECT"
		xSql = xSql & " [ﾒﾆｭｰ分類CD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_ﾒﾆｭｰ分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		xSql = xSql & " AND [ﾒﾆｭｰ分類区分] = 2"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_MenuBunrui2 = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_MenuBunrui2 = apstrObPatternDetail_MenuBunrui2 & ", "
				End If
				apstrObPatternDetail_MenuBunrui2 = apstrObPatternDetail_MenuBunrui2 & xListTbl(0, xIdx)
			Next
		End Select
		xParameterList.Clear()
	End If
	If CInt(xTempTbl(16,0)) = 1 Then
		'部門
		xSql = "SELECT"
		xSql = xSql & " [部門CD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_部門] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_Bumon = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_Bumon = apstrObPatternDetail_Bumon & ", "
				End If
				apstrObPatternDetail_Bumon = apstrObPatternDetail_Bumon & xListTbl(0, xIdx)
			Next
		End Select
		xParameterList.Clear()
	End If
	If CInt(xTempTbl(17,0)) = 1 Then
		'仕入先
		xSql = "SELECT"
		xSql = xSql & " [仕入先CD]"
		xSql = xSql & ",[配送部門CD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_仕入先] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_Shiiresaki = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_Shiiresaki = apstrObPatternDetail_Shiiresaki & ", "
				End If
				apstrObPatternDetail_Shiiresaki = apstrObPatternDetail_Shiiresaki & Right("00000000" & xListTbl(0, xIdx), 8) & Right("0000" & xListTbl(1, xIdx), 4)
			Next
		End Select
		xParameterList.Clear()
	End If
	If CInt(xTempTbl(18,0)) = 1 Then
		'食材大分類
		xSql = "SELECT"
		xSql = xSql & " [大分類CD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_大分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_DaiBunrui = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_DaiBunrui = apstrObPatternDetail_DaiBunrui & ", "
				End If
				apstrObPatternDetail_DaiBunrui = apstrObPatternDetail_DaiBunrui & xListTbl(0, xIdx)
			Next
		End Select
		xParameterList.Clear()
	End If
	If CInt(xTempTbl(19,0)) = 1 Then
		'食材中分類
		xSql = "SELECT"
		xSql = xSql & " [大分類CD]"
		xSql = xSql & ",[中分類CD]"
		xSql = xSql & " FROM [M_OB作成支援登録ﾊﾟﾀｰﾝ_中分類] WITH(NOLOCK)"
		xSql = xSql & " WHERE [ﾊﾟﾀｰﾝID] = ?"
		Call xParameterList.AddNumeric(apstrObPatternDetail_PatternId, 32, 0)	'ﾊﾟﾀｰﾝID:Numeric(32, 0)
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xListTbl, "afObPatternDetail_layer_ajaxMain(obPatternDetail_layer_ajax.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
		Case Else
			'SQL_SUCCESS
			apstrObPatternDetail_ChuBunrui = ""
			For xIdx = 0 To UBound(xListTbl, 2)
				If xIdx > 0 Then
					apstrObPatternDetail_ChuBunrui = apstrObPatternDetail_ChuBunrui & ", "
				End If
				apstrObPatternDetail_ChuBunrui = apstrObPatternDetail_ChuBunrui & Right("0000" & xListTbl(0, xIdx), 4) & Right("0000" & xListTbl(1, xIdx), 4)
			Next
		End Select
		xParameterList.Clear()
	End If
	
	Set xParameterList = Nothing
	
	afObPatternDetail_layer_ajaxMain = True
	
End Function
%>
