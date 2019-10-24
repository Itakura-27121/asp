<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/eigyosho/EigyoshoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : EigyoshoSelect_ajax.asp
'*  機能概要        : 営業所セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.3.20  新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMode				'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xstrLogonUserId			'ログオンユーザID
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xstrSelTenpoIndex		'選択店舗INDEX(選択無し時)
	Dim xstrShiiresaki			'選択発注元仕入先(選択無し時"0")
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(0:"選択無し"、4:"全営業所")
	Dim xintValueType			'値の持ち方（0:営業所CD、1:営業所CD(テキスト部にもコード)、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	Dim xintFlagRefineOnlyKigyo	'絞り込み条件企業限定フラグ(0:店舗でも絞り込む 1:企業のみで絞り込む)
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelTenpoIndex			= cfRequestToCStr("strSelTenpoIndex")
	xstrShiiresaki				= cfRequestToCStr("strShiiresaki")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xintFlagRefineOnlyKigyo		= cfRequestToCInt("intFlagRefineOnlyKigyo", 0)
	
	'--------------------------------------------------------
	' 表示営業所リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(EigyoshoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT DISTINCT"
	xSql = xSql & " [M_仕入先営業所].[営業所CD]"
	xSql = xSql & ",[M_仕入先営業所].[営業所略称]"
	xSql = xSql & ",[M_仕入先営業所].[仕入先CD]"
	xSql = xSql & ",[M_仕入先営業所].[営業所名称]"
	xSql = xSql & " FROM [M_仕入先営業所] WITH(NOLOCK)"
	If CLng(xstrShiiresaki) > 0 Then
		xSql = xSql & " WHERE [仕入先CD] = ?"
		Call xParameterList.AddNumeric(xstrShiiresaki, 8, 0)	'仕入先CD…Numeric(8, 0)
	Else
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM [M_企業仕入先] WITH(NOLOCK)"
		xSql = xSql & " WHERE [M_企業仕入先].[仕入先CD] = [M_仕入先営業所].[仕入先CD]"
		If xintFlagRefineOnlyKigyo = 1 Then
			'企業のみで絞り込み
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, "0", "0", xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業仕入先].[企業CD]"
			xSql = xSql & ")"
		Else
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_店舗仕入先選択]"
			xSql = xSql & " WHERE [M_店舗仕入先選択].[企業CD] = [M_企業仕入先].[企業CD]"
			xSql = xSql & " AND [M_店舗仕入先選択].[仕入先CD] = [M_企業仕入先].[仕入先CD]"
			If xintMode = 0 And (Trim(Session("wk_ComType")) = CON_TENPO) Then
				'店舗ユーザ
				xSql = xSql & " AND [M_店舗仕入先選択].[企業CD] = ?"
				xSql = xSql & " AND [M_店舗仕入先選択].[店舗CD] = ?"
				Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
				Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
			Else
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM ("
				xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, "0", "0", xParameterList)
				xSql = xSql & ") AS WK_店舗"
				xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗仕入先選択].[企業CD]"
				xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗仕入先選択].[店舗CD]"
				xSql = xSql & ")"
			End If
			xSql = xSql & ")"
		End If
		xSql = xSql & ")"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_仕入先営業所].[営業所CD]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(EigyoshoSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
		Set xParameterList = Nothing
		Call cfCloseDatabase
		Response.End()
	End If
	Set xParameterList = Nothing
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintFlgNoSelect = 1 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = cfGetNoSelectLabelName(xintNoSelectLabelType)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_EIGYOSHO_SELECT_VALUE_TYPE_CODE_TEXT
				xValue = xDataListTbl(0, xIdx)
				xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>
