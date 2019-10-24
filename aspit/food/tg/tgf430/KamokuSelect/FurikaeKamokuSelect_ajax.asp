<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<%
'************************************************************************
'*  モジュール名    : KamokuSelect_ajax.asp
'*  機能概要        : 科目セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.11.19 新規作成 by 成尾
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintValueType			'値の持ち方（0:科目CD、1:企業CD8桁+科目CD4桁、その他:エラー）
	Dim xintSummaryKubun		'集計区分（0:集計科目以外、1:集計科目、9:全て）
	Dim xintCostKubun			'経費区分（0:仕入、1:経費科目、2:原価科目、9:全て）
	Dim xstrDisplayGyomuKubun	'表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用 ※カンマ区切りで複数指定可）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xArray
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCLng("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCLng("intTenpoKubun", G_CON_TENPO_KBN_ALL)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintFlgNoSelect				= cfRequestToCLng("intFlgNoSelect", 0)
	xintValueType				= cfRequestToCLng("intValueType", G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE)
	xintSummaryKubun			= cfRequestToCLng("intSummaryKubun", G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL)
	xintCostKubun				= cfRequestToCLng("intCostKubun", G_CON_KAMOKU_SELECT_COST_KUBUN_ALL)
	xstrDisplayGyomuKubun		= cfRequestToCStr("strDisplayGyomuKubun")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示科目リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(KamokuSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [M_科目].[企業CD]"
	xSql = xSql & ",[M_科目].[科目CD]"
	xSql = xSql & ",[M_科目].[科目名称]"
	xSql = xSql & " FROM [M_科目] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_科目].[企業CD]"
	xSql = xSql & ")"
	If xintSummaryKubun < G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL Then
		xSql = xSql & " AND [M_科目].[集計区分] = ?"
		Call xParameterList.AddNumeric(xintSummaryKubun, 1, 0)	'集計区分…Numeric(1, 0)
	End If
	If xintCostKubun < G_CON_KAMOKU_SELECT_COST_KUBUN_ALL Then
		xSql = xSql & " AND [M_科目].[経費区分] = ?"
		Call xParameterList.AddNumeric(xintCostKubun, 1, 0)		'経費区分…Numeric(1, 0)
	End If
	If xstrDisplayGyomuKubun <> "" Then
		xArray = Split(xstrDisplayGyomuKubun, ",")
		xSql = xSql & " AND [M_科目].[表示業務区分] IN ("
		For xIdx = 0 To UBound(xArray)
			If xIdx = 0 Then
				xSql = xSql & "?"
			Else
				xSql = xSql & ", ?"
			End If
			Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 1, 0)	'表示業務区分…Numeric(1, 0)
		Next
		xSql = xSql & ")"
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_科目].[企業CD]"
	xSql = xSql & ",[M_科目].[科目CD]"
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(KamokuSelect_ajax.asp)", "tgf430", xblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
		Set xParameterList = Nothing
		Call cfCloseDatabase
        Response.Clear()
        Response.Write(cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG))
		Response.End()
    End Select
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
			xValue = "00000000"
			xText  = "食材(商品)に紐づく科目"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
