<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../kigyo/KigyoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : KigyoSelect_ajax.asp
'*  機能概要        : 企業セレクトボックス(仕入先ログイン用)の中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.9.25  仕入先ログイン用追加 新規作成 by 吉村
'*                  : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMstReferType		'マスタ参照区分（0:M_企業選択を参照、1:M_企業仕入先を参照、2:M_仕入先営業所設定）
	Dim xblnFlagMaintenanceOnly	'メンテナンス企業限定フラグ
	Dim xlngLogonShiiresakiCd	'ログオン仕入先CD
	Dim xintLogonEigyoshoCd		'ログオン営業所CD
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintValueType			'値の持ち方（100:企業CD、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
    Dim xFtpNew			    '企業マスタの管理パターンが「専用（トーホー発注）」か否か（M_FTP企業管理_新の企業CDの有無で判別）
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示企業リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(KigyoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT DISTINCT"
	xSql = xSql & " [M_企業].[企業CD]"
	xSql = xSql & ",[M_企業].[企業略称]"
    xSql = xSql & ",CASE WHEN EXISTS"
    xSql = xSql & " (SELECT [M_FTP企業管理_新].[企業CD] FROM [M_FTP企業管理_新]"
    xSql = xSql & " WHERE [M_FTP企業管理_新].[企業CD] = [M_企業].[企業CD]"
    xSql = xSql & ") THEN 1 ELSE 0 END AS FTP企業管理_新"
	xSql = xSql & " FROM [M_企業] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " WHERE WK_店舗.企業CD = [M_企業].[企業CD]"
	xSql = xSql & ")"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_企業].[企業CD]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(KigyoSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
		If xintNoSelectLabelType = G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO Then
			xValue = "-1"
			xText  = cfGetNoSelectLabelName(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO)
			xOptionId = "idOption00_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>" data-ftpnew ="0"><% = xText %></option><%
		Else
			xValue = "0"
			xText  = cfGetNoSelectLabelName(G_CON_NOSELECT_LABEL_TYPE_EVERY_KIGYO)
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>" data-ftpnew ="0"><% = xText %></option><%
		End If
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_S_KIGYO_SELECT_VALUE_TYPE_CODE, G_CON_KIGYO_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
                xFtpNew  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>" data-ftpnew = "<% = xFtpNew %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>
