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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kamoku/KamokuSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : KamokuSelect_ajax.asp
'*  機能概要        : 科目セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.2.17  新規作成 by 吉村
'*                  : Rev 14.3.20  「(ID名)_CostKubun」を複数指定可能に変更 by 吉村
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
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(企業)が選択無しの場合選択無しのみ)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(0:"選択無し"、1:"指定無し")
	Dim xintValueType			'値の持ち方（0:科目CD、1:企業CD8桁+科目CD4桁、その他:エラー）
	Dim xintSummaryKubun		'集計区分（0:集計科目以外、1:集計科目、9:全て）
	Dim xstrCostKubun			'経費区分（0:仕入、1:経費科目、2:原価科目、9:全て ※カンマ区切りで複数指定可）
	Dim xstrDisplayGyomuKubun	'表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用 ※カンマ区切りで複数指定可）
	Dim xblnDebugMode			'デバッグモードフラグ
	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xArray
	Dim xIdx
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= cfRequestToCInt("intNoSelectLabelType", G_CON_NOSELECT_LABEL_TYPE_DEFAULT)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE)
	xintSummaryKubun			= cfRequestToCInt("intSummaryKubun", G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL)
	xstrCostKubun				= cfRequestToCStr("strCostKubun")
	xstrDisplayGyomuKubun		= cfRequestToCStr("strDisplayGyomuKubun")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	Set objBASP = Nothing
	If CStr(xstrCostKubun) = CStr(G_CON_S_KAMOKU_SELECT_COST_KUBUN_ALL) Then
		xstrCostKubun = ""
	End If
	If CStr(xstrDisplayGyomuKubun) = CStr(G_CON_S_KAMOKU_SELECT_DISPLAY_GYOMU_KUBUN_ALL) Then
		xstrDisplayGyomuKubun = ""
	End If
	
	'--------------------------------------------------------
	' 表示科目リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xlngSelKigyoCd = 0 Then
		'選択無しのみ
		xDataListCnt = 0
	Else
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
		xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_科目].[企業CD]"
		xSql = xSql & ")"
		If xintSummaryKubun < G_CON_KAMOKU_SELECT_SUMMARY_KUBUN_ALL Then
			xSql = xSql & " AND [M_科目].[集計区分] = ?"
			Call xParameterList.AddNumeric(xintSummaryKubun, 1, 0)	'集計区分…Numeric(1, 0)
		End If
		If xstrCostKubun <> "" Then
			xArray = Split(xstrCostKubun, ",")
			xSql = xSql & " AND [M_科目].[経費区分] IN ("
			For xIdx = 0 To UBound(xArray)
				If xIdx = 0 Then
					xSql = xSql & "?"
				Else
					xSql = xSql & ", ?"
				End If
				Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 1, 0)	'経費区分…Numeric(1, 0)
			Next
			xSql = xSql & ")"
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
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(KamokuSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
			Set xParameterList = Nothing
			Call cfCloseDatabase
			Response.End()
		End If
		Set xParameterList = Nothing
		'DB接続解除
		Call cfCloseDatabase
	End If
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	If xintFlgNoSelect > 0 Then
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
			Case G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE, G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU, G_CON_S_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
