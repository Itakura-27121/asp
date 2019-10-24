<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/tenpo_tmf410/Tenpo_tmf410_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : Tenpo_tmf410_Select_ajax.asp
'*  機能概要        : 店舗セレクトボックスの中身を変更する
'*  備考            : ★★★★★★★★★★★★★★★★★★★
'*                  : 標準店舗セレクトのRev 13.12.18から分岐
'*                  : 業態CDによる絞り込みを実装した
'*                  : ★★★★★★★★★★★★★★★★★★★
'*  更新履歴        : Rev 14.2.4   No.13_001 新受発注システム 新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		'セレクトボックスのID
	Dim xintMode			'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	'ログオン企業CD
	Dim xstrLogonUserId		'ログオンユーザID
	Dim xintTenpoKubun		'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		'基点日
	Dim xlngSelKigyoCd		'選択企業CD(選択無し時0)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintFlgTenpoTanka	'店舗単価適用フラグ(0:適用しない 1:適用する 9:全て)
	Dim xintGyotaiCd		'業態CD(指定された業態CDで絞り込む)
	Dim xintAddHaisouTenpo	'9999:"配送部門（店舗設定）"の追加フラグ(0:追加しない 1:追加する)
	Dim xintValueType		'値の持ち方（0:店舗INDEX、その他:エラー）
	Dim xblnDebugMode		'デバッグモードフラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	Dim xFlg
	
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
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintFlgTenpoTanka			= cfRequestToCInt("intFlgTenpoTanka", 9)
	xintGyotaiCd				= cfRequestToCInt("intGyotaiCd", 0)
	xintAddHaisouTenpo			= cfRequestToCInt("intAddHaisouTenpo", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_TENPO_SELECT_VALUE_TYPE_INDEX)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(Tenpo_tmf410_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & ",WK_店舗.店舗名称"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	Select Case xintFlgTenpoTanka
	Case 0	'店舗単価適用しない
		xSql = xSql & " WHERE [M_店舗].[FC区分] = 0"
		xFlg = False
	Case 1	'店舗単価適用する
		xSql = xSql & " WHERE [M_店舗].[FC区分] = 1"
		xFlg = False
	Case Else
		xFlg = True
	End Select
	If xintGyotaiCd > 0 Then
		If xFlg Then
			xSql = xSql & " WHERE [M_店舗].[業態CD] = ?"
		Else
			xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		End If
		Call xParameterList.AddNumeric(xintGyotaiCd, 4, 0)		'業態CD…Numeric(4, 0)
	End If
	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_店舗.表示順"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(Tenpo_tmf410_Select_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
			xText  = "選択無し"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_TENPO_SELECT_VALUE_TYPE_INDEX
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
	If xintAddHaisouTenpo = 1 Then
		'末尾の配送部門（店舗設定）<option>を作成
			xValue = "9999"
			xText  = "配送部門（店舗設定）"
			xOptionId = "idOption_" & xstrSelectId & "_" & xValue
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
%>
