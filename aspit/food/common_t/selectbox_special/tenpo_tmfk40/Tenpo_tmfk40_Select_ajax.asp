<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<%
'************************************************************************
'*  モジュール名    : Tenpo_tmfk40_Select_ajax.asp
'*  機能概要        : 店舗セレクトボックスの中身を変更する
'*  備考            : common_t\selectbox_param\tenpo配下から利用
'*  更新履歴        : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		'セレクトボックスのID
	Dim xintMode			'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	'ログオン企業CD
	Dim xstrLogonUserId		'ログオンユーザID
	Dim xintTenpoKubun		'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		'基点日
    Dim xlngSelGyotai       '選択業態CD(選択無し時0)
	Dim xlngSelTenpo		'選択複写元店舗CD(選択無し時0)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintAddHaisouTenpo	'9999:"配送部門（店舗設定）"の追加フラグ(0:追加しない 1:追加する)
	Dim xintValueType		'値の持ち方（0:店舗INDEX、その他:エラー）
	Dim xblnDebugMode		'デバッグモードフラグ
	Dim xlngLogonTenpoCd	'ログオン店舗CD
	'・その他
	Dim xSql
	Dim xParameterList
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	Dim xFlg
	Dim xDBResult

	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCLng("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCLng("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelGyotai				= cfRequestToCLng("lngSelGyotai", 0)
	xlngSelTenpo				= cfRequestToCLng("lngSelTenpo", 0)
	xintFlgNoSelect				= cfRequestToCLng("intFlgNoSelect", 0)
	xintAddHaisouTenpo			= cfRequestToCLng("intAddHaisouTenpo", 0)
	xintValueType				= cfRequestToCLng("intValueType", G_CON_TENPO_SELECT_VALUE_TYPE_INDEX)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCLng("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xlngLogonTenpoCd			= cfRequestToCLng("lngLogonTenpoCd", 0)
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(Tenpo_tmfk40_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & ",WK_店舗.店舗名称"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, "0", "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	
	'選択複写元店舗CD以外
	If xlngSelTenpo <> "0" Then
		If xFlg Then
			xSql = xSql & " WHERE [WK_店舗].[表示順] <> ?"
		    xFlg = False
		Else
			xSql = xSql & " AND [WK_店舗].[表示順] <> ?"
		End If
		Call xParameterList.AddNumeric(xlngSelTenpo, 4, 0)	'店舗CD…Numeric(4, 0)
	End If
	'選択業態CD絞り込み
    If xlngSelGyotai <> "0" Then
        xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		Call xParameterList.AddNumeric(xlngSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
    End If

	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_店舗.表示順"
	
	'SQL実行
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "selectbox_param(Tenpo_tmfk40_Select_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
		Set xParameterList = Nothing
		Call cfCloseDatabase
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
			xValue = "0"
			xText  = "選択無し"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDBResult.RecordCnt > 0 Then
		For xIdx = 0 To UBound(xDBResult.RecordTbl, 2)
			Select Case xintValueType
			Case G_CON_TENPO_SELECT_VALUE_TYPE_INDEX
				xValue = xDBResult.RecordTbl(0, xIdx)
				xText  = xDBResult.RecordTbl(1, xIdx)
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
