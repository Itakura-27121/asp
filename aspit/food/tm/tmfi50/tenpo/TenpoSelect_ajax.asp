<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_sql_shokuzai.asp"-->
<%
'************************************************************************
'*  モジュール名    : TenpoSelect_ajax.asp
'*  機能概要        : 店舗セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.11.8  「(ID名)_AddHaisouTenpo」追加 by 吉村
'*                  : Rev 13.12.18 SVR時の動作を既存に合わせるため名称を修正 by 吉村
'*                  : Rev 14.4.9   「(ID名)_IdGyotaiSelect」追加 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		'セレクトボックスのID
	Dim xintMode			'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	'ログオン企業CD
	Dim xstrLogonUserId		'ログオンユーザID
	Dim xintTenpoKubun		'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		'基点日
	Dim xlngSelTenpoCd		'選択企業CD(選択無し時0)
	Dim xstrSelGyotai		'選択業態(選択無し時0)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintFlgTenpoTanka	'店舗単価適用フラグ(0:適用しない 1:適用する 9:全て)
	Dim xintFlgHacchuBunrui	'発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintAddHaisouTenpo	'9999:"配送部門（店舗設定）"の追加フラグ(0:追加しない 1:追加する)
	Dim xintValueType		'値の持ち方（0:店舗INDEX、その他:エラー）
	Dim xblnDebugMode		'デバッグモードフラグ
	Dim xlngLogonTenpoCd	'ログオン店舗CD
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
	xlngSelTenpoCd				= cfRequestToCLng("lngSelTenpoCd", 0)
	xstrSelGyotai				= cfRequestToCStr("strSelGyotai")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintFlgTenpoTanka			= cfRequestToCInt("intFlgTenpoTanka", 9)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintAddHaisouTenpo			= cfRequestToCInt("intAddHaisouTenpo", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_TENPO_SELECT_VALUE_TYPE_INDEX)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xlngLogonTenpoCd			= cfRequestToCLng("lngLogonTenpoCd", 0)
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(TenpoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & ",WK_店舗.店舗名称"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, "0", "0", xParameterList)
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
	

	
	
	If xstrSelGyotai <> "0" Then
		If xFlg Then
			xSql = xSql & " WHERE [M_店舗].[業態CD] = ?"
			xFlg = False
		Else
			xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		End If
		Call xParameterList.AddNumeric(xstrSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
	End If

    '店舗ログイン時
	If xlngLogonTenpoCd <> "0" Then
		If xFlg Then
			xSql = xSql & " WHERE [M_店舗].[店舗CD] = ?"
			xFlg = False
		Else
			xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		End If
		Call xParameterList.AddNumeric(xlngLogonTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)
	Else
	    '対象店舗以外
	    If xlngSelTenpoCd <> "0" Then
		    If xFlg Then
			    xSql = xSql & " WHERE [WK_店舗].[表示順] <> ?"
		        xFlg = False
		    Else
			    xSql = xSql & " AND [WK_店舗].[表示順] <> ?"
		    End If
		    Call xParameterList.AddNumeric(xlngSelTenpoCd, 4, 0)	'店舗CD…Numeric(4, 0)
	    End If	
	End If	
	
	If xintFlgHacchuBunrui = 1 Then
		If xFlg Then
			xSql = xSql & " WHERE EXISTS "
			xFlg = False
		Else
			xSql = xSql & " AND EXISTS "
		End If
		xSql = xSql & "(SELECT * FROM [M_発注分類]"
		xSql = xSql & " WHERE [M_発注分類].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
	End If

    '共通SQL関数用
    Dim xObjArgument
    '共通SQL関数用オブジェクト生成
    Set xObjArgument = New Argument_TenpoShiyoShokuzai	
    xObjArgument.Select_KigyoItem = True
    xObjArgument.Select_ShiiresakiItem = True
	If xFlg Then
		xSql = xSql & " WHERE EXISTS "
	Else
		xSql = xSql & " AND EXISTS "
	End If
	xSql = xSql & " (SELECT * FROM ( " & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument) & ") AS WK_食材一覧"
	xSql = xSql & " WHERE [WK_食材一覧].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & "     AND [WK_食材一覧].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & "     AND WK_食材一覧.開始日 <= CONVERT(VARCHAR,GETDATE(),111)"
	xSql = xSql & "     AND WK_食材一覧.終了日 > CONVERT(VARCHAR,GETDATE(),111)"
	xSql = xSql & "     AND WK_食材一覧.取扱開始日 <= CONVERT(VARCHAR,GETDATE(),111)"
	xSql = xSql & "     AND WK_食材一覧.取扱終了日 >= CONVERT(VARCHAR,GETDATE(),111)"
	xSql = xSql & ")"
    Set xObjArgument = Nothing

	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_店舗.表示順"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(TenpoSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
