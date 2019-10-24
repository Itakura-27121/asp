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

<!--#INCLUDE FILE="FurikaeMokutekiSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : FurikaeMokutekiSelect_ajax.asp
'*  機能概要        : 振替目的セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 13.11.19 新規作成 by 成尾
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*                  : Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId		            'セレクトボックスのID
	Dim xintMode			            'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xlngLogonKigyoCd	            'ログオン企業CD
	Dim xstrLogonUserId		            'ログオンユーザID
	Dim xintTenpoKubun		            '表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay		            '基点日
	Dim xlngSelKigyoCd		            '選択企業CD(選択無し時0)
	Dim xintFlgNoSelect		            '選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintValueType		            '値の持ち方（0:地区CD、1:企業CD8桁+地区CD4桁、その他:エラー）
	Dim xblnDebugMode		            'デバッグモードフラグ
	Dim xlngComType                     '０：本部、店舗 １：本部のみ ２：店舗のみ
    Dim xintHaisouFurikaeTenpoFlg       '配送部門振替店舗制御フラグ
	'・その他
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	Dim xValue
	Dim xText
	Dim xOptionId
	Dim xIdx
	Dim xFurikaeSakiSeigyo
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId		          = cfRequestToCStr("strSelectId")
	xintMode			          = cfRequestToCLng("intMode", 0)
	xlngLogonKigyoCd	          = cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId		          = cfRequestToCStr("strLogonUserId")
	xintTenpoKubun		          = cfRequestToCLng("intTenpoKubun", 9)
	xstrKitenDay		          = cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd		          = cfRequestToCLng("lngSelKigyoCd", 0)
	xintFlgNoSelect		          = cfRequestToCLng("intFlgNoSelect", 0)
	xintHaisouFurikaeTenpoFlg	  = cfRequestToCLng("intHaisouFurikaeTenpoFlg", 0)
	xintValueType		          = cfRequestToCLng("intValueType", P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode		          = (cfRequestToCStr("blnDebugMode") = "True")
	xlngComType                   = cfRequestToCLng("xlngComType", 1)
	
	'--------------------------------------------------------
	' 振替目的リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(FurikaeMokutekiSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [M_振替目的].[企業CD]"
	xSql = xSql & ",[M_振替目的].[振替目的CD]"
	xSql = xSql & ",[M_振替目的].[振替目的]"
	xSql = xSql & ",[M_振替目的].[振替先店舗部門制御]"
	xSql = xSql & " FROM [M_振替目的]"
	xSql = xSql & " WHERE [M_振替目的].[企業CD] = ?"
	Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)			'企業CD:Numeric(8, 0)
	
	xSql = xSql & " AND ([M_振替目的].[振替目的使用制御] = ? OR [M_振替目的].[振替目的使用制御] = ?)"    ''追加
	Select Case CLng(Trim(Session("wk_ComType")))
	    Case 4
	        Call xParameterList.AddNumeric(0, 1, 0) ''店舗表示
	        Call xParameterList.AddNumeric(2, 1, 0)
	    Case Else
	        Call xParameterList.AddNumeric(0, 1, 0) ''本部表示
	        Call xParameterList.AddNumeric(1, 1, 0)
	End Select

    '配送部門振替店舗制御フラグが1の場合
    'NOT (振替先店舗部門制御 = 1 AND 振替先店舗CD、部門CDが表示対象外)
    If xintHaisouFurikaeTenpoFlg = 1 Then
    	xSql = xSql & " AND (   ([M_振替目的].[振替先店舗部門制御] <> 1)"
    	xSql = xSql & "      OR ((    [M_振替目的].[振替先店舗部門制御] = 1)"
	    xSql = xSql & "           AND EXISTS ("
	    xSql = xSql & "                       SELECT *"
	    xSql = xSql & "                         FROM [G_在庫照会対象店舗部門F]"
	    xSql = xSql & "                        WHERE [M_振替目的].[企業CD]       = [G_在庫照会対象店舗部門F].[基準企業CD]"
	    xSql = xSql & "                          AND [M_振替目的].[振替先店舗CD] = [G_在庫照会対象店舗部門F].[表示対象店舗CD]"
	    xSql = xSql & "                      )"
	    xSql = xSql & "         )"
    	xSql = xSql & "     )"
    End If
	
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [M_振替目的].[振替目的CD]"
	
	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "(FurikaeMokutekiSelect_ajax.asp)", "tgf430", xblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
		Set xParameterList = Nothing
		Call cfCloseDatabase
        Response.Clear()
        Response.Write(G_CON_RESULT_CODE_NG)
		Response.End()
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
			xValue = "0"
			'xText  = "選択無し"
			xText  = ""
			xOptionId = "idOption0_" & xstrSelectId
			xFurikaeSakiSeigyo = "0"
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>" name="<% = xFurikaeSakiSeigyo %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
				xFurikaeSakiSeigyo = xDataListTbl(3, xIdx)
			Case P_CON_FURIKAEMOKUTEKI_SELECT_VALUE_TYPE_KIGYO_FURIKAEMOKUTEKI
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
				xFurikaeSakiSeigyo = xDataListTbl(3, xIdx)
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>" name="<% = xFurikaeSakiSeigyo %>"><% = xText %></option><%
		Next
	End If
%>
