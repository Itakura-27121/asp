<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<%
'************************************************************************
'*  モジュール名    : HacchuBunruiTenpoSelect_ajax.asp
'*  機能概要        : 店舗発注分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.4.24 新規作成 by 原田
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
	Dim xstrSelTenpo			'選択店舗(選択無し時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(店舗)が選択無しの場合選択無しのみ)
	Dim xintNoSelectLabelType	'選択なし項目のラベル区分(現在、0:"選択無し"固定)
	Dim xintValueType			'値の持ち方（0:発注分類CD、1:発注分類CD4桁+発注分類名称、2:業態CD4桁+店舗CD4桁+発注分類CD4桁、その他:エラー）
	Dim xblnDebugMode			'デバッグモードフラグ
	Dim xstrYear                '基準日（年)
	Dim xstrMonth               '基準日（月)
	Dim xstrDay                 '基準日（日)
	Dim xblnKizyunFlg           '基準日妥当性
	Dim xstrKizyunDay           '基準日(9999/99/99)
	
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
	xintMstReferType			= cfRequestToCInt("intMstReferType", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonShiiresakiCd		= cfRequestToCLng("lngLogonShiiresakiCd", 0)
	xintLogonEigyoshoCd			= cfRequestToCLng("intLogonEigyoshoCd", 0)
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelTenpo				= cfRequestToCStr("strSelTenpo")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xintNoSelectLabelType		= G_CON_NOSELECT_LABEL_TYPE_DEFAULT
	xintValueType				= cfRequestToCInt("intValueType", G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xstrYear                    = cfRequestToCStr("strYear")
	xstrMonth                   = cfRequestToCStr("strMonth")
	xstrDay                     = cfRequestToCStr("strDay")
	xblnKizyunFlg				= cfRequestToCStr("blnKizyunFlg")
	
	xstrKizyunDay = xstrYear + "/" + xstrMonth + "/" + xstrDay
	
	'--------------------------------------------------------
	' 表示店舗発注分類リスト取得
	'--------------------------------------------------------
	If xintFlgNoSelect = 2 And xstrSelTenpo = "0" Then
		'選択無しのみ
		xDataListCnt = 0
	Else
		'DB接続
		If Not(cfConnectDatabase) Then
			Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunruiTenpoSelect_ajax.asp):" & err.Description, "Error", "selectbox_param")
			Response.End()
		End If
		
		Set xParameterList = New ParameterList
		Select Case xintValueType
		Case G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE, G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE
			'業態店舗CDもMIX
			xSql = "SELECT"
			xSql = xSql & " 0 AS [業態CD]"
			xSql = xSql & ",[店舗CD]"
			xSql = xSql & ",[発注分類CD]"
			xSql = xSql & ",[発注分類名称]"
			xSql = xSql & " FROM [M_発注分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_発注分類].[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = [M_発注分類].[店舗CD]"
			xSql = xSql & ")"
			If xblnFlagMaintenanceOnly Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [M_発注分類制御_仕入先] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_発注分類制御_仕入先].[企業CD] = [M_発注分類].[企業CD]"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[仕入先CD] = ?"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[Key区分] = 1"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[KeyCD] = [M_発注分類].[店舗CD]"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[発注分類CD] = [M_発注分類].[発注分類CD]"
				Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
				xSql = xSql & ")"
			End If
			
			'正しい年月日が入力されている場合
		    If xblnKizyunFlg = "true" And xstrKizyunDay <> "9999/99/99" AND xstrKizyunDay <> "/99/99" Then
                xSql = xSql & "     AND 使用開始日 <= '" & xstrKizyunDay & "'"  '※基準日指定有の場合
                xSql = xSql & "     AND 使用終了日 >= '" & xstrKizyunDay & "'"  '※基準日指定有の場合
		    End If
		    
			xSql = xSql & " "
			xSql = xSql & "UNION ALL"
			xSql = xSql & " "
			xSql = xSql & "SELECT"
			xSql = xSql & " [業態CD]"
			xSql = xSql & ",0 AS [店舗CD]"
			xSql = xSql & ",[発注分類CD]"
			xSql = xSql & ",'(業態)' + [発注分類名称]"
			xSql = xSql & " FROM [M_業態発注分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態発注分類].[企業CD]"
			xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
			xSql = xSql & ")"
			xSql = xSql & ")"
			If xblnFlagMaintenanceOnly Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [M_発注分類制御_仕入先] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_発注分類制御_仕入先].[企業CD] = [M_業態発注分類].[企業CD]"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[仕入先CD] = ?"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[Key区分] = 0"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[KeyCD] = [M_業態発注分類].[業態CD]"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[発注分類CD] = [M_業態発注分類].[発注分類CD]"
				Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
				xSql = xSql & ")"
			End If
			
			'正しい年月日が入力されている場合
		    If xblnKizyunFlg = "true" And xstrKizyunDay <> "9999/99/99" AND xstrKizyunDay <> "/99/99" Then
                xSql = xSql & "     AND 使用開始日 <= '" & xstrKizyunDay & "'"  '※基準日指定有の場合
                xSql = xSql & "     AND 使用終了日 >= '" & xstrKizyunDay & "'"  '※基準日指定有の場合
		    End If
		    
			xSql = xSql & " ORDER BY"
			xSql = xSql & " [業態CD]"
			xSql = xSql & ",[店舗CD]"
			xSql = xSql & ",[発注分類CD]"
		Case Else
			'通常時
			xSql = "SELECT DISTINCT"
			xSql = xSql & " [発注分類CD]"
			xSql = xSql & ",[発注分類名称]"
			xSql = xSql & " FROM [M_発注分類] WITH(NOLOCK)"
			xSql = xSql & " WHERE EXISTS "
			xSql = xSql & "(SELECT * FROM ("
			xSql = xSql & cfGetSelectedTenpoSubQuery_ShiiresakiE(xintMstReferType, xblnFlagMaintenanceOnly, xlngLogonShiiresakiCd, xintLogonEigyoshoCd, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
			xSql = xSql & ") AS WK_店舗"
			xSql = xSql & " WHERE WK_店舗.企業CD = [M_発注分類].[企業CD]"
			xSql = xSql & " AND WK_店舗.店舗CD = [M_発注分類].[店舗CD]"
			xSql = xSql & ")"
			If xblnFlagMaintenanceOnly Then
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT * FROM [M_発注分類制御_仕入先] WITH(NOLOCK)"
				xSql = xSql & " WHERE [M_発注分類制御_仕入先].[企業CD] = [M_発注分類].[企業CD]"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[仕入先CD] = ?"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[Key区分] = 1"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[KeyCD] = [M_発注分類].[店舗CD]"
				xSql = xSql & " AND [M_発注分類制御_仕入先].[発注分類CD] = [M_発注分類].[発注分類CD]"
				Call xParameterList.AddNumeric(xlngLogonShiiresakiCd, 8, 0)	'仕入先CD…Numeric(8, 0)
				xSql = xSql & ")"
			End If
			
			'正しい年月日が入力されている場合
		    If xblnKizyunFlg = "true" And xstrKizyunDay <> "9999/99/99" AND xstrKizyunDay <> "/99/99" Then
                xSql = xSql & "     AND 使用開始日 <= '" & xstrKizyunDay & "'"  '※基準日指定有の場合
                xSql = xSql & "     AND 使用終了日 >= '" & xstrKizyunDay & "'"  '※基準日指定有の場合
		    End If
		    
			xSql = xSql & " ORDER BY"
			xSql = xSql & " [発注分類CD]"
			xSql = xSql & ",[発注分類名称]"
		End Select
		
		'SQL実行
		If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuBunruiTenpoSelect_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
			Case G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE, G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME, G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_NAME
				xValue = Right("0000" & xDataListTbl(0, xIdx), 4) & xDataListTbl(1, xIdx)
				xText  = "(" & xDataListTbl(0, xIdx) & ")" & xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_S_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE, G_CON_HACCHU_BUNRUI_TENPO_SELECT_VALUE_TYPE_GYOTAI_TENPO_CODE
				xValue = Right("0000" & xDataListTbl(0, xIdx), 4) & Right("0000" & xDataListTbl(1, xIdx), 4) & Right("0000" & xDataListTbl(2, xIdx), 4)
				xText  = xDataListTbl(3, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = cfHtmlEncode(xText) %></option><%
		Next
	End If
%>
