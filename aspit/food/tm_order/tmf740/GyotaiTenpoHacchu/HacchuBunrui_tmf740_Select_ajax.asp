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
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_shiiresaki/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../defaultConnection.asp"-->

<%
'************************************************************************
'*  モジュール名    : HacchuBunrui_tmf740_Select_ajax.asp
'*  機能概要        : 発注分類セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 14.4.7   新規作成 by 吉村
'************************************************************************
	'■変数宣言
	'・引継パラメータ
	Dim xstrSelectId			'セレクトボックスのID
	Dim xintMode				'モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR)
	Dim xblnFlagMaintenanceOnly	'メンテナンス企業限定フラグ
	Dim xlngLogonKigyoCd		'ログオン企業CD
	Dim xstrLogonUserId			'ログオンユーザID
	Dim xintTenpoKubun			'表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
	Dim xstrKitenDay			'基点日
	Dim xlngSelKigyoCd			'選択企業CD(選択無し時0)
	Dim xstrSelGyotai			'選択業態(選択無し時0)
	Dim xstrSelTenpo			'選択店舗(選択無し時0)
	Dim xintFlgNoSelect			'選択無し表示フラグ(0:表示しない 1:表示する(初期値))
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
	
	Dim xxKizyunbi
    Dim xxAfter
    Dim xxNow
    Dim xxBefore
    Dim xxOr
    Dim xxHacchu
    Dim xxZaiko
    
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xblnFlagMaintenanceOnly		= (cfRequestToCInt("intFlagMaintenanceOnly", 0) = 1)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelGyotai				= cfRequestToCStr("strSelGyotai")
	xstrSelTenpo				= cfRequestToCStr("strSelTenpo")
	xintFlgNoSelect				= cfRequestToCInt("intFlgNoSelect", 0)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	
	xxKizyunbi  = cfRequestToCStr("strKizyunbi")
    xxAfter     = cfRequestToCStr("strAfter")
    xxNow       = cfRequestToCStr("strNow")
    xxBefore    = cfRequestToCStr("strBefore")
    xxOr        = cfRequestToCStr("strOr")
    xxHacchu    = cfRequestToCStr("strHacchu")
    xxZaiko     = cfRequestToCStr("strZaiko")
	
	'--------------------------------------------------------
	' 店舗発注分類リスト取得
	' ・業態選択なし＋店舗選択なし ＝ 店舗発注分類と店舗に紐付く業態発注分類全件
	' ・業態選択あり＋店舗選択なし ＝ 業態発注分類と選択業態に紐付く店舗発注分類
	' ・              店舗選択あり ＝ 店舗発注分類と選択店舗に紐付く業態発注分類
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(HacchuBunrui_tmf740_Select_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT DISTINCT"
	xSql = xSql & " [表示用発注分類CD]"
	xSql = xSql & ",[表示用発注分類名称]"
	xSql = xSql & " FROM "
	xSql = xSql & "("
	xSql = xSql & "SELECT"
	xSql = xSql & " [業態CD]"
	xSql = xSql & ",0 AS [店舗CD]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[発注分類名称]"
	xSql = xSql & ",'0' + RIGHT('0000' + CONVERT(VARCHAR, [発注分類CD]), 4) AS 表示用発注分類CD"
	xSql = xSql & ",'(業態)[' + CONVERT(VARCHAR, [発注分類CD]) + ']' + [発注分類名称] AS 表示用発注分類名称"
	xSql = xSql & ",[使用開始日]"
	xSql = xSql & ",[使用終了日]"
	xSql = xSql & ",[使用区分]"
	xSql = xSql & " FROM [M_業態発注分類] WITH(NOLOCK)"
	xSql = xSql & " WHERE EXISTS "
	xSql = xSql & "(SELECT * FROM [M_店舗] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態発注分類].[企業CD]"
	xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態発注分類].[業態CD]"
	If (CInt(xintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
		'店舗ユーザ
		xSql = xSql & " AND [M_店舗].[企業CD] = ?"
		xSql = xSql & " AND [M_店舗].[店舗CD] = ?"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
	Else
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
	End If
	If InStr("," & xstrSelTenpo & ",", ",0,") > 0 And xstrSelGyotai <> "0" Then
		'業態選択あり＋店舗選択なし
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		Call xParameterList.AddNumeric(xstrSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
	End If
	xSql = xSql & ")"
	xSql = xSql & " "
	xSql = xSql & "UNION ALL"
	xSql = xSql & " "
	xSql = xSql & "SELECT"
	xSql = xSql & " 0 AS [業態CD]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[発注分類CD]"
	xSql = xSql & ",[発注分類名称]"
	xSql = xSql & ",'1' + RIGHT('0000' + CONVERT(VARCHAR, [発注分類CD]), 4) AS 表示用発注分類CD"
	xSql = xSql & ",'[' + CONVERT(VARCHAR, [発注分類CD]) + ']' + [発注分類名称] AS 表示用発注分類名称"
	xSql = xSql & ",[使用開始日]"
	xSql = xSql & ",[使用終了日]"
	xSql = xSql & ",[使用区分]"
	xSql = xSql & " FROM [M_発注分類] WITH(NOLOCK)"
	If (CInt(xintMode) = 0 And (Trim(Session("wk_ComType")) = CON_TENPO)) Then
		'店舗ユーザ
		xSql = xSql & " WHERE [企業CD] = ?"
		xSql = xSql & " AND [店舗CD] = ?"
		Call xParameterList.AddNumeric(Trim(Session("wk_ComCd")), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Trim(Session("wk_BrcCd")), 4, 0)	'店舗CD…Numeric(4, 0)
		If xblnFlagMaintenanceOnly Then
			xSql = xSql & " AND EXISTS "
			xSql = xSql & "(SELECT * FROM [M_発注分類制御_店舗] WITH(NOLOCK)"
			xSql = xSql & " WHERE [M_発注分類制御_店舗].[企業CD] = [M_発注分類].[企業CD]"
			xSql = xSql & " AND [M_発注分類制御_店舗].[店舗CD] = [M_発注分類].[店舗CD]"
			xSql = xSql & " AND [M_発注分類制御_店舗].[発注分類CD] = [M_発注分類].[発注分類CD]"
			xSql = xSql & ")"
		End If
	Else
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, xstrSelTenpo, xParameterList)
		xSql = xSql & ") AS WK_店舗"
		If InStr("," & xstrSelTenpo & ",", ",0,") > 0 And xstrSelGyotai <> "0" Then
			'業態選択あり＋店舗選択なし
			xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
			xSql = xSql & " ON [M_店舗].[企業CD] = WK_店舗.企業CD"
			xSql = xSql & " AND [M_店舗].[店舗CD] = WK_店舗.店舗CD"
			xSql = xSql & " AND [M_店舗].[業態CD] = ?"
			Call xParameterList.AddNumeric(xstrSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
		End If
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_発注分類].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_発注分類].[店舗CD]"
		xSql = xSql & ")"
	End If
	xSql = xSql & ") AS TMP"
	
	xSql = xSql & " Where 1=1"
	
	'◆基準日が入力済みの場合
	If Left(xxKizyunbi,4) <> "9999" Then
	    
        '使用終了選択時
        If xxAfter <> "true" Then
            xSql = xSql & " AND TMP.使用終了日 >= ?"
            Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)            
        End If
        
        '--使用中選択時
        If xxNow <> "true" Then
            xSql = xSql & " AND ( "
            xSql = xSql & "TMP.使用終了日 < ?"
            Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)
            xSql = xSql & " OR TMP.使用開始日 > ? )"
            Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)            
        End If
        
        '--使用開始前選択時
        If xxBefore <> "true" Then
            xSql = xSql & " AND TMP.使用開始日 <= ? "
            Call xParameterList.AddVarchar(xxKizyunbi,10)   '基準日…Varchar(10)
        End If        
    End If
    
    '◆使用業務区分が入力済みの場合
    If xxOr = "true" OR xxHacchu = "true" OR xxZaiko = "true" Then
        xSql = xSql & " AND( " 
        
        If xxOr = "true" Then
            xSql = xSql & "TMP.使用区分 = 0 "
            If xxHacchu = "true" OR xxZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If xxHacchu = "true" Then
            xSql = xSql & "TMP.使用区分 = 1 "
            If xxZaiko = "true" Then
                xSql = xSql & "OR "
            End If
        End If
        
        If xxZaiko = "true" Then
            xSql = xSql & "TMP.使用区分 = 2 "
        End If
        
        xSql = xSql & " ) " 
    End If       
    
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [表示用発注分類CD]"
	xSql = xSql & ",[表示用発注分類名称]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(HacchuBunrui_tmf740_Select_ajax.asp)", "selectbox_param", xblnDebugMode) = SQL_NG Then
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
	
	If xintFlgNoSelect > 0 Then
		'先頭の選択無し<option>を作成
			xValue = "0"
			xText  = "選択無し"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
				xValue = xDataListTbl(0, xIdx)
				xText  = xDataListTbl(1, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
