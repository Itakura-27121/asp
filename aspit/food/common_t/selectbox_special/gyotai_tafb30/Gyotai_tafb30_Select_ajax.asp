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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/gyotai_tafb30/Gyotai_tafb30_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : Gyotai_tafb30_Select_ajax.asp
'*  機能概要        : 業態セレクトボックスの中身を変更する
'*  備考            : 
'*  更新履歴        : Rev 15.2.13   No.14_011 ウインズジャパン営業日報 新規作成 by 江崎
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
	Dim xintFlgHacchuBunrui	'発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintValueType		'値の持ち方（0:業態CD、1:企業CD8桁+業態CD4桁、その他:エラー）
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
	Dim xstrWkComType
	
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
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintValueType				= cfRequestToCInt("intValueType", G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE)
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	xstrWkComType               = Trim(Session("wk_ComType"))
	
	'--------------------------------------------------------
	' 表示業態リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(Gyotai_tafb30_Select_ajax.asp):" & err.Description, "Error", "selectbox_special")
		Response.End()
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " [M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"
	xSql = xSql & ",[M_業態].[業態名称]"
	xSql = xSql & " FROM [M_業態]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " [M_店舗]"
	xSql = xSql & "  ON [M_店舗].[企業CD] = [M_業態].[企業CD]"
	xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & " ("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS [WK_店舗]"
	xSql = xSql & "  ON [WK_店舗].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_店舗].[店舗CD]"
	If xintMode <> 0 Then
		xSql = xSql & " WHERE EXISTS "
		xSql = xSql & "(SELECT * FROM [M_店舗]"
		xSql = xSql & " WHERE [M_店舗].[企業CD] = [M_業態].[企業CD]"
		xSql = xSql & " AND [M_店舗].[業態CD] = [M_業態].[業態CD]"
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM ("
		xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
		xSql = xSql & ") AS WK_店舗"
		xSql = xSql & " WHERE WK_店舗.企業CD = [M_店舗].[企業CD]"
		xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
		xSql = xSql & ")"
		xFlg = False
	Else
		xFlg = True
	End If
	If xintFlgHacchuBunrui = 1 Then
		If xFlg Then
			xSql = xSql & " WHERE EXISTS "
		Else
			xSql = xSql & " AND EXISTS "
		End If
		xSql = xSql & "(SELECT * FROM [M_業態発注分類]"
		xSql = xSql & " WHERE [M_業態発注分類].[企業CD] = [M_業態].[企業CD]"
		xSql = xSql & " AND [M_業態発注分類].[業態CD] = [M_業態].[業態CD]"
		xSql = xSql & ")"
	End If

	If xstrWkComType = CON_TENPO Then
		If xFlg Then
			xSql = xSql & " WHERE EXISTS( "
		Else
			xSql = xSql & " AND EXISTS( "
		End If
	    xSql = xSql & "     SELECT 参照店舗区分 "
	    xSql = xSql & "     FROM ( "
	    xSql = xSql & "         SELECT"
	    xSql = xSql & "           M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分"
	    xSql = xSql & "           , M_ﾕｰｻﾞ.企業CD 自企業CD"
	    xSql = xSql & "           , M_ﾕｰｻﾞ.店舗CD 自店舗CD"
	    xSql = xSql & "           , M_閲覧可能店舗.権限対象企業CD 他店舗企業CD"
	    xSql = xSql & "           , M_閲覧可能店舗.権限対象店舗CD 他店舗店舗CD"
	    xSql = xSql & "           , M_店舗.企業CD 全店舗企業CD"
	    xSql = xSql & "           , M_店舗.店舗CD 全店舗店舗CD"
	    xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD"
	    xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象店舗CD "
	    xSql = xSql & "         FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	    xSql = xSql & "           LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	    xSql = xSql & "             ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	    xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	    xSql = xSql & "           INNER JOIN M_ﾕｰｻﾞ "
	    xSql = xSql & "             ON M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	    xSql = xSql & "             AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID "
	    xSql = xSql & "           INNER JOIN M_店舗 "
	    xSql = xSql & "             ON M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	    xSql = xSql & "         WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	    xSql = xSql & "           AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = ? "
	    xSql = xSql & "           AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = ? "
	    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	    Call xParameterList.AddVarchar(xstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	    xSql = xSql & "         UNION ALL "
	    xSql = xSql & "         SELECT M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分"
	    xSql = xSql & "           , M_ﾕｰｻﾞ.企業CD 自企業CD"
	    xSql = xSql & "           , M_ﾕｰｻﾞ.店舗CD 自店舗CD"
	    xSql = xSql & "           , M_閲覧可能店舗.権限対象企業CD 他店舗企業CD"
	    xSql = xSql & "           , M_閲覧可能店舗.権限対象店舗CD 他店舗店舗CD"
	    xSql = xSql & "           , M_店舗.企業CD 全店舗企業CD"
	    xSql = xSql & "           , M_店舗.店舗CD 全店舗店舗CD"
	    xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD"
	    xSql = xSql & "           , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象店舗CD "
	    xSql = xSql & "         FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	    xSql = xSql & "           INNER JOIN M_権限ｸﾞﾙｰﾌﾟ関連付け "
	    xSql = xSql & "             ON M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	    xSql = xSql & "             AND M_ﾌﾟﾛｸﾞﾗﾑ権限.権限ｸﾞﾙｰﾌﾟCD = M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 "
	    xSql = xSql & "           LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	    xSql = xSql & "             ON M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = M_閲覧可能店舗.企業CD "
	    xSql = xSql & "             AND M_権限ｸﾞﾙｰﾌﾟ関連付け.権限ｸﾞﾙｰﾌﾟCD_ﾌﾟﾛｸﾞﾗﾑ制御 = M_閲覧可能店舗.権限ｸﾞﾙｰﾌﾟCD "
	    xSql = xSql & "           INNER JOIN M_ﾕｰｻﾞ "
	    xSql = xSql & "             ON M_ﾕｰｻﾞ.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	    xSql = xSql & "             AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID "
	    xSql = xSql & "           INNER JOIN M_店舗 "
	    xSql = xSql & "             ON M_店舗.企業CD = M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD "
	    xSql = xSql & "         WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	    xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.企業CD = ? "
	    xSql = xSql & "           AND M_権限ｸﾞﾙｰﾌﾟ関連付け.設定ﾕｰｻﾞID = ? "
	    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	    Call xParameterList.AddVarchar(xstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	    xSql = xSql & "           AND NOT EXISTS( "
	    xSql = xSql & "             SELECT"
	    xSql = xSql & "               M_ﾌﾟﾛｸﾞﾗﾑ権限.参照店舗区分"
	    xSql = xSql & "               , M_ﾕｰｻﾞ.企業CD"
	    xSql = xSql & "               , M_閲覧可能店舗.権限対象企業CD"
	    xSql = xSql & "               , M_店舗.企業CD"
	    xSql = xSql & "               , M_ﾌﾟﾛｸﾞﾗﾑ権限.権限対象企業CD "
	    xSql = xSql & "             FROM M_ﾌﾟﾛｸﾞﾗﾑ権限 WITH (NOLOCK) "
	    xSql = xSql & "               LEFT JOIN M_閲覧可能店舗 WITH (NOLOCK) "
	    xSql = xSql & "                 ON M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = M_閲覧可能店舗.企業CD "
	    xSql = xSql & "                 AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = M_閲覧可能店舗.ﾕｰｻﾞID "
	    xSql = xSql & "               INNER JOIN M_ﾕｰｻﾞ "
	    xSql = xSql & "                 ON M_ﾕｰｻﾞ.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	    xSql = xSql & "                 AND M_ﾕｰｻﾞ.ﾕｰｻﾞID = M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID "
	    xSql = xSql & "               INNER JOIN M_店舗 "
	    xSql = xSql & "                 ON M_店舗.企業CD = M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD "
	    xSql = xSql & "             WHERE M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾌﾟﾛｸﾞﾗﾑID = 'tafb30' "
	    xSql = xSql & "               AND M_ﾌﾟﾛｸﾞﾗﾑ権限.企業CD = ? "
	    xSql = xSql & "               AND M_ﾌﾟﾛｸﾞﾗﾑ権限.ﾕｰｻﾞID = ?"
	    Call xParameterList.AddNumeric(xlngLogonKigyoCd, 8, 0)	'ﾛｸﾞｲﾝ企業CD…Numeric(8, 0)
	    Call xParameterList.AddVarchar(xstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID…Varchar(8)
	    xSql = xSql & "           )"
	    xSql = xSql & "       ) WK権限 "
	    xSql = xSql & "     WHERE WK_店舗.企業CD = CASE WHEN 参照店舗区分 = 0 THEN 自企業CD "
	    xSql = xSql & "         WHEN 参照店舗区分 = 1 THEN 他店舗企業CD "
	    xSql = xSql & "         WHEN 参照店舗区分 = 2 THEN 全店舗企業CD "
	    xSql = xSql & "         WHEN 参照店舗区分 = 9 THEN 権限対象企業CD "
	    xSql = xSql & "         END "
	    xSql = xSql & "       AND WK_店舗.店舗CD = CASE WHEN 参照店舗区分 = 0 THEN 自店舗CD "
	    xSql = xSql & "         WHEN 参照店舗区分 = 1 THEN 他店舗店舗CD "
	    xSql = xSql & "         WHEN 参照店舗区分 = 2 THEN 全店舗店舗CD "
	    xSql = xSql & "         WHEN 参照店舗区分 = 9 THEN 権限対象店舗CD "
	    xSql = xSql & "         END"
	    xSql = xSql & "   ) "
    End If

	xSql = xSql & " GROUP BY"
	xSql = xSql & " [M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"
	xSql = xSql & ",[M_業態].[業態名称]"

	xSql = xSql & " ORDER BY"
	xSql = xSql & " MIN([WK_店舗].[表示順])"
	xSql = xSql & ",[M_業態].[企業CD]"
	xSql = xSql & ",[M_業態].[業態CD]"
	
	'SQL実行
	If cfMkArraySearchData_Param(xSql, xParameterList, xDataListCnt, xDataListTbl, "(Gyotai_tafb30_Select_ajax.asp)", "selectbox_special", xblnDebugMode) = SQL_NG Then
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
			xText  = "全ての業態"
			xOptionId = "idOption0_" & xstrSelectId
		%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
	End If
	'DB取得項目から<option>を作成
	If xDataListCnt > 0 Then
		For xIdx = 0 To UBound(xDataListTbl, 2)
			Select Case xintValueType
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE
				xValue = xDataListTbl(1, xIdx)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xIdx
			Case G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI
				xValue = Right("00000000" & xDataListTbl(0, xIdx), 8) & Right("0000" & xDataListTbl(1, xIdx), 4)
				xText  = xDataListTbl(2, xIdx)
				xOptionId = "idOption_" & xstrSelectId & "_" & xValue
			End Select
			'※xOptionIdはValueTypeが一意性を持ち、日本語を含まない場合のみxIdxでなくxValue
			%><option class="opt_<% = xstrSelectId %>" id="<% = xOptionId %>" value="<% = xValue %>"><% = xText %></option><%
		Next
	End If
%>
