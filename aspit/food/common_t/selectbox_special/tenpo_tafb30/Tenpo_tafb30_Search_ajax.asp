<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_special/tenpo_tafb30/Tenpo_tafb30_Select.asp"-->
<%
'************************************************************************
'*  モジュール名    : Tenpo_tafb30_Search_ajax.asp
'*  機能概要        : 店舗検索レイヤーの検索処理を行う
'*  備考            : 
'*  更新履歴        : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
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
	Dim xstrSelGyotai		'選択業態(選択無し時0)
	Dim xstrInitSelected	'初期選択リスト(カンマ区切り)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintDispMaxCnt		'1ページ最大表示件数
	Dim xstrCodeFrom		'検索条件 - 店舗CD From
	Dim xstrCodeTo			'検索条件 - 店舗CD To
	Dim xstrName			'検索条件 - 店舗名称
	Dim xstrBunsekiGroup	'分析グループ(選択無し時"0")
	Dim xintFlgTenpoTanka	'店舗単価適用フラグ(0:適用しない 1:適用する 9:全て)
	Dim xintFlgHacchuBunrui	'発注分類必須フラグ(0:なし 1:発注分類必須)
	Dim xintPageHoukou		'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber		'検索開始レコード位置
	Dim xblnMultipleFlg		'マルチ選択フラグ
	Dim xstrSelectedVal		'選択店舗の表示順番号
	Dim xstrSecond			'二番目のレイヤの場合"Second"
	Dim xblnDebugMode		'デバッグモードフラグ
	'・その他
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xParameterList
	Dim xstrWkComType
	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t_Select_Param()) Then
		Call csOutputLogTxt(err.number, "cfSessionCheck_t_Select_Param(Tenpo_tafb30_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	xstrSelectId				= cfRequestToCStr("strSelectId")
	xintMode					= cfRequestToCInt("intMode", 0)
	xlngLogonKigyoCd			= cfRequestToCLng("lngLogonKigyoCd", 0)
	xstrLogonUserId				= cfRequestToCStr("strLogonUserId")
	xintTenpoKubun				= cfRequestToCInt("intTenpoKubun", 9)
	xstrKitenDay				= cfRequestToCStr("strKitenDay")
	xlngSelKigyoCd				= cfRequestToCLng("lngSelKigyoCd", 0)
	xstrSelGyotai				= cfRequestToCStr("strSelGyotai")
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xstrCodeFrom				= cfRequestToCStr("strCodeFrom")
	xstrCodeTo					= cfRequestToCStr("strCodeTo")
	xstrName					= cfRequestToCStrWithBASP("strName", objBASP)
	xstrBunsekiGroup			= cfRequestToCInt("strBunsekiGroup", 0)
	xintFlgTenpoTanka			= cfRequestToCInt("intFlgTenpoTanka", 9)
	xintFlgHacchuBunrui			= cfRequestToCInt("intFlgHacchuBunrui", 0)
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xblnMultipleFlg				= (cfRequestToCStr("blnMultipleFlg") = "true")
	xstrSelectedVal				= "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond					= cfRequestToCStr("strSecond")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	If xstrCodeFrom = "" Then
		xstrCodeFrom = "0"
	End If
	If xstrCodeTo = "" Then
		xstrCodeTo = "9999"
	End If
	Set objBASP = Nothing
	xstrWkComType               = Trim(Session("wk_ComType"))
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(Tenpo_tafb30_Search_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT"
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & ",[M_店舗].[店舗CD]"
	xSql = xSql & ",WK_店舗.店舗名称"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(xstrCodeFrom, 4, 0)	'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xstrCodeTo, 4, 0)	'店舗CD…Numeric(4, 0)
	If xstrName <> "" Then
		xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrName & "%", 32)	'店舗名称…Varchar(30)
	End If
	If xstrBunsekiGroup <> "" And xstrBunsekiGroup <> "0" And xstrBunsekiGroup <> "NOSELECT" Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ設定]"
		xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [MT_分析ｸﾞﾙｰﾌﾟ]"
		xSql = xSql & " WHERE [MT_分析ｸﾞﾙｰﾌﾟ].[企業CD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD]"
		xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ].[分析ｸﾞﾙｰﾌﾟCD] = [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD]"
		xSql = xSql & ")"
		xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[企業CD] = ?"
		xSql = xSql & " AND [MT_分析ｸﾞﾙｰﾌﾟ設定].[分析ｸﾞﾙｰﾌﾟCD] = ?"
		xSql = xSql & ")"
		Call xParameterList.AddNumeric(Left(xstrBunsekiGroup, 8), 8, 0)	'企業CD…Numeric(8, 0)
		Call xParameterList.AddNumeric(Right(xstrBunsekiGroup, 4), 4, 0)	'分析ｸﾞﾙｰﾌﾟCD…Numeric(4, 0)
	End If
	Select Case xintFlgTenpoTanka
	Case 0	'店舗単価適用しない
		xSql = xSql & " AND [M_店舗].[FC区分] = 0"
	Case 1	'店舗単価適用する
		xSql = xSql & " AND [M_店舗].[FC区分] = 1"
	End Select
	If xstrSelGyotai <> "0" Then
		xSql = xSql & " AND [M_店舗].[業態CD] = ?"
		Call xParameterList.AddNumeric(xstrSelGyotai, 4, 0)	'業態CD…Numeric(4, 0)
	End If
	If xintFlgHacchuBunrui = 1 Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT * FROM [M_発注分類]"
		xSql = xSql & " WHERE [M_発注分類].[企業CD] = [M_店舗].[企業CD]"
		xSql = xSql & " AND [M_発注分類].[店舗CD] = [M_店舗].[店舗CD]"
		xSql = xSql & ")"
	End If
	
	If xstrWkComType = CON_TENPO Then	
		xSql = xSql & "  AND EXISTS( "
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
	xSql = xSql & " ORDER BY"
	xSql = xSql & " WK_店舗.表示順"
	'SQL実行
	xResult = cfMkSearchTbl_Param(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(Tenpo_tafb30_Search_ajax.asp)", "selectbox_param", xblnDebugMode)
	Set xParameterList = Nothing
	
	'DB接続解除
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	Select Case xResult
	Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call csTenpo_tafb30_Search_CreateMessageHtml(MSG_INF007)
	Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call csTenpo_tafb30_Search_CreateMessageHtml(MSG_ERR002)
	Case SQL_NG
		'処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		Call csTenpo_tafb30_Search_CreateMessageHtml(MSG_ERR001)
	Case Else
		'明細HTMLを出力
		Call csTenpo_tafb30_Search_CreateMeisaiHtml(xResult, xblnMultipleFlg, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
	End Select
	
End Sub

Sub csTenpo_tafb30_Search_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub csTenpo_tafb30_Search_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub csTenpo_tafb30_Search_CreateMeisaiHtml(ByVal vResult, ByVal vblnMultipleFlg, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub csTenpo_tafb30_Search_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.1.20   No.14_011 ウインズジャパン営業日報 新規作成 by 安田
'************************************************************************
	Dim xCurrentPage	'現在ページ
	Dim xMaxPage		'総ページ数
	Dim xIdx
	xCurrentPage = CLng(vlngRcdNumber)/CLng(vintDispMaxCnt) + 1
	xMaxPage = (CLng(vDataListCnt) + CLng(vintDispMaxCnt) - 1) \ CLng(vintDispMaxCnt)
%>

<%'次へ、前へボタン%>
<table align="center" width="100%">
<tr>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_BACK) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="cfExecuteTenpo_tafb30_Search<% = vSecond %>(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="cfExecuteTenpo_tafb30_Search<% = vSecond %>(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<% If vblnMultipleFlg Then %>
<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="cfChangeAllCheckbox_Tenpo_tafb30_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true);">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="cfChangeAllCheckbox_Tenpo_tafb30_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false);">
	</td>
</tr>
</table>
<% End If %>

<%'明細部%>
<table id="idTenpo_tafb30_SearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="<% = cfIIf(vblnMultipleFlg, 3, 2) %>">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="cfExecuteTenpo_tafb30_Search<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_header" width="5%"></td>
	<td class="common_search_cell_header" width="15%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% Else %>
	<td class="common_search_cell_header" width="20%">コード</td>
	<td class="common_search_cell_header" width="*">名称</td>
	<% End If %>
</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2) %>
<tr>
	<% If vblnMultipleFlg Then %>
	<td class="common_search_cell_field">
		<input type="checkbox" id="idCheck_<% = vSelectId & "_" & vDataListTbl(0, xIdx) %>" class="chk_<% = vSelectId %>" value="<%= vDataListTbl(0, xIdx) %>"
		 onclick="cfOnChangeCheckBox_Tenpo_tafb30_SearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this.checked, this.value);"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & vDataListTbl(0, xIdx) & ",") <> 0, True) %> />
	</td>
	<td class="common_search_cell_field cell_right">
		<%= vDataListTbl(1, xIdx)%>
	</td>
	<td class="common_search_cell_field cell_left">
		<%= vDataListTbl(2, xIdx)%>
	</td>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<span class="forLinkText" onclick="cfOnClickLink_Tenpo_tafb30_Search<% = vSecond %>('<% = vSelectId %>', <%= vDataListTbl(0, xIdx)%>);">
			<%= vDataListTbl(1, xIdx)%>
		</span>
	</td>
	<td class="common_search_cell_field cell_left">
		<span class="forLinkText" onclick="cfOnClickLink_Tenpo_tafb30_Search<% = vSecond %>('<% = vSelectId %>', <%= vDataListTbl(0, xIdx)%>);">
			<%= vDataListTbl(2, xIdx)%>
		</span>
	</td>
	<% End If %>
</tr>
<% Next %>
<%
End Sub
%>
