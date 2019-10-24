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
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<%
'************************************************************************
'*  モジュール名    : TenpoBumonSearch_ajax.asp
'*  機能概要        : 店舗検索レイヤーの検索処理を行う【在庫照会機能専用】
'*  備考            : 
'*  更新履歴        : Rev 15.2.19 新規作成 by末永
'*                  : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
	Dim xintTenpoIndex		'選択店舗Index(選択無し時0)
	Dim xintBumonCd			'選択部門CD(選択無し時0)
	Dim xstrInitSelected	'初期選択リスト(カンマ区切り)
	Dim xintFlgNoSelect		'選択無し表示フラグ(0:表示しない 1:表示する)
	Dim xintDispMaxCnt		'1ページ最大表示件数
	Dim xstrTenpoCodeFrom	'検索条件 - 店舗CD From
	Dim xstrTenpoCodeTo		'検索条件 - 店舗CD To
	Dim xstrTenpoName		'検索条件 - 店舗名称
	Dim xstrBumonCodeFrom	'検索条件 - 部門CD From
	Dim xstrBumonCodeTo		'検索条件 - 部門CD To
	Dim xstrBumonName		'検索条件 - 部門名称
	Dim xintPageHoukou		'初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
	Dim xlngRcdNumber		'検索開始レコード位置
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
	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Call csOutputLogTxt(err.number, "cfValidateSessionConnection(TenpoBumonSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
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
	xintTenpoIndex				= cfRequestToCLng("intKijunTenpoCode", 0)
	xintBumonCd					= cfRequestToCLng("intKijunBumonCode", 0)
	xintDispMaxCnt				= cfRequestToCInt("intDispMaxCnt", 10)
	xstrTenpoCodeFrom			= cfRequestToCStr("strTenpoCodeFrom")
	xstrTenpoCodeTo				= cfRequestToCStr("strTenpoCodeTo")
	xstrTenpoName				= cfRequestToCStrWithBASP("strTenpoName", objBASP)
	xstrBumonCodeFrom			= cfRequestToCStr("strBumonCodeFrom")
	xstrBumonCodeTo				= cfRequestToCStr("strBumonCodeTo")	
	xstrBumonName				= cfRequestToCStrWithBASP("strBumonName", objBASP)
	xintPageHoukou				= cfRequestToCInt("intPageHoukou", 0)
	xlngRcdNumber				= cfRequestToCLng("lngRcdNumber", 0)
	xstrSelectedVal				= "," & cfRequestToCStr("strSelectedVal") & ","
	xstrSecond					= cfRequestToCStr("strSecond")
	xblnDebugMode				= (cfRequestToCStr("blnDebugMode") = "True")
	agintDefaultDBConnection	= cfRequestToCInt("intDefaultDBConnection", G_CON_DBCONNECTION_STANDARD)
	If xstrTenpoCodeFrom = "" Then
		xstrTenpoCodeFrom = "0"
	End If
	If xstrTenpoCodeTo = "" Then
		xstrTenpoCodeTo = "9999"
	End If
	If xstrBumonCodeFrom = "" Then
		xstrBumonCodeFrom = "0"
	End If
	If xstrBumonCodeTo = "" Then
		xstrBumonCodeTo = "9999"
	End If
	Set objBASP = Nothing
	
	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "cfConnectDatabase(TenpoSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If
	
	Set xParameterList = New ParameterList
	xSql = "SELECT * FROM ("
	xSql = xSql & " SELECT"
	xSql = xSql & " WK_店舗.表示順 "
	xSql = xSql & ",RIGHT('0000' + LTRIM(STR([M_店舗].[店舗CD])), 4) AS 店舗CD"
	xSql = xSql & ",WK_店舗.店舗名称"
	xSql = xSql & ",RIGHT('0000' + LTRIM(STR([M_部門].[部門CD])), 4) AS 部門CD"
	xSql = xSql & ",[M_部門].[部門名称]"
	xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " INNER JOIN [M_部門]"
	xSql = xSql & " ON [M_部門].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_部門].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_店舗].[企業CD]"
	
	xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(xstrTenpoCodeFrom, 4, 0)	'店舗CDFrom…Numeric(4, 0)
	Call xParameterList.AddNumeric(xstrTenpoCodeTo, 4, 0)	'店舗CDTo…Numeric(4, 0)
	If xstrTenpoName <> "" Then
		xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrTenpoName & "%", 32)	'店舗名称…Varchar(30)
	End If

	xSql = xSql & " AND [M_部門].[部門CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(xstrBumonCodeFrom, 4, 0)	'部門CDFrom…Numeric(4, 0)
	Call xParameterList.AddNumeric(xstrBumonCodeTo, 4, 0)	'部門CDTo…Numeric(4, 0)
	If xstrBumonName <> "" Then
		xSql = xSql & " AND [M_部門].[部門名称] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrBumonName & "%", 32)	'部門名称…Varchar(30)
	End If
	If xintTenpoIndex <> 0 Then
		xSql = xSql & " AND NOT ( [WK_店舗].[表示順] = ? AND [M_部門].[部門CD] = ? )"
		Call xParameterList.AddNumeric(xintTenpoIndex, 4, 0)	'店舗Index…Numeric(4, 0)
		Call xParameterList.AddNumeric(xintBumonCd, 4, 0)	'部門CD…Numeric(4, 0)
	End If
	xSql = xSql & " AND [M_部門].[終了日付] >= ?"
	Call xParameterList.AddVarchar(xstrKitenDay, 10)	'終了日付…Varchar(10)
	If xlngSelKigyoCd <> 0 Then
		xSql = xSql & " AND [M_店舗].[企業CD] = ?"
		Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0) 	
	End If
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT "
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & ",RIGHT ('0000' + LTRIM(STR([M_店舗].[店舗CD])), 4) AS 店舗CD"
	xSql = xSql & ", WK_店舗.店舗名称"
	xSql = xSql & ", '0000' AS 部門CD"
	xSql = xSql & ",CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分] = 2 THEN '未設定' ELSE '' END AS 部門名称"	
	xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " LEFT JOIN [M_部門]"
	xSql = xSql & " ON [M_部門].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_部門].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_店舗].[企業CD]"
	
	xSql = xSql & " WHERE [M_店舗].[店舗CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(xstrTenpoCodeFrom, 4, 0)	'店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(xstrTenpoCodeTo, 4, 0)	'店舗CD…Numeric(4, 0)
	If xstrTenpoName <> "" Then
		xSql = xSql & " AND [M_店舗].[店舗名称] LIKE ?"
		Call xParameterList.AddVarchar("%" & xstrTenpoName & "%", 32)	'店舗名称…Varchar(30)
	End If
	If xintTenpoIndex <> 0 And xintBumonCd = -1 Then
		xSql = xSql & " AND NOT [WK_店舗].[表示順] = ? "
		Call xParameterList.AddNumeric(xintTenpoIndex, 4, 0)	'店舗Index…Numeric(4, 0)
	End If
	xSql = xSql & " AND ((CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分] = 1 THEN [M_部門].[部門CD] ELSE NULL END) IS NULL"		
	xSql = xSql & "       OR ( CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分] = 1 THEN [M_部門].[終了日付] ELSE '9999/99/99' END) <= ?"
	Call xParameterList.AddVarchar(xstrKitenDay, 10)	'終了日付…Varchar(10)
	xSql = xSql & "		)"
	If xlngSelKigyoCd <> 0 Then
		xSql = xSql & " AND [M_店舗].[企業CD] = ?"
		Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0) 	
	End If	

	'終了店舗部門のみの店舗を検索結果から取り除く
	xSql = xSql & " EXCEPT"
	xSql = xSql & " SELECT "
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & ",RIGHT ('0000' + LTRIM(STR([M_店舗].[店舗CD])), 4) AS 店舗CD"
	xSql = xSql & ", WK_店舗.店舗名称"
	xSql = xSql & ", '0000' AS 部門CD"
	xSql = xSql & ", '' AS 部門名称"	
	xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " LEFT JOIN [M_部門]"
	xSql = xSql & " ON [M_部門].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_部門].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " WHERE ( CASE WHEN [M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分] = 1 THEN [M_部門].[終了日付] ELSE '9999/99/99' END) >= ?"
	Call xParameterList.AddVarchar(xstrKitenDay, 10)	'終了日付…Varchar(10)
	'選択基準店舗部門を検索結果から取り除く
	xSql = xSql & " EXCEPT"
	xSql = xSql & " SELECT "
	xSql = xSql & " WK_店舗.表示順"
	xSql = xSql & ",RIGHT ('0000' + LTRIM(STR([M_店舗].[店舗CD])), 4) AS 店舗CD"
	xSql = xSql & ", WK_店舗.店舗名称"
	xSql = xSql & ", '0000' AS 部門CD"
	xSql = xSql & ", '' AS 部門名称"	
	xSql = xSql & ",[M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分]"
	xSql = xSql & " FROM [M_店舗]"
	xSql = xSql & " LEFT JOIN [M_部門]"
	xSql = xSql & " ON [M_部門].[企業CD] = [M_店舗].[企業CD]"
	xSql = xSql & " AND [M_部門].[店舗CD] = [M_店舗].[店舗CD]"
	xSql = xSql & " INNER JOIN "
	xSql = xSql & "("
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(xintMode, xlngLogonKigyoCd, xstrLogonUserId, xintTenpoKubun, xstrKitenDay, xlngSelKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS WK_店舗"
	xSql = xSql & " ON WK_店舗.企業CD = [M_店舗].[企業CD]"
	xSql = xSql & " AND WK_店舗.店舗CD = [M_店舗].[店舗CD]"
	xSql = xSql & " LEFT JOIN [M_在庫ｺﾝﾄﾛｰﾙ]"
	xSql = xSql & " ON [M_在庫ｺﾝﾄﾛｰﾙ].[企業CD] = [M_店舗].[企業CD]"


	If xintTenpoIndex <> 0  Then
		xSql = xSql & " WHERE [WK_店舗].[表示順] = ? "
		Call xParameterList.AddNumeric(xintTenpoIndex, 4, 0)	'店舗Index…Numeric(4, 0)
	Else
		xSql = xSql & " WHERE [M_在庫ｺﾝﾄﾛｰﾙ].[棚卸実施区分] = 2"
	End If	
	If xlngSelKigyoCd <> 0 Then
		xSql = xSql & " AND [M_店舗].[企業CD] = ?"
		Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)	'企業CD…Numeric(8, 0) 	
	End If		
	

	xSql = xSql & ") AS 店舗部門"
	xSql = xSql & " WHERE 店舗部門.[部門CD] BETWEEN ? AND ?"
	Call xParameterList.AddNumeric(xstrBumonCodeFrom, 4, 0)	'部門CDFrom…Numeric(4, 0)
	Call xParameterList.AddNumeric(xstrBumonCodeTo, 4, 0)	'部門CDTo…Numeric(4, 0)	

	xSql = xSql & " ORDER BY"
	xSql = xSql & " 表示順"
	'SQL実行
    xResult = cfSelectPageData_CPT(xSql, xParameterList, xintPageHoukou, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl,  "(TenpoSearch_ajax.asp)", "selectbox_param", xblnDebugMode)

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
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
		'明細HTMLを出力
		Call asTenpoBumonSearch_CreateMeisaiHtml(xResult, xintDispMaxCnt, xlngRcdNumber, xDataListCnt, xDataListTbl, xstrSelectId, xstrSecond)
    Case SQL_DATA_NONE
		'検索データはありませんでした。
		Call asTenpoBumonSearch_CreateMessageHtml(MSG_INF007)
    Case SQL_DATA_DEL
		'ユーザによりデータが削除されています。<br>検索をやり直してください。
		Call asTenpoBumonSearch_CreateMessageHtml(MSG_ERR002)
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResult) Then
		    '処理がタイムアウトになりました。<br>時間をおいて再度実行してください。
		    Call asTenpoBumonSearch_CreateMessageHtml(MSG_ERR001)
        Else
		    'サーバエラーです。
		    Call asTenpoBumonSearch_CreateMessageHtml(MSG_ERR057)
        End If
    End Select
	
End Sub

Sub asTenpoBumonSearch_CreateMessageHtml(ByVal vMessage)
'************************************************************************
'*  関数名      : Sub asTenpoBumonSearch_CreateMessageHtml
'*  機能概要    : メッセージ表示HTMLを出力
'*  引数        : ByVal vMessage : メッセージ(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
<table align="center" width="100%">
<tr>
	<td class="forMessage" align="center"><%= vMessage %></td>
</tr>
</table>
<%
End Sub

Sub asTenpoBumonSearch_CreateMeisaiHtml(ByVal vResult, ByVal vintDispMaxCnt, ByVal vlngRcdNumber, ByVal vDataListCnt, ByVal vDataListTbl(), ByVal vSelectId, ByVal vSecond)
'************************************************************************
'*  関数名      : Sub asTenpoBumonSearch_CreateMeisaiHtml
'*  機能概要    : 明細HTMLを出力
'*  引数        : ByVal vResult         : 検索結果(IN)
'*              : ByVal vblnMultipleFlg : マルチ選択フラグ(IN)
'*              : ByVal vintDispMaxCnt  : 1ページ最大表示件数(IN)
'*              : ByVal vlngRcdNumber   : 検索開始レコード位置(IN)
'*              : ByVal vDataListCnt    : データ件数(IN)
'*              : ByVal vDataListTbl    : データリスト(IN)
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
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
		<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA%>" class="img_button" onclick="afExecuteTenpoBumonSearch<% = vSecond %>(2, <% = vlngRcdNumber %>);">
		<% End If%>
	</td>
	<td align="center" width="50%">
		<% If (xResult = BUTTON_BOTH) Or (xResult = BUTTON_NEXT) Then %>
		<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA%>" class="img_button" onclick="afExecuteTenpoBumonSearch<% = vSecond %>(1, <% = vlngRcdNumber %>);">
		<% End If %>
	</td>
</tr>
</table>

<%'全選択、選択解除ボタン%>
<table width="100%" style="margin-top:10px;">
<tr>
	<td align="left">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL        %>" class="img_button" onclick="afChangeAllCheckbox_TenpoBumonSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', true, '<%=vintDispMaxCnt %>');">
		<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL %>" class="img_button" onclick="afChangeAllCheckbox_TenpoBumonSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', false, '<%=vintDispMaxCnt %>');">
	</td>
</tr>
</table>

<%'明細部%>
<table id="idTenpoSearchArea<% = vSecond %>_MeisaiTable" style="width:100%; margin-bottom:10px;">
<tr>
	<td class="common_search_cell_header" style="text-align:center;" colspan="5">
		件数：<strong><% = vDataListCnt %></strong>件（
		<select onchange="afExecuteTenpoBumonSearch<% = vSecond %>(1, (<% = vintDispMaxCnt %> * (this.value - 2)));">
			<% For xIdx = 1 To xMaxPage %>
			<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xCurrentPage) %>><% = xIdx %></option>
			<% Next %>
		</select>
		 / <% = xMaxPage %>ページ）
	</td>
</tr>
<tr>
	<td class="common_search_cell_header cell_center" width="10%">選択</td>
	<td class="common_search_cell_header cell_center" width="15%">店舗コード</td>
	<td class="common_search_cell_header cell_center" width="30%">店舗名称</td>
	<td class="common_search_cell_header cell_center" width="15%">部門コード</td>
	<td class="common_search_cell_header cell_center" width="*">部門名称</td>

</tr>
<% For xIdx = 0 To UBound(vDataListTbl, 2) %>
<tr>

	<td class="common_search_cell_field cell_center">
		<input type="checkbox" id="idCheck_<% = vSelectId & "_" & xIdx %>" class="chk_<% = vSelectId %>" value="<%= vDataListTbl(1, xIdx) %>"
		 onclick="afOnChangeCheckBox_TenpoBumonSearchMultiSelect<% = vSecond %>('<% = vSelectId %>', this, '<% = vDataListTbl(1, xIdx) %>', '<% = vDataListTbl(2, xIdx) %>', '<% = vDataListTbl(3, xIdx) %>', '<% = vDataListTbl(4, xIdx) %>');"
		 <% = cfCompareToChecked(InStr(xstrSelectedVal, "," & vDataListTbl(1, xIdx) & vDataListTbl(3, xIdx) & ",") <> 0, True) %> />
		 <input type="hidden" id="idTenpoCd_<% = vSelectId & "_" & xIdx %>" value="<% = vDataListTbl(1, xIdx) %>"/>
		 <input type="hidden" id="idTenpoName_<% = vSelectId & "_" & xIdx %>" value="<% = vDataListTbl(2, xIdx) %>"/>
		 <input type="hidden" id="idBumonCd_<% = vSelectId & "_" & xIdx %>" value="<% = vDataListTbl(3, xIdx) %>"/>
		 <input type="hidden" id="idBumonName_<% = vSelectId & "_" & xIdx %>" value="<% = vDataListTbl(4, xIdx) %>"/>
	</td>
	<% If vDataListCnt > 1 Then %>
		<% If vDataListTbl(1, cfIIf(xIdx = 0, 1, xIdx - 1)) = vDataListTbl(1, xIdx) And xIdx <> 0 Then %>
		<td class="common_search_cell_field cell_right"></td>
		<td class="common_search_cell_field cell_left"></td>
		<%Else %>	
		<td class="common_search_cell_field cell_right">
			<% cwStr(CInt(vDataListTbl(1, xIdx))) %>
		</td>
		<td class="common_search_cell_field cell_left">
			<% cwStr(vDataListTbl(2, xIdx)) %>
		</td>
		<%End If %>
	<% Else %>
	<td class="common_search_cell_field cell_right">
		<% cwStr(CInt(vDataListTbl(1, xIdx))) %>
	</td>
	<td class="common_search_cell_field cell_left">
		<% cwStr(vDataListTbl(2, xIdx)) %>
	</td>	
	<% End If %>
	<td class="common_search_cell_field cell_right">
		<%If vDataListTbl(5, xIdx) = "2" Or CInt(vDataListTbl(3, xIdx)) <> 0 Then %>
			<% cwStr(CInt(vDataListTbl(3, xIdx))) %>
		<%End If %>
	</td>
	<td class="common_search_cell_field cell_left">
		<% cwStr(vDataListTbl(4, xIdx)) %>
	</td>

</tr>
<% Next %>
</table>
<input type="hidden" id="idCount_<% = vSelectId %>" value="<% = UBound(vDataListTbl, 2) + 1 %>" />
<%
End Sub
%>
