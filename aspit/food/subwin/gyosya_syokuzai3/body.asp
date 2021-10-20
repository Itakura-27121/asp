<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  改修時の変更ファイル検出用
'*
'*  更新履歴    : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</head>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>

<%
Sub asEditDefault()
%>
	<body>
	</body>
	</html>
<%
End Sub

'************************************************************************
'*  関数名　　: Sub asEditTable() 
'*  機能概要　: 検索データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'*  更新履歴　: Rev 11.12.20 取扱食材条件追加 by 田坂
'************************************************************************
Sub asEditTable()
	dim apintSyokuzai_From		'検索条件(食材CDFROM)
	dim apintSyokuzai_To		'検索条件(食材CDTO)
	dim apstrSyokuzai_Nm		'検索条件(食材名称)
	dim apstrSQL				'SQL文格納変数
	Dim apstrWkNew
	
	dim apstrShoninFlg			'検索条件(企業未承認  0:含まない 1:含む)
	dim apstrTaisyoDate			'検索条件(最終更新日)
	dim apstrOrderBookFlg		'検索条件(オーダーブック 0:全て 1:設定済 2:未設定)

	if Request("txtFrom")="" then
		apintSyokuzai_From = ""
	else
		apintSyokuzai_From = CStr(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintSyokuzai_To = "ZZZZZZZZZZZZZ"
	else
		apintSyokuzai_To = CStr(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrSyokuzai_Nm = ""
	else
		apstrSyokuzai_Nm = Request("txtKana")
	end if
		
	'2013/05/15 add sato --
	apstrShoninFlg = Request("rdoShonin")
		
		
	if (request("Taisyo_Year") = "0") then
		apstrTaisyoDate = ""
	else
		apstrTaisyoDate = request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) & " " & "00:00:00"
	end if
	
	apstrOrderBookFlg = Request("rdoOrderBook")
	'2013/05/15 add sato --


	'SQL文
	apstrSQL = "SELECT DISTINCT 企業食材CD,企業食材名称"
	apstrSQL = apstrSQL & " FROM M_業者企業食材 " 
	apstrSQL = apstrSQL & " WHERE (M_業者企業食材.業者CD = " & Session("wk_ComCD") & ")"						'実際は仕入先CD

    'コード
	apstrSQL = apstrSQL & " AND (M_業者企業食材.企業食材CD BETWEEN '" & apintSyokuzai_From & "' AND '" & apintSyokuzai_To & "')"
	
    '企業が指定されていれば条件に指定
	if Request.QueryString("cgintSiireCd") <> "NOSELECT" then
		apstrSQL = apstrSQL & " AND (M_業者企業食材.企業CD = " & Request.QueryString("cgintSiireCd") & ")"	'実際は企業CD
	end if

    '食材名称
	if apstrSyokuzai_Nm <> "" then
		apstrSQL = apstrSQL & " AND (M_業者企業食材.業者食材名称 LIKE '%" & apstrSyokuzai_Nm & "%' or M_業者企業食材.企業食材名称 LIKE '%" & apstrSyokuzai_Nm & "%')"
	end if

    '取扱食材
    Select Case Request.Form("rdoDispExpire")
    Case "1"    '取扱中
        apstrSQL = apstrSQL & " AND M_業者企業食材.取扱終了日 >= CONVERT(VARCHAR, GETDATE(), 111)"
    Case "2"    '取扱終了
        apstrSQL = apstrSQL & " AND M_業者企業食材.取扱終了日 < CONVERT(VARCHAR, GETDATE(), 111)"
    End Select
    
	'2013/05/15 add sato --
	apstrSQL = apstrSQL & " AND M_業者企業食材.企業食材CD <> '' "
	
	'企業未承認 
	'【0:含まない】選択時のみ条件追加
	if (apstrShoninFlg = "0") then
		apstrSQL = apstrSQL & "	AND EXISTS "
		apstrSQL = apstrSQL & "			(SELECT 'X'"
		apstrSQL = apstrSQL & "			FROM"
		apstrSQL = apstrSQL & "				M_企業食材 WITH (NOLOCK)"
		apstrSQL = apstrSQL & "			WHERE"
		apstrSQL = apstrSQL & "				M_企業食材.企業CD = M_業者企業食材.企業CD"
		apstrSQL = apstrSQL & "			AND M_企業食材.企業食材CD = M_業者企業食材.企業食材CD"
		apstrSQL = apstrSQL & "			)"
	end if
	
	
	'最終更新日
	if (apstrTaisyoDate <> "") then
		apstrSQL = apstrSQL & " and ISNULL(M_業者企業食材.修正日付,M_業者企業食材.登録日付) >= '" & apstrTaisyoDate & "'"
	end if
	
	'オーダーブック(0:全て 1:設定済 2:未設定)
	if (apstrOrderBookFlg = "1") then
	'1:設定済
		apstrSQL = apstrSQL & "		AND EXISTS"
	elseif (apstrOrderBookFlg = "2") then
	'2:未設定
		apstrSQL = apstrSQL & "		AND NOT EXISTS"
	end if	

	'オーダーブック(0:全て 1:設定済 2:未設定)
	if (apstrOrderBookFlg <> "0") then
	'1:設定済 2:未設定のみ
	
		apstrSQL = apstrSQL & "			("
		apstrSQL = apstrSQL & "			SELECT 'X'"
		apstrSQL = apstrSQL & "			FROM ("
		apstrSQL = apstrSQL & "				SELECT 食材CD"
		apstrSQL = apstrSQL & "				FROM"
		apstrSQL = apstrSQL & "					M_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
		apstrSQL = apstrSQL & "				WHERE"
		apstrSQL = apstrSQL & "					企業CD = " & Request("cgintSiireCd")
		apstrSQL = apstrSQL & "				AND 食材CD = M_業者企業食材.企業食材CD"
		apstrSQL = apstrSQL & "				UNION ALL"
		apstrSQL = apstrSQL & "				SELECT 食材CD"
		apstrSQL = apstrSQL & "				FROM"
		apstrSQL = apstrSQL & "					M_業態ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
		apstrSQL = apstrSQL & "				WHERE"
		apstrSQL = apstrSQL & "					企業CD = " & Request("cgintSiireCd")
		apstrSQL = apstrSQL & "				AND 食材CD = M_業者企業食材.企業食材CD"
		apstrSQL = apstrSQL & "				) AS TMP_ｵｰﾀﾞﾌﾞｯｸ"
		apstrSQL = apstrSQL & "			)"
	end if
	
	'2013/05/15 add sato --
    

	apstrSQL = apstrSQL & " ORDER BY M_業者企業食材.企業食材CD"
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML		
	case else
	'HTML文作成
		call asEditHTML
	end select
End Sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'*  更新履歴　: Rev 11.12.20 取扱食材条件追加 by 田坂
'************************************************************************
	'HTML作成
	%>
	<body>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" disabled>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		<input type="hidden" name="rdoDispExpire" value="<% = Request.Form("rdoDispExpire") %>">

		<input type="hidden" name="rdoShonin" value="<% = Request("rdoShonin") %>">
		<input type="hidden" name="Taisyo_Year" value="<% = Request("Taisyo_Year") %>">
		<input type="hidden" name="Taisyo_Month" value="<% = Request("Taisyo_Month") %>">
		<input type="hidden" name="Taisyo_Day" value="<% = Request("Taisyo_Day") %>">
		<input type="hidden" name="rdoOrderBook" value="<% = Request("rdoOrderBook") %>">

		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		<input type="hidden" name="rdoDispExpire" value="<% = Request.Form("rdoDispExpire") %>">
		
		<input type="hidden" name="rdoShonin" value="<% = Request("rdoShonin") %>">
		<input type="hidden" name="Taisyo_Year" value="<% = Request("Taisyo_Year") %>">
		<input type="hidden" name="Taisyo_Month" value="<% = Request("Taisyo_Month") %>">
		<input type="hidden" name="Taisyo_Day" value="<% = Request("Taisyo_Day") %>">
		<input type="hidden" name="rdoOrderBook" value="<% = Request("rdoOrderBook") %>">

		</form>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		<input type="hidden" name="rdoDispExpire" value="<% = Request.Form("rdoDispExpire") %>">

		<input type="hidden" name="rdoShonin" value="<% = Request("rdoShonin") %>">
		<input type="hidden" name="Taisyo_Year" value="<% = Request("Taisyo_Year") %>">
		<input type="hidden" name="Taisyo_Month" value="<% = Request("Taisyo_Month") %>">
		<input type="hidden" name="Taisyo_Day" value="<% = Request("Taisyo_Day") %>">
		<input type="hidden" name="rdoOrderBook" value="<% = Request("rdoOrderBook") %>">

		</form>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		<input type="hidden" name="rdoDispExpire" value="<% = Request.Form("rdoDispExpire") %>">

		<input type="hidden" name="rdoShonin" value="<% = Request("rdoShonin") %>">
		<input type="hidden" name="Taisyo_Year" value="<% = Request("Taisyo_Year") %>">
		<input type="hidden" name="Taisyo_Month" value="<% = Request("Taisyo_Month") %>">
		<input type="hidden" name="Taisyo_Day" value="<% = Request("Taisyo_Day") %>">
		<input type="hidden" name="rdoOrderBook" value="<% = Request("rdoOrderBook") %>">

		</form>
		</body>
		</html>
		<%
	end select %>
<script language="JavaScript">
<!--
function fncSetValue(apstrSyoCd,apstrSyoNm){
	parent.close();
	<%=Request("cgstrProc") %>
}
//-->
</script>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
Dim apintIndex

	%>
	<table WIDTH="300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = agintTotalData %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</font>
		</td>
	</tr>
	</table>

	<table WIDTH="300px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="110px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="190px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">企業食材名称</font></td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--食材CD-->
			<td width="110px" align="left"><a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%=cfSetSpace(agvalTblData(1,apintIndex)) %>')"><%= agvalTblData(0,apintIndex) %></a></td>
			<!--食材名称-->
			<td width="190px"><a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%=cfSetSpace(agvalTblData(1,apintIndex)) %>')"><%=cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
		</tr>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</table>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています。<br>
	検索をやり直してください。</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
