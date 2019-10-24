<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
	'＊＊＊＊＊注意＊＊＊＊＊
	'このサブ画面はgif070にあるものと同じものです by Shido
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim agstrTenpoCd		'店舗CD
	
	agstrTenpoCd = Request("selTenpoList")			'店舗CD
	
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
%>
<%
Sub asEditTable()
	dim apintMenu_From		'検索条件(ﾒﾆｭｰCDFROM)
	dim apintMenu_To		'検索条件(ﾒﾆｭｰCDTO)
	dim apstrMenu_Nm		'検索条件(ﾒﾆｭｰ名称)
	dim apstrSQL				'SQL文格納変数
	Dim apstrWkNew

	
	if Request("txtKana")="" then
		apstrMenu_Nm = ""
	else
		apstrMenu_Nm = Request("txtKana")
	end if
		
	'SQL文
	apstrSQL = "SELECT M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称,M_店舗ﾒﾆｭｰ.売価,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD "
	apstrSQL = apstrSQL & "FROM M_店舗ﾒﾆｭｰ "
	apstrSQL = apstrSQL & "LEFT JOIN (SELECT * FROM WI_ﾒﾆｭｰ予約入力 "
	apstrSQL = apstrSQL & "WHERE WI_ﾒﾆｭｰ予約入力.SESSIONID = '" & Request("agstrWkID") & "' "
	apstrSQL = apstrSQL & "AND WI_ﾒﾆｭｰ予約入力.作成日時 = '" & Request("agstrWkDate") & "') AS ﾒﾆｭｰ予約 "
	apstrSQL = apstrSQL & "ON M_店舗ﾒﾆｭｰ.企業CD = ﾒﾆｭｰ予約.企業CD "
	apstrSQL = apstrSQL & "AND M_店舗ﾒﾆｭｰ.店舗CD = ﾒﾆｭｰ予約.店舗CD "
	apstrSQL = apstrSQL & "AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = ﾒﾆｭｰ予約.ﾒﾆｭｰCD "
	apstrSQL = apstrSQL & "WHERE M_店舗ﾒﾆｭｰ.企業CD = " & Session("wk_ComCD") & " "
	apstrSQL = apstrSQL & "AND M_店舗ﾒﾆｭｰ.店舗CD = " & agstrTenpoCd & " "
	if Request("txtFrom")<>"" then
		apstrSQL = apstrSQL & "AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & Request("txtFrom") & "' "
	end if
	if Request("txtTo")<>"" then
		apstrSQL = apstrSQL & "AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & Request("txtTo") & "' "
	end if
	if apstrMenu_Nm <> "" then
		apstrSQL = apstrSQL & "AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE '%" & apstrMenu_Nm & "%' "
	end if
	apstrSQL = apstrSQL & "AND ﾒﾆｭｰ予約.ﾒﾆｭｰCD IS NULL "
	apstrSQL = apstrSQL & "ORDER BY M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
	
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
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
		<input type="hidden" name="agstrWkID" value="<% = Request("agstrWkID") %>">
		<input type="hidden" name="agstrWkDate" value="<% = Request("agstrWkDate") %>">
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
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
		<input type="hidden" name="agstrWkID" value="<% = Request("agstrWkID") %>">
		<input type="hidden" name="agstrWkDate" value="<% = Request("agstrWkDate") %>">
		</form>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
		<input type="hidden" name="agstrWkID" value="<% = Request("agstrWkID") %>">
		<input type="hidden" name="agstrWkDate" value="<% = Request("agstrWkDate") %>">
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
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
		<input type="hidden" name="agstrWkID" value="<% = Request("agstrWkID") %>">
		<input type="hidden" name="agstrWkDate" value="<% = Request("agstrWkDate") %>">
		</form>
		</body>
		</html>
		<%
	end select %>
<script language="JavaScript">
<!--
function fncSetValue(xMenuCd,xMenuNm,xTanka,xTankaNm,xMenuBumonCd){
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
	<td width="60px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="180px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
	<td width="60px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">単価</font></td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--ﾒﾆｭｰCD-->
			<td width="60px" align="right">
			<a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%=cfSetSpace(agvalTblData(1,apintIndex)) %>','<%=agvalTblData(2,apintIndex) %>','<%=cfChgKingaku(agvalTblData(2,apintIndex)) %>','<%= agvalTblData(3,apintIndex) %>')"><%= agvalTblData(0,apintIndex) %></a></td>
			<!--ﾒﾆｭｰ名称-->
			<td width="180px"><a href="JavaScript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%=cfSetSpace(agvalTblData(1,apintIndex)) %>','<%=agvalTblData(2,apintIndex) %>','<%=cfChgKingaku(agvalTblData(2,apintIndex)) %>','<%= agvalTblData(3,apintIndex) %>')"><%=cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
			<!--ﾒﾆｭｰ売価-->
			<td width="60px" align="right">
			<%=cfChgKingaku(agvalTblData(2,apintIndex)) %>　</td>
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
	<strong><font color="red">処理がタイムアウトになりました。時間をおいて再度実行してください</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
