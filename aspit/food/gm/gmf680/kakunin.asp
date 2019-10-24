<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: M_補助科目のデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim aglngKigyoCd		'企業CD
	
	'メイン
	call Main
	
Sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	
	Select case Request("hidPhase")
	case 7
	'削除
		'データチェック
		if not DelChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red">以下の内容を削除しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "削除"
		call asEditHTML
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
				<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNm = "登録"
		call asEditHTML_Add
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
				<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "更新"
		call asEditHTML
	End select
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
	Dim agblnResultFlg      '検索結果フラグ

	'HTML作成
%>
	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="370px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidKamokuCd") %></label>
				<input type="hidden" name="hidKamokuCd" value="<% = Request("hidKamokuCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidKamokuNm") %></label>
				<input type="hidden" name="hidKamokuNm" value="<% = Request("hidKamokuNm") %>"></td></tr>
		<tr>
			<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHojyoKamokuCd") %></label>
				<input type="hidden" name="hidHojyoKamokuCd" value="<% = Request("hidHojyoKamokuCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHojyoKamokuNm") %></label>
				<input type="hidden" name="hidHojyoKamokuNm" value="<% = Request("hidHojyoKamokuNm") %>"></td></tr>
<!--Del Hayashida 2002/04/01
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入力区分</font></td>
			<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
            <%if Request("hidNyuuryokuKbn") = "0" then%>店舗<%else%>	本部<%end if%>
			</label>
			<input type="hidden" name="hidNyuuryokuKbn" value="<%= Request("hidNyuuryokuKbn") %>"></td></tr>-->
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
Sub asEditHTML_Add()
'************************************************************************
'*  関数名　　: asEditHTML_TOUROKU 
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
'HTML作成
%>

	<table align="center" border="1" cellpadding="0" cellSpacing="0" width="370px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("selKamokuCd") %></label>
				<input type="hidden" name="hidKamokuCd" value="<% = Request("selKamokuCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">科目名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidKamokuNm") %></label>
				<input type="hidden" name="hidKamokuNm" value="<% = Request("hidKamokuNm") %>"></td></tr>
		<tr>
			<td noWrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目コード</font></td>
			<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtHojyoKamokuCd") %></label>
				<input type="hidden" name="hidHojyoKamokuCd" value="<% = Request("txtHojyoKamokuCd") %>"></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">補助科目名称</font></td>
			<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHojyoKamokuNm") %></label>
				<input type="hidden" name="hidHojyoKamokuNm" value="<% = Request("hidHojyoKamokuNm") %>"></td></tr>
<!--Del Hayashida 2002/04/01
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">入力区分</font></td>
			<td noWrap width="100px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>
            <%if Request("hidNyuuryokuKbn") = "0" then%>店舗<%else%>	本部<%end if%>
			</label>
			<input type="hidden" name="hidNyuuryokuKbn" value="<%= Request("hidNyuuryokuKbn") %>"></td></tr>-->
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************

	afTourokuChk = true
	
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="SELECT 補助科目CD FROM M_補助科目" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 科目CD = " & Request("selKamokuCd")  & " AND 補助科目CD = " & Request("txtHojyoKamokuCd")
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red"><strong>補助科目コード「<% = Request("txtHojyoKamokuCd") %>」はすでに登録済みです</strong></font>
			<p>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidKamokuCd" value="<% = Request("selKamokuCd") %>">
					<input type="hidden" name="hidHojyoKamokuCd" value="<% = Request("txtHojyoKamokuCd") %>">
					<input type="hidden" name="hidHojyoKamokuNm" value="<% = Request("hidHojyoKamokuNm") %>">
<!--Del Hayashida 2002/04/01
					<input type="hidden" name="hidNyuuryokuKbn" value="<% = Request("hidNyuuryokuKbn") %>">-->
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="SELECT 補助科目CD FROM M_補助科目" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 科目CD = " & Request("hidKamokuCd") & " AND 補助科目CD = " & Request("hidHojyoKamokuCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>補助科目コード「<% = Request("hidHojyoKamokuCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>

<%
function DelChk()
'************************************************************************
'*  関数名　　: DelChk 
'*  版数　　　: 001
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************

	DelChk = true
	
	call cfConnectDatabase
	
	'データ削除チェック
	
	xStr ="SELECT 補助科目CD FROM M_補助科目"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 科目CD = " & Request("hidKamokuCd")  & " AND 補助科目CD = " & Request("hidHojyoKamokuCd")
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		DelChk = false
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red"><strong>補助科目コード「<% = Request("HojyoKamokuCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase

end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
		</CENTER>
	</body>
	</html>
	<%
end sub
%>