<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: kakunin.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)
	
	Dim aglngKigyoCd		'企業CD
	Dim aglngTicketCd		'チケットCD
	Dim agstrTicketNm		'チケット名称
	Dim agintTicketKbn		'チケット区分
	Dim agstrTicketKbnNm	'チケット区分名称
	
	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("WK_ComCD")
	aglngTicketCd = Request("txtTicketCd")
	agstrTicketNm = Request("txtTicketNm")
	agintTicketKbn = Request("selTicketKbn")
	agstrTicketKbnNm = Request("hidTicketKbnNm")
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を削除しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
					<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
	%>
	<table WIDTH="385px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チケットコード</font></td>
		<td nowrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngTicketCd %></label>  
			<input type="hidden" name="txtTicketCd" value="<% = aglngTicketCd %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チケット名称</font></td>    
	    <td nowrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTicketNm %></label>  
			<input type="hidden" name="txtTicketNm" value="<% = agstrTicketNm %>"></td></tr>
	<tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チケット区分</font></td>
	    <td nowrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTicketKbnNm %></label>
			<input type="hidden" name="selTicketKbn" value="<% = agintTicketKbn %>"></td></tr>    	    		       
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<tr>
		<td align="center">
			<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table></form></td></tr>
	</table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="SELECT ﾁｹｯﾄCD,名称,ﾁｹｯﾄ区分 FROM M_売上ﾁｹｯﾄ WHERE 企業CD = " & aglngKigyoCd & " AND ﾁｹｯﾄCD = " & aglngTicketCd
	objRS.Open xStr,objConn

	if err<>0 then
		call asErrorHTML
		exit function
	end if

	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
			<center><font color="red"><strong>チケットコード「<% = aglngTicketCd %>」はすでに登録済みです</strong></font>
			<p>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="txtTicketCd" value="<% = aglngTicketCd %>">
				<input type="hidden" name="txtTicketNm" value="<% = agstrTicketNm %>">
				<input type="hidden" name="selTicketKbn" value="<% = agintTicketKbn %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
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
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="SELECT ﾁｹｯﾄCD,名称,ﾁｹｯﾄ区分 FROM M_売上ﾁｹｯﾄ WHERE 企業CD = " & aglngKigyoCd & " AND ﾁｹｯﾄCD = " & aglngTicketCd
	objRS.Open xStr,objConn

	if err<>0 then
		call asErrorHTML
		exit function
	end if

	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>チケットコード「<% = aglngTicketCd %>」は、ユーザにより<br>
				すでにデータが削除されています</strong></font>	</center></td></tr>
			</table>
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
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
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