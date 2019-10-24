<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: テーブルマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/11 Ver 001 版数を001とする  by 志藤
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

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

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
	End select

	call asEditHTML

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
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************

	Dim agblnResultFlg      '検索結果フラグ

	'HTML作成
%>
	<table align="center" border="1" cellpadding="1" cellSpacing="0" width="370px" HEIGHT="26px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
		<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("selTenpoCd") %></label>
			<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>"></td></tr>
	<tr>
		<td noWrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
		<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidTenpoNm") %></label>
			<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
	<tr>
		<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">テーブル№</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtTableNum") %></label>
			<input type="hidden" name="txtTableNum" value="<% = Request("txtTableNum") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">定員</font></td>
		<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtTeiin") %></label>
			<input type="hidden" name="txtTeiin" value="<% = Request("txtTeiin") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋コード</font></td>
		<td noWrap height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("txtHeyaCd") %></label>
			<input type="hidden" name="txtHeyaCd" value="<% = Request("txtHeyaCd") %>"></td></tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋名称</font></td>
		<td noWrap width="260px" height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidHeyaNm") %></label>
			<input type="hidden" name="hidHeyaNm" value="<% = Request("hidHeyaNm") %>"></td></tr>

	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
	<tr>
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin"></td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td></tr>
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
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************

on error resume next

	afTourokuChk = false
	
	if cfConnectDatabase=false then
		call asErrorHTML
		exit function
	end if
	
	'データ重複チェック
	xStr ="SELECT 企業CD FROM M_ﾃｰﾌﾞﾙ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Request("selTenpoCd") 
	xStr = xStr & " AND 部屋CD = " & Request("txtHeyaCd") & " AND [ﾃｰﾌﾞﾙ№] = " & Request("txtTableNum") 
	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if

	if objRS.EOF then
		afTourokuChk = true
	else
		call asDisplayMsg(1)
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
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'************************************************************************

on error resume next

	afKoushinChk = false
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'データ削除チェック
	xStr ="SELECT 企業CD FROM M_ﾃｰﾌﾞﾙ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & Request("selTenpoCd") 
	xStr = xStr & " AND 部屋CD = " & Request("txtHeyaCd") & " AND [ﾃｰﾌﾞﾙ№] = " & Request("txtTableNum") 
	objRS.Open xStr,objConn
	if err<>0 then
		call asDisplayMsg(99)
		exit function
	end if

	if objRS.EOF then
		call asDisplayMsg(2)
		exit function
	else
		afKoushinChk = true
	end if
	'データベース接続解除
	call cfCloseDatabase
	
end function
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "テーブル№「" & Request("txtTableNum") & "」は、すでに登録済みです"
	case 2
		apstrMsg = "テーブル№「" & Request("txtTableNum") & "」は、他のユーザによりデータが削除されています"
	case 99
		apstrMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select	
	
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center>
<%
	if apintMsgCd=1 then
%>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="txtTableNum" value="<% = Request("txtTableNum") %>">
				<input type="hidden" name="txtTeiin" value="<% = Request("txtTeiin") %>">
				<input type="hidden" name="txtHeyaCd" value="<% = Request("txtHeyaCd") %>">
				<input type="hidden" name="hidHeyaNm" value="<% = Request("hidHeyaNm") %>">
				<input type="hidden" name="selTenpoCd" value="<% = Request("selTenpoCd") %>">
				<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
			<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase">
				<input type="hidden" name="selHyoujiKensuList"></form>
<%	
	end if
%>
		</td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>

