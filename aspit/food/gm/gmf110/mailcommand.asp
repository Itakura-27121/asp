<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/12/26 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


function ajTojiruOn(){
	imgTojiru.src="../images/tojiru_on.gif";
}
function ajTojiruOff(){
	imgTojiru.src="../images/tojiru.gif";
}
function ajShinkiOn(){
	imgShinkiimg.src="../images/touroku_on.gif";
}
function ajShinkiOff(){
	imgShinkiimg.src="../images/touroku.gif";
}

function afAskEnd(){
	//プログラム終了確認
	<% csAskEnd "受注お知らせ送信設定" %>
	return true;
}
//-->
</script>
</head>

<body onload="frmIchiran.submit();">
	<table align="center" border="0" cellspacing="0" cellpadding="0" height="">
	<!--新規登録ボタン(使用可)-->
	<tr>
		<td nowrap><a href="#" target="_self" onMouseOver="ajShinkiOn()" onMouseOut="ajShinkiOff()">
		<img src="../images/touroku.gif" name="imgShinkiimg" alt="新規登録" onclick="frmShinki.submit();" border="0" width="90" height="18"></a></td></tr>
	<!--閉じるボタン-->
	<tr valign="middle"><td align="center" NOWRAP>
		<a href="#" target="_self" onMouseOver="ajTojiruOn()" onMouseOut="ajTojiruOff()">
		<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="top.window.close();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
	</table>
	<form action="mailupdate.asp" method="POST" name="frmShinki" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidShiiresaki" value="<%=Request("hidShiiresaki")%>">
	</form>
	<form action="mailList.asp" method="POST" name="frmIchiran" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidShiiresaki" value="<%=Request("hidShiiresaki")%>">
	</form>

</body>
</html>
