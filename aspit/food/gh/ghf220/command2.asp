<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: command2.asp
'*  版数			: 001
'*  機能概要		: コマンドフレームを表示
'*  備考			:
'*  更新履歴		: 2005/10/07 Rev 5.10.7 版数を001とする  by toho大森
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function imgTojiru1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function imgTojiru2()
{
document.imgTojiru.src="../images/tojiru.gif";
}

function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "発注データアップロード" %>
	return true;
}
//-->
</script>
</head>

<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr><td align="center" valign="center">
		<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<!--ﾛｸﾞｲﾝID入力画面に戻るボタン(使用可)-->
			<tr><td align="center" NOWRAP>
				<a href="command.asp#" target="_self" onMouseOver="imgTojiru1()" onMouseOut="imgTojiru2()">
				<img SRC="../../gm/images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="parent.window.close();" border="0" WIDTH="90" HEIGHT="18"></a></td></tr>
		</table>
	</td></tr>
 	</table>

</body>
</html>
