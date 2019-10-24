<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : popcommand.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 単価時間設定(特殊)ｳｨﾝﾄﾞｳのコマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/02/23 Ver 5.0.0 項目追加・変更 by nishimura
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//コマンドボタン動作処理
function imgTojiru1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function imgTojiru2()
{
document.imgTojiru.src="../images/tojiru.gif";
}

//ウィンドウを閉じる
function asWindowClose()
{
    top.window.close();
}
-->
</script>
</head>
<body>
<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="100%">
	<!--閉じるボタン-->
	<tr valign="middle"><td align="center" NOWRAP>
	<a href="popcommand.asp#" target="_self" onMouseOver="imgTojiru1()" onMouseOut="imgTojiru2()">
	<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="asWindowClose();" border="0" WIDTH="90" HEIGHT="18"></a></td>
	</tr>
</table>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</body>
</html>
