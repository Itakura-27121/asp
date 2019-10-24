<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : command_input.asp
'*  版数　　　　　: 001
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2010/08/05 Ver 001 版数を001とする  by 神田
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

//コマンドボタン動作処理
function afTojiruimg1()
{
document.imgTojiru.src="../images/tojiru_on.gif";
}
function afTojiruimg2()
{
document.imgTojiru.src="../images/tojiru.gif";
}
function askEnd()
{
	//プログラム終了確認
	<%' csAskEnd "業者食材登録" %>
	return true;
}
-->
</script>
</head>

<!--検索-->
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr><td NOWRAP valign=center>
		<!--コマンドボタン-->
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
			<tr>
			    <!--閉じるボタン(使用可)-->
				<td NOWRAP ALIGN="center"><a href="#" target="_self" onMouseOver="afTojiruimg1()" onMouseOut="afTojiruimg2()">
				<img SRC="../images/tojiru.gif" name="imgTojiru" alt="閉じる" onclick="if (askEnd()){parent.window.close();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
			</tr>
		</table>
		</td></tr>
	<!--閉じる-->
	<form action="Javascript:window.close();" method="POST" name="frmTojiru" target="_parent" onsubmit="return false">
	</form>
	</table>

</body>
</html>

