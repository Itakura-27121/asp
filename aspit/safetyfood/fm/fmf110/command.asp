<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名      : command.asp
'*  版数            : 001
'*  機能概要        : FDB商品情報履歴
'*  備考            :
'*  更新履歴        : 2009/11/4 Rev 9.11.4 新規作成 By 池松
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
<title>商品情報履歴</title>
</head>
<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();

//コマンドボタン動作処理
function afCloseimg1()
{
document.closeimg.src="../images/tojiru_on.gif";
}
function afCloseimg2()
{
document.closeimg.src="../images/tojiru.gif";
}

//[閉じる」ボタン押下時
function afAskEnd()
{
	//プログラム終了確認
	<% csAskEnd "商品情報履歴" %>
	return true;
}

//-->
</script>
</head>
<body>
<form name="frmCommand" action="command.asp" method="post" target="fraCommand">
<table height="100%" width="100%">
<tr>
	<td valign="middle" ALIGN="center">
		<table class="tblCommand" align="center">	
		<tr>
			<td NOWRAP align="center">
				<a href="#" target="_self" onMouseOver="afCloseimg1()" onMouseOut="afCloseimg2()">						
					<img SRC="../images/tojiru.gif" name="closeimg" alt="閉じる" 
						 onclick="if(afAskEnd()){parent.window.close();}" border="0" WIDTH="90" HEIGHT="18"></a>
			</td>
		</tr>
		<!--閉じる-->
		<form action="parent.window.close()" method="POST" name="frmClose">
		</form>
		</table>
	</td>
</tr>
</table>
</body>
</html>

