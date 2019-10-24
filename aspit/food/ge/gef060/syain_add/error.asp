<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　　: error.asp
'*  機能概要　　　: エラー画面の表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
<title>従業員検索</title>
</HEAD>

<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<center>
			<font color="red"><strong><%=Request("errorMsg")%></strong></font>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form method="POST" name="frmMenu" target="_parent">
				<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" onclick="top.window.close();" id=button1 name=button1>
			</form>
		</center>

		</td>
	</tr>
</table>
</body>

</html>