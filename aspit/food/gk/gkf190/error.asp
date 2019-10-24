<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/03/30 Ver 001 版数を001とする  by toho大森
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
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
<title>エラー画面</title>
</head>

<script language="javascript">
<!--
	history.forward(); 

function asCloseWin()
{
	if (opener==null){
		return true;
	}
	if (opener.closed){
		return true;
	}else{
		opener.close();
	}
}
-->
</script>



<body >
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
<center><font color="red" size="4"><%=request("errMsg")%></font>
<p>
<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" id="qweqwe2" name="btnEnd" onclick="top.window.close();" >
</center>
</td></tr></table>
</body>
</html>
