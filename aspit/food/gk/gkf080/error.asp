<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : Data_none.asp
'*  版数　　　　　: 002
'*  機能概要　　　: データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/21 Ver 001 版数を001とする  by 山本
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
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
<center><b><font color="red"><%=request("errMsg")%></font></b>
<p>
<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" id="qweqwe2" name="btnEnd" onclick="top.window.close();" >
</center>
</td></tr></table>
</body>
</html>
