<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 002
'*  機能概要　　　: データ無しを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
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
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<title>データベースエラー</title>
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center><font color="red"><strong><%=request("errMsg")%></strong></font>
<p>
<%if cint(request("hidCd")) = 1 then%>
<%'伝票一覧時→ﾒﾆｭｰに戻る%>
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<input type="submit" value="メニューに戻る" style="HEIGHT: 25px; WIDTH: 110px" id="submit1" name="submit1">
</form>
<%else%>
<%'伝票入力時→閉じる%>
<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 110px" onclick="parent.close()">
<%end if%>
</center>
</td></tr></table>
</body>
</html>
