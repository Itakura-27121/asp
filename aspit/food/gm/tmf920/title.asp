<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : title.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ?^?C?g???a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2002/07/31 Ver 001 ?A???d001?A?・?e  by ?A?c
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
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>


<body>
<table border="0" cellspacing="0" cellpadding="0" HEIGHT="100%" WIDTH="100%">
 <tr valign="top">
  <td align="left">  
  <table border="0" cellspacing="0" cellpadding="0" HEIGHT="28">
     <tr>
	   <td nowrap width="175px" valign="top">
	    <!--タイトル画像-->
	    <img src="images/tmf920.gif" HEIGHT="40"></td>
     </tr>
  </table>
 </td></tr>
 <tr align="center">
  <td align="left"> 
   <table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
   	<tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		 <font color="white">USER</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="100px" NOWRAP>
		 <% = Session("LogonID") %></td></tr>
	 <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		 <font color="white">企業名</font></td>
		<td colspan="3" bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
	     <% = Session("wk_ComName") %></td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		 <font color="white">店舗名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
	     <% = Session("wk_BrcName") %></td>
	</tr>
  </table>
</td></tr></table> 
</body>
</html>
