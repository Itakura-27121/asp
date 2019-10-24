<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 年度リストを表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/08/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

	<%call asmain 

sub asmain
	'セッションチェック
	if not cfSessionChk then exit sub
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>
	<script Language="JavaScript">
	<!--
		//ブラウザの戻るボタンを無効化
		history.forward();
	-->
	</script>

	<body>

	<form method="POST" name="frmNendo" action="main.asp?hidphase=0" target=main>
	  <center>
	  <table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="76%">
	    <tr>     
	      <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="37%"><font color="white">対象年</font></td> 
	      <td width="70%" bgcolor="<% = MASTER_TABLE_FIELD %>" align=left valign=middle>
	      <select id=1 name="nendo" style="WIDTH:90px"> 
		  
						<option value=<%= year(now) -1%>><%= year(now) - 1%></option> 
						<option selected value=<%= year(now)%>><%= year(now)%></option> 
						<option value=<%= year(now) + 1%>><%= year(now) + 1%></option> 
						<option value=<%= year(now) + 2%>><%= year(now) + 2%></option> 
						<option value=<%= year(now) + 3%>><%= year(now) + 3%></option> 
					</select>年</td>
	    </tr> 
	  </table>
	  </center>
	 </form>
	</body>
<%end sub%>

