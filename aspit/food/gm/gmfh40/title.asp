<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">

<script Language="JavaScript">
<!--

	//ブラウザの戻るボタンを無効化
	history.forward();

-->
</script>
</head>
<body>
 
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap valign="top">
	<!--タイトル画像-->
	<img src="images/gmfh40.gif" width="200" height="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table border="1" cellspacing="1" cellpadding="2" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
<tr>
	<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" width="80px" height="12px">
		<font color="white">USER</font>
	</td>
	<td nowrap colspan="3" bgcolor="<%=MASTER_TABLE_FIELD%>" height="12px" width="100px">
		<%=Session("LogonID")%>&nbsp;
	</td>
</tr>

<tr>
	<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" width="60px" height="12px">
		<font color="white">企業名</font>
	</td>
	<td nowrap bgcolor="<%=MASTER_TABLE_FIELD%>" height="12px">
		<%=Session("wk_ComName")%>&nbsp;
	</td>
</tr>
<tr>
	<td nowrap bgcolor="<%=MASTER_TABLE_TITLE%>" width="60px" height="12px">
		<%If Session("wk_Comtype")="2" Then%>
			<font color="white">営業所名</font>
		<%Else%>
			<font color="white">店舗名</font>
		<%End If%>
	</td>
	<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px">
		<%=Session("wk_BrcName")%>&nbsp;
	</td>
</tr>
</table>
</body>
</html>