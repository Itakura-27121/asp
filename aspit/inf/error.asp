<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴        : 2009/08/27 Rev 9.8.27 新規作成  by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<title>ＡＳＰＩＴからのお知らせ</title>
</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<body style="margin:0px;">
<table cellspacing="0" cellpadding="0" border="0" width="750">
	<tr><td>
	<% if cstr(SESSION("ComType")) = CON_ASPIT then %>
	<img Src="../image/header/mnt-i.gif" WIDTH="776" HEIGHT="55">
	<% else %>
	<img Src="../image/header/pwd-s.gif" WIDTH="776" HEIGHT="55">
	<% end if %>
	</td></tr>
	<tr><td width="100%">&nbsp;</td></tr>
	<tr><td>
	<table width="750" border="0" cellspacing="0" cellpadding="0"> 
		<tr>
			<form action="../portal/default.asp" method="post" id="form1" name="form1" target="_parent">
			<td align="left">&nbsp;&nbsp;	
				<input type="image" src="../Image/button/top-go.gif" id="image1" name="image1" alt="TOPへ戻る" WIDTH="85">
			</td>
	</tr>
	<tr align="center">
		<td NOWRAP align="center" height="250">
		<%
		select case Request("errorCd")
		case "99"
		'データベースエラー処理
			%>
			<font color="red"><strong>データベースエラー<br><br>管理者に連絡してください。</strong></font>
			<%
		case "999"
		'その他
			%>
			<font color="red"><strong>処理がタイムアウトになりました。<br><br>時間をおいて再度実行してください。</strong></font>
			<%
		end select
		%>
		</td>
	</tr>
	</table>
	</td></tr>
</table>
</body>
</html>
