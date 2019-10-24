<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : wait.asp
'*  機能概要　　　: 待ち画面
'*  備考　　　　　:
'*  更新履歴　　　: Rev.12.6.22 新規作成 by 田坂
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><%=Request("message")%>中 -- 終了まで操作をしないで下さい</title>
</head>
<body bgcolor=Black>
<TABLE WIDTH="100%" height="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<TR align=center><TD NOWRAP>
<marquee><strong><font size="4" color=DarkOrange>
只今<%=Request("message")%>中です。<%=Request("message")%>終了までそのままお待ちください。
</font></strong></marquee>
</TD></TR>
</TABLE>
</body>
</html>
