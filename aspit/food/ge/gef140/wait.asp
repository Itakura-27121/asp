<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : wait.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 待ち画面
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/29 Ver 001 版数を001とする  by yamamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>終了まで操作をしないで下さい</title>
</head>
<body bgcolor=Black>
<TABLE WIDTH="100%" height="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<TR align=center><TD NOWRAP>
<marquee><strong><font size="4" color=DarkOrange>
<%  select case cint(Request("hidPhase"))
	case 1	%>
只今計算中です。計算終了までそのままお待ちください。
<%  case 2 %>
只今ページ切替中です。終了までそのままお待ちください。
<%  case 3 %>
只今更新中です。検索終了までそのままお待ちください。
<%  case else %>
只今検索中です。検索終了までそのままお待ちください。
<%  end select	%>
</font></strong></marquee>
</TD></TR>
</TABLE>
</body>
</html>
