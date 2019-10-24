<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼@  : error.asp
'*  ”Å”@@@@@: 001
'*  ‹@”\ŠT—v@@@: ƒGƒ‰[‰æ–Ê‚ð•\Ž¦
'*  ”õl@@@@@:
'*  XV—š—ð@@@: 2007/02/09 Rev6.12.27 V‹Kì¬ by ˆÀ”{
'*				  : 2010/05/10 Rev10.5.10 SVF‰»‘Î‰ž by ‹{–{
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ð–³Œø‰»
	history.forward();
-->
</script>

</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>

<%
	Dim xMsg
	select case Request("errorCd")
		Case "0"
			xMsg = "Šî€“ú‚ðŽæ“¾‚Å‚«‚Ü‚¹‚ñ‚Å‚µ‚½"
		Case "1"
			xMsg = "ÒÆ­°¸ÞÙ°Ìß‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "2"
			xMsg = "ÒÆ­°•”–å‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "3"
			xMsg = "“X•ÜÒÆ­°•”–å‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "4"
			xMsg = "ÒÆ­°•ª—Þ‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "5"
			xMsg = "•”–å‚ª“o˜^‚³‚ê‚¢‚Ü‚¹‚ñ"
		Case "6"
			xMsg = "Žd“üæ‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "7"
			xMsg = "HÞ‘å•ª—Þ‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "8"
			xMsg = "HÞ’†•ª—Þ‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "9"
			xMsg = "‹Æ‘Ô‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "10"
			xMsg = "“X•Ü‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "11"
			xMsg = "”­’•ª—Þ‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case "12"
			xMsg = "”­’•ª—Þ‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ"
		Case Else
			xMsg = "ˆ—‚ªƒ^ƒCƒ€ƒAƒEƒg‚É‚È‚è‚Ü‚µ‚½<br>ŽžŠÔ‚ð’u‚¢‚ÄÄ“xŽÀs‚µ‚Ä‚­‚¾‚³‚¢"
	End Select
%>
	<font color="red" size="4"><strong><%=xMsg%><br></strong></font>

<p>
<!--ÒÆ­°‰æ–Ê‚É–ß‚é-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
<INPUT type="submit" value="ÒÆ­°‚É–ß‚é" style="HEIGHT: 25px; WIDTH: 100px" id=submit1 name=submit1>
</form>
</center>
</td></tr></table>
</body>
</html>
