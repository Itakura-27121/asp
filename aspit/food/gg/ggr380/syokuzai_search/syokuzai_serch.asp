<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>Šé‹ÆHŞ‘I‘ğ</title>
</head>

	<frameset frameborder="YES" border="0" rows="223px,*,61px">
		<frame name="fraHed" scrolling="auto" 
		src="hed.asp?hidButsuCenCd=<% = Request("hidButsuCenCd")%>
					&hidButsuCenShiireCd=<% = Request("hidButsuCenShiireCd")%>">
		<frame name="fraBody" scrolling="auto" src="body.asp">
		<frame name="fraBottom" scrolling="auto" src="bottom.asp">
	</frameset>
	
</html>
