<!--#INCLUDE FILE="../common/include.asp"-->
<html>
<head>
<title>無題ドキュメント</title>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
<style>
<!--
body         { font-size: 8pt }
-->
</style>
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
<%
	Dim wallName
	Dim HR_Color

	Select Case cstr(Session("WK_ComType"))
	Case CON_ASPIT
		wallName = "../images/asp_wall.gif"
		HR_Color = "#000066"
	Case CON_HONBU
		wallName = "../images/honbu_wall.gif"
		HR_Color = "#FFFF66"
	Case CON_TENPO
		wallName = "../images/tenpo_wall.gif"
		HR_Color = "#FFCC00"
	Case CON_SIIRE
		wallName = "../images/siire_wall.gif"
		HR_Color = "#00FF00"
	End Select 
%>
<body bgcolor="#FFFFFF" background="<%=wallName%>">
<hr color="<%=HR_Color%>">
<center>
Copyright(C) 2001 ASPIT. All Rights Reserved
</body>  
</html>  
