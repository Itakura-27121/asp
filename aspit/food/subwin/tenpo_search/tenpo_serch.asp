<%@ Language=VBScript %>
<% Option Explicit %>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ìXï‹åüçı</title>
</head>

	<frameset frameborder="YES" border="0" rows="150,*,70"> 
		<frame name="fraHed" scrolling="auto" 
		 src="hed.asp?hidKigyoCd=<%=Request("hidKigyoCd")%>&ctlTenpoCd=<%=Request("ctlTenpoCd")%>&hidShiiresakiCd=<%=Request("hidShiiresakiCd")%>&hidClosedTempoFlg=<%=Request("hidClosedTempoFlg")%>">
		<frame name="fraBody" scrolling="auto" 
		 src="body.asp?hidKigyoCd=<%=Request("hidKigyoCd")%>&ctlTenpoCd=<%=Request("ctlTenpoCd")%>&hidShiiresakiCd=<%=Request("hidShiiresakiCd")%>">
		<frame name="fraBottom" scrolling="auto" 
		 src="bottom.asp?hidKigyoCd=<%=Request("hidKigyoCd")%>&ctlTenpoCd=<%=Request("ctlTenpoCd")%>&hidShiiresakiCd=<%=Request("hidShiiresakiCd")%>">
	</frameset>
	
</html>
