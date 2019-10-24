<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</HEAD>
<BODY onload="parent.close();">
<%
	Session("WK_ComCD")=Request("selComCD")
	Session("WK_ComName")=Request("hidComName")
	Session("KigyoType")=Request("hidKigyoType")
%>
</BODY>
</HTML>
