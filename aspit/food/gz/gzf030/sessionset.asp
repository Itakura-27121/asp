<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</HEAD>
<BODY onload="parent.close();">
<%
	Session("WK_ComCD")=Request("selComCD")
	Session("WK_ComName")=Request("hidComName")
	if Request("selBrcCD")="NOSELECT" then
		Session("WK_BrcCD")=0
	else
		Session("WK_BrcCD")=clng(right(Request("selBrcCD"),4))
	end if
	Session("WK_BrcName")=Request("hidBrcName")
	
	if request("hidKbn") = "2" then
		session("hidType")=CON_SIIRE
	else
		session("hidType")=CON_HONBU
	end if
	if left(Request("selBrcCD"),1)="1" then
		Session("WK_Kbn")=CON_HONBU
	else
		Session("WK_Kbn")=CON_TENPO
	end if
%>

</BODY>
</HTML>
