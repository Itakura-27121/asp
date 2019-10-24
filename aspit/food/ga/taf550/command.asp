<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ?t?@?C????	: command.asp
'*  ?A??			: 001
'*  ?@?\?T?v		: ?R?}???h?t???[?€?d?\?|
'*  ?o?l			:
'*  ?X?V???d?@?@	: 2001/09/20 Ver 001 ?A???d001?A?E?e  by ?{?e
'*   @@@@@@	: 2011/08/19 Rev 11.8.19 V”„ãŠÇ—‘Î‰ž  by ‹´–{
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--

	//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ð–³Œø‰»
	history.forward();

//ƒRƒ}ƒ“ƒhƒ{ƒ^ƒ““®ìˆ—
function afKensakuimg1()
{
document.imgKensaku.src="../images/kensakukaishi_on.gif";
}
function afKensakuimg2()
{
document.imgKensaku.src="../images/kensakukaishi.gif";
}
function koushinimg1()
{
	if (koushinimg.disabled==false){
	document.koushinimg.src="../images/koushin_on.gif";}
}
function koushinimg2()
{
	if (koushinimg.disabled==false){
	document.koushinimg.src="../images/koushin.gif";}
}
function imgMenu1()
{
document.imgMenu.src="../images/menu_on.gif";
}
function imgMenu2()
{
document.imgMenu.src="../images/menu.gif";
}
function imgMenu3()
{
document.imgUrinyu.src="../images/modoru_on.gif";
}
function imgMenu4()
{
document.imgUrinyu.src="../images/modoru.gif";
}
function imgTop1()
{
document.imgTop.src="../images/top_on.gif";
}
function imgTop2()
{
document.imgTop.src="../images/top.gif";
}
function afAskEnd()
{
	//ƒvƒƒOƒ‰ƒ€I—¹Šm”F
	<% csAskEnd "Žx•¥¥’lˆø“à–ó“ü—Í" %>
	return true;
}
function afkensaku()
{
	//alert();
	parent.fraKensaku.frmKensaku.action='meisai.asp';
	parent.fraKensaku.frmKensaku.submit();
}

-->
</script>
<% dim startPosi
	
	call csGetCookie	'ƒNƒbƒL[Žæ“¾ŠÖ”‚ÌŒÄ‚Ño‚µ
%>
</head>
<body>
<table height="100%" width="100%">
<tr><td valign="middle" ALIGN="center">


<%	'HTML•¶ì¬
	'‰Šú•\Ž¦
	%>
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
 		<tr>
			<!--ƒvƒŒƒrƒ…[ƒ{ƒ^ƒ“(Žg—p‰Â)-->
			<td nowrap align="center">
				<a href="#" target="_self" onMouseOver="afKensakuimg1()" onMouseOut="afKensakuimg2()">
					<img src="../images/kensakukaishi.gif" name="imgKensaku" alt="ŒŸõ" onclick="if(parent.fraKensaku.afTaisyobiChk()){afkensaku();}" border="0" width="90" height="18"></a></td></tr>
		<tr>
			<!--XVƒ{ƒ^ƒ“(Žg—p•s‰Â)-->
			<td nowrap align="center"><a href="#" target="_self" onMouseOver="koushinimg1()" onMouseOut="koushinimg2()">
			<img src="../images/koushin_disable.gif" name="koushinimg" alt="XV" onclick="if(parent.fraMeisai.afInputCheck()){parent.fraMeisai.frmMeisai.submit();}" border="0" width="90" height="18" disabled></td></a>	
		</tr>

	<% If CStr(Session("ComType"))=CStr(CON_ASPIT) Then %>
		<!--ÒÆ­°‚É–ß‚éƒ{ƒ^ƒ“(Žg—p‰Â)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp?hidstart=0&amp;hidCommandPhase=<%=Request("hidCommandPhase")%>" target="_self" onMouseOver="imgMenu1()" onMouseOut="imgMenu2()">
					<img SRC="../images/menu.gif" name="imgMenu" alt="ÒÆ­°‚É–ß‚é" onclick="if(afAskEnd()){frmMenu.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
		<!--Û¸Þ²ÝID“ü—Í‰æ–Ê‚É–ß‚éƒ{ƒ^ƒ“(Žg—p‰Â)-->
		<tr>
			<td align="center" NOWRAP>
				<a href="command.asp?hidstart=<%=Request("hidstart")%>&amp;hidCommandPhase=<%=Request("hidCommandPhase")%>&amp;nextjyoken=<%=request("nextjyoken")%>" target="_self" onMouseOver="imgTop1()" onMouseOut="imgTop2()">
					<img SRC="../images/top.gif" name="imgTop" alt="top‚É–ß‚é" onclick="if(afAskEnd()){frmTop.submit();}" border="0" WIDTH="90" HEIGHT="18"></a></td>
		</tr>
	<% End If %>

	</table>
	<%
%>

	</td>
	</tr>
	


	<!--ÒÆ­°‰æ–Ê‚É–ß‚é-->
	<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
	</form>
	<form action="../gaf100/default.asp?hidstr=1&amp;nextjyoken=<%=request("nextjyoken")%>" method="POST" name="frmUrinyu" target="_parent">
	</form>
	<!--Û¸Þ²ÝID“ü—Í‰æ–Ê‚É–ß‚é-->
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
	
	</table>	

</body>
</html>
