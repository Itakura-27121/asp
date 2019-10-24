<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼      : default.asp
'*  ”Å”            : 001
'*  ‹@”\ŠT—v        : ‰Šú‰æ–Ê‚ð•\Ž¦
'*  ”õl            :
'*  XV—š—ð        : 2001/08/20 Ver 001 ?A???d001?A?E?e  by ?{?e
'*                  : 2002/02/01 Ver 001 ?P???C?A?I??  by ?{?e
'*                  : 2002/04/24 Rev 2.3.1 ?@DLL???I?e???â?A???[?i?Ê?????J?nOP?‹?T?\?|  by ???{
'*                  : 2002/04/26 Rev 2.4.1 ?N???I???u?\?|?I?X  by ???{
'*                  : 2002/06/19 Rev 2.5.1 ?H???n???C?A  by ???{
'*                  : 2002/10/10 Rev 2.6.1 ?H???i?????X?U?N?R???I?D?o?n?\?|?I??(?g???h?[???I??)  by ?{?e
'*                  : 2005/03/25 Rev 5.3.25 ?€?U?C?A(???o???O?E?c?A???O?E÷3YA1?`3)?A?l???i?Z?o?u?@?I?X by nishimura
'*                  : 2005/06/01 Rev 5.6.1 FC”»’f•”‚ðŒ^‚ð‚»‚ë‚¦‚Ä”äŠr‚·‚é‚æ‚¤‚ÉC³ by nishimura
'*                  : 2006/06/05 Ver 6.6.5 ŒŸõðŒ’Ç‰Á
'*                                         FCƒU[—p‰æ–Ê’Ç‰Á
'*                                         ’¼ÚŠÖ˜A‚Ì‚È‚¢‰ž‰‡‚ÉŠÖ‚·‚éƒ}ƒXƒN by T.Yoshimura
'*                  : 2007/07/23 Rev 7.7.23 ]‹Æˆõ•Ê’ •[o—ÍŽž‚Ì‰ü•ÅðŒ•s‹ï‡C³ by ˆÀ”{
'*					: 2007/08/21 Rev 7.8.21 ŒŸõðŒ‚Éu“ú•t”ÍˆÍŽw’èv’Ç‰Á by “c‘º
'*					: 2008/01/11 Rev 7.8.21 “X•ÜŒŸõƒ{ƒ^ƒ“‚©‚ç“X•Ü‘I‘ð‚µ‚½Û‚Éiž‚Ý‚ª³‚µ‚­s‚í‚ê‚È‚¢•s‹ï‡‚É‘Î‰ž by ˆÀ”{
'*                  : 2008/06/17 Rev 8.6.17 “ú•t”ÍˆÍŽw’èŽž‚Ì”ÍˆÍ”»’è•s‹ï‡‚ðC³ by ˆÀ”{
'*                  : 2009/06/04 Rev 9.6.4 InsLogíœ(ƒeƒLƒXƒgƒƒO‚ª‚Í‚©‚ê‚é‚æ‚¤‚ÉC³) by M.Iiduka
'*                  : 2010/03/01 Rev 10.3.1 ’ •[SVF‰»ASVR‘Î‰ž by‘å’ë
'*                  : 2010/11/24 Rev 10.11.24 C³ƒf[ƒ^•\Ž¦‘Î‰žA‹Î–±‹æ•ª’Ç‰Á‘Î‰ž
'*                  :                         FCƒW[EƒU[ESVR]‹Æˆõƒ|ƒbƒvƒAƒbƒv‘Î‰ž by M.Iiduka
'*    @ @@@	    : Rev 12.3.19 V‹Î‘ÓŠÇ—‘Î‰ž  by “yˆä
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'VŒnŒÝŠ·‚Ì‚½‚ß‚Ì‹¤’ÊJavaScript“Ç‚Ýž‚Ý
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
%>

	<html>
	<!-- Revision 12.3.19 -->
	<head>
	<meta HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
	<meta name="GENERATOR" content="Microsoft Visual Studio 6.0">
	<title>‹Î‘Óˆê——•\</title>
	<script Language="JavaScript">
	<!--
		//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ð–³Œø‰»
		history.forward();
	-->
	</script>
	</head>
<%
	SESSION("PROCID") = "TBR020"
	'ƒZƒbƒVƒ‡ƒ“‚Ì’lÝ’è
	call cfSessionSet
	'ƒƒCƒ“
	call asMain
	
Sub asMain()		
	'ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	if not cfSessionChk then exit sub

	'Žg—p‰Â”\ƒ†[ƒU‚Å‚ ‚é‚©‚Ç‚¤‚©ƒ`ƒFƒbƒN
	Call csCheckUseFunction(SESSION("PROCID"))
	%>	

	<frameset rows="224px,*" cols="*">
	<frameset cols="*,540px,118px" cols="*">
		<frame name="title" src="title.asp" target="main" scrolling="no" marginheight="10px" marginwidth="2px">
		<frame name="list" src="list.asp" target="main" scrolling="no" marginheight="5px" marginwidth="5px">
		<frame name="fraCommand" src="command.asp" target="main" scrolling="auto" marginheight="5px" marginwidth="10px">
	</frameset>
		<frame name="main" src="../null.asp" scrolling="no">
	</frameset>
	
	<noframes>
	<body>
	<p>‚±‚Ìƒy[ƒW‚É‚ÍƒtƒŒ[ƒ€‚ªŽg—p‚³‚ê‚Ä‚¢‚Ü‚·‚ªA‚¨Žg‚¢‚Ìƒuƒ‰ƒEƒU‚Å‚ÍƒTƒ|[ƒg‚³‚ê‚Ä‚¢‚Ü‚¹‚ñB</p>
	</body>
	</noframes>
	
	</html>
<%end sub%>
