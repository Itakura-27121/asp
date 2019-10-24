<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼@  : syosai.asp
'*  ”Å”@@@@@: 001
'*  ‹@”\ŠT—v@@@: Ú×•\¦
'*  ”õl@@@@@:
'*  XV—š—ğ@@@: 2001/12/20 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by u“¡
'************************************************************************	
	Const MAXTUIKA = 4			'V‹K’Ç‰ÁÒÆ­°Å‘å”(0ŠÜ‚Ş)
	
	Dim agintPhase				'ƒtƒFƒCƒY
	Dim agstrKigyoCd			'Šé‹ÆƒR[ƒh
	Dim agstrTenpoCd			'“X•ÜCD
	Dim agstrYoyakuDate			'—\–ñ“ú•t
	Dim agstrYoyakuNum			'—\–ñ”Ô†
	Dim agstrHyojiTbl()
	Dim agstrTableTbl()
	
	Dim xTemp
	
	'ƒƒCƒ“
	call asMain
	
sub asMain()
	
	'ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	if not cfSessionChk then exit sub


	agintPhase = Request("hidPhase")				'ƒtƒFƒCƒY
	agstrKigyoCd = Session("wk_ComCD")				'Šé‹ÆƒR[ƒh
	agstrTenpoCd = Request("selTenpoList")			'“X•ÜCD
	agstrYoyakuDate = Request("hidYoyakuDate")		'—\–ñ“ú•t
	agstrYoyakuNum = Request("txtYoyakuNum")		'—\–ñ”Ô†
	if cstr(agstrYoyakuNum) = "" then
		agstrYoyakuNum = "NONE"
	end if
	
	if afGetData()=false then exit sub
	
	call MakeHTML
	
End sub
%>

<%
Function afGetData
'************************************************************************
'*  ŠÖ”–¼@@: afGetData
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: •\¦ƒf[ƒ^‚ğæ“¾
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: True:¬Œ÷, False:¸”s
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/12/20 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by u“¡
'************************************************************************

	afGetData = false

	xStr = "SELECT M_ó•t’S“–Ò.–¼,I_—\–ñ.l”,I_—\–ñ.—ˆ“XŠÔ,I_—\–ñ.—˜—pŠÔ,"
	xStr = xStr & "I_—\–ñ.•”‰®CD,M_•”‰®.•”‰®–¼Ì,I_—\–ñ.[Ã°ÌŞÙ‡‚],I_—\–ñ.—\Z,I_—\–ñ.—\ZŠm’è,I_—\–ñ.ºÒİÄ,"
	xStr = xStr & "I_—\–ñ.–¼,I_—\–ñ.“d˜b”Ô†,I_—\–ñ.ŒÚ‹qCD "
	xStr = xStr & "FROM I_—\–ñ INNER JOIN M_ó•t’S“–Ò "
	xStr = xStr & "ON I_—\–ñ.’S“–ÒCD = M_ó•t’S“–Ò.’S“–ÒCD AND I_—\–ñ.“X•ÜCD = M_ó•t’S“–Ò.“X•ÜCD "
	xStr = xStr & "AND I_—\–ñ.Šé‹ÆCD = M_ó•t’S“–Ò.Šé‹ÆCD "
	xStr = xStr & "INNER JOIN M_•”‰® "
	xStr = xStr & "ON I_—\–ñ.Šé‹ÆCD = M_•”‰®.Šé‹ÆCD AND I_—\–ñ.“X•ÜCD = M_•”‰®.“X•ÜCD "
	xStr = xStr & "AND I_—\–ñ.•”‰®CD = M_•”‰®.•”‰®CD "
	xStr = xStr & "WHERE I_—\–ñ.Šé‹ÆCD = " & agstrKigyoCd & " "
	xStr = xStr & "AND I_—\–ñ.“X•ÜCD = " & agstrTenpoCd & " "
	xStr = xStr & "AND I_—\–ñ.—ˆ“X“ú = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND I_—\–ñ.—\–ñ”Ô† = " & agstrYoyakuNum & " "
	select case cfMkArraySearchData(xStr,xTemp,agstrHyojiTbl,true)
	case SQL_SUCCESS

	case SQL_DATA_NONE
		call asGoToErrorHTML(2)
		exit function
	case SQL_NG
	'ƒGƒ‰[
		call asGoToErrorHTML(99)
		exit function
	end select

	xStr = "SELECT M_•”‰®.•”‰®–¼Ì,I_Ã°ÌŞÙ—\–ñ.[Ã°ÌŞÙ‡‚] FROM I_Ã°ÌŞÙ—\–ñ "
	xStr = xStr & "INNER JOIN M_•”‰® "
	xStr = xStr & "ON I_Ã°ÌŞÙ—\–ñ.Šé‹ÆCD = M_•”‰®.Šé‹ÆCD AND I_Ã°ÌŞÙ—\–ñ.“X•ÜCD = M_•”‰®.“X•ÜCD "
	xStr = xStr & "AND I_Ã°ÌŞÙ—\–ñ.•”‰®CD = M_•”‰®.•”‰®CD "
	xStr = xStr & "WHERE I_Ã°ÌŞÙ—\–ñ.Šé‹ÆCD = " & agstrKigyoCd & " "
	xStr = xStr & "AND I_Ã°ÌŞÙ—\–ñ.“X•ÜCD = " & agstrTenpoCd & " "
	xStr = xStr & "AND I_Ã°ÌŞÙ—\–ñ.—ˆ“X“ú = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND (I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†0900 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†0930 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1000 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1030 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1100 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1130 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1200 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1230 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1300 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1330 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1400 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1430 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1500 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1530 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1600 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1630 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1700 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1730 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1800 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1830 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1900 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†1930 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2000 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2030 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2100 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2130 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2200 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2230 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2300 = " &  agstrYoyakuNum & " "
	xStr = xStr & "OR I_Ã°ÌŞÙ—\–ñ.—\–ñ”Ô†2330 = " &  agstrYoyakuNum & ") "
	xStr = xStr & "ORDER BY I_Ã°ÌŞÙ—\–ñ.•”‰®CD,[Ã°ÌŞÙ‡‚]"
	select case cfMkArraySearchData(xStr,xTemp,agstrTableTbl,true)
	case SQL_SUCCESS

	case SQL_DATA_NONE
		call asGoToErrorHTML(3)
		exit function
	case SQL_NG
	'ƒGƒ‰[
		call asGoToErrorHTML(99)
		exit function
	end select
	
	afGetData = true
End Function
%>

<%
Sub MakeHTML()
'************************************************************************
'*  ŠÖ”–¼@@: MakeHTML
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: HTML•¶ì¬
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/12/20 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by u“¡
'************************************************************************
Dim i
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ƒuƒ‰ƒEƒU‚Ì–ß‚éÎŞÀİ‚Ì–³Œø‰»
history.forward(); 
//‹N“®ˆ—
function LoadSyori(){
	//–¾×‰æ–Ê‹N“®
	parent.fraMeisai.location.href = "meisai.asp?selTenpoList=<%=agstrTenpoCd%>&hidYoyakuDate=<%=agstrYoyakuDate%>&txtYoyakuNum=<%=agstrYoyakuNum%>"
}
//XV
function MenuTouroku(){
	if(parent.fraMeisai.ChkTouroku()==false){return false;}
	if (confirm("XV‚µ‚Ü‚·‚©H")==false){return false;}
	parent.fraMeisai.frmChgPage.hidPhase.value = 1;
	parent.fraMeisai.frmChgPage.hidKensakuHoukou.value = 1;
	parent.fraTitle.KakuninFlg=false;
	parent.fraMeisai.frmChgPage.submit();
}
//“o˜^I—¹Œãˆ—
function EndSyosai(){
	frmKoushin.BtnShinki.disabled = true;
	frmKoushin.BtnTouroku.disabled = true;
	Gokei.innerText = "@";
}
var subWinMenu;
//ÒÆ­°ŒŸõ‰æ–ÊŒÄ‚Ño‚µ
function asOpenSubWin(apbolNew,apstrProc){
	var url;
	var option;
	
	//’Ç‰Á”Å‘åƒ`ƒFƒbƒN
	if (xTuikaIdx >= <%=MAXTUIKA%>){
		alert("‚±‚êˆÈã‚ÌV‹K’Ç‰Á‚Í‚Å‚«‚Ü‚¹‚ñB‰üƒy[ƒW‚Ü‚½‚ÍXVŒã‚É‚à‚¤ˆê“xs‚Á‚Ä‚­‚¾‚³‚¢@");
		return false;}
	url = parent.fraMeisai.frmChgPage.hidWkDate.value;
	url = 'subwin/menu_search.asp?agstrWkID=<%=SESSION.SessionID%>&agstrWkDate=' + url + '&selTenpoList=<%=agstrTenpoCd%>&cgbolNew=' + apbolNew + '&cgstrProc=' + apstrProc;
	option = 'width=350,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	
	subWinMenu = window.open(url,'subWinMenu',option)	
}
function CloseWindow(){
	if (subWinMenu==null){
		return true;
	}
	if (subWinMenu.closed){
		return true;
	}else{
		subWinMenu.close();
	}
}
//ÒÆ­°’Ç‰Áˆ—
var xTuikaIdx=-1;
var gTuikaMenuBumonCd = new Array();
var gTuikaMenuCd = new Array();
var gTuikaMenuNm = new Array();
var gTuikaTanka = new Array();
var gTuikaTankaNm = new Array();
var gTuikaSuryo = new Array();

function MenuTuika(xMenuCd,xMenuNm,xTanka,xTankaNm,xMenuBumonCd){
var xHTML="";
var i;
	//d•¡ƒ`ƒFƒbƒN
	for (i=0; i<=xTuikaIdx; i++){
		if(gTuikaMenuCd[i]==xMenuCd && gTuikaMenuBumonCd[i]==xMenuBumonCd){
			alert("‚±‚Ìƒƒjƒ…[‚Í‚·‚Å‚É’Ç‰ÁÏ‚Å‚·@");
			return false;}
	}
	parent.fraTitle.KakuninFlg=true;
	xTuikaIdx = xTuikaIdx + 1;
	gTuikaMenuBumonCd[xTuikaIdx] = xMenuBumonCd;
	gTuikaMenuCd[xTuikaIdx] = xMenuCd;
	gTuikaMenuNm[xTuikaIdx] = xMenuNm;
	gTuikaTanka[xTuikaIdx] = xTanka;
	gTuikaTankaNm[xTuikaIdx] = xTankaNm;
	gTuikaSuryo[xTuikaIdx] = 0;
	
	for (i=0; i<=xTuikaIdx; i++){
		xHTML = xHTML + '<table WIDTH=470px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=0 '
		xHTML = xHTML + 'bordercolor=<% = GI_TABLE_BORDERCOLOR %> bordercolordark=<% = GI_TABLE_BORDERCOLORDARK %> '
		xHTML = xHTML + 'bordercolorlight=<% = GI_TABLE_BORDERCOLORLIGHT %>>'
		xHTML = xHTML + '<tr HEIGHT=24px bgcolor=<% = GI_TABLE_FIELD %>>'
		xHTML = xHTML + '<td noWrap width=230px ALIGN=left>' + gTuikaMenuNm[i] + '</td>'
		xHTML = xHTML + '<td noWrap width=70px><input name=txtTuikaSuryo' + i + ' style="HEIGHT:20px; WIDTH:70px; text-align:right"'
		xHTML = xHTML + 'maxlength=8 value=' + gTuikaSuryo[i] + ' onChange=TuikaKingakuKeisan(' + i + ');parent.fraTitle.KakuninFlg=true;></td>'
		xHTML = xHTML + '<td noWrap width=70px ALIGN=right>' + gTuikaTankaNm[i] + '</td>'
		xHTML = xHTML + '<td noWrap width=100px ALIGN=right><font id=TuikaKingaku' + i + '>0</font></td>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaMenuBumonCd' + i + ' value=' + gTuikaMenuBumonCd[i] + '>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaMenuCd' + i + ' value=' + gTuikaMenuCd[i] + '>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaTanka' + i + ' value=' + gTuikaTanka[i] + '>'
		xHTML = xHTML + '<input type=hidden name=hidTuikaMenuNm' + i + ' value="' + gTuikaMenuNm[i] + '"></tr></table>'
	}				
	parent.fraMeisai.AddMenu.innerHTML = xHTML;
	parent.fraMeisai.frmChgPage.hidTuikaKensu.value = xTuikaIdx;
	for (i=0; i<xTuikaIdx; i++){
		parent.fraMeisai.TuikaKingakuKeisan(i);}
}
//-->
</script>
<body Onload="LoadSyori();">
<table WIDTH="235px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
<input type="hidden" name="hidYoyakuDate">
<tr HEIGHT="22px">
	<td noWrap width="65px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">ó•t’S“–</font></td>
	<td noWrap width="170px" bgcolor="<% = GI_TABLE_FIELD %>">
	<% = agstrHyojiTbl(0,0) %>
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">l”</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<% = agstrHyojiTbl(1,0) %>l
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">ŠÔ</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<% = left(agstrHyojiTbl(2,0),2) %><% = right(agstrHyojiTbl(2,0),2) %>•ª`@
	<% = agstrHyojiTbl(3,0) %>ŠÔ
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">ƒe[ƒuƒ‹</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<%xTemp = agstrTableTbl(0,0) & "-" & agstrTableTbl(1,0)
	for i=1 to ubound(agstrTableTbl,2)
		if agstrTableTbl(0,i) <> agstrTableTbl(0,i-1) then%>
			<% = xTemp %><br>
			<%xTemp = agstrTableTbl(0,i) & "-" & agstrTableTbl(1,i)
		else
			xTemp = xTemp & "," & agstrTableTbl(1,i)
		end if
	next%>
	<% = xTemp %>
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">—\–ñ‹æ•ª</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">	
	’c‘Ì
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">—\Z‹àŠz</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">	
	<% = agstrHyojiTbl(7,0) %>‰~/l@
	<%if cstr(agstrHyojiTbl(8,0)) = "0" then%>
		‘OŒã
	<%else%>
		Šm’è
	<%end if%>
	</td></tr>
<tr HEIGHT="40px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">ƒRƒƒ“ƒg</font></td>
	<td bgcolor="<% = GI_TABLE_FIELD %>" wrap>		
	<%= agstrHyojiTbl(9,0) %>@
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">‚²—\–ñ–¼</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	<%= agstrHyojiTbl(10,0) %>@
	</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">“d˜b”Ô†</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">			
	<%= agstrHyojiTbl(11,0) %>@
	</td></tr>
</table><br>
<table WIDTH="235px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr><td ALIGN="center">
	<input type="button" name="BtnShinki" value="V‹KÒÆ­°’Ç‰Á" style="HEIGHT: 25px; WIDTH: 100px" disabled
		onclick="asOpenSubWin(true,'parent.opener.MenuTuika(xMenuCd,xMenuNm,xTanka,xTankaNm,xMenuBumonCd)');">
	<input type="button" name="BtnTouroku" value="XV" style="HEIGHT: 25px; WIDTH: 100px" disabled
		onclick="MenuTouroku();">
</td></tr></table><br>
<table WIDTH="235px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
<tr HEIGHT="22px">
	<td WIDTH="100px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">Œ»İ‚Ì‡Œv‹àŠz</font></td>
	<td WIDTH="135px" ALIGN="right" bgcolor="<% = GI_TABLE_FIELD %>">
	<font id="Gokei">@</font></td></tr>
</table>
</form>
</body></html>
<%
End Sub
%>

<%
Sub asGoToErrorHTML(apErrorNum)
'************************************************************************
'*  ŠÖ”–¼@@: Sub asGoToErrorHTML() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒGƒ‰[HTML•¶ì¬
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/12/20 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by u“¡
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<%=apErrorNum%>"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

