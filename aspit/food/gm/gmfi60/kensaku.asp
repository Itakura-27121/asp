<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : kensaku.asp
'*  ‹@”\ŠT—v    : ŒŸõ‰æ–Ê‚ð•\Ž¦
'*  ”õl        :
'*  XV—š—ð    : 2012/11/15 Rev 12.11.15 V‹Kì¬ by Žð“õ
'*              : Rev 21.10.29 No.234 ASPITŽó’”„Š|‹@”\‚Ìƒ}ƒ‹ƒ`ƒuƒ‰ƒEƒUŒŸØ‘Î‰žENo3-4 by ‹g‘º
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<%

'•Ï”éŒ¾
Dim aglngKigyoCd				'Š‘®Šé‹Æº°ÄÞ
Dim agintError					'´×°ˆ—º°ÄÞ

Dim agstrTenpoTbl()				'“X•Ü•Û‘¶”z—ñ
Dim agintTenpoCnt				'“X•Ü•Û‘¶”z—ñEŒ”

Dim apstrBaseDate               '•Â“X”ñ•\Ž¦Šî“_“ú

%>
<script Language="JavaScript">
<!--
	//ÌÞ×³»Þ‚Ì–ß‚éÎÞÀÝ‚ð–³Œø‰»
	history.forward();
	

//-->
</script>
</head>

<%
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  ŠÖ”–¼      : Sub asMain() 
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : Ò²Ýˆ—
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : –³‚µ
'*  ”õl        :
'*  XV—š—ð	: 2012/11/15 Rev 12.11.15 V‹Kì¬ by Žð“õ
'************************************************************************

	aglngKigyoCd   = Session("wk_ComCD")
	
	'‚c‚aÚ‘±
	if cfConnectDatabase = false then exit sub	
	
	'ŒŸõðŒ‚Ì“X•ÜÃÞ°ÀŽæ“¾
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
	
	'HTMLì¬
	call asEditHtml
	
	'‚c‚aØ’f
	call cfCloseDatabase	

End Sub
%>

<%
function afGetTenpo()
'************************************************************************
'*  ŠÖ”–¼      : function afGetTenpo() 
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : ŒŸõðŒ‚Ì“X•ÜÃÞ°ÀŽæ“¾
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : –³‚µ
'*  ”õl        :
'*  XV—š—ð	: 2012/11/15 Rev 12.11.15 V‹Kì¬ by Žð“õ
'************************************************************************
Dim xSql     		'SQL•¶
Dim xIdx    		'Ù°Ìß¶³ÝÀ
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo

	afGetTenpo = false

	
	'Šî€“úŽæ“¾
	select case cfGetKijunbi(aglngKigyoCd,apstrBaseDate,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(pop_kensaku.asp):" & err.Description & "ySQLzcfGetKijunbi", "Error","gmfi60")
		agintError = 99
		exit function
	case SQL_DATA_NONE
		apstrBaseDate = format(Now(),"yyyy/mm/dd")
	end select


	'“X•Üƒf[ƒ^Žæ“¾(•Â“X“X•Ü‘Î‰ž)
	'select case cfGetTenpo(aglngKigyoCd, apstrBaseDate, 0, agintTenpoCnt,agstrTenpoTbl,false)
	
	'M_‘î”z¼½ÃÑŠÇ—‚É“o˜^‚ª‚ ‚é‚à‚Ì‚Ì‚Ý•\Ž¦
	xSql = "SELECT M_“X•Ü.“X•ÜCD,M_“X•Ü.“X•Ü–¼Ì FROM M_“X•Ü"
	xSql = xSql & " LEFT JOIN M_“X•ÜÚ× ON M_“X•Ü.Šé‹ÆCD = M_“X•ÜÚ×.Šé‹ÆCD AND M_“X•Ü.“X•ÜCD = M_“X•ÜÚ×.“X•ÜCD"
	xSql = xSql & " LEFT JOIN M_Šé‹ÆC³ ON M_“X•Ü.Šé‹ÆCD = M_Šé‹ÆC³.Šé‹ÆCD"
	xSql = xSql & " INNER JOIN M_‘î”z¼½ÃÑŠÇ— ON M_“X•Ü.Šé‹ÆCD = M_‘î”z¼½ÃÑŠÇ—.Šé‹ÆCD AND M_“X•Ü.“X•ÜCD = M_‘î”z¼½ÃÑŠÇ—.“X•ÜCD"
    xSql = xSql & " WHERE (CASE WHEN M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_Šé‹ÆC³.I—¹“X•Ü•\Ž¦ŠúŠÔ,M_“X•ÜÚ×.aspitƒf[ƒ^I—¹“ú•t),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
	xSql = xSql & " AND M_“X•Ü.Šé‹ÆCD = " & aglngKigyoCd & " AND M_“X•Ü.“X•Ü‹æ•ª = 0"
	xSql = xSql & " ORDER BY M_“X•Ü.“X•ÜCD"
	
	select case cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(pop_kensaku.asp):" & err.Description & "ySQLz" & xSql, "Error","gmfi60")
		agintError = 99
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
%>

<%
Sub asEditHtml()
'************************************************************************
'*  ŠÖ”–¼      : Sub asEditHtml() 
'*  ‹@”\ŠT—v    : HTML•¶ì¬
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : 2012/11/15 Rev 12.11.15 V‹Kì¬ by Žð“õ
'*              : Rev 21.10.29 No.234 ASPITŽó’”„Š|‹@”\‚Ìƒ}ƒ‹ƒ`ƒuƒ‰ƒEƒUŒŸØ‘Î‰žENo3-4 by ‹g‘º
'************************************************************************
Dim xIdx


%>
<!--HTML–{•¶ŠJŽn-->
<body onunload="afjWinClose();">
<form action="meisai.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
<br>
<table align="center" width="600px" height="100%">
	<tr align="center"><td align="center" VALIGN="top">
		<table ALIGN="center" WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		<td WIDTH="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">‘I‘ð“X•Ü</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select name="selTenpoList" style="WIDTH: 100%" multiple size="5">
	<% for xIdx=0 to agintTenpoCnt-1 %>
		<option value="<% = agstrTenpoTbl(0,xIdx)%>"><% = agstrTenpoTbl(1,xIdx) %></option>
	<% next %>
		</select>
		</td>
		<td WIDTH="70px" bgcolor="<% = SELL_TABLE_FIELD %>">
		<input type="button" value="“X•ÜŒŸõ" style="width:100%" name="btnTenpoSubWin" onclick="asOpenTenpoSubWinS_multiChk('frmKensaku.selTenpoList',<%=aglngKigyoCd%>,'<%=apstrBaseDate%>',0,0)">
		</td>
		</tr>
		</table>
	</td>
	</tr>
</table>		
</form>
</body>
</html>

<script Language="JavaScript">
<!--
	
//“X•ÜŒŸõƒEƒBƒ“ƒhƒEclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	
//•¡”“X•Ü‘I‘ð—p»ÌÞ³¨ÝÄÞ³OPENiM_‘î”z¼½ÃÑŠÇ—‚É“o˜^‚ª‚ ‚é“X•Ü‚Ì‚Ý‘ÎÛj
function asOpenTenpoSubWinS_multiChk(apstrTenpo,apstrKigyo,apstrBaseDate,apstrTenpoFlg,apstrFcKbn,apstrFcKigyo,apstrFunc,apstrDataFmt){
	var url
	var option

	if (apstrFcKbn == 2 && apstrFcKigyo == 0 && apstrFcKigyo != ''){
		apstrFcKigyo=apstrKigyo;
	}
	url = 'tenpo_multichk/tenpo_serch.asp?selTenpo=' + apstrTenpo + '&apstrKigyo=' + apstrKigyo + '&apstrBaseDate=' + apstrBaseDate;
	url = url + '&apstrTenpoFlg=' + apstrTenpoFlg + '&apstrFcKbn=' + apstrFcKbn + '&apstrFcKigyo=' + apstrFcKigyo + '&apstrFunc=' + apstrFunc + '&apstrDataFmt=' + apstrDataFmt;
	option = 'width=540,height=670,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
-->

</script>
<%
	'•¡”“X•Ü‘I‘ð—p»ÌÞ³¨ÝÄÞ³OPENŠÖ”‘‚«o‚µ
	'call csOpenTenpoSubWinS_multiChk()

end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  ŠÖ”–¼      : Sub asErrorHTML() 
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : ´×°HTML•¶ì¬
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : –³‚µ
'*  ”õl        :
'*  XV—š—ð	: 2012/11/15 Rev 12.11.15 V‹Kì¬ by Žð“õ
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>