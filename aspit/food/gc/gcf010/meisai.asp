<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ÉtÉ@ÉCÉãñºÅ@  : meisai.asp
'*  î≈êîÅ@Å@Å@Å@Å@: 001
'*  ã@î\äTóvÅ@Å@Å@: ñæç◊âÊñ Çï\é¶
'*  îıçlÅ@Å@Å@Å@Å@:
'*  çXêVóöóÅ@Å@Å@: 2001/10/05 Ver 001 î≈êîÇ001Ç∆Ç∑ÇÈ  by ëÂíJ
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">
<script language="JavaScript">
<!--

//ÉuÉâÉEÉUÇÃñﬂÇÈÉ{É^ÉìÇñ≥å¯âª
history.forward();

//ñæç◊âÊñ ÇÃílÇéÊìæ
function afSendData(aplngNo,apstrJ,apstrF,aplngTenpoCd,apstrTenpoNm,aplngTokuCd,aplngKyakusu,aplngKingaku)
{

	frmMeisai.txtDenpyoNoU.value = aplngNo;			//ì`ï[î‘çÜ
	frmMeisai.hidJi.value = apstrJ;					//éû
	frmMeisai.hidFun.value = apstrF;				//ï™
	frmMeisai.selTenpoU.value = aplngTenpoCd;		//ìXï‹CD
	frmMeisai.hidTenpoNm.value = apstrTenpoNm;		//ìXï‹ñº
	frmMeisai.selTokuisakiU.value = aplngTokuCd;	//ìæà”êÊCD
	frmMeisai.hidKyakusu.value = aplngKyakusu;		//ãqêî
	frmMeisai.hidKingaku.value = aplngKingaku;		//îÑä|ã‡äz
	
	frmMeisai.action="update.asp";
	frmMeisai.target="fraUpdate";
	frmMeisai.submit();
}

//-->
</script>
</head>

<%
'Åü ïœêîêÈåæ Åü
Dim aglngKigyoCd		'äÈã∆CD
Dim aglngTenpoCd		'ìXï‹CD
Dim aglngTokuCd			'ìæà”êÊCD
Dim agstrUriagebi		'îÑè„ì˙
Dim aglngDenpyoNo		'ì`ï[î‘çÜ
	
Dim agstrDataTbl()		'ï€ë∂îzóÒ
Dim agintDataCnt		'ï€ë∂îzóÒÅEåèêî
Dim agstrSql			'SQLï∂
	
	
	'ÉÅÉCÉì
	call asMain

Sub asMain()
'************************************************************************
'*  ä÷êîñºÅ@Å@: Sub asMain() 
'*  î≈êîÅ@Å@Å@: 001
'*  ã@î\äTóvÅ@: ÉÅÉCÉìèàóù
'*  à¯êîÅ@Å@Å@: ñ≥Çµ
'*  ñﬂÇËílÅ@Å@: ñ≥Çµ
'*  îıçlÅ@Å@Å@:
'*  çXêVóöóÅ@: 2001/10/05 Ver 001 î≈êîÇ001Ç∆Ç∑ÇÈ  by ëÂíJ
'************************************************************************

	'ÉZÉbÉVÉáÉìÉ`ÉFÉbÉN
	if not cfSessionChk then exit sub
	
	'Åü ÉfÅ[É^ÇïœêîÇ…äiî[ Åü
	aglngKigyoCd = Request("hidKigyoCd")	'äÈã∆CD
	aglngTenpoCd = Request("selTenpo")		'ìXï‹CD
	aglngTokuCd  = Request("selTokuisaki")	'ìæà”êÊCD
	agstrUriagebi = Request("Taisho_Year") & "/" & Request("Taisho_Month") & "/" & Request("Taisho_Day")
	aglngDenpyoNo = Request("txtDenpyoNo")	'ì`ï[î‘çÜ
	
	'Åü ÉÅÉCÉìèàóù Åü
	'C_îÑä|FÇÊÇËÉfÅ[É^ÇéÊìæÇµÅAñæç◊Çï\é¶Ç∑ÇÈ
	Call afGetData
	
end sub
%>


<%
Sub afGetData()
'************************************************************************
'*  ä÷êîñºÅ@Å@: Sub afGetData()
'*  î≈êîÅ@Å@Å@: 001
'*  ã@î\äTóvÅ@: C_îÑä|FÇÊÇËÉfÅ[É^éÊìæ
'*  à¯êîÅ@Å@Å@: ñ≥Çµ
'*  ñﬂÇËílÅ@Å@: 
'*  îıçlÅ@Å@Å@:
'*  çXêVóöóÅ@: 2001/10/05 Ver 001 î≈êîÇ001Ç∆Ç∑ÇÈ  by ëÂíJ
'************************************************************************
	
	
	'Åü C_îÑä|Fåüçı Åü
	'SQLï∂çÏê¨
'	agstrSql = "SELECT C_îÑä|F.ìXï‹CD, M_ìXï‹.ìXï‹ñºèÃ, C_îÑä|F.ì`ï[î‘çÜ, C_îÑä|F.îÑè„ì˙, C_îÑä|F.îÑè„éûä‘, " _
'			 & "C_îÑä|F.ìæà”êÊCD, M_ìæà”êÊ.ìæà”êÊñºèÃ, C_îÑä|F.ãqêî, C_îÑä|F.îÑä|ã‡äz, C_êøãÅí˜F.í˜ì˙, C_ì¸ã‡F.ì¸ã‡ì˙ " _
'			 & "FROM C_îÑä|F " _
'			 & "LEFT JOIN M_ìXï‹ " _
'			 & "ON C_îÑä|F.äÈã∆CD = M_ìXï‹.äÈã∆CD AND C_îÑä|F.ìXï‹CD = M_ìXï‹.ìXï‹CD " _
'			 & "LEFT JOIN M_ìæà”êÊ " _
'			 & "ON C_îÑä|F.äÈã∆CD = M_ìæà”êÊ.äÈã∆CD AND C_îÑä|F.ìæà”êÊCD = M_ìæà”êÊ.ìæà”êÊCD " _
'			 & "LEFT JOIN C_êøãÅí˜F " _
'			 & "ON  C_îÑä|F.äÈã∆CD = C_êøãÅí˜F.äÈã∆CD " _
'			 & "AND C_îÑä|F.ìæà”êÊCD = C_êøãÅí˜F.ìæà”êÊCD " _  
'			 & "AND left(C_îÑä|F.îÑè„ì˙,7) = left(C_êøãÅí˜F.í˜ì˙,7) " _
'			 & "LEFT JOIN C_ì¸ã‡F " _
'			 & "ON  C_îÑä|F.äÈã∆CD = C_ì¸ã‡F.äÈã∆CD " _
'			 & "AND C_îÑä|F.ìXï‹CD = C_ì¸ã‡F.ìXï‹CD " _  
'			 & "AND C_îÑä|F.ì`ï[î‘çÜ = C_ì¸ã‡F.îÑä|ì`ï[î‘çÜ " _  
'			 & "AND C_îÑä|F.îÑè„ì˙ = C_ì¸ã‡F.îÑè„ì˙ " _
'			 & "WHERE C_îÑä|F.äÈã∆CD = " & aglngKigyoCd & " " _
'			 & "and C_îÑä|F.îÑè„ì˙ = '" & agstrUriagebi & "' "

'	agstrSql = "SELECT C_îÑä|F.ìXï‹CD, M_ìXï‹.ìXï‹ñºèÃ, C_îÑä|F.ì`ï[î‘çÜ, C_îÑä|F.îÑè„ì˙, C_îÑä|F.îÑè„éûä‘, " _
'			 & "C_îÑä|F.ìæà”êÊCD, M_ìæà”êÊ.ìæà”êÊñºèÃ, C_îÑä|F.ãqêî, C_îÑä|F.îÑä|ã‡äz, C_ì¸ã‡F.ì¸ã‡ì˙ " _
'			 & "FROM C_îÑä|F " _
'			 & "LEFT JOIN M_ìXï‹ " _
'			 & "ON C_îÑä|F.äÈã∆CD = M_ìXï‹.äÈã∆CD AND C_îÑä|F.ìXï‹CD = M_ìXï‹.ìXï‹CD " _
'			 & "LEFT JOIN M_ìæà”êÊ " _
'			 & "ON C_îÑä|F.äÈã∆CD = M_ìæà”êÊ.äÈã∆CD AND C_îÑä|F.ìæà”êÊCD = M_ìæà”êÊ.ìæà”êÊCD " _
'			 & "LEFT JOIN C_ì¸ã‡F " _
'			 & "ON  C_îÑä|F.äÈã∆CD = C_ì¸ã‡F.äÈã∆CD " _
'			 & "AND C_îÑä|F.ì`ï[î‘çÜ = C_ì¸ã‡F.îÑä|ì`ï[î‘çÜ " _  
'			 & "WHERE C_îÑä|F.äÈã∆CD = " & aglngKigyoCd & " " _
'			 & "and C_îÑä|F.êøãÅî‘çÜ = 0 " _
'			 & "and C_îÑä|F.îÑè„ì˙ = '" & agstrUriagebi & "' "
	
	agstrSql = "SELECT C_îÑä|F.ìXï‹CD, M_ìXï‹.ìXï‹ñºèÃ, C_îÑä|F.ì`ï[î‘çÜ, C_îÑä|F.îÑè„ì˙, C_îÑä|F.îÑè„éûä‘, " _
			 & "C_îÑä|F.ìæà”êÊCD, M_ìæà”êÊ.ìæà”êÊñºèÃ, C_îÑä|F.ãqêî, C_îÑä|F.îÑä|ã‡äz, C_îÑä|F.êøãÅî‘çÜ " _
			 & "FROM C_îÑä|F " _
			 & "LEFT JOIN M_ìXï‹ " _
			 & "ON C_îÑä|F.äÈã∆CD = M_ìXï‹.äÈã∆CD AND C_îÑä|F.ìXï‹CD = M_ìXï‹.ìXï‹CD " _
			 & "LEFT JOIN M_ìæà”êÊ " _
			 & "ON C_îÑä|F.äÈã∆CD = M_ìæà”êÊ.äÈã∆CD AND C_îÑä|F.ìæà”êÊCD = M_ìæà”êÊ.ìæà”êÊCD " _
			 & "WHERE C_îÑä|F.äÈã∆CD = " & aglngKigyoCd & " " _
			 & "and C_îÑä|F.îÑè„ì˙ = '" & agstrUriagebi & "' "
	
	
	'ìXï‹CD	 
	if (aglngTenpoCd <> "NOSELECT") then
		agstrSql = agstrSql & "and C_îÑä|F.ìXï‹CD = " & aglngTenpoCd & " "
	end if 

	'ìæà”êÊCD
	if (aglngTokuCd <> "NOSELECT") then
		agstrSql = agstrSql & "and C_îÑä|F.ìæà”êÊCD = " & aglngTokuCd & " "
	end if 
	
	'ì`ï[î‘çÜ
	if (aglngDenpyoNo <> "") then
		agstrSql = agstrSql & "and C_îÑä|F.ì`ï[î‘çÜ = " & aglngDenpyoNo & " "
	end if 
	
	agstrSql = agstrSql & "ORDER BY C_îÑä|F.îÑè„ì˙, C_îÑä|F.îÑè„éûä‘, C_îÑä|F.ìXï‹CD, C_îÑä|F.ìæà”êÊCD "
	

	select case cfMkArraySearchData(agstrSql,agintDataCnt,agstrDataTbl,True)
	case SQL_NG
	'ÉGÉâÅ[
		call asErrorHTML("ÉfÅ[É^ÉxÅ[ÉXÉGÉâÅ[(ä«óùé“Ç…ñ‚Ç¢çáÇÌÇπÇƒÇ≠ÇæÇ≥Ç¢)")
		
	case SQL_DATA_NONE
	'åüçıÉfÅ[É^ñ≥Çµ
		call asErrorHTML("åüçıÉfÅ[É^ÇÕÇ†ÇËÇ‹ÇπÇÒ")
		
	case SQL_SUCCESS
	'åüçıÉfÅ[É^Ç†ÇË
		call asEditHTML
		
	end select
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  ä÷êîñºÅ@Å@: Sub asEditHTML() 
'*  î≈êîÅ@Å@Å@: 001
'*  ã@î\äTóvÅ@: ñæç◊ï\é¶HTMLï∂çÏê¨
'*  à¯êîÅ@Å@Å@: ñ≥Çµ
'*  ñﬂÇËílÅ@Å@: ñ≥Çµ
'*  îıçlÅ@Å@Å@:
'*  çXêVóöóÅ@: 2001/10/05 Ver 001 î≈êîÇ001Ç∆Ç∑ÇÈ  by ëÂíJ
'************************************************************************
Dim apintIdx		'ÉãÅ[ÉvÉJÉEÉìÉ^
		
	'HTMLï∂çÏê¨
	%>
<body>
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">

		<table width="760px" align="center" border="1" cellspacing="1" cellpadding="1" 
			   bordercolor		="<% = GC_TABLE_BORDERCOLOR %>" 
			   bordercolordark	="<% = GC_TABLE_BORDERCOLORDARK %>" 
			   bordercolorlight	="<% = GC_TABLE_BORDERCOLORLIGHT %>">
			<!--å©èoÇµïî-->
			<tr height="20px" bgcolor="<% = GC_TABLE_TITLE %>">
				<td nowrap width="10%" align="center">
					<font color="white">ì`ï[î‘çÜ</font>
				</td>
				<td width="12%" align="center">
					<font color="white">îÑè„ì˙</font>
				</td>
				<td width="8%" align="center">
					<font color="white">îÑè„éûä‘</font>
				</td>
				<td nowrap width="25%" align="center">
					<font color="white">ìXï‹ñº</font>
				</td>
				<td nowrap width="25%" align="center">
					<font color="white">ìæà”êÊñº</font>
				</td>
				<td nowrap width="10%" align="center">
					<font color="white">ãqêî</font>
				</td>
				<td nowrap width="10%" align="center">
					<font color=white>îÑä|ã‡äz</font>
				</td>
			</tr>
					
			<!--ñæç◊ïî-->
			<% for apintIdx = 0 to agintDataCnt - 1	%>
			
				<% if (agstrDataTbl(9,apintIdx)="0") then %>
					<tr height="20px" bgcolor="<% = GC_TABLE_FIELD %>">
						<!--ì`ï[î‘çÜ-->
						<td nowrap align="right">
							<a href="javascript:afSendData(<% = agstrDataTbl(2,apintIdx) %>,
														  '<% =  left(agstrDataTbl(4,apintIdx),2) %>',
														  '<% = right(agstrDataTbl(4,apintIdx),2) %>',
														   <% = agstrDataTbl(0,apintIdx) %>,
														  '<% = agstrDataTbl(1,apintIdx) %>',
														   <% = agstrDataTbl(5,apintIdx) %>,
														   <% = agstrDataTbl(7,apintIdx) %>,
														   <% = agstrDataTbl(8,apintIdx) %>);">
														   <% = agstrDataTbl(2,apintIdx) %></a>
						</td>

				<% else %>
					<tr height="20px" bgcolor="<% = GC_TABLE_BORDERCOLORLIGHT %>">
						<!--ì`ï[î‘çÜ-->
						<td nowrap align="right"><% = agstrDataTbl(2,apintIdx) %></td>
				<% end if %>

						<!--îÑè„ì˙-->
						<td nowrap align="center"><% = agstrDataTbl(3,apintIdx) %></td>
						<!--îÑè„éûä‘-->
						<td nowrap align="center"><% = agstrDataTbl(4,apintIdx) %></td>
						<!--ìXï‹ñº-->
						<td align="left"><% = cfSetSpace(agstrDataTbl(1,apintIdx)) %></td>
						<!--ìæà”êÊñº-->
						<td align="left"><% = cfSetSpace(agstrDataTbl(6,apintIdx)) %></td>
						<!--ãqêî-->
						<td align="right"><% = agstrDataTbl(7,apintIdx) %></td>
						<!--îÑä|ã‡äz-->
						<td align="right"><% = formatnumber(agstrDataTbl(8,apintIdx),0,,,-1) %></td>

					</tr>
			<% next %>
	

		</table>

		<input type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>">				<!--äÈã∆CD-->
		<input type="hidden" name="selTenpo"		value="<% = aglngTenpoCd %>">				<!--ìXï‹CD-->
		<input type="hidden" name="selTokuisaki"	value="<% = aglngTokuCd %>">				<!--ìæà”êÊCD-->
		<input type="hidden" name="txtDenpyoNo"		value="<% = aglngDenpyoNo %>">				<!--ì`ï[î‘çÜ-->
		<input type="hidden" name="hidTenpoKbn"		value="<% = Request("hidTenpoKbn") %>">		<!--ìXï‹ãÊï™-->
	
		<input type="hidden" name="txtDenpyoNoU">												<!--ì`ï[î‘çÜ-->
		<input type="hidden" name="Taisho_Year" 	value="<% = left(agstrUriagebi,4) %>">		<!--îN-->
		<input type="hidden" name="Taisho_Month" 	value="<% = mid(agstrUriagebi,6,2) %>">		<!--åé-->
		<input type="hidden" name="Taisho_Day" 		value="<% = right(agstrUriagebi,2) %>">		<!--ì˙-->
		<input type="hidden" name="hidJi">														<!--éû-->
		<input type="hidden" name="hidFun">														<!--ï™-->
		<input type="hidden" name="selTenpoU">													<!--ìXï‹CD-->
		<input type="hidden" name="hidTenpoNm"		value="<% = Request("hidTenpoNm") %>">		<!--ìXï‹ñº-->
		<input type="hidden" name="selTokuisakiU">												<!--ìæà”êÊCD-->
		<input type="hidden" name="hidKyakusu">													<!--ãqêî-->
		<input type="hidden" name="hidKingaku">													<!--îÑä|ã‡äz-->

		<input type="hidden" name="hidPhase" value="1">											<!--ÉtÉFÉCÉY(1ÅFçXêV)-->
		<input type="hidden" name="hidExeFlg" value="99">										<!--é¿çsÉtÉâÉO(99ÅFñ¢é¿çs)-->
			
	
	</form>	
	</center>
	
</body>
</html>
	
<%
end sub
%>


<%
Sub asErrorHTML(apstrMsg)
'************************************************************************
'*  ä÷êîñºÅ@Å@: Sub asErrorHTML(apstrMsg)
'*  î≈êîÅ@Å@Å@: 001
'*  ã@î\äTóvÅ@: ÉGÉâÅ[ï\é¶éûÇÃHTMLï∂çÏê¨
'*  à¯êîÅ@Å@Å@: apstrMsg :ÉGÉâÅ[ÉÅÉbÉZÅ[ÉW
'*  ñﬂÇËílÅ@Å@: ñ≥Çµ
'*  îıçlÅ@Å@Å@:
'*  çXêVóöóÅ@: 2001/10/05 Ver 001 î≈êîÇ001Ç∆Ç∑ÇÈ  by ëÂíJ
'************************************************************************
%>
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>
	</body>
	</html>
	
<%
end sub
%>