<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼      : meisai.asp
'*  ”Å”            : 001
'*  ‹@”\ŠT—v        : ”ƒŠ|“`•[–¾×î•ñ‚ð•\Ž¦iFCƒW[j
'*  ”õl            :
'*  XV—š—ð        : 2002/11/29 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ŽR‘º
'*                  : 2006/10/13 Ver 6.10.13 ˆáŽZÁž‹@”\’Ç‰Á by T.Yoshimura
'*                  : 2019/05/21 Rev 19.05.21 No.18_015 ŒyŒ¸Å—¦‘Î‰ž(s-57) by Îì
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
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<title>”ƒŠ|–¾×Æ‡</title>
<script Language="JavaScript">
<!--
//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ð–³Œø‰»
	history.forward();
-->
</script>
</head>

<%
'ƒOƒ[ƒoƒ‹’è”’è‹`
Const TABLE_WIDTH = "780px"
Const COL1_WIDTH = "70px"
Const COL2_WIDTH = "70px"
Const COL3_WIDTH = "80px"
Const COL4_WIDTH = "333px"
Const COL5_WIDTH = "141px"
Const COL6_WIDTH = "80px"
Const COL7_WIDTH = "80px"
Const COL8_WIDTH = "60px"
Const COL9_WIDTH = "60px"
Const COL10_WIDTH = "70px"
Const COL11_WIDTH = "75px"
Const COL12_WIDTH = "100px"
Const COL13_WIDTH = "70px"
Const COL14_WIDTH = "70px"
Const COL15_WIDTH = "100px"
Const COL16_WIDTH = "100px"

'ƒOƒ[ƒoƒ‹•Ï”’è‹`
Dim agstrKigyo		'Šé‹ÆƒR[ƒh
Dim agstrTenpo		'“X•ÜƒR[ƒh
Dim agstrSiire		'Žd“üæƒR[ƒh
Dim agstrDenpyoNo	'“`•[”Ô†
Dim agstrTblData()	'ŒŸõŒ‹‰Êƒf[ƒ^(”ƒŠ|–¾×Æ‡)
Dim agintReducedTaxStartFlg 'ŒyŒ¸Å—¦ŠJŽnÌ×¸Þ

	Call asMain

Sub asMain()
'************************************************************************
'*  ŠÖ”–¼      : Sub asMain()
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : ƒƒCƒ“ˆ—
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : 2002/11/29 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ŽR‘º
'*              : 2006/10/13 Ver 6.10.13 ˆáŽZÁž‹@”\’Ç‰Á by T.Yoshimura
'************************************************************************
Dim xSql
Dim xRecCont
Dim xIdx
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ‚PDƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	If Not cfSessionChk Then Exit Sub
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ‚QDRequest•Ï”Žæ“¾
	agstrKigyo = Request("hdnselKigyo")
	agstrTenpo = Request("hdnTenpoCD")
	agstrSiire = Request("hdnSiireCD")
	agstrDenpyoNo = Request("hdnDenpyoNo")
	
	If Request("hidPhase") = 1 Then
		'@@@@@@@@@@@@@@@@@@@@@@ ‚R-1DˆáŽZÁž
		If Not(afExecIsanTorikeshi(CLng(agstrKigyo),CLng(agstrDenpyoNo))) Then
			Exit Sub
		End If
		
		'@@@@@@@@@@@@@@@@@@@@@@ ‚R-2DŒ‹‰Ê•\Ž¦
		Call asDisplayMsg(2)
		Exit Sub
	Else
		'@@@@@@@@@@@@@@@@@@@@@@ ‚S-1D”ƒŠ|–¾×Æ‡
		xSql = afGetMeisaiShougouSQL(CLng(agstrKigyo),CLng(agstrTenpo),CLng(agstrSiire),CLng(agstrDenpyoNo))
		'ŒŸõƒf[ƒ^‚ÌŽæ“¾
		'Response.Write vbCRLF & "<textarea name=""debug"" cols=""60"" rows=""8"">" & xSql & "</textarea>"
		'Response.End
		Select Case cfMkArraySearchData(xSql, xRecCont, agstrTblData, True)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'ƒf[ƒ^–³‚µˆ—
			Call asDisplayMsg(1)
			Exit Sub
		Case SQL_NG
			Response.Write "<!--" & xSql & "-->"
			Call asDisplayMsg(99)
			Exit Sub
		End Select

        'ŒyŒ¸Å—¦ŠJŽnƒtƒ‰ƒO‚ðÝ’è
        agintReducedTaxStartFlg = agstrTblData(18,0)
		
		'@@@@@@@@@@@@@@@@@@@@@@ ‚S-2D‹àŠz‚ð•ÒW‚·‚é
		For xIdx=0 To UBound(agstrTblData,2)
			If agstrTblData(13,xIdx) = "1" Then
				'“`•[‹æ•ª‚ª•Ô•i‚Ìê‡‚Íƒ}ƒCƒiƒX•\Ž¦‚·‚é
				agstrTblData(9,xIdx)  = Ccur(cfSetZero(agstrTblData(9,xIdx))) * (-1)
				agstrTblData(10,xIdx) = Ccur(cfSetZero(agstrTblData(10,xIdx))) * (-1)
				agstrTblData(4,xIdx)  = Ccur(cfSetZero(agstrTblData(4,xIdx))) * (-1)
				agstrTblData(5,xIdx) = Ccur(cfSetZero(agstrTblData(5,xIdx))) * (-1)
			End If
		Next
		
		'@@@@@@@@@@@@@@@@@@@@@@ ‚S-3D‰æ–Êo—Í
		Call asCreate_HTML
		
	End If
	
End Sub


Sub asCreate_HTML()
'************************************************************************
'*  ŠÖ”–¼      : asCreate_HTML()
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : ‰æ–Ê•\Ž¦HTML
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : 2002/11/29 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ŽR‘º
'*              : 2006/10/13 Ver 6.10.13 ˆáŽZÁž‹@”\’Ç‰Á by T.Yoshimura
'*              : 2019/05/21 Rev 19.05.21 No.18_015 ŒyŒ¸Å—¦‘Î‰ž(s-57) by Îì
'************************************************************************
Dim xIdx	'ƒ‹[ƒvƒJƒEƒ“ƒ^
Dim aplngSyukka		'o‰×‹àŠz
Dim aplngKaikake	'”ƒŠ|‹àŠz
%>
<body>
	<form method="post" name="Kakunin" target="fraMeisai" onsubmit="return false">
	<!--ƒ{ƒ^ƒ“EŒ”•”-->
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td width="30%">
			&nbsp;
		</td>
		<td width="50%" align="center">
		<table width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
		 BORDERCOLOR="<% = BUYING_TABLE_BORDERCOLOR %>"
		 BORDERCOLORDARK="<% = BUYING_TABLE_BORDERCOLORDARK %>"
		 BORDERCOLORLIGHT="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
		<tr HEIGHT="21px">
			<td ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
				<font color=white>Œ”F</font>
				<font color=white><strong><% = CLng(UBound(agstrTblData,2)) + 1 %></strong></font>
				<font color=white>Œ	</font>
			</td>
		</tr>
		</table>
		</td>
		<td width="20%">
			&nbsp;
		</td>
	</tr>
	</table>
	
	<table width="<% = TABLE_WIDTH %>" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 BORDERCOLOR="<% = BUYING_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = BUYING_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="26px">
		<td WIDTH="<% = COL1_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">o‰×‹àŠz</font>
		</td>
		<td WIDTH="<% = COL2_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">”ƒŠ|‹àŠz</font>
		</td>
		<td WIDTH="<% = COL3_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">·ˆÙ‹àŠz</font>
		</td>
		<td WIDTH="<% = COL4_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">HÞ–¼</font>
		</td>
		<td WIDTH="<% = COL5_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">‹KŠi</font>
		</td>
		<td WIDTH="<% = COL6_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">o‰×—Ê</font>
		</td>
		<td WIDTH="<% = COL7_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">”ƒŠ|—Ê</font>
		</td>
		<td WIDTH="<% = COL8_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">’PˆÊ</font>
		</td>
		<td WIDTH="<% = COL9_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">“ü”</font>
		</td>
		<td WIDTH="<% = COL10_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">o‰×’P‰¿</font>
		</td>
		<td WIDTH="<% = COL11_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">”ƒŠ|’P‰¿</font>
		</td>
        <% if cint(Request("hdnOldFlg")) = 0 Then %>
		    <td WIDTH="<% = COL13_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			    <font color="white">o‰×Å‹æ•ª</font>
		    </td>
		    <td WIDTH="<% = COL14_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			    <font color="white">”ƒŠ|Å‹æ•ª</font>
		    </td>
            <% if agintReducedTaxStartFlg = 1 Then %>
		        <td WIDTH="<% = COL15_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			        <font color="white">o‰×Å—¦‹æ•ª</font>
		        </td>
		        <td WIDTH="<% = COL16_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			        <font color="white">”ƒŠ|Å—¦‹æ•ª</font>
		        </td>
            <% end if %>
        <% end if  %>


		<td WIDTH="<% = COL12_WIDTH %>" ALIGN="center" BGCOLOR="<% = BUYING_TABLE_TITLE %>" NOWRAP>
			<font color="white">HÞƒR[ƒh</font>
		</td>
	</tr>
<%
	For xIdx = 0 To UBound(agstrTblData,2)
		'o‰×‹àŠz
		aplngSyukka = cfSetZero(agstrTblData(9,xIdx))
		'”ƒŠ|‹àŠz
		aplngKaikake = cfSetZero(agstrTblData(10,xIdx))
%>	<tr height="15px">
		<!--o‰×‹àŠz-->
		<td WIDTH="<% = COL1_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(aplngSyukka,0) %>
		</td>
		<!--”ƒŠ|‹àŠz-->
		<td WIDTH="<% = COL2_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(aplngKaikake,0) %>
		</td>
		<!--·ˆÙ‹àŠz-->
		<td WIDTH="<% = COL3_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(Clng(aplngSyukka)-Clng(aplngKaikake),0) %>
		</td>
		<!--HÞ–¼-->
		<td WIDTH="<% = COL4_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(1,xIdx)) %>
		</td>
		<!--‹KŠi-->
		<td WIDTH="<% = COL5_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(2,xIdx)) %>
		</td>
		<!--o‰×—Ê-->
		<td WIDTH="<% = COL6_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(4,xIdx)),3,-1,0,-1) %>
		</td>
		<!--”ƒŠ|—Ê-->
		<td WIDTH="<% = COL7_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(5,xIdx)),3,-1,0,-1) %>
		</td>
		<!--’PˆÊ-->
		<td WIDTH="<% = COL8_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(6,xIdx)) %>
		</td>
		<!--“ü”-->
		<td WIDTH="<% = COL9_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(3,xIdx)),3,-1,0,-1) %>
		</td>
		<!--o‰×’P‰¿-->
		<td WIDTH="<% = COL10_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(7,xIdx)),2,-1,0,-1) %>
		</td>
		<!--”ƒŠ|’P‰¿-->
		<td WIDTH="<% = COL11_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= FormatNumber(cfSetZero(agstrTblData(8,xIdx)),2,-1,0,-1) %>
		</td>
        <% if cint(Request("hdnOldFlg")) = 0 Then %>
    		<!--o‰×Å‹æ•ª-->
		    <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			    <%= Trim(agstrTblData(14,xIdx)) %>&nbsp;
		    </td>
		    <!--”ƒŠ|Å‹æ•ª-->
		    <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			    <%= Trim(agstrTblData(15,xIdx)) %>&nbsp;
		    </td>
            <% if agintReducedTaxStartFlg = 1 Then %>
		        <!--o‰×Å—¦‹æ•ª-->
		        <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			        <%= Trim(agstrTblData(16,xIdx)) %>&nbsp;
		        </td>
		        <!--”ƒŠ|Å—¦‹æ•ª-->
		        <td WIDTH="<% = COL11_WIDTH %>" ALIGN="left" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			        <%= Trim(agstrTblData(17,xIdx)) %>&nbsp;
		        </td>
            <% end if  %>
        <% end if  %>


		<!--HÞƒR[ƒh-->
		<td WIDTH="<% = COL12_WIDTH %>" ALIGN="right" BGCOLOR="<% = BUYING_TABLE_FIELD %>" NOWRAP>
			<%= cfSetSpace(agstrTblData(0,xIdx)) %>
		</td>
	</tr>
<%
	Next
%>	</table>
	</form>
</body>
</html>
<%
End Sub


Function afExecIsanTorikeshi(apintKigyoCd,apintDenpyoNo)
'************************************************************************
'*  ŠÖ”–¼      : Function afExecIsanTorikeshi()
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : ˆáŽZÁž‚ÌŽÀs
'*  ˆø”        : apintKigyoCd : Šé‹ÆCD
'*              : apintDenpyoNo : “`•[CD
'*  –ß‚è’l      : True:¬Œ÷AFalse:Ž¸”s
'*  ”õl        :
'*  XV—š—ð    : 2006/10/13 Ver 6.10.13 ˆáŽZÁž‹@”\’Ç‰Á by T.Yoshimura
'*              : 2019/05/21 Rev 19.05.21 No.18_015 ŒyŒ¸Å—¦‘Î‰ž(s-57) by Îì
'************************************************************************
Dim apstrSysDate
Dim xSql
Dim xType
Dim xRecCont

	afExecIsanTorikeshi = False
	
	apstrSysDate = cfSetDatetime()
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ DBÚ‘±
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(90)
		Exit Function
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ƒe[ƒuƒ‹‘¶Ýƒ`ƒFƒbƒN
	xSql = "SELECT CASE WHEN S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† IS NULL"
	xSql = xSql & " THEN (CASE WHEN S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô† IS NULL THEN 0 ELSE 1 END)"
	xSql = xSql & " ELSE (CASE WHEN S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô† IS NULL THEN 2 ELSE 3 END) END"
	xSql = xSql & " FROM (SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô† FROM S_”„ã“`•[HF"
	xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
	xSql = xSql & ") AS S_”„ã“`•[HF"
	xSql = xSql & " LEFT JOIN (SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô† FROM S_Žd“ü“`•[HF"
	xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
	xSql = xSql & ") AS S_Žd“ü“`•[HF"
	xSql = xSql & " ON S_Žd“ü“`•[HF.Šé‹ÆCD=S_”„ã“`•[HF.Šé‹ÆCD AND S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô†=S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†"
	Select Case cfGetSearchData(xSql,xType,False)
	Case SQL_DATA_NONE
		'–¢o‰×‚Ì“`•[‚ÍˆáŽZÁž‚Å‚«‚Ü‚¹‚ñ
		Call asDisplayMsg(3)
		Call cfCloseDatabase
		Exit Function
	Case SQL_NG
		Response.Write "<!--" & xSql & "-->"
		Call asDisplayMsg(91)
		Call cfCloseDatabase
		Exit Function
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ƒ^ƒCƒv•Êˆ—
	Select Case CInt(xType)
	Case 0,1	'–¢o‰×
		'–¢o‰×‚Ì“`•[‚ÍˆáŽZÁž‚Å‚«‚Ü‚¹‚ñ
		'ƒƒWƒbƒNã–¢“ž’BiƒtƒFƒCƒ‹ƒZ[ƒtj
		Call asDisplayMsg(3)
		Call cfCloseDatabase
		Exit Function
	Case 2	'–¢ŒŸ•i
		objConn.BeginTrans
		
		'S_Žd“ü“`•[MF‚ÌXViíœ•‘}“üj
		xSql = "DELETE FROM S_Žd“ü“`•[MF WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(92)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		xSql = "INSERT INTO S_Žd“ü“`•[MF (Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,Žd“ü”—Ê,“X•ÜŽd“ü’P‰¿,“X•ÜŽd“ü‹àŠz,Žd“ü’P‰¿,Žd“ü‹àŠz"
		xSql = xSql & ",Õ°»ÞID,XV“ú•t"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & ") SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,”„ã”—Ê,“X•Ü”„ã’P‰¿,“X•Ü”„ã‹àŠz,”„ã’P‰¿,”„ã‹àŠz"
		xSql = xSql & ",'" & Session("LogonID") & "','" & apstrSysDate & "'"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & " FROM S_”„ã“`•[MF"
		xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(93)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_Žd“ü“`•[HF‚Ì‘}“ü
		xSql = "INSERT INTO S_Žd“ü“`•[HF (Šé‹ÆCD,Šé‹Æ“`•[”Ô†,Œ³Šé‹Æ“`•[”Ô†,Žd“üæ“`•[”Ô†"
		xSql = xSql & ",“X•ÜCD,•”–åCD,Žd“üæCD,Žd“üæ‰c‹ÆŠCD,‰È–ÚCD"
		xSql = xSql & ",”­’“ú,Žd“ü“ú,¸ŽZŽd“ü“ú,ŒŸ•i‹æ•ª,“`•[‹æ•ª,Žx•¥‹æ•ª"
		xSql = xSql & ",“X•Ü“`•[‡Œv‹àŠz,“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz,“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",“`•[‡Œv‹àŠz,“`•[ŠOÅ‘ÎÛ‹àŠz,“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",ŒŸ•i“úŽž,XVÌ×¸Þ,“`•[”­s‹æ•ª"
		xSql = xSql & ",Õ°»ÞID,XV“ú•t"
        xSql = xSql & ",•Ô•iŒ³”NŒŽ,‹ŒÅ—¦Ì×¸Þ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
		xSql = xSql & ") SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô†,Œ³Šé‹Æ“`•[”Ô†,Žd“üæŠé‹Æ“`•[”Ô†"
		xSql = xSql & ",“X•ÜCD,•”–åCD,Žd“üæCD,Žd“üæ‰c‹ÆŠCD,‰È–ÚCD"
		xSql = xSql & ",”­’“ú,o‰×“ú,”„ã“ú,ŒŸ•i‹æ•ª,“`•[‹æ•ª,Žx•¥‹æ•ª"
		xSql = xSql & ",“X•Ü“`•[‡Œv‹àŠz,“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz,“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",“`•[‡Œv‹àŠz,“`•[ŠOÅ‘ÎÛ‹àŠz,“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",'" & apstrSysDate & "',XVÌ×¸Þ,“`•[”­s‹æ•ª"
		xSql = xSql & ",'" & Session("LogonID") & "','" & apstrSysDate & "'"
        xSql = xSql & ",•Ô•iŒ³”NŒŽ,‹ŒÅ—¦Ì×¸Þ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
		xSql = xSql & " FROM S_”„ã“`•[HF"
		xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(94)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_Žd“ü“`•[»ÌÞHF‚Ì‘}“ü
		xSql = "INSERT INTO S_Žd“ü“`•[»ÌÞHF (Šé‹ÆCD,Šé‹Æ“`•[”Ô†"
        xSql = xSql & ",”z‘—ÊßÀ°ÝCD"
        xSql = xSql & ",Á”ïÅ—¦"
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz"
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz"
        xSql = xSql & ",Õ°»ÞID,XV“ú•t"
        xSql = xSql & ",Á”ïÅ—¦_ŒyŒ¸"
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz"
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz"
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz"
        xSql = xSql & ",“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz"
		xSql = xSql & ") SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô†"
        xSql = xSql & ",”z‘—ÊßÀ°ÝCD"
        xSql = xSql & ",Á”ïÅ—¦"
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz"
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",'" & Session("LogonID") & "','" & apstrSysDate & "'"
        xSql = xSql & ",Á”ïÅ—¦_ŒyŒ¸"
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz"
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz"
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ"
        xSql = xSql & ",“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz"
        xSql = xSql & ",“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz"
		xSql = xSql & " FROM S_”„ã“`•[»ÌÞHF"
		xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(94)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If

		'S_“üo‰×—\’è“`•[MF‚ÌXViíœ•‘}“üj
		xSql = "DELETE FROM S_“üo‰×—\’è“`•[MF WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(95)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		xSql = "INSERT INTO S_“üo‰×—\’è“`•[MF (Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,Žd“ü”—Ê,“X•ÜŽd“ü’P‰¿,“X•ÜŽd“ü‹àŠz,Žd“ü’P‰¿,Žd“ü‹àŠz"
		xSql = xSql & ",Õ°»ÞID,XV“ú•t"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & ") SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,”„ã”—Ê,“X•Ü”„ã’P‰¿,“X•Ü”„ã‹àŠz,”„ã’P‰¿,”„ã‹àŠz"
		xSql = xSql & ",'" & Session("LogonID") & "','" & apstrSysDate & "'"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & " FROM S_”„ã“`•[MF"
		xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(96)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_“üo‰×—\’è“`•[HF‚ÌXV
		xSql = "UPDATE S_“üo‰×—\’è“`•[HF SET"
		xSql = xSql & " ¸ŽZŽd“ü“ú=S_”„ã“`•[HF.”„ã“ú"
		xSql = xSql & ",“X•Ü“`•[‡Œv‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[‡Œv‹àŠz"
		xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz"
		xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",“`•[‡Œv‹àŠz=S_”„ã“`•[HF.“`•[‡Œv‹àŠz"
		xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz=S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz"
		xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz=S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",–¾×Œ”=" & xRecCont
		xSql = xSql & ",Õ°»ÞID='" & Session("LogonID") & "'"
		xSql = xSql & ",XV“ú•t='" & apstrSysDate & "'"
        xSql = xSql & ",•Ô•iŒ³”NŒŽ = S_”„ã“`•[HF.•Ô•iŒ³”NŒŽ "
        xSql = xSql & ",‹ŒÅ—¦Ì×¸Þ = S_”„ã“`•[HF.‹ŒÅ—¦ƒtƒ‰ƒO "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
		xSql = xSql & " FROM S_”„ã“`•[HF"
		xSql = xSql & " WHERE S_”„ã“`•[HF.Šé‹ÆCD=S_“üo‰×—\’è“`•[HF.Šé‹ÆCD"
		xSql = xSql & " AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†=S_“üo‰×—\’è“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & " AND S_“üo‰×—\’è“`•[HF.Šé‹ÆCD=" & apintKigyoCd
		xSql = xSql & " AND S_“üo‰×—\’è“`•[HF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(97)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_“üo‰×—\’è“`•[»ÌÞHF
		xSql = "UPDATE S_“üo‰×—\’è“`•[»ÌÞHF SET"
        xSql = xSql & " ”z‘—ÊßÀ°ÝCD = S_”„ã“`•[»ÌÞHF.”z‘—ÊßÀ°ÝCD "
        xSql = xSql & ",Á”ïÅ—¦ = S_”„ã“`•[»ÌÞHF.Á”ïÅ—¦ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz "
        xSql = xSql & ",Õ°»ÞID = S_”„ã“`•[»ÌÞHF.Õ°»ÞID "
        xSql = xSql & ",XV“ú•t = S_”„ã“`•[»ÌÞHF.XV“ú•t "
        xSql = xSql & ",Á”ïÅ—¦_ŒyŒ¸ = S_”„ã“`•[»ÌÞHF.Á”ïÅ—¦_ŒyŒ¸ "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz "
		xSql = xSql & " FROM S_”„ã“`•[»ÌÞHF"
		xSql = xSql & " WHERE S_”„ã“`•[»ÌÞHF.Šé‹ÆCD=S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹ÆCD"
		xSql = xSql & " AND S_”„ã“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†=S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & " AND S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹ÆCD=" & apintKigyoCd
		xSql = xSql & " AND S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(97)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If

		'S_ˆáŽZ“`•[–¾×‚Ìíœ
        If Cint(Request("hdnOldFlg"))=0 Then
		    xSql = "DELETE FROM S_ˆáŽZ“`•[–¾× WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		    objConn.EXECUTE xSql,xRecCont
		    If err<>0 then
			    CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    Call asDisplayMsg(95)
			    objConn.RollbackTrans
			    Call cfCloseDatabase
			    Exit Function
		    End If
        End If

		objConn.CommitTrans
	Case 3	'‘o•ûŠm’èÏ‚Ý
		objConn.BeginTrans
		
		'S_Žd“ü“`•[MF‚ÌXViíœ•‘}“üj
		xSql = "DELETE FROM S_Žd“ü“`•[MF WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(92)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		xSql = "INSERT INTO S_Žd“ü“`•[MF (Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,Žd“ü”—Ê,“X•ÜŽd“ü’P‰¿,“X•ÜŽd“ü‹àŠz,Žd“ü’P‰¿,Žd“ü‹àŠz"
		xSql = xSql & ",Õ°»ÞID,XV“ú•t"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & ") SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,”„ã”—Ê,“X•Ü”„ã’P‰¿,“X•Ü”„ã‹àŠz,”„ã’P‰¿,”„ã‹àŠz"
		xSql = xSql & ",'" & Session("LogonID") & "','" & apstrSysDate & "'"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & " FROM S_”„ã“`•[MF"
		xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(93)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_Žd“ü“`•[HF‚ÌXV
		xSql = "UPDATE S_Žd“ü“`•[HF SET"
		xSql = xSql & " ¸ŽZŽd“ü“ú=S_”„ã“`•[HF.”„ã“ú"
		xSql = xSql & ",“X•Ü“`•[‡Œv‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[‡Œv‹àŠz"
		xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz"
		xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",“`•[‡Œv‹àŠz=S_”„ã“`•[HF.“`•[‡Œv‹àŠz"
		xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz=S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz"
		xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz=S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",Õ°»ÞID='" & Session("LogonID") & "'"
		xSql = xSql & ",XV“ú•t='" & apstrSysDate & "'"
        xSql = xSql & ",•Ô•iŒ³”NŒŽ = S_”„ã“`•[HF.•Ô•iŒ³”NŒŽ "
        xSql = xSql & ",‹ŒÅ—¦Ì×¸Þ = S_”„ã“`•[HF.‹ŒÅ—¦ƒtƒ‰ƒO "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
		xSql = xSql & " FROM S_”„ã“`•[HF"
		xSql = xSql & " WHERE S_”„ã“`•[HF.Šé‹ÆCD=S_Žd“ü“`•[HF.Šé‹ÆCD"
		xSql = xSql & " AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†=S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & " AND S_Žd“ü“`•[HF.Šé‹ÆCD=" & apintKigyoCd
		xSql = xSql & " AND S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(94)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If

		'S_Žd“ü“`•[»ÌÞHF‚ÌXV
		xSql = "UPDATE S_Žd“ü“`•[»ÌÞHF SET"
        xSql = xSql & " ”z‘—ÊßÀ°ÝCD = S_”„ã“`•[»ÌÞHF.”z‘—ÊßÀ°ÝCD "
        xSql = xSql & ",Á”ïÅ—¦ = S_”„ã“`•[»ÌÞHF.Á”ïÅ—¦ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz "
        xSql = xSql & ",Õ°»ÞID = S_”„ã“`•[»ÌÞHF.Õ°»ÞID "
        xSql = xSql & ",XV“ú•t = S_”„ã“`•[»ÌÞHF.XV“ú•t "
        xSql = xSql & ",Á”ïÅ—¦_ŒyŒ¸ = S_”„ã“`•[»ÌÞHF.Á”ïÅ—¦_ŒyŒ¸ "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz "
		xSql = xSql & " FROM S_”„ã“`•[»ÌÞHF"
		xSql = xSql & " WHERE S_Žd“ü“`•[»ÌÞHF.Šé‹ÆCD=S_”„ã“`•[»ÌÞHF.Šé‹ÆCD"
		xSql = xSql & " AND S_Žd“ü“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†=S_”„ã“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & " AND S_Žd“ü“`•[»ÌÞHF.Šé‹ÆCD=" & apintKigyoCd
		xSql = xSql & " AND S_Žd“ü“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			Call csOutputLogTxt(err.number, "afExecIsanTorikeshi(meisai.asp):" & err.Description & "ySQLz" & xSql , "Error", "GUF020")
			Call asDisplayMsg(94)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_“üo‰×—\’è“`•[MF‚ÌXViíœ•‘}“üj
		xSql = "DELETE FROM S_“üo‰×—\’è“`•[MF WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(95)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		xSql = "INSERT INTO S_“üo‰×—\’è“`•[MF (Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,Žd“ü”—Ê,“X•ÜŽd“ü’P‰¿,“X•ÜŽd“ü‹àŠz,Žd“ü’P‰¿,Žd“ü‹àŠz"
		xSql = xSql & ",Õ°»ÞID,XV“ú•t"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & ") SELECT Šé‹ÆCD,Šé‹Æ“`•[”Ô†,s”Ô†,Šé‹ÆHÞCD,‹ÆŽÒHÞCD"
		xSql = xSql & ",”­’”—Ê,o‰×”—Ê,”„ã”—Ê,“X•Ü”„ã’P‰¿,“X•Ü”„ã‹àŠz,”„ã’P‰¿,”„ã‹àŠz"
		xSql = xSql & ",'" & Session("LogonID") & "','" & apstrSysDate & "'"
        xSql = xSql & ",Á”ïÅ‹æ•ª,Á”ïÅ—¦‹æ•ª,Å”²’P‰¿,“X•ÜÅ”²’P‰¿,’P‰¿Á”ïÅ,“X•Ü’P‰¿Á”ïÅ "
		xSql = xSql & " FROM S_”„ã“`•[MF"
		xSql = xSql & " WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(96)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_“üo‰×—\’è“`•[HF‚ÌXV
		xSql = "UPDATE S_“üo‰×—\’è“`•[HF SET"
		xSql = xSql & " ¸ŽZŽd“ü“ú=S_”„ã“`•[HF.”„ã“ú"
		xSql = xSql & ",“X•Ü“`•[‡Œv‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[‡Œv‹àŠz"
		xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz"
		xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz=S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",“`•[‡Œv‹àŠz=S_”„ã“`•[HF.“`•[‡Œv‹àŠz"
		xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz=S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz"
		xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz=S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & ",–¾×Œ”=" & xRecCont
		xSql = xSql & ",Õ°»ÞID='" & Session("LogonID") & "'"
		xSql = xSql & ",XV“ú•t='" & apstrSysDate & "'"
        xSql = xSql & ",•Ô•iŒ³”NŒŽ = S_”„ã“`•[HF.•Ô•iŒ³”NŒŽ "
        xSql = xSql & ",‹ŒÅ—¦Ì×¸Þ = S_”„ã“`•[HF.‹ŒÅ—¦ƒtƒ‰ƒO "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
		xSql = xSql & " FROM S_”„ã“`•[HF"
		xSql = xSql & " WHERE S_”„ã“`•[HF.Šé‹ÆCD=S_“üo‰×—\’è“`•[HF.Šé‹ÆCD"
		xSql = xSql & " AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†=S_“üo‰×—\’è“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & " AND S_“üo‰×—\’è“`•[HF.Šé‹ÆCD=" & apintKigyoCd
		xSql = xSql & " AND S_“üo‰×—\’è“`•[HF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(97)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If
		
		'S_“üo‰×—\’è“`•[»ÌÞHF
		xSql = "UPDATE S_“üo‰×—\’è“`•[»ÌÞHF SET"
        xSql = xSql & " ”z‘—ÊßÀ°ÝCD = S_”„ã“`•[»ÌÞHF.”z‘—ÊßÀ°ÝCD "
        xSql = xSql & ",Á”ïÅ—¦ = S_”„ã“`•[»ÌÞHF.Á”ïÅ—¦ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz "
        xSql = xSql & ",Õ°»ÞID = S_”„ã“`•[»ÌÞHF.Õ°»ÞID "
        xSql = xSql & ",XV“ú•t = S_”„ã“`•[»ÌÞHF.XV“ú•t "
        xSql = xSql & ",Á”ïÅ—¦_ŒyŒ¸ = S_”„ã“`•[»ÌÞHF.Á”ïÅ—¦_ŒyŒ¸ "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅ‘ÎÛ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz_•W€Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ = S_”„ã“`•[»ÌÞHF.“`•[“àÅÁ”ïÅ‹àŠz_ŒyŒ¸Å—¦‘ÎÛ "
        xSql = xSql & ",“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz "
        xSql = xSql & ",“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz = S_”„ã“`•[»ÌÞHF.“X•Ü“`•[”ñ‰ÛÅ‘ÎÛ‹àŠz "
		xSql = xSql & " FROM S_”„ã“`•[»ÌÞHF"
		xSql = xSql & " WHERE S_”„ã“`•[»ÌÞHF.Šé‹ÆCD=S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹ÆCD"
		xSql = xSql & " AND S_”„ã“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†=S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & " AND S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹ÆCD=" & apintKigyoCd
		xSql = xSql & " AND S_“üo‰×—\’è“`•[»ÌÞHF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		objConn.EXECUTE xSql,xRecCont
		If err<>0 then
			CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			Call asDisplayMsg(97)
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Function
		End If

        'S_ˆáŽZ“`•[–¾×‚Ìíœ
        If Cint(Request("hdnOldFlg"))=0 Then
		    xSql = "DELETE FROM S_ˆáŽZ“`•[–¾× WHERE Šé‹ÆCD=" & apintKigyoCd & " AND Šé‹Æ“`•[”Ô†=" & apintDenpyoNo
		    objConn.EXECUTE xSql,xRecCont
		    If err<>0 then
			    CALL csInsLog(1,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    Call asDisplayMsg(95)
			    objConn.RollbackTrans
			    Call cfCloseDatabase
			    Exit Function
		    End If
        End If


		objConn.CommitTrans
	End Select
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ DBÚ‘±‰ðœ
	Call cfCloseDatabase
	
	afExecIsanTorikeshi = True
	
End Function


Function afGetMeisaiShougouSQL(apintKigyoCd,apintTenpoCd,apintSiiresakiCd,apintDenpyoNo)
'************************************************************************
'*  ŠÖ”–¼      : Function afGetMeisaiShougouSQL()
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : ”ƒŠ|–¾×Æ‡—p‚ÌSQLŽæ“¾
'*  ˆø”        : apintKigyoCd : Šé‹ÆCD
'*              : apintTenpoCd : “X•ÜCD
'*              : apintSiiresakiCd : Žd“üæCD
'*              : apintDenpyoNo : “`•[CD
'*  –ß‚è’l      : SQL•¶Žš—ñ
'*  ”õl        :
'*  XV—š—ð    : 2006/10/13 Ver 6.10.13 ˆáŽZÁž‹@”\’Ç‰Á by T.Yoshimura
'*              : 2019/05/21 Rev 19.05.21 No.18_015 ŒyŒ¸Å—¦‘Î‰ž(s-57) by Îì
'************************************************************************
Dim apIsHonbu
Dim xSql
	
	'FCƒW[Šé‹Æ—p‚È‚Ì‚ÅAí‚ÉFalse
	'If CLng(Session("WK_COMTYPE")) = 3 Then
	'	apIsHonbu = True
	'Else
		apIsHonbu = False
	'End If
	
	xSql = "SELECT ”„ã“`•[F.Šé‹ÆHÞCD,VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆHÞ–¼Ì"				'Šé‹ÆHÞCD,Šé‹ÆHÞ–¼Ì
	xSql = xSql & ",CASE WHEN (VM_Šé‹Æ“X•ÜHÞ.Žd“üæCD=" & apintSiiresakiCd & ")"	'‹KŠi
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.‹KŠi"
	xSql = xSql & " WHEN (VM_Šé‹Æ“X•ÜHÞ.VŽd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.V‹KŠi"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",CASE WHEN (VM_Šé‹Æ“X•ÜHÞ.Žd“üæCD=" & apintSiiresakiCd & ")"	'”­’“ü”
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.”­’“ü”"
	xSql = xSql & " WHEN (VM_Šé‹Æ“X•ÜHÞ.VŽd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.V”­’“ü”"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",”„ã“`•[F.”„ã”—Ê,Žd“ü“`•[F.Žd“ü”—Ê"							'”„ã”—Ê,Žd“ü”—Ê
	xSql = xSql & ",M_’PˆÊ.’PˆÊ–¼Ì"												'’PˆÊ–¼Ì
	xSql = xSql & ",”„ã“`•[F.”„ã’P‰¿,Žd“ü“`•[F.Žd“ü’P‰¿"							'”„ã’P‰¿,Žd“ü’P‰¿
	xSql = xSql & ",”„ã“`•[F.”„ã‹àŠz,Žd“ü“`•[F.Žd“ü‹àŠz"							'”„ã‹àŠz,Žd“ü‹àŠz
	xSql = xSql & ",”„ã“`•[F.s”Ô†,”„ã“`•[F.Šé‹Æ“`•[”Ô†,”„ã“`•[F.“`•[‹æ•ª"		's”Ô†,Šé‹Æ“`•[”Ô†,“`•[‹æ•ª
    xSql = xSql & ", ”„ã“`•[F.”„ãÁ”ïÅ‹æ•ª, Žd“ü“`•[F.Žd“üÁ”ïÅ‹æ•ª, ”„ã“`•[F.”„ãÁ”ïÅ—¦‹æ•ª, Žd“ü“`•[F.Žd“üÁ”ïÅ—¦‹æ•ª "
    xSql = xSql & ",CASE WHEN ISNULL(Žd“ü“`•[F.¸ŽZŽd“ü“ú,”„ã“`•[F.”„ã“ú) >= M_ºÝÄÛ°Ù.ŒyŒ¸Å—¦ŠJŽn“ú "
	xSql = xSql & "      THEN 1 ELSE 0 END AS ŒyŒ¸Å—¦ŠJŽnƒtƒ‰ƒO "
	xSql = xSql & " FROM ("
	'”„ã“`•[F
	xSql = xSql & "(SELECT S_”„ã“`•[HF.Šé‹ÆCD,S_”„ã“`•[HF.“X•ÜCD,S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†,S_”„ã“`•[HF.”„ã“ú,S_”„ã“`•[MF.s”Ô†"
	xSql = xSql & ",S_”„ã“`•[MF.Šé‹ÆHÞCD,S_”„ã“`•[HF.Žd“üæCD,S_”„ã“`•[MF.”„ã”—Ê"
	'If apIsHonbu Then
	'	xSql = xSql & ",S_”„ã“`•[MF.”„ã’P‰¿ AS ”„ã’P‰¿,S_”„ã“`•[MF.”„ã‹àŠz AS ”„ã‹àŠz"
	'Else
		xSql = xSql & ",S_”„ã“`•[MF.“X•Ü”„ã’P‰¿ AS ”„ã’P‰¿,S_”„ã“`•[MF.“X•Ü”„ã‹àŠz AS ”„ã‹àŠz"
	'End If
	xSql = xSql & ",S_”„ã“`•[HF.“`•[‹æ•ª"
    xSql = xSql & ", CASE S_”„ã“`•[MF.Á”ïÅ‹æ•ª WHEN 0 THEN 'ŠOÅ' WHEN 1 THEN '“àÅ' WHEN 2 THEN '”ñ‰ÛÅ' ELSE '' END ”„ãÁ”ïÅ‹æ•ª "
	xSql = xSql & ",CASE WHEN S_”„ã“`•[HF.‹ŒÅ—¦Ì×¸Þ = 1 "
	xSql = xSql & "      THEN '‹ŒÅ—¦' "
	xSql = xSql & "      ELSE CASE S_”„ã“`•[MF.Á”ïÅ—¦‹æ•ª " 
	xSql = xSql & "           WHEN 0 THEN 'ŒyŒ¸' "
	xSql = xSql & "           WHEN 1 THEN '•W€' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS ”„ãÁ”ïÅ—¦‹æ•ª "
	xSql = xSql & " FROM S_”„ã“`•[HF"
	xSql = xSql & " INNER JOIN S_”„ã“`•[MF"
	xSql = xSql & " ON (S_”„ã“`•[HF.Šé‹ÆCD = S_”„ã“`•[MF.Šé‹ÆCD) AND (S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† = S_”„ã“`•[MF.Šé‹Æ“`•[”Ô†)"
	xSql = xSql & " WHERE (S_”„ã“`•[HF.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_”„ã“`•[HF.“X•ÜCD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_”„ã“`•[HF.Žd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS ”„ã“`•[F"
	'Žd“ü“`•[F
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT S_Žd“ü“`•[HF.Šé‹ÆCD,S_Žd“ü“`•[HF.“X•ÜCD,S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô†,S_Žd“ü“`•[HF.¸ŽZŽd“ü“ú,S_Žd“ü“`•[MF.s”Ô†"
	xSql = xSql & ",S_Žd“ü“`•[MF.Šé‹ÆHÞCD,S_Žd“ü“`•[HF.Žd“üæCD,S_Žd“ü“`•[MF.Žd“ü”—Ê"
	'If apIsHonbu Then
	'	xSql = xSql & ",S_Žd“ü“`•[MF.Žd“ü’P‰¿ AS Žd“ü’P‰¿,S_Žd“ü“`•[MF.Žd“ü‹àŠz AS Žd“ü‹àŠz"
	'Else
		xSql = xSql & ",S_Žd“ü“`•[MF.“X•ÜŽd“ü’P‰¿ AS Žd“ü’P‰¿,S_Žd“ü“`•[MF.“X•ÜŽd“ü‹àŠz AS Žd“ü‹àŠz"
	'End If
	xSql = xSql & ",S_Žd“ü“`•[HF.“`•[‹æ•ª"
    xSql = xSql & ", CASE S_Žd“ü“`•[MF.Á”ïÅ‹æ•ª WHEN 0 THEN 'ŠOÅ' WHEN 1 THEN '“àÅ' WHEN 2 THEN '”ñ‰ÛÅ' ELSE '' END Žd“üÁ”ïÅ‹æ•ª "
    xSql = xSql & ",CASE WHEN S_Žd“ü“`•[HF.‹ŒÅ—¦Ì×¸Þ = 1 "
	xSql = xSql & "      THEN '‹ŒÅ—¦' "
	xSql = xSql & "      ELSE CASE S_Žd“ü“`•[MF.Á”ïÅ—¦‹æ•ª " 
	xSql = xSql & "           WHEN 0 THEN 'ŒyŒ¸' "
	xSql = xSql & "           WHEN 1 THEN '•W€' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS Žd“üÁ”ïÅ—¦‹æ•ª "
	xSql = xSql & " FROM S_Žd“ü“`•[HF"
	xSql = xSql & " INNER JOIN S_Žd“ü“`•[MF"
	xSql = xSql & " ON (S_Žd“ü“`•[HF.Šé‹ÆCD = S_Žd“ü“`•[MF.Šé‹ÆCD) AND (S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô† = S_Žd“ü“`•[MF.Šé‹Æ“`•[”Ô†)"
	xSql = xSql & " WHERE (S_Žd“ü“`•[HF.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_Žd“ü“`•[HF.“X•ÜCD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_Žd“ü“`•[HF.Žd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS Žd“ü“`•[F"
	xSql = xSql & " ON (”„ã“`•[F.Žd“üæCD = Žd“ü“`•[F.Žd“üæCD)"
	xSql = xSql & " AND (”„ã“`•[F.Šé‹ÆHÞCD = Žd“ü“`•[F.Šé‹ÆHÞCD)"
	xSql = xSql & " AND (”„ã“`•[F.s”Ô† = Žd“ü“`•[F.s”Ô†)"
	xSql = xSql & " AND (”„ã“`•[F.Šé‹Æ“`•[”Ô† = Žd“ü“`•[F.Šé‹Æ“`•[”Ô†)"
	xSql = xSql & " AND (”„ã“`•[F.“X•ÜCD = Žd“ü“`•[F.“X•ÜCD)"
	xSql = xSql & " AND (”„ã“`•[F.Šé‹ÆCD = Žd“ü“`•[F.Šé‹ÆCD)"
	xSql = xSql & ")"
	'VM_Šé‹Æ“X•ÜHÞ•M_’PˆÊ
	xSql = xSql & " LEFT JOIN VM_Šé‹Æ“X•ÜHÞ"
	xSql = xSql & " ON (”„ã“`•[F.Šé‹ÆHÞCD = VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆHÞCD)"
	xSql = xSql & " AND (”„ã“`•[F.“X•ÜCD = VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD)"
	xSql = xSql & " AND (”„ã“`•[F.Šé‹ÆCD = VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD)"
	xSql = xSql & " LEFT JOIN M_’PˆÊ"
	xSql = xSql & " ON (CASE WHEN (VM_Šé‹Æ“X•ÜHÞ.Žd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.’P‰¿’PˆÊ"
	xSql = xSql & " WHEN VM_Šé‹Æ“X•ÜHÞ.VŽd“üæCD=" & apintSiiresakiCd & ""
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.V’P‰¿’PˆÊ"
	xSql = xSql & " ELSE NULL END) = M_’PˆÊ.’PˆÊCD"
	xSql = xSql & " LEFT JOIN M_ºÝÄÛ°Ù WITH(NOLOCK) "    
	xSql = xSql & " ON M_ºÝÄÛ°Ù.ID = 1 "
	xSql = xSql & " "
	xSql = xSql & "UNION"
	xSql = xSql & " "
	xSql = xSql & "SELECT Žd“ü“`•[F.Šé‹ÆHÞCD,VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆHÞ–¼Ì"		'Šé‹ÆHÞCD,Šé‹ÆHÞ–¼Ì
	xSql = xSql & ",CASE WHEN (VM_Šé‹Æ“X•ÜHÞ.Žd“üæCD=" & apintSiiresakiCd & ")"	'‹KŠi
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.‹KŠi"
	xSql = xSql & " WHEN (VM_Šé‹Æ“X•ÜHÞ.VŽd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.V‹KŠi"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",CASE WHEN (VM_Šé‹Æ“X•ÜHÞ.Žd“üæCD=" & apintSiiresakiCd & ")"	'”­’“ü”
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.”­’“ü”"
	xSql = xSql & " WHEN (VM_Šé‹Æ“X•ÜHÞ.VŽd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.V”­’“ü”"
	xSql = xSql & " ELSE NULL END"
	xSql = xSql & ",”„ã“`•[F.”„ã”—Ê,Žd“ü“`•[F.Žd“ü”—Ê"							'”„ã”—Ê,Žd“ü”—Ê
	xSql = xSql & ",M_’PˆÊ.’PˆÊ–¼Ì"												'’PˆÊ–¼Ì
	xSql = xSql & ",”„ã“`•[F.”„ã’P‰¿,Žd“ü“`•[F.Žd“ü’P‰¿"							'”„ã’P‰¿,Žd“ü’P‰¿
	xSql = xSql & ",”„ã“`•[F.”„ã‹àŠz,Žd“ü“`•[F.Žd“ü‹àŠz"							'”„ã‹àŠz,Žd“ü‹àŠz
	xSql = xSql & ",Žd“ü“`•[F.s”Ô†,Žd“ü“`•[F.Šé‹Æ“`•[”Ô†,Žd“ü“`•[F.“`•[‹æ•ª"		's”Ô†,Šé‹Æ“`•[”Ô†,“`•[‹æ•ª
    xSql = xSql & ", ”„ã“`•[F.”„ãÁ”ïÅ‹æ•ª, Žd“ü“`•[F.Žd“üÁ”ïÅ‹æ•ª, ”„ã“`•[F.”„ãÁ”ïÅ—¦‹æ•ª, Žd“ü“`•[F.Žd“üÁ”ïÅ—¦‹æ•ª "
    xSql = xSql & ",CASE WHEN ISNULL(Žd“ü“`•[F.¸ŽZŽd“ü“ú,”„ã“`•[F.”„ã“ú) >= M_ºÝÄÛ°Ù.ŒyŒ¸Å—¦ŠJŽn“ú "
	xSql = xSql & "      THEN 1 ELSE 0 END AS ŒyŒ¸Å—¦ŠJŽnƒtƒ‰ƒO "
	xSql = xSql & " FROM ("
	'Žd“ü“`•[F
	xSql = xSql & "(SELECT S_Žd“ü“`•[HF.Šé‹ÆCD,S_Žd“ü“`•[HF.“X•ÜCD,S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô†,S_Žd“ü“`•[HF.¸ŽZŽd“ü“ú,S_Žd“ü“`•[MF.s”Ô†"
	xSql = xSql & ",S_Žd“ü“`•[MF.Šé‹ÆHÞCD,S_Žd“ü“`•[HF.Žd“üæCD,S_Žd“ü“`•[MF.Žd“ü”—Ê"
	'If apIsHonbu Then
	'	xSql = xSql & ",S_Žd“ü“`•[MF.Žd“ü’P‰¿ AS Žd“ü’P‰¿,S_Žd“ü“`•[MF.Žd“ü‹àŠz AS Žd“ü‹àŠz"
	'Else
		xSql = xSql & ",S_Žd“ü“`•[MF.“X•ÜŽd“ü’P‰¿ AS Žd“ü’P‰¿,S_Žd“ü“`•[MF.“X•ÜŽd“ü‹àŠz AS Žd“ü‹àŠz"
	'End If
	xSql = xSql & ",S_Žd“ü“`•[HF.“`•[‹æ•ª"
    xSql = xSql & ", CASE S_Žd“ü“`•[MF.Á”ïÅ‹æ•ª WHEN 0 THEN 'ŠOÅ' WHEN 1 THEN '“àÅ' WHEN 2 THEN '”ñ‰ÛÅ' ELSE '' END Žd“üÁ”ïÅ‹æ•ª "
    xSql = xSql & ",CASE WHEN S_Žd“ü“`•[HF.‹ŒÅ—¦Ì×¸Þ = 1 "
	xSql = xSql & "      THEN '‹ŒÅ—¦' "
	xSql = xSql & "      ELSE CASE S_Žd“ü“`•[MF.Á”ïÅ—¦‹æ•ª " 
	xSql = xSql & "           WHEN 0 THEN 'ŒyŒ¸' "
	xSql = xSql & "           WHEN 1 THEN '•W€' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS Žd“üÁ”ïÅ—¦‹æ•ª "
	xSql = xSql & " FROM S_Žd“ü“`•[HF"
	xSql = xSql & " INNER JOIN S_Žd“ü“`•[MF"
	xSql = xSql & " ON (S_Žd“ü“`•[HF.Šé‹ÆCD = S_Žd“ü“`•[MF.Šé‹ÆCD) AND (S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô† = S_Žd“ü“`•[MF.Šé‹Æ“`•[”Ô†)"
	xSql = xSql & " WHERE (S_Žd“ü“`•[HF.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_Žd“ü“`•[HF.“X•ÜCD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_Žd“ü“`•[HF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_Žd“ü“`•[HF.Žd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS Žd“ü“`•[F"
	'”„ã“`•[F
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & "(SELECT S_”„ã“`•[HF.Šé‹ÆCD,S_”„ã“`•[HF.“X•ÜCD,S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†,S_”„ã“`•[HF.”„ã“ú,S_”„ã“`•[MF.s”Ô†"
	xSql = xSql & ",S_”„ã“`•[MF.Šé‹ÆHÞCD,S_”„ã“`•[HF.Žd“üæCD,S_”„ã“`•[MF.”„ã”—Ê"
	'If apIsHonbu Then
	'	xSql = xSql & ",S_”„ã“`•[MF.”„ã’P‰¿ AS ”„ã’P‰¿,S_”„ã“`•[MF.”„ã‹àŠz AS ”„ã‹àŠz"
	'Else
		xSql = xSql & ",S_”„ã“`•[MF.“X•Ü”„ã’P‰¿ AS ”„ã’P‰¿,S_”„ã“`•[MF.“X•Ü”„ã‹àŠz AS ”„ã‹àŠz"
	'End If
	xSql = xSql & ",S_”„ã“`•[HF.“`•[‹æ•ª"
    xSql = xSql & ", CASE S_”„ã“`•[MF.Á”ïÅ‹æ•ª WHEN 0 THEN 'ŠOÅ' WHEN 1 THEN '“àÅ' WHEN 2 THEN '”ñ‰ÛÅ' ELSE '' END ”„ãÁ”ïÅ‹æ•ª "
	xSql = xSql & ",CASE WHEN S_”„ã“`•[HF.‹ŒÅ—¦Ì×¸Þ = 1 "
	xSql = xSql & "      THEN '‹ŒÅ—¦' "
	xSql = xSql & "      ELSE CASE S_”„ã“`•[MF.Á”ïÅ—¦‹æ•ª " 
	xSql = xSql & "           WHEN 0 THEN 'ŒyŒ¸' "
	xSql = xSql & "           WHEN 1 THEN '•W€' "
	xSql = xSql & "           ELSE '' END "
	xSql = xSql & "      END AS ”„ãÁ”ïÅ—¦‹æ•ª "
	xSql = xSql & " FROM S_”„ã“`•[HF"
	xSql = xSql & " INNER JOIN S_”„ã“`•[MF"
	xSql = xSql & " ON (S_”„ã“`•[HF.Šé‹ÆCD = S_”„ã“`•[MF.Šé‹ÆCD) AND (S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† = S_”„ã“`•[MF.Šé‹Æ“`•[”Ô†)"
	xSql = xSql & " WHERE (S_”„ã“`•[HF.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (S_”„ã“`•[HF.“X•ÜCD=" & apintTenpoCd & ")"
	xSql = xSql & " AND (S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†=" & apintDenpyoNo & ")"
	xSql = xSql & " AND (S_”„ã“`•[HF.Žd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & ") AS ”„ã“`•[F"
	xSql = xSql & " ON (Žd“ü“`•[F.Žd“üæCD = ”„ã“`•[F.Žd“üæCD)"
	xSql = xSql & " AND (Žd“ü“`•[F.Šé‹ÆHÞCD = ”„ã“`•[F.Šé‹ÆHÞCD)"
	xSql = xSql & " AND (Žd“ü“`•[F.s”Ô† = ”„ã“`•[F.s”Ô†)"
	xSql = xSql & " AND (Žd“ü“`•[F.Šé‹Æ“`•[”Ô† = ”„ã“`•[F.Šé‹Æ“`•[”Ô†)"
	xSql = xSql & " AND (Žd“ü“`•[F.Šé‹ÆCD = ”„ã“`•[F.Šé‹ÆCD)"
	xSql = xSql & ")"
	'VM_Šé‹Æ“X•ÜHÞ•M_’PˆÊ
	xSql = xSql & " LEFT JOIN VM_Šé‹Æ“X•ÜHÞ"
	xSql = xSql & " ON (Žd“ü“`•[F.Šé‹ÆHÞCD = VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆHÞCD)"
	xSql = xSql & " AND (Žd“ü“`•[F.“X•ÜCD = VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD)"
	xSql = xSql & " AND (Žd“ü“`•[F.Šé‹ÆCD = VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD)"
	xSql = xSql & " LEFT JOIN M_’PˆÊ"
	xSql = xSql & " ON (CASE WHEN (VM_Šé‹Æ“X•ÜHÞ.Žd“üæCD=" & apintSiiresakiCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.’P‰¿’PˆÊ"
	xSql = xSql & " WHEN VM_Šé‹Æ“X•ÜHÞ.VŽd“üæCD=" & apintSiiresakiCd & ""
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.Šé‹ÆCD=" & apintKigyoCd & ")"
	xSql = xSql & " AND (VM_Šé‹Æ“X•ÜHÞ.“X•ÜCD=" & apintTenpoCd & ") THEN VM_Šé‹Æ“X•ÜHÞ.V’P‰¿’PˆÊ"
	xSql = xSql & " ELSE NULL END) = M_’PˆÊ.’PˆÊCD"
	xSql = xSql & " LEFT JOIN M_ºÝÄÛ°Ù WITH(NOLOCK) "    
	xSql = xSql & " ON M_ºÝÄÛ°Ù.ID = 1 "

	xSql = xSql & " ORDER BY ”„ã“`•[F.s”Ô†"
	
	afGetMeisaiShougouSQL=xSql
	
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  ŠÖ”–¼      : asDisplayMsg()
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : ƒƒbƒZ[ƒW•\Ž¦HTML•¶ì¬
'*  ˆø”        : apintMsgCd:ƒƒbƒZ[ƒWCD
'*  –ß‚è’l      : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : 2002/11/29 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ŽR‘º
'*              : 2006/10/13 Ver 6.10.13 ˆáŽZÁž‹@”\’Ç‰Á by T.Yoshimura
'************************************************************************
Dim apstrMsg
	Select Case apintMsgCd
	Case 1
		'apstrMsg = "ƒf[ƒ^‚ªíœ‚³‚ê‚Ä‚¢‚Ü‚·"
		apstrMsg = "ŒŸõƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½"
	Case 2
		apstrMsg = "ˆáŽZÁž‚ªŠ®—¹‚µ‚Ü‚µ‚½"
'
'<script Language="JavaScript">
'<!--
'//‹­§Ä•\Ž¦c‚·‚é‚Æ•›ì—p‚ÅƒEƒBƒ“ƒhƒE‚ª‘¦close‚·‚é
'	if (window.top.opener != undefined) {
'		if (window.top.opener.top.fraCommand != undefined) {
'			if (window.top.opener.top.fraList != undefined) {
'				if(window.top.opener.top.fraCommand.afErrChk()){
'					window.top.opener.top.fraList.document.frmSearch.submit();
'				}
'			}
'		}
'	}
'-->
'</script>
'
	Case 3
		apstrMsg = "–¢o‰×‚Ì“`•[‚ÍˆáŽZÁž‚Å‚«‚Ü‚¹‚ñ"
	Case Else
		'apstrMsg = "ƒf[ƒ^ƒx[ƒXƒGƒ‰[<br>(ŠÇ—ŽÒ‚É–â‚¢‡‚í‚¹‚Ä‚­‚¾‚³‚¢)"
		apstrMsg = "ˆ—‚ªƒ^ƒCƒ€ƒAƒEƒg‚É‚È‚è‚Ü‚µ‚½<br>ŽžŠÔ‚ð‚¨‚¢‚ÄÄ“xŽÀs‚µ‚Ä‚­‚¾‚³‚¢"
	End Select
%>
<body onload="parent.fraCommand.asEnableButtons()">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr valign="center">
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>
