<%@ Language=VBScript %>
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼@  : crw.asp
'*  ”Å”@@@@@: 001
'*  ‹@”\ŠT—v@@@: ƒRƒ}ƒ“ƒh‰æ–Ê‚ð•\Ž¦
'*  ”õl@@@@@:
'*  XV—š—ð@@@: 2001/10/24 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ‚É‚µ‚Þ‚ç
'************************************************************************
%>

<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GC_STYLESHEET %>">

<script language="javascript">
<!--
//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ð–³Œø‰»
history.forward();

-->
</script>
<%


Dim agvalTblData()		'ŒŸõŒ‹‰Êƒf[ƒ^
Dim agvalTblCnt			'ŒŸõŒ‹‰Êƒf[ƒ^

Dim agstrSessionID		'¾¯¼®ÝID
Dim agstrUserID			'Õ°»Þ°ID
Dim agintKigyoCd		'Šé‹ÆCD
Dim agintTenpoKbn		'“X•Ü‹æ•ªi0F“X•Ü 1:–{•”j

Dim agstrDateF			'“ú•tFROM
Dim agstrDateT			'“ú•tTO

Dim agstrSelTenpo		'‘I‘ð“X•ÜCD
Dim agintSelTenpoCnt	'‘I‘ð“X•ÜŒ”
Dim agintI				'Ù°Ìß¶³ÝÀ
Dim agstrSQL			'SQL•¶
Dim agstrSysDate		'¼½ÃÑ“ú•t
Dim aglngHasu			'’[”ˆ—

	call Main

Sub Main()
'************************************************************************
'*  ŠÖ”–¼@@: Sub asMain() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒƒCƒ“ˆ—
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ð@: 2001/10/24 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ‚É‚µ‚Þ‚ç
'************************************************************************

	'ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	if not cfSessionChk then exit sub

	'’ •[ì¬ˆ—ŠJŽnÒ¯¾°¼Þ§ŒäŠÖ”
'	call csClrRPTSTATUS()
	'’ •[ì¬ˆ—ŠJŽnÒ¯¾°¼Þ•\Ž¦
'	call csSetRPTSTATUS()

	agstrSessionID	= Request("hidSessionId")	'¾¯¼®ÝID
	agstrUserID		= Request("hidUserId")		'Õ°»Þ°ID
	agintKigyoCd	= Request("hidKigyoCd")		'Šé‹ÆCD
	agintTenpoKbn	= Request("hidTenpoKbn")	'“X•Ü‹æ•ª
	agstrDateF	= Request("Taisho_Year_Fr") & "/" & Request("Taisho_Month_Fr") & "/" & Request("Taisho_Day_Fr")
	agstrDateT	= Request("Taisho_Year_To") & "/" & Request("Taisho_Month_To") & "/" & Request("Taisho_Day_To")
	
	if (agintTenpoKbn = 1) then
	'–{•”
		agstrSelTenpo	= Request("selTenpo")	'‘I‘ð“X•ÜCD 
	else
	'“X•Ü
		agstrSelTenpo	= Request("hidTenpoCd")	'“X•ÜCD
	end if
	
	call afGetData

end sub
%>
<%
sub afGetData
'************************************************************************
'*  ŠÖ”–¼@@: sub afGetData()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: C_“ü‹àFAC_”„Š|FAM_“X•ÜAM_“¾ˆÓæ‚æ‚èƒf[ƒ^’Šo
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: 
'*  ”õl@@@:
'*  XV—š—ð@: 2001/10/25 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ‚É‚µ‚Þ‚ç
'************************************************************************
	
	'===========================ŠY“–ƒf[ƒ^’Šo============================
	'---ins-sta 2001/12/11 by ‚É‚µ‚Þ‚ç
	'(C_“ü‹àF/C_”„Š|F)
	agstrSQL = "SELECT M_“X•Ü.“X•ÜCD,M_“X•Ü.“X•Ü–¼Ì"
	agstrSQL = agstrSQL & ",C_“ü‹àF.“ü‹à“ú,C_“ü‹àF.“ü‹à“`•[”Ô†,C_“ü‹àF.”„Š|“`•[”Ô†"
	agstrSQL = agstrSQL & ",C_”„Š|F.”„ã“ú,C_“ü‹àF.“¾ˆÓæCD,M_“¾ˆÓæ.“¾ˆÓæ–¼Ì,C_“ü‹àF.“ü‹à•û–@"
	agstrSQL = agstrSQL & ",C_“ü‹àF.“ü‹àŠz AS “ü‹à‹àŠz"
	'¦C_“ü‹àF‚©‚ç“ü‹àÏ‹àŠzŽæ“¾
	agstrSQL = agstrSQL & ",SUM(CASE WHEN"
	agstrSQL = agstrSQL & " C_“ü‹àÏF.“ü‹à“ú <= C_“ü‹àF.“ü‹à“ú"	
	agstrSQL = agstrSQL & " AND C_“ü‹àÏF.“ü‹à“`•[”Ô† < C_“ü‹àF.“ü‹à“`•[”Ô†"
	agstrSQL = agstrSQL & " THEN C_“ü‹àÏF.“ü‹àŠz ELSE 0 END) AS “ü‹àÏŠz"
	agstrSQL = agstrSQL & ",C_”„Š|F.“X•ÜCD AS ”„Š|“X•ÜCD,M_“X•Ü2.“X•Ü–¼Ì AS ”„Š|“X•Ü–¼Ì,C_”„Š|F.”„ãŽžŠÔ,C_”„Š|F.‹q”,C_”„Š|F.”„Š|‹àŠz"
	'(C_“ü‹àF‚ð“ü‹à“`•[’PˆÊ‚ÉWŒv)
	agstrSQL = agstrSQL & ",C_“ü‹à‡ŒvF.“ü‹àŠz AS “ü‹àŠzŒv,C_“ü‹à‡ŒvF.’lˆøŠz AS ’lˆøŠzŒv,C_“ü‹à‡ŒvF.UžŽè”—¿ AS UžŽè”—¿Œv"
	agstrSQL = agstrSQL & ",C_“ü‹à‡ŒvF.“ü‹àŠz+C_“ü‹à‡ŒvF.’lˆøŠz+C_“ü‹à‡ŒvF.UžŽè”—¿ AS “ü‹à‹àŠzŒv"
	agstrSQL = agstrSQL & " FROM"
	agstrSQL = agstrSQL & " M_“X•Ü,M_“X•Ü AS M_“X•Ü2,M_“¾ˆÓæ,C_”„Š|F"
	agstrSQL = agstrSQL & ",(SELECT Šé‹ÆCD,“ü‹à“ú,“ü‹à“`•[”Ô†,SUM(“ü‹àŠz) - AVG(’lˆøŠz) -AVG(UžŽè”—¿) AS “ü‹àŠz,AVG(’lˆøŠz) AS ’lˆøŠz,AVG(UžŽè”—¿) AS UžŽè”—¿"
	agstrSQL = agstrSQL & " FROM C_“ü‹àF GROUP BY Šé‹ÆCD,“ü‹à“ú,“ü‹à“`•[”Ô†"
	agstrSQL = agstrSQL & " ) AS C_“ü‹à‡ŒvF"
	'(“ü‹àÏ‹àŠz—pAC_“ü‹àF)
	agstrSQL = agstrSQL & ",C_“ü‹àF LEFT JOIN ("
	agstrSQL = agstrSQL & " SELECT Šé‹ÆCD,“X•ÜCD,“ü‹à“`•[”Ô†,”„Š|“`•[”Ô†,”„Š|“X•ÜCD,”„ã“ú,“ü‹à“ú,“ü‹àŠz"
	agstrSQL = agstrSQL & " FROM C_“ü‹àF"
	agstrSQL = agstrSQL & " ) C_“ü‹àÏF ON "
	agstrSQL = agstrSQL & " C_“ü‹àF.Šé‹ÆCD = C_“ü‹àÏF.Šé‹ÆCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.”„Š|“`•[”Ô† = C_“ü‹àÏF.”„Š|“`•[”Ô†"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.”„Š|“X•ÜCD = C_“ü‹àÏF.”„Š|“X•ÜCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.”„ã“ú = C_“ü‹àÏF.”„ã“ú"
	
	agstrSQL = agstrSQL & " WHERE C_“ü‹àF.Šé‹ÆCD = " & agintKigyoCd 
	'“X•ÜŽw’èŽž
	if (agstrSelTenpo <> "0") then
		agstrSQL = agstrSQL & " AND C_“ü‹àF.“X•ÜCD IN (" & agstrSelTenpo & ")"
	end if 
	agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“ú >= '" & agstrDateF & "'"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“ú <= '" & agstrDateT & "'"

	agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.“X•ÜCD = M_“X•Ü.“X•ÜCD"
	agstrSQL = agstrSQL & " AND C_”„Š|F.Šé‹ÆCD = M_“X•Ü2.Šé‹ÆCD"
	agstrSQL = agstrSQL & " AND C_”„Š|F.“X•ÜCD = M_“X•Ü2.“X•ÜCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = M_“¾ˆÓæ.Šé‹ÆCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.“¾ˆÓæCD=M_“¾ˆÓæ.“¾ˆÓæCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = C_”„Š|F.Šé‹ÆCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.”„Š|“`•[”Ô† = C_”„Š|F.“`•[”Ô†"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.”„ã“ú = C_”„Š|F.”„ã“ú"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = C_“ü‹à‡ŒvF.Šé‹ÆCD"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“ú = C_“ü‹à‡ŒvF.“ü‹à“ú"
	agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“`•[”Ô† = C_“ü‹à‡ŒvF.“ü‹à“`•[”Ô†"
	'“ü‹àÏŠzˆÈŠO‚ð¸ÞÙ°Ìß‰»
	agstrSQL = agstrSQL & " GROUP BY"
	agstrSQL = agstrSQL & " M_“X•Ü.“X•ÜCD,M_“X•Ü.“X•Ü–¼Ì,C_“ü‹àF.“ü‹à“ú,C_“ü‹àF.“ü‹à“`•[”Ô†"
	agstrSQL = agstrSQL & ",C_“ü‹àF.”„Š|“`•[”Ô†,C_”„Š|F.”„ã“ú,C_“ü‹àF.“¾ˆÓæCD,M_“¾ˆÓæ.“¾ˆÓæ–¼Ì"
	agstrSQL = agstrSQL & ",C_“ü‹àF.“ü‹à•û–@,C_“ü‹àF.“ü‹àŠz"	
	agstrSQL = agstrSQL & ",C_”„Š|F.“X•ÜCD,M_“X•Ü2.“X•Ü–¼Ì"	
	agstrSQL = agstrSQL & ",C_”„Š|F.”„ãŽžŠÔ,C_”„Š|F.‹q”,C_”„Š|F.”„Š|‹àŠz"	
	agstrSQL = agstrSQL & ",C_“ü‹à‡ŒvF.“ü‹àŠz,C_“ü‹à‡ŒvF.’lˆøŠz,C_“ü‹à‡ŒvF.UžŽè”—¿"	

	agstrSQL = agstrSQL & " ORDER BY M_“X•Ü.“X•ÜCD,C_“ü‹àF.“ü‹à“ú,C_“ü‹àF.“ü‹à“`•[”Ô†"
	agstrSQL = agstrSQL & ",C_”„Š|F.”„ã“ú,C_”„Š|F.“X•ÜCD,C_“ü‹àF.”„Š|“`•[”Ô†"
	
	''(C_“ü‹àF/C_”„Š|F)
	'agstrSQL = "SELECT M_“X•Ü.“X•ÜCD,M_“X•Ü.“X•Ü–¼Ì"
	'agstrSQL = agstrSQL & ",C_“ü‹àF.“ü‹à“ú,C_“ü‹àF.“ü‹à“`•[”Ô†,C_“ü‹àF.”„Š|“`•[”Ô†"
	'agstrSQL = agstrSQL & ",C_”„Š|F.”„ã“ú,C_“ü‹àF.“¾ˆÓæCD,M_“¾ˆÓæ.“¾ˆÓæ–¼Ì,C_“ü‹àF.“ü‹à•û–@"
	'agstrSQL = agstrSQL & ",C_“ü‹àF.“ü‹àŠz AS “ü‹à‹àŠz"
	
	'agstrSQL = agstrSQL & ",C_”„Š|F.“X•ÜCD AS ”„Š|“X•ÜCD,M_“X•Ü2.“X•Ü–¼Ì AS ”„Š|“X•Ü–¼Ì,C_”„Š|F.”„ãŽžŠÔ,C_”„Š|F.‹q”,C_”„Š|F.”„Š|‹àŠz"
	''(C_“ü‹àF‚ð“ü‹à“`•[’PˆÊ‚ÉWŒv)
	'agstrSQL = agstrSQL & ",C_“ü‹à‡ŒvF.“ü‹àŠz AS “ü‹àŠzŒv,C_“ü‹à‡ŒvF.’lˆøŠz AS ’lˆøŠzŒv,C_“ü‹à‡ŒvF.UžŽè”—¿ AS UžŽè”—¿Œv"
	'agstrSQL = agstrSQL & ",C_“ü‹à‡ŒvF.“ü‹àŠz+C_“ü‹à‡ŒvF.’lˆøŠz+C_“ü‹à‡ŒvF.UžŽè”—¿ AS “ü‹à‹àŠzŒv"
	'agstrSQL = agstrSQL & " FROM"
	'agstrSQL = agstrSQL & " C_“ü‹àF,M_“X•Ü,M_“X•Ü AS M_“X•Ü2,M_“¾ˆÓæ,C_”„Š|F"
	'agstrSQL = agstrSQL & ",(SELECT Šé‹ÆCD,“ü‹à“ú,“ü‹à“`•[”Ô†,SUM(“ü‹àŠz) - AVG(’lˆøŠz) -AVG(UžŽè”—¿) AS “ü‹àŠz,AVG(’lˆøŠz) AS ’lˆøŠz,AVG(UžŽè”—¿) AS UžŽè”—¿"
	'agstrSQL = agstrSQL & " FROM C_“ü‹àF GROUP BY Šé‹ÆCD,“ü‹à“ú,“ü‹à“`•[”Ô†"
	'agstrSQL = agstrSQL & " ) AS C_“ü‹à‡ŒvF"
	
	'agstrSQL = agstrSQL & " WHERE C_“ü‹àF.Šé‹ÆCD = " & agintKigyoCd 
	''“X•ÜŽw’èŽž
	'if (agstrSelTenpo <> "0") then
	'	agstrSQL = agstrSQL & " AND C_“ü‹àF.“X•ÜCD IN (" & agstrSelTenpo & ")"
	'end if 
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“ú >= '" & agstrDateF & "'"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“ú <= '" & agstrDateT & "'"

	'agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.“X•ÜCD = M_“X•Ü.“X•ÜCD"
	'agstrSQL = agstrSQL & " AND C_”„Š|F.Šé‹ÆCD = M_“X•Ü2.Šé‹ÆCD"
	'agstrSQL = agstrSQL & " AND C_”„Š|F.“X•ÜCD = M_“X•Ü2.“X•ÜCD"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = M_“¾ˆÓæ.Šé‹ÆCD"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.“¾ˆÓæCD=M_“¾ˆÓæ.“¾ˆÓæCD"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = C_”„Š|F.Šé‹ÆCD"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.”„Š|“`•[”Ô† = C_”„Š|F.“`•[”Ô†"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.”„ã“ú = C_”„Š|F.”„ã“ú"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.Šé‹ÆCD = C_“ü‹à‡ŒvF.Šé‹ÆCD"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“ú = C_“ü‹à‡ŒvF.“ü‹à“ú"
	'agstrSQL = agstrSQL & " AND C_“ü‹àF.“ü‹à“`•[”Ô† = C_“ü‹à‡ŒvF.“ü‹à“`•[”Ô†"
	'agstrSQL = agstrSQL & " ORDER BY M_“X•Ü.“X•ÜCD,C_“ü‹àF.“ü‹à“ú,C_“ü‹àF.“ü‹à“`•[”Ô†"
	'agstrSQL = agstrSQL & ",C_“ü‹àF.”„Š|“`•[”Ô†,C_“ü‹àF.”„ã“ú,C_”„Š|F.“X•ÜCD"
	'---ins-end 2001/12/11
	
	'===========================ŒŸõƒf[ƒ^‚ÌŽæ“¾===========================
	select case cfMkArraySearchData(agstrSQL,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'ƒGƒ‰[
		call asMsgHTML("ƒf[ƒ^ƒx[ƒXƒGƒ‰[(ŠÇ—ŽÒ‚É–â‚¢‡‚í‚¹‚Ä‚­‚¾‚³‚¢)","")
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
		call asMsgHTML("ŒŸõƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½","")
	case SQL_SUCCESS
	'ŒŸõƒf[ƒ^‚ ‚è
		call afOpenRpt
	end select

end sub
%>

<%
sub afOpenRpt()
'************************************************************************
'*  ŠÖ”–¼@@: sub afOpenRpt() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒŒƒ|[ƒg•\Ž¦
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ð@: 2001/10/24 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ‚É‚µ‚Þ‚ç
'************************************************************************
	dim agstrHeader

	'‡@ƒf[ƒ^ƒx[ƒXÚ‘±
	call cfConnectDatabase
	
	'‡AƒŒƒ|[ƒg•\Ž¦
	'±¸Ã¨ÌÞÚÎß°Äì¬
	'šššš‚±‚±‚©‚çššššš

	Set rptServer = CreateObject(AR_GCR040 & ".ReportServer")
			
	rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

	rptServer.Report = cint(RPT_GCR040)

	rptServer.EnhancedLogging=False
	rptServer.RptPath = RPT_OUTPUT_PATH
		
	rptServer.SQL = agstrSQL

	'Êß×Ò°ÀŽw’è(Íß°¼ÞE“ú•tEŽžŠÔEŠé‹ÆCDEŠé‹Æ–¼E”NŒŽ)
	rptServer.PagePtn = Request("hidPage")
	rptServer.DatePtn = Request("hidDate")
	rptServer.timePtn = Request("hidTime")

	rptServer.gcr040_KigyoCd = agintKigyoCd
	rptServer.gcr040_KigyoNm = Session("wk_ComName")
	'‘ÎÛŠúŠÔƒwƒbƒ_
	agstrHeader =Left(agstrDateF,4) & "”N" & _
					  Mid(agstrDateF,6,2) & "ŒŽ" & _
					  Right(agstrDateF,2) & "“ú" & _
					  " ` " & _
					  Left(agstrDateT,4) & "”N" & _
					  Mid(agstrDateT,6,2) & "ŒŽ" & _
					  Right(agstrDateT,2) & "“ú"
	rptServer.gcr040_Taisyobi = agstrHeader

	'ƒŒƒ|[ƒg‚ðì¬‚µ‚Ü‚·B
	bRunSuccess = rptServer.RunReport()

	fName = rptServer.FileName
				
	If  bRunSuccess  Then ' ¬Œ÷
			
		'ActiveX Control‚ÌƒR[ƒh‚ðì¬‚µ‚Ü‚·B
		Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
	Else '<!-- rptServer.RunReport() Ž¸”s -->
			
		Call SendRunReportError()
	End If
			
	Set rptServer = Nothing

	Call CloseAndCleanup()

	'šššš‚±‚±‚Ü‚Åššššš

    '‡Bƒf[ƒ^ƒx[ƒXÚ‘±‰ðœ
	call cfCloseDatabase

end sub

%>
<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  ŠÖ”–¼@@: Sub asMsgHTML() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒƒbƒZ[ƒWHTML•¶ì¬
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ð@: 2001/10/03 Ver 001 ”Å”‚ð001‚Æ‚·‚é  by ‚É‚µ‚Þ‚ç
'************************************************************************

	'HTMLì¬
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

