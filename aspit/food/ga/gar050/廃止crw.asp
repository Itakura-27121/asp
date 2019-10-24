<%@ Language=VBScript %>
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
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	<% 'ƒXƒe[ƒ^ƒX•\¦ƒtƒ@ƒCƒ‹ %>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ğ–³Œø‰»
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
//-->
</script>
<%
Const RPT_NAME = "gar050r100.ReportServer"
'Const RPT_NAME = "rpturiage.ReportServer"

Dim aglngKigyoCd				'Š‘®Šé‹ÆƒR[ƒh
Dim agintJyoken					'ŒŸõğŒ
Dim agintJikanKbn				'o—ÍŠÔ‹æ•ª(´ZŠÔFµ°ÀŞ°ŠÔ”»’è)
Dim agstrDateF					'‘ÎÛ“úFROM
Dim agstrDateT					'‘ÎÛ“úTO
Dim agstrRuikeiDateF			'‘ÎÛ“ú—İŒvFROM
Dim agstrRuikeiDateT			'‘ÎÛ“ú—İŒvTO
Dim agstrHeader					'‘ÎÛ“úÍ¯ÀŞ
Dim agintRuikei					'—İŒv•\¦Ì×¸Ş
Dim agintRuiDef					'—İŒv•\¦Ì×¸Ş(•\¦ğŒ)
Dim agintSort					'¿°Ä‡
Dim agstrSql					'SQL•¶
Dim agstrSessionID
Dim agstrSystemDate
Dim agstrYoubi
Dim agstrTenpoData				'“X•Ü‘I‘ğÃŞ°À(ˆêŸŒ³”z—ñ)
Dim agstrKessanD				'ŒˆZ“ú
Dim agstrKessanM				'ŒˆZŒ
Dim agintNendoFlg
Dim agintGetudoFlg
Dim agKintaiKbn					'‹Î‘Ó—\’è‹æ•ª(0:‹Î‘Ó±¯ÌßÛ°ÄŞ,1:¼ÌÄ)
Dim agintZennenKbn				'‘O”NÀÑ•\¦Ì×¸Ş
Dim agintKizonKbn				'‘O”N‘Î”äŒvZ‹æ•ª

	call asMain

'™™™@Satus•\¦@™™™™
	call csClsPGSTATUS()	'ˆÙíI—¹‘Î‰
'™™™@Satus•\¦@™™™™

Sub asMain()
'************************************************************************
'*  ŠÖ”–¼@@: Sub asMain() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: Ò²İˆ—
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/07/26 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by —Ñ“c
'************************************************************************
Dim apintError		'´×°º°ÄŞ
Dim apintIndex		'Ù°Ìß¶³İÀ
Dim xSql 
Dim apintTenpoData

	'¾¯¼®İÁª¯¸
	if not cfSessionChk then exit sub

'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_H()
'™™™@Satus•\¦@™™™™

	
	'’ •[ì¬ˆ—ŠJnÒ¯¾°¼Ş§ŒäŠÖ”
'	call csClrRPTSTATUS()
	'’ •[ì¬ˆ—ŠJnÒ¯¾°¼Ş•\¦
'	call csSetRPTSTATUS()

	agstrSessionID = session.SessionID				'SESSIONID	
	agstrSystemDate = cfSetDatetime()				'ƒVƒXƒeƒ€“ú•t
	aglngKigyoCd	= Request("hidKigyoCd")			'Šé‹ÆCD
	agintSort       = Request("rdoSort")			'¿°Ä‡
	agintJyoken     = Request("rdoJyoken")			'ŒŸõğŒ
	agintKizonKbn   = Request("rdoKizon")			'‘O”N‘Î”äŒvZ‹æ•ª
	
	agstrTenpoData=Request("hidTenpoData")

	agstrTenpoData	= replace(Request("selTenpo")," ","")
	apintTenpoData  = split(cstr(agstrTenpoData),",",-1,1)

	'–{•”‹N“®E‘I‘ğ–³‚µ
	if agstrTenpoData="0" then
		redim apintTenpoData(0)
		apintTenpoData(0)="0"
		agstrTenpoData=Request("hidTenpoData")
	end if

	'“X•Ü‹N“®
	if agstrTenpoData="" then
		redim apintTenpoData(0)
		apintTenpoData(0)=Request("hidTenpoData")
		agstrTenpoData=Request("hidTenpoData")
	end if

	'ŒˆZŒEŒˆZ“ú‚ğ’Šo
	agstrKessanD = Request("hidKessanD")
	agstrKessanM = Request("hidKessanM")
	agintNendoFlg = Request("hidNendoFlg")
	agintGetudoFlg = Request("hidGetudoFlg")
	agintRuiDef = Request("rdoRuikei")
	

	'‚c‚aÚ‘±
	if cfConnectDatabase = false then exit sub
	
	xSql = "SELECT ‹Î‘Ó—\’èo—Í‹æ•ª FROM M_Šé‹ÆC³ WHERE Šé‹ÆCD = " & aglngKigyoCd
	Select Case cfGetSearchData(xSql,agKintaiKbn,false)
	case SQL_NG
	'´×°
		call asErrorHTML(SQL_NG)
		Exit Sub
	case SQL_DATA_NONE
	'ŒŸõÃŞ°À–³‚µ
		agKintaiKbn = "0"
	end select
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
	
	if afGetHiduke<>SQL_SUCCESS then	'“ú•tÃŞ°À¾¯Ä
		call asErrorHTML(apintError)
		Exit Sub
	end if
		
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
	
'	if afGetMeisai<>SQL_SUCCESS then	'–¾×‘¶İÁª¯¸
'		call asErrorHTML(apintError)
'		Exit Sub
'	end if	

	
	if afOpenRpt=false then				'½Ä±ÄŞì¬EÚÎß°Ä•\¦
		apintError = 5
		call asErrorHTML(apintError)
	end if
	
	'‚c‚aÚ‘±‰ğœ
	call cfCloseDatabase

end sub
%>

<%
Function afGetHiduke
'************************************************************************
'*  ŠÖ”–¼@@: Function afGetHiduke() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ‘ÎÛ“ú•tE—İÏ“ú•t¹Ş¯Ä
'*  ˆø”@@@: 
'*  –ß‚è’l@@: 
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/07/30 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by —Ñ“c
'************************************************************************
Dim apstrDay				'WK
Dim apstrHikakuRuikeiF		'—İŒv‘ÎÛ“úFROM
Dim apstrHikakuRuikeiT		'—İŒv‘ÎÛ“úTO
Dim apintCount				'‘ÎÛ“úFROM`TO‚ÌŠÔ
Dim apintYearF				'”N
Dim apintMonthF				'Œ
Dim apintDateF				'“ú
Dim apintYearT				'”N
Dim apintMonthT				'Œ
Dim apintDateT				'“ú
Dim apstrFrom
Dim apstrTo
Dim xTemp
Dim agstrKessanM_Wk			'ŒˆZŒ

	
	apintYearF  = Request("TaisyoFrom_Year")
	apintMonthF = right("00" & Request("TaisyoFrom_Month"),2)
	apintDateF  = right("00" & Request("TaisyoFrom_Day"),2)
	apintYearT  = Request("TaisyoTo_Year")
	apintMonthT = right("00" & Request("TaisyoTo_Month"),2)
	apintDateT  = right("00" & Request("TaisyoTo_Day"),2)
	agintZennenKbn = 1	'‰Šú‰»	
	
	Select Case agintJyoken
	'”N“xw’è
	Case "1"
		'‘ÎÛŠúŠÔFROM
		agstrDateF = apintYearF 
		'‘ÎÛŠúŠÔTO
		agstrDateT = apintYearT
		'Í¯ÀŞ
		call csChangeNendo(apintYearF ,right("0" & agstrKessanM,2),right("0" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,apstrFrom,xTemp)
		call csChangeNendo(apintYearT ,right("0" & agstrKessanM,2),right("0" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,xTemp,apstrTo)
		
		'‘O”NÀÑA”ä—¦•\¦
		if apstrFrom <= Format(Dateadd("yyyy",-1,apstrTo),"yyyy/mm/dd") then
			agintZennenKbn = 0
		end if

		agstrHeader = left(agstrDateF,4) & "”N“x" & _
					  " ` " & left(apintYearT,4) & "”N“x" & _
					  "@@" & _
					  left(apstrFrom,4) & "”N" & _
					  mid(apstrFrom,6,2) & "Œ" & _
					  right(apstrFrom,2) & "“ú" & _
					  " ` " & _
					  left(apstrTo,4) & "”N" & _
					  mid(apstrTo,6,2) & "Œ" & _
					  right(apstrTo,2) & "“ú" 
		'—İŒv•\¦–³‚µ
		agintRuikei = 0		
	'Œ“xw’è
	Case "2"
		'‘ÎÛŠúŠÔFROM
		agstrDateF = apintYearF & "/" & apintMonthF
		call csGetGetudoDate(agstrDateF,right("0" & agstrKessanD,2),agintGetudoFlg,apstrFrom,xTemp)
		'‘ÎÛŠúŠÔTO
		agstrDateT = apintYearT & "/" & apintMonthT
		call csGetGetudoDate(agstrDateT,right("0" & agstrKessanD,2),agintGetudoFlg,xTemp,apstrTo)
		
		'‘O”NÀÑA”ä—¦•\¦
		if apstrFrom <= Format(Dateadd("yyyy",-1,apstrTo),"yyyy/mm/dd") then
			agintZennenKbn = 0
		end if
		
		agstrKessanM_Wk =  cint(agstrKessanM) + 1
		if (agstrKessanM_Wk = 13) then
			agstrKessanM_Wk  = "01"
		else
			agstrKessanM_Wk = right("00" & agstrKessanM_Wk,2)
		end if
		
		'”N“xƒ`ƒFƒbƒN
		if (cfGetNendo(agstrDateF,right("0" & agstrKessanM,2),agintNendoFlg) = cfGetNendo(agstrDateT,right("0" & agstrKessanM,2),agintNendoFlg)) then
			'ƒ—İŒv•\¦‚ ‚è„
			agintRuikei = 1
		else
			'ƒ—İŒv•\¦–³‚µ„
			agintRuikei = 0
		end if
		
		'‡B—İŒv‘ÎÛ“úFROM
		if (agstrKessanM < apintMonthF) or (agstrKessanM = "12") then
			agstrRuikeiDateF = apintYearF & "/" & agstrKessanM_Wk
		else
			agstrRuikeiDateF = apintYearF - 1 & "/" & agstrKessanM_Wk
		end if

		'‡C—İŒv‘ÎÛ“úTO
		agstrRuikeiDateT = apintYearT & "/" & apintMonthT
		'Í¯ÀŞ
		agstrHeader = left(agstrDateF,4) & "”N" & _
					  mid(agstrDateF,6,2) & "Œ“x" & _
					  " ` " 
		agstrHeader = agstrHeader & _
				  left(agstrDateT,4) & "”N" & _
				  mid(agstrDateT,6,2) & "Œ“x"
		agstrHeader = agstrHeader & _
				  "@@" & _
				  left(apstrFrom,4) & "”N" & _
				  mid(apstrFrom,6,2) & "Œ" & _
				  right("00" & apstrFrom,2) & "“ú" & _
				  " ` " & _
				  left(apstrTo,4) & "”N" & _
				  mid(apstrTo,6,2) & "Œ" & _
				  right(apstrTo,2) & "“ú"
	'“úw’è
	Case "3"
		'‘ÎÛ“úFROM
		agstrDateF = apintYearF & "/" & apintMonthF & "/" & apintDateF
		'‘ÎÛ“úTO
		agstrDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT

		apstrFrom = cfChangeNengetudo(agstrDateF,agstrKessanM,right("0" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg)
		apstrTo = cfChangeNengetudo(agstrDateT,agstrKessanM,right("0" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg)

		'‘O”NÀÑA”ä—¦•\¦
		if agstrDateF <= Format(Dateadd("yyyy",-1,agstrDateT),"yyyy/mm/dd") then
			agintZennenKbn = 0
		end if

		if (apstrFrom = apstrTo) then
			'ƒ—İŒv•\¦‚ ‚è„
			agintRuikei = 1
		else
			'ƒ—İŒv•\¦‚È‚µ„
			agintRuikei = 0
		end if
		'‡B—İŒv‘ÎÛ“úFROM
		if (agstrKessanD = 99) then
			agstrRuikeiDateF = left(agstrDateF,8) & "01"
		else
		
			if (right(agstrDateF,2) > right("00" & agstrKessanD,2)) then
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)			
			else
				
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & agstrKessanD,2)
				agstrRuikeiDateF = left(agstrDateF,8) & right("00" & datepart("d",dateadd("d",1,agstrRuikeiDateF)),2)
				agstrRuikeiDateF = datepart("yyyy",dateadd("m",-1,agstrRuikeiDateF)) & "/" & right("00" & datepart("m",dateadd("m",-1,agstrRuikeiDateF)),2) & "/" & right(agstrRuikeiDateF,2)
			end if
		end if	
		'‡C—İŒv‘ÎÛ“úTO
		agstrRuikeiDateT = apintYearT & "/" & apintMonthT & "/" & apintDateT
		'Í¯ÀŞ
		'FROM`TO‚ª“¯‚¶“ú‚ÍA“VŒó‚à•\¦‚·‚é
		if agstrDateF = agstrDateT then
			agstrHeader = left(agstrDateF,4) & "”N" & _
						  mid(agstrDateF,6,2) & "Œ" & _
						  right(agstrDateF,2) & "“ú"
		else
			agstrHeader = left(agstrDateF,4) & "”N" & _
						  mid(agstrDateF,6,2) & "Œ" & _
						  right(agstrDateF,2) & "“ú" & _
						  " ` " & _
						  left(agstrDateT,4) & "”N" & _
						  mid(agstrDateT,6,2) & "Œ" & _
						  right(agstrDateT,2) & "“ú"
		end if
	End Select

	afGetHiduke = SQL_SUCCESS

end Function
%>



<%
function afOpenRpt()
'************************************************************************
'*  ŠÖ”–¼@@: function afOpenRpt() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ÚÎß°Ä•\¦
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/07/25 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by —Ñ“c
'************************************************************************
Dim apintRuikei			'—İŒvÌ×¸Ş

'On Error Resume Next

	afOpenRpt = false
	
	if afGetTenpoData() = false then 
		afOpenRpt = true
		exit function
	end if
	
	'”N•Ê‚Ì‚Æ‚«‚ÆA—İŒv•\¦‚È‚µ‚Ì‚Æ‚«‚ÍÌ×¸Ş‚ğ‚½‚Ä‚é
	if agintJyoken = "1" or agintRuikei = 0 or agintRuiDef = "0" then
		apintRuikei = 1
	end if
	
	'SQL•¶ì¬
'	if agintJyoken = "3" then
'		if asMakeSqlHi() = false then exit function
'	else
'		if asMakeSqlTuki() = false then exit function
'	end if


	'±¸Ã¨ÌŞÚÎß°Äì¬
	'šššš‚±‚±‚©‚çššššš
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
	
		Set rptServer = CreateObject(AR_GAR050 & ".ReportServer")
		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT
				
		iWhichRpt = CInt(Request.QueryString("cboReport"))

		rptServer.Report = cint(RPT_GAR050)

		rptServer.EnhancedLogging=False
		rptServer.RptPath = RPT_OUTPUT_PATH

		rptServer.SQL = agstrSql

		'Êß×Ò°Àw’è(Íß°¼ŞE“ú•tEŠÔEŠé‹Æ–¼E‘ÎÛ”NŒ“ú)
		rptServer.PagePtn             = Request("hidPage")
		rptServer.DatePtn             = Request("hidDate")
		rptServer.timePtn             = Request("hidTime")
		rptServer.gar050_KigyoCD      = aglngKigyoCd
		rptServer.gar050_KigyoNM      = Session("wk_ComName")
		rptServer.gar050_Date         = agstrHeader
		rptServer.gar050_Shitei       = apintRuikei
		rptServer.gar050_Sort         = agintSort
		rptServer.gar050_Youbi        = agstrYoubi
		rptServer.gar050_ZenDispKbn   = agintZennenKbn
		rptServer.gar050_KizonKbn     = agintKizonKbn
		
		'ƒŒƒ|[ƒg‚ğì¬‚µ‚Ü‚·B
		bRunSuccess = rptServer.RunReport()

		fName = rptServer.FileName
				
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'™™™@Satus•\¦@™™™™
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
		If  bRunSuccess  Then ' ¬Œ÷
			
			'ActiveX Control‚ÌƒR[ƒh‚ğì¬‚µ‚Ü‚·B
			Call SendActiveXHTML(false,"parent.fraCommand.afPreview();")
			
		Else '<!-- rptServer.RunReport() ¸”s -->
			
			Call SendRunReportError()
		End If
			
		Set rptServer = Nothing

		Call CloseAndCleanup()
	'šššš‚±‚±‚Ü‚Åššššš

	afOpenRpt = true

end function
%>


<%
function afGetTenpoData()
'************************************************************************
'*  ŠÖ”–¼@@: afGetTenpoData()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: “X•Üƒf[ƒ^æ“¾
'*  ˆø”@@@: 
'*  –ß‚è’l@@: 
'*  ”õl@@@:
'*  XV—š—ğ@: 2003/11/20 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by R‘º
'************************************************************************
Dim xTemp					'Temp
Dim xTempTbl()				'Temp”z—ñ
Dim apstrTable				'ƒe[ƒuƒ‹–¼
Dim apstrZenRuikeiDateF		'‘O”N—İŒvFROM
Dim apstrZenRuikeiDateT		'‘O”N—İŒvTO
Dim apTenpoData()			'“X•Üƒf[ƒ^
Dim xTenpoLoop				'INDEX
Dim xDataLoop				'INDEX
Dim xCol					'INDEX
Dim xTenpoS					'V“X”»’fŠJn“ú
Dim xTenpoE					'•Â“X”»’fI—¹“ú
Dim xMonthF					'ŒŸõŠJnŒ
Dim xMonthT					'ŒŸõI—¹Œ
Dim xWorkTimeF				'‹Î‘Ó—\’èæ“¾ŠJn“ú
Dim xWorkTimeT				'‹Î‘Ó—\’èæ“¾I—¹“ú
Dim xWorkTimeRuiF			'‹Î‘Ó—\’èæ“¾ŠJn“ú(—İŒv)
Dim xWorkTimeRuiT			'‹Î‘Ó—\’èæ“¾I—¹“ú(—İŒv)

	afGetTenpoData = false

	if agintJyoken = "3" then
	'“ú•Ê
		apstrZenRuikeiDateF = cstr(dateadd("yyyy",-1,agstrRuikeiDateF))
		apstrZenRuikeiDateT = cstr(dateadd("yyyy",-1,agstrRuikeiDateT))
		xTenpoS = apstrZenRuikeiDateF
		xTenpoE = agstrRuikeiDateT
		xWorkTimeF = agstrDateF
		xWorkTimeT = agstrDateT
		xWorkTimeRuiF = agstrRuikeiDateF
		xWorkTimeRuiT = agstrRuikeiDateT
	else
	'Œ•Ê,”N•Ê
		if agintJyoken = "2" then
			apstrZenRuikeiDateF = left(cstr(dateadd("yyyy",-1,agstrRuikeiDateF)),7)
			apstrZenRuikeiDateT = left(cstr(dateadd("yyyy",-1,agstrRuikeiDateT)),7)
			xMonthF = agstrDateF
			xMonthT = agstrDateT
			call csGetGetudoDate(apstrZenRuikeiDateF,right("0" & agstrKessanD,2),agintGetudoFlg,xTenpoS,xTemp)
			call csGetGetudoDate(xMonthF,right("0" & agstrKessanD,2),agintGetudoFlg,xWorkTimeF,xTemp)
			call csGetGetudoDate(xMonthT,right("0" & agstrKessanD,2),agintGetudoFlg,xTemp,xTenpoE)
			xWorkTimeT = xTenpoE
			call csGetGetudoDate(agstrRuikeiDateF,right("0" & agstrKessanD,2),agintGetudoFlg,xWorkTimeRuiF,xTemp)
			xWorkTimeRuiT = xTenpoE
		else
			call csChangeNendo(agstrDateF-1,right("0" & agstrKessanM,2),right("0" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,xTenpoS,xTemp)
			call csChangeNendo(agstrDateF,right("0" & agstrKessanM,2),right("0" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,xWorkTimeF,xTemp)
			call csChangeNendo(agstrDateT ,right("0" & agstrKessanM,2),right("0" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,xTemp,xTenpoE)
			call csGetGetudo(xWorkTimeF,agstrKessanD,agintGetudoFlg,xMonthF)
			call csGetGetudo(xTenpoE,agstrKessanD,agintGetudoFlg,xMonthT)
			xWorkTimeT = xTenpoE
		end if
	end if
	
	if agintSort = "1" then
		apstrTable = "‹Æ‘Ô"
	else
		apstrTable = "’n‹æ"
	end if
	
	'M_“X•Ü‚©‚çæ“¾
	agstrSql = "SELECT M_“X•Ü." & apstrTable & "CD,M_" & apstrTable & "." & apstrTable & "–¼Ì,M_“X•Ü.“X•ÜCD,M_“X•Ü.“X•Ü–¼Ì"
	agstrSql = agstrSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0"
	agstrSql = agstrSql & ",0,0,0,0,0,0,0,0,0,0,0,0,0,0"
	agstrSql = agstrSql & ",M_“X•Ü.È”"
	agstrSql = agstrSql & ",CASE WHEN IsNull(M_“X•ÜÚ×.ASPITÃŞ°ÀŠJn“ú•t,'')<='" & xTenpoS & "'"
	agstrSql = agstrSql & " AND IsNull(M_“X•ÜÚ×.ASPITÃŞ°ÀI—¹“ú•t,'9999/99/99')>='" & xTenpoE & "' "
	agstrSql = agstrSql & " THEN 0 ELSE 1 END,M_“X•ÜÚ×.ASPITÃŞ°ÀŠJn“ú•t,M_“X•ÜÚ×.ASPITÃŞ°ÀI—¹“ú•t "
	agstrSql = agstrSql & "FROM M_“X•Ü INNER JOIN M_" & apstrTable & " ON M_“X•Ü.Šé‹ÆCD = M_" & apstrTable & ".Šé‹ÆCD "
	agstrSql = agstrSql & "AND M_“X•Ü." & apstrTable & "CD = M_" & apstrTable & "." & apstrTable & "CD "
	agstrSql = agstrSql & "LEFT JOIN M_“X•ÜÚ× ON M_“X•Ü.Šé‹ÆCD=M_“X•ÜÚ×.Šé‹ÆCD AND M_“X•Ü.“X•ÜCD=M_“X•ÜÚ×.“X•ÜCD "
	agstrSql = agstrSql & "WHERE M_“X•Ü.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND M_“X•Ü.“X•ÜCD In (" & agstrTenpoData & ") "
	agstrSql = agstrSql & "ORDER BY M_“X•Ü." & apstrTable & "CD,M_“X•Ü.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,apTenpoData,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ‚Í‚ ‚è‚¦‚È‚¢
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(2)
'™™™@Satus•\¦@™™™™

	'”„ã—\ZF‚©‚çæ“¾(”„ã—\Z)
	if agintJyoken = "3" then
		agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_“ú•Ê”„ã—\ZF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”„ã“ú >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”„ã“ú <= '" & agstrDateT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
		agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_Œ•Ê”„ã—\ZF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & xMonthF & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & xMonthT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xDataLoop=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xDataLoop)) then
				'“o˜^
					apTenpoData(4,xTenpoLoop) = xTempTbl(1,xDataLoop)	'”„ã—\Z
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select	

	if agintKizonKbn="2" then
	'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_“ú•Ê”„ã—\ZF "
				agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
				agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
				agstrSql = agstrSql & "AND ”„ã“ú >= '" & xWorkTimeF & "' "
				agstrSql = agstrSql & "AND ”„ã“ú <= '" & xWorkTimeT & "' "
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”„ã“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”„ã“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
				end if
				agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
				Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
					'“o˜^
					apTenpoData(11,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶”„ã—\Z
				case SQL_DATA_NONE
				'ŒŸõƒf[ƒ^–³‚µ
				case SQL_NG
				'ƒGƒ‰[
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™

	'”„ãF‚©‚çæ“¾(”„ãÀÑ,‹q”,‰ñ“]—¦)
	if agintJyoken = "3" then
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),COUNT(*) FROM A_“ú•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”„ã“ú >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”„ã“ú <= '" & agstrDateT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),SUM(”„ãŒ”) FROM A_Œ•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & xMonthF & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & xMonthT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'“o˜^
					apTenpoData(5,xTenpoLoop) = xTempTbl(1,xCol)	'”„ãÀÑ
					apTenpoData(7,xTenpoLoop) = xTempTbl(2,xCol)	'‹q”
					apTenpoData(8,xTenpoLoop) = ccur(xTempTbl(3,xCol))	'”„ãƒtƒ@ƒCƒ‹Œ”
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	if agintKizonKbn="2" then
	'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),COUNT(*) FROM A_“ú•Ê”„ãF "
				agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
				agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
				agstrSql = agstrSql & "AND ”„ã“ú >= '" & xWorkTimeF & "' "
				agstrSql = agstrSql & "AND ”„ã“ú <= '" & xWorkTimeT & "' "
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”„ã“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”„ã“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
				end if
				agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
				Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
					'“o˜^
					apTenpoData(12,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶”„ã—\Z
					apTenpoData(14,xTenpoLoop) = xTempTbl(2,0)	'Šù‘¶‹q”
					apTenpoData(15,xTenpoLoop) = xTempTbl(3,0)	'Šù‘¶Œ”
				case SQL_DATA_NONE
				'ŒŸõƒf[ƒ^–³‚µ
				case SQL_NG
				'ƒGƒ‰[
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if

'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™

	'”„ãF‚©‚çæ“¾(‘O”NÀÑ)
	if agintJyoken = "3" then
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã) FROM A_“ú•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”„ã“ú >= '" & Format(DateAdd("yyyy",-1,agstrDateF),"yyyy/mm/dd") & "' "
		agstrSql = agstrSql & "AND ”„ã“ú <= '" & Format(DateAdd("yyyy",-1,agstrDateT),"yyyy/mm/dd") & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã) FROM A_Œ•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & Format(DateAdd("yyyy",-1,xMonthF),"yyyy/mm") & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & Format(DateAdd("yyyy",-1,xMonthT),"yyyy/mm") & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'“o˜^
					apTenpoData(6,xTenpoLoop) = xTempTbl(1,xCol)	'‘O”NÀÑ
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	if agintKizonKbn="2" then
	'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã) FROM A_“ú•Ê”„ãF "
				agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
				agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
				agstrSql = agstrSql & "AND ”„ã“ú >= '" & Format(DateAdd("yyyy",-1,xWorkTimeF),"yyyy/mm/dd") & "' "
				agstrSql = agstrSql & "AND ”„ã“ú <= '" & Format(DateAdd("yyyy",-1,xWorkTimeT),"yyyy/mm/dd") & "' "
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”„ã“ú >= '" & apTenpoData(34,xTenpoLoop) & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop)) or apTenpoData(35,xTenpoLoop)="9999/99/99") then
					agstrSql = agstrSql & "AND ”„ã“ú <= '" & Format(DateAdd("yyyy",-1,apTenpoData(35,xTenpoLoop)),"yyyy/mm/dd") & "' "
				end if
				agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
				Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
					'“o˜^
					apTenpoData(13,xTenpoLoop) = xTempTbl(1,0)	'‘O”NÀÑ
				case SQL_DATA_NONE
				'ŒŸõƒf[ƒ^–³‚µ
				case SQL_NG
				'ƒGƒ‰[
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
	
	if agKintaiKbn = "1" then
	'¼ÌÄÃŞ°À‚©‚çæ“¾
		agstrSql = "SELECT “X•ÜCD,SUM(˜J“­ŠÔ) FROM E_lˆõ”z’uF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”NŒ“ú >= '" & xWorkTimeF & "' "
		agstrSql = agstrSql & "AND ”NŒ“ú <= '" & xWorkTimeT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
	'B_‹Î‘Ó—\’èÃŞ°À‚©‚çæ“¾
		agstrSql = "SELECT “X•ÜCD,SUM(ĞˆõH+PAH) FROM B_‹Î‘Ó—\’èÃŞ°À "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”NŒ“ú >= '" & xWorkTimeF & "' "
		agstrSql = agstrSql & "AND ”NŒ“ú <= '" & xWorkTimeT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'“o˜^
					apTenpoData(9,xTenpoLoop) = xTempTbl(1,xCol)	'‹Î‘Ó—\’è
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	if agintKizonKbn="2" then
	'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				if agKintaiKbn = "1" then
					agstrSql = "SELECT “X•ÜCD,SUM(˜J“­ŠÔ) FROM E_lˆõ”z’uF "
				else
					agstrSql = "SELECT “X•ÜCD,SUM(ĞˆõH+PAH) FROM B_‹Î‘Ó—\’èÃŞ°À "
				end if
				agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
				agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
				agstrSql = agstrSql & "AND ”NŒ“ú >= '" & xWorkTimeF & "' "
				agstrSql = agstrSql & "AND ”NŒ“ú <= '" & xWorkTimeT & "' "
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”NŒ“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”NŒ“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
				end if
				agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
				Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
					'“o˜^
					apTenpoData(16,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶—\’è˜J“­
				case SQL_DATA_NONE
				'ŒŸõƒf[ƒ^–³‚µ
				case SQL_NG
				'ƒGƒ‰[
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
	
	'À“­ŠÔF‚©‚çæ“¾(l¶Y«)
	if agintJyoken = "3" then
		agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM VA_“ú•ÊÀ“­ŠÔ "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”NŒ“ú >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”NŒ“ú <= '" & agstrDateT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
		agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM B_Œ•ÊÀ“­ŠÔF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”NŒ >= '" & xMonthF & "' "
		agstrSql = agstrSql & "AND ”NŒ <= '" & xMonthT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			for xCol=0 to ubound(xTempTbl,2)
				if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
				'“o˜^
					apTenpoData(10,xTenpoLoop) = xTempTbl(1,xCol)	'À˜J“­ŠÔ
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select

	if agintKizonKbn="2" then
	'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
		for xTenpoLoop=0 to ubound(apTenpoData,2)
			if cstr(apTenpoData(33,xTenpoLoop))="1" then
				agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM VA_“ú•ÊÀ“­ŠÔ "
				agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
				agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
				agstrSql = agstrSql & "AND ”NŒ“ú >= '" & xWorkTimeF & "' "
				agstrSql = agstrSql & "AND ”NŒ“ú <= '" & xWorkTimeT & "' "
				if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”NŒ“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
				end if
				if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
					agstrSql = agstrSql & "AND ”NŒ“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
				end if
				agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
				Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
				case SQL_SUCCESS
				'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
					'“o˜^
					apTenpoData(17,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶—\’è˜J“­
				case SQL_DATA_NONE
				'ŒŸõƒf[ƒ^–³‚µ
				case SQL_NG
				'ƒGƒ‰[
					call asErrorHTML(SQL_NG)
					exit function
				end select	
			end if
		next
	end if
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
	
'œœœœœ@—İŒv‚ÌŒvZ@œœœœœ

	'—İŒv•\¦‚ ‚è
	if agintRuikei = "1" and agintRuiDef = "1" then	

		'”„ã—\ZF‚©‚çæ“¾(”„ã—\Z)
		if agintJyoken = "3" then
			agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_“ú•Ê”„ã—\ZF "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”„ã“ú >= '" & agstrRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”„ã“ú <= '" & agstrRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		else
			agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_Œ•Ê”„ã—\ZF "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & agstrRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & agstrRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		end if
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'“o˜^
						apTenpoData(18,xTenpoLoop) = xTempTbl(1,xCol)	'”„ã—\Z
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select

		if agintKizonKbn="2" then
		'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_“ú•Ê”„ã—\ZF "
					agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
					agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
					agstrSql = agstrSql & "AND ”„ã“ú >= '" & xWorkTimeRuiF & "' "
					agstrSql = agstrSql & "AND ”„ã“ú <= '" & xWorkTimeRuiT & "' "
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”„ã“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”„ã“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
					end if
					agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
					Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
						'“o˜^
						apTenpoData(25,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶—İŒv”„ã—\Z
					case SQL_DATA_NONE
					'ŒŸõƒf[ƒ^–³‚µ
					case SQL_NG
					'ƒGƒ‰[
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
		
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_Bar(2)
'™™™@Satus•\¦@™™™™
		
		'”„ãF‚©‚çæ“¾(”„ãÀÑ,‹q”,‰ñ“]—¦)
		if agintJyoken = "3" then
			agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),COUNT(*) FROM A_“ú•Ê”„ãF "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”„ã“ú >= '" & agstrRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”„ã“ú <= '" & agstrRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		else
			agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),SUM(”„ãŒ”) FROM A_Œ•Ê”„ãF "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & agstrRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & agstrRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		end if		
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'“o˜^
						apTenpoData(19,xTenpoLoop) = xTempTbl(1,xCol)	'”„ãÀÑ
						apTenpoData(21,xTenpoLoop) = xTempTbl(2,xCol)	'‹q”
						apTenpoData(22,xTenpoLoop) = ccur(xTempTbl(3,xCol))	'”„ãƒtƒ@ƒCƒ‹Œ”
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select

		if agintKizonKbn="2" then
		'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),COUNT(*) FROM A_“ú•Ê”„ãF "
					agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
					agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
					agstrSql = agstrSql & "AND ”„ã“ú >= '" & xWorkTimeRuiF & "' "
					agstrSql = agstrSql & "AND ”„ã“ú <= '" & xWorkTimeRuiT & "' "
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”„ã“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”„ã“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
					end if
					agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
					Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
						'“o˜^
						apTenpoData(26,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶—İŒv”„ã—\Z
						apTenpoData(28,xTenpoLoop) = xTempTbl(2,0)	'Šù‘¶—İŒv‹q”
						apTenpoData(29,xTenpoLoop) = xTempTbl(3,0)	'Šù‘¶—İŒvŒ”
					case SQL_DATA_NONE
					'ŒŸõƒf[ƒ^–³‚µ
					case SQL_NG
					'ƒGƒ‰[
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_Bar(2)
'™™™@Satus•\¦@™™™™

		'”„ãF‚©‚çæ“¾(‘O”N”„ãÀÑ)
		if agintJyoken = "3" then
			agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã) FROM A_“ú•Ê”„ãF "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”„ã“ú >= '" & apstrZenRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”„ã“ú <= '" & apstrZenRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		else
			agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã) FROM A_Œ•Ê”„ãF "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & apstrZenRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & apstrZenRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		end if
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'“o˜^
						apTenpoData(20,xTenpoLoop) = xTempTbl(1,xCol)	'‘O”NÀÑ
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
		
		if agintKizonKbn="2" then
		'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã) FROM A_“ú•Ê”„ãF "
					agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
					agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
					agstrSql = agstrSql & "AND ”„ã“ú >= '" & Format(DateAdd("yyyy",-1,xWorkTimeRuiF),"yyyy/mm/dd") & "' "
					agstrSql = agstrSql & "AND ”„ã“ú <= '" & Format(DateAdd("yyyy",-1,xWorkTimeRuiT),"yyyy/mm/dd") & "' "
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”„ã“ú >= '" & apTenpoData(34,xTenpoLoop) & "' "
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop)) or apTenpoData(35,xTenpoLoop)="9999/99/99") then
						agstrSql = agstrSql & "AND ”„ã“ú <= '" & Format(DateAdd("yyyy",-1,apTenpoData(35,xTenpoLoop)),"yyyy/mm/dd") & "' "
					end if
					agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
					Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
						'“o˜^
						apTenpoData(27,xTenpoLoop) = xTempTbl(1,0)	'‘O”NÀÑ
					case SQL_DATA_NONE
					'ŒŸõƒf[ƒ^–³‚µ
					case SQL_NG
					'ƒGƒ‰[
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_Bar(2)
'™™™@Satus•\¦@™™™™
		
		if agKintaiKbn = "1" then
		'¼ÌÄÃŞ°À‚©‚çæ“¾
			agstrSql = "SELECT “X•ÜCD,SUM(˜J“­ŠÔ) FROM E_lˆõ”z’uF "
		else
		'‹Î‘Ó—\’èÃŞ°À‚©‚çæ“¾
			agstrSql = "SELECT “X•ÜCD,SUM(ĞˆõH+PAH) FROM B_‹Î‘Ó—\’èÃŞ°À "
		end if
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
		agstrSql = agstrSql & "AND ”NŒ“ú >= '" & xWorkTimeRuiF & "' "
		agstrSql = agstrSql & "AND ”NŒ“ú <= '" & xWorkTimeRuiT & "' "
		agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"

		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'“o˜^
						apTenpoData(23,xTenpoLoop) = xTempTbl(1,xCol)	'—İŒv‹Î‘Ó—\’è
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
		
		if agintKizonKbn="2" then
		'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					if agKintaiKbn = "1" then
						agstrSql = "SELECT “X•ÜCD,SUM(˜J“­ŠÔ) FROM E_lˆõ”z’uF "
					else
						agstrSql = "SELECT “X•ÜCD,SUM(ĞˆõH+PAH) FROM B_‹Î‘Ó—\’èÃŞ°À "
					end if
					agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
					agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
					agstrSql = agstrSql & "AND ”NŒ“ú >= '" & xWorkTimeRuiF & "' "
					agstrSql = agstrSql & "AND ”NŒ“ú <= '" & xWorkTimeRuiT & "' "
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”NŒ“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”NŒ“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
					end if
					agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
					Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
						'“o˜^
						apTenpoData(30,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶—İŒv—\’è˜J“­
					case SQL_DATA_NONE
					'ŒŸõƒf[ƒ^–³‚µ
					case SQL_NG
					'ƒGƒ‰[
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_Bar(2)
'™™™@Satus•\¦@™™™™
		
		'À“­ŠÔF‚©‚çæ“¾(l¶Y«)
		if agintJyoken = "3" then
			agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM VA_“ú•ÊÀ“­ŠÔ "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”NŒ“ú >= '" & agstrRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”NŒ“ú <= '" & agstrRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		else
			agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM B_Œ•ÊÀ“­ŠÔF "
			agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
			agstrSql = agstrSql & "AND “X•ÜCD In (" & agstrTenpoData & ") "
			agstrSql = agstrSql & "AND ”NŒ >= '" & agstrRuikeiDateF & "' "
			agstrSql = agstrSql & "AND ”NŒ <= '" & agstrRuikeiDateT & "' "
			agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
		end if
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				for xCol=0 to ubound(xTempTbl,2)
					if cstr(apTenpoData(2,xTenpoLoop)) = cstr(xTempTbl(0,xCol)) then
					'“o˜^
						apTenpoData(24,xTenpoLoop) = xTempTbl(1,xCol)	'À˜J“­ŠÔ
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
		
		if agintKizonKbn="2" then
		'‘O”N‘Î”ä‚ğ“¯ˆêŠúŠÔ‚Ås‚¤ê‡
			for xTenpoLoop=0 to ubound(apTenpoData,2)
				if cstr(apTenpoData(33,xTenpoLoop))="1" then
					agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM VA_“ú•ÊÀ“­ŠÔ "
					agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
					agstrSql = agstrSql & "AND “X•ÜCD = " & apTenpoData(2,xTenpoLoop) & " "
					agstrSql = agstrSql & "AND ”NŒ“ú >= '" & xWorkTimeRuiF & "' "
					agstrSql = agstrSql & "AND ”NŒ“ú <= '" & xWorkTimeRuiT & "' "
					if not (apTenpoData(34,xTenpoLoop)="" or isNull(apTenpoData(34,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”NŒ“ú >= '" & Format(DateAdd("yyyy",1,apTenpoData(34,xTenpoLoop)),"yyyy/mm/dd") & "' "
					end if
					if not (apTenpoData(35,xTenpoLoop)="" or isNull(apTenpoData(35,xTenpoLoop))) then
						agstrSql = agstrSql & "AND ”NŒ“ú <= '" & apTenpoData(35,xTenpoLoop) & "' "
					end if
					agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"
					Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
					case SQL_SUCCESS
					'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
						'“o˜^
						apTenpoData(31,xTenpoLoop) = xTempTbl(1,0)	'Šù‘¶—İŒvÀ˜J“­
					case SQL_DATA_NONE
					'ŒŸõƒf[ƒ^–³‚µ
					case SQL_NG
					'ƒGƒ‰[
						call asErrorHTML(SQL_NG)
						exit function
					end select	
				end if
			next
		end if
	
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_Bar(2)
'™™™@Satus•\¦@™™™™

'œœœœœ@—İŒv‚ÌŒvZ@œœœœœ

	else
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_Bar(10)
'™™™@Satus•\¦@™™™™	
	end if
	
	'ƒ[ƒN‚É“o˜^
	for xTenpoLoop=0 to ubound(apTenpoData,2)
		if apTenpoData(35,xTenpoLoop)="9999/99/99" then
			apTenpoData(35,xTenpoLoop)=""
		end if
		agstrSql = "INSERT INTO WA_”„ã•ñ‘(Šé‹ÆCD,SESSIONID,ì¬“ú,‹Æ‘ÔCD,‹Æ‘Ô–¼Ì,“X•ÜCD,“X•Ü–¼Ì,ŠJn“ú,I—¹“ú,"
		agstrSql = agstrSql & "”„ã—\Z,”„ãÀÑ,‘O”NÀÑ,‹q”,Œ”,—\’è˜J“­ŠÔ,À˜J“­ŠÔ,"
		agstrSql = agstrSql & "Šù‘¶”„ã—\Z,Šù‘¶”„ãÀÑ,Šù‘¶‘O”NÀÑ,Šù‘¶‹q”,Šù‘¶Œ”,Šù‘¶—\’è˜J“­ŠÔ,Šù‘¶À˜J“­ŠÔ,"
		agstrSql = agstrSql & "—İŒv”„ã—\Z,—İŒv”„ãÀÑ,—İŒv‘O”NÀÑ,—İŒv‹q”,Œ”—İŒv,—İŒv—\’è˜J“­ŠÔ,À˜J“­ŠÔ—İŒv,"
		agstrSql = agstrSql & "Šù‘¶—İŒv”„ã—\Z,Šù‘¶—İŒv”„ãÀÑ,Šù‘¶—İŒv‘O”NÀÑ,Šù‘¶—İŒv‹q”,Šù‘¶Œ”—İŒv,Šù‘¶—İŒv—\’è˜J“­ŠÔ,Šù‘¶À˜J“­ŠÔ—İŒv,"
		agstrSql = agstrSql & "È”,V“XÌ×¸Ş) VALUES"
		agstrSql = agstrSql & "(" & aglngKigyoCd & ",'" & agstrSessionID & "','" & agstrSystemDate & "'"
		agstrSql = agstrSql & "," & apTenpoData(0,xTenpoLoop) & ",'" & apTenpoData(1,xTenpoLoop) & "'"
		agstrSql = agstrSql & "," & apTenpoData(2,xTenpoLoop) & ",'" & apTenpoData(3,xTenpoLoop) & "'"
		agstrSql = agstrSql & ",'" & apTenpoData(34,xTenpoLoop) & "','" & apTenpoData(35,xTenpoLoop) & "'"
		for xCol=4 to 33
			agstrSql = agstrSql & "," & apTenpoData(xCol,xTenpoLoop)
		next
		agstrSql = agstrSql & ")"
		
		if cfExecSql(agstrSql) = false then 
			call asErrorHTML(SQL_NG)
			exit function
		end if
	next
	if agintJyoken = "3" then
		'‘ÎÛ“ú‚ª1“ú‚Ì‚Í—j“ú‚Ìæ“¾
		if cstr(agstrDateF) = cstr(agstrDateT) then
			agstrYoubi = "(" & weekdayname(weekday(agstrDateF),true) & ")"
		end if	
	end if

	agstrSql = "SELECT * FROM WA_”„ã•ñ‘ "
	agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " AND SESSIONID = '" & agstrSessionID & "' "
	agstrSql = agstrSql & "AND ì¬“ú = '" & agstrSystemDate & "' "
	agstrSql = agstrSql & "ORDER BY ‹Æ‘ÔCD,“X•ÜCD"
		
	afGetTenpoData = true
	
end function
%>


<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  ŠÖ”–¼@@: Sub asErrorHTML() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: DBƒGƒ‰[‚ÌHTML•¶ì¬
'*  ˆø”@@@: apintError(IN):SQL_DATA_NONE¥¥¥ÃŞ°À–³‚µESQL_NG¥¥¥ÃŞ°ÀÍŞ°½´×°
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/07/30 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by —Ñ“c
'************************************************************************
	Dim apstrMsg  'ƒGƒ‰[ƒƒbƒZ[ƒW
	
	'ƒGƒ‰[•ª•Ê
	select case apintError
		case SQL_DATA_NONE
			apstrMsg = "ŒŸõƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½"
		case SQL_NG
			apstrMsg = "ƒf[ƒ^ƒx[ƒXƒGƒ‰[(ŠÇ—Ò‚É–â‚¢‡‚í‚¹‚Ä‚­‚¾‚³‚¢)"
		case 222
			apstrMsg = "”„ãƒf[ƒ^‚É•s”õ‚ª‚ ‚è‚Ü‚·"
		case ELSE
			apstrMsg = "WKƒe[ƒuƒ‹‚Ìì¬‚É¸”s‚µ‚Ü‚µ‚½"
	end select

	call csSetPGSTATUS_F()

	'HTMLì¬
%>
	<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

<%
'««ˆÈ‰º•s—v
function cfRoundNumber(apcurNumber,apintKeta)
'************************************************************************
'*  ŠÖ”–¼@@: function cfRoundNumber()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: lÌŒÜ“ü‚ğ‚·‚é
'*  ˆø”@@@: apcurNumber(in) •ÏŠ·‘ÎÛ”’l
'*  @@@@@: apintKeta(in) •ÏŠ·Œ…”	 1:1‚ÌŒ…@	2:10‚ÌŒ…		3:100‚ÌŒ…		
'*  –ß‚è’l@@: •ÏŠ·Œã•¶š—ñ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/04/26 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by u“¡
'************************************************************************
Dim aplngRate		'Œ…”
Dim apResult		'•ÏŠ·Œã”’l
Dim apResultInt

	'Œ…”»’è
	select case cint(apintKeta)
	case 2		'10‚ÌŒ…
		aplngRate = 10
	case 3		'100‚ÌŒ…
		aplngRate = 100
	case else	'1‚ÌŒ…
		aplngRate = 1
	end select
	apResult = Round(ccur(apcurNumber) * 10)
	apResultInt = (ccur(apResult) / 10) / ccur(aplngRate)
	
	'”’lŠÛ‚ß
	if InStr(1,cstr(apResultInt),".")<>0 and right(apResultInt,1)="5" then
		apResult = Round(ccur(apResultInt)) + 1
	else
		apResult = Round(ccur(apResultInt))
	end if
	
	'”’lİ’è
	cfRoundNumber = ccur(apResult) * ccur(aplngRate)
	
end function
%>

<%
function afGetMeisai
'************************************************************************
'*  ŠÖ”–¼@@: Function afGetMeisai() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: –¾×‘¶İÁª¯¸
'*  ˆø”@@@: 
'*  –ß‚è’l@@: SQL_SUCCESS:¬Œ÷		SQL_NG/SQL_DATA_NONE:¸”s
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/07/30 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by —Ñ“c
'************************************************************************
Dim apintIndex			'Ù°Ìß¶³İÀ
Dim apintCounter		'Ù°Ìß¶³İÀ
Dim apstrSql			'ÃŞ°ÀÁª¯¸—pSQL
Dim apintCD				'ÃŞ°À‘¶İÁª¯¸æ“¾ÃŞ°À
Dim apStrFileNM			'ÃŞ°À‘¶İÁª¯¸Ì§²Ù–¼
Dim apintTenpoData		'“X•Ü‘I‘ğÃŞ°À(¶İÏ‹æØ‚è)
Dim apStrNM				'“ú•ÊorŒ•Ê
Dim apintJokenCnt		'Ù°Ìß¶³İÀ
		
	'–¾×¾¯Ä
	agstrTenpoData	= replace(Request("selTenpo")," ","")
	apintTenpoData  = split(cstr(agstrTenpoData),",",-1,1)

	'–{•”‹N“®E‘I‘ğ–³‚µ
	if agstrTenpoData="0" then
		redim apintTenpoData(0)
		apintTenpoData(0)="0"
		agstrTenpoData=Request("hidTenpoData")
	end if

	'“X•Ü‹N“®
	if agstrTenpoData="" then
		redim apintTenpoData(0)
		apintTenpoData(0)=Request("hidTenpoData")
		agstrTenpoData=Request("hidTenpoData")
	end if

	'ŒŸõğŒ‚É‚æ‚Á‚Äg—pÌ§²Ù‚ğ•ÏX‚·‚é
	if agintJyoken = "3" then
		apStrNM = "“ú"
	else
		apStrNM = "Œ"
	end if	

	'****‘ÎÛÃŞ°À‘¶İÁª¯¸****
	
	'š“ú•ÊEŒ•Ê”„ãÌ§²Ùš
	'š“ú•ÊEŒ•Ê”„ã—\ZÌ§²Ùš
	'š“ú•ÊEŒ•ÊÀ“­ŠÔÌ§²Ùš
	for apintCounter = 0 to 2
	
		Select Case apintCounter
		Case 0
			apStrFileNM = "A_" & apStrNM & "•Ê”„ãF"
		Case 1
			apStrFileNM = "A_" & apStrNM & "•Ê”„ã—\ZF"
		Case 2
			apStrFileNM = "B_" & apStrNM & "•ÊÀ“­ŠÔF"
		end Select
	
		apstrSql = " SELECT Šé‹ÆCD FROM " & apStrFileNM & _
				   " WHERE Šé‹ÆCD=" & aglngKigyoCd
		
		Select Case agintJyoken	   
		Case "1"
			if apintCounter = 2 then
				apstrSql = apstrSql & " AND" & _
									  " ”N“x>='" & left(agstrDateF,7) & "' AND" & _
									  " ”N“x<='" & left(agstrDateT,7) & "'"
			else
				apstrSql = apstrSql & " AND" & _
									  " ”„ã”N“x>='" & left(agstrDateF,7) & "' AND" & _
									  " ”„ã”N“x<='" & left(agstrDateT,7) & "'"
			end if
		Case "2"
			if apintCounter = 2 then
				apstrSql = apstrSql & " AND" & _
									  " ”NŒ>='" & left(agstrDateF,7) & "' AND" & _
									  " ”NŒ<='" & left(agstrDateT,7) & "'"
			else
				apstrSql = apstrSql & " AND" & _
									  " ”„ã”NŒ>='" & left(agstrDateF,7) & "' AND" & _
									  " ”„ã”NŒ<='" & left(agstrDateT,7) & "'"
			end if
		Case "3"
			if apintCounter = 2 then
				apstrSql = apstrSql & " AND" & _
						   " ”NŒ“ú>='" & agstrDateF & "' AND" & _
						   " ”NŒ“ú<='" & agstrDateT & "'"
			else
				apstrSql = apstrSql & " AND" & _
						   " ”„ã“ú>='" & agstrDateF & "' AND" & _
						   " ”„ã“ú<='" & agstrDateT & "'"
			end if
		end Select

		if apintTenpoData(0)<>"0" then
			for apintIndex = 0 to ubound(apintTenpoData)
				if ubound(apintTenpoData) = "0" then
					apstrSql = apstrSql & _
						   " AND “X•ÜCD=" & apintTenpoData(apintIndex)
				else
					if apintindex = 0 then
						apstrSql = apstrSql & _
							   " AND (“X•ÜCD=" & apintTenpoData(apintIndex)				
					else
						apstrSql = apstrSql & _
							   " or “X•ÜCD=" & apintTenpoData(apintIndex)				
					end if
				end if
			next
			if ubound(apintTenpoData) <> "0" then apstrSql = apstrSql & ")"
		end if

		Select Case cfGetSearchData(apstrSql,apintCD,true)
		case SQL_NG
		'´×°
			afGetMeisai = SQL_NG
			exit function
		case SQL_DATA_NONE
		'ŒŸõÃŞ°À–³‚µ
			'—\Zƒf[ƒ^ˆÈŠO‚·‚×‚Ä‚È‚©‚Á‚½ê‡A•\¦‚·‚éB
	'		if apintCounter <> "1" then
	'			afGetMeisai = 222
	'			exit function
	'		end if
		case SQL_SUCCESS
		end select

	Next

	afGetMeisai=SQL_SUCCESS

end function
%>


<%
function asMakeSqlHi()
'************************************************************************
'*  ŠÖ”–¼@@: function asMakeSqlHi()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: SQLì¬(“ú•Ê)
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/09/07 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by u“¡
'************************************************************************
Dim apstrZenRuikeiDateF		'‘O”N—İŒvFROM
Dim apstrZenRuikeiDateT		'‘O”N—İŒvTO
Dim apstrZenMonth			'‘O”N“¯Œ
Dim apstrTable
Dim xTemp
Dim apintDataIdx
Dim i
Dim j
Dim xTempTbl()
	
	asMakeSqlHi = false
		
	'‘O”N—İŒvFROM`TO
	apstrZenRuikeiDateF = cstr(dateadd("yyyy",-1,agstrRuikeiDateF))
	apstrZenRuikeiDateT = cstr(dateadd("yyyy",-1,agstrRuikeiDateT))
	
	apstrZenMonth = left(apstrZenRuikeiDateF,7)	'‚Æ‚è‚ ‚¦‚¸EEE
	
	if agintSort = "1" then
		apstrTable = "‹Æ‘Ô"
	else
		apstrTable = "’n‹æ"
	end if
	
	'M_“X•Ü‚©‚çæ“¾
	agstrSql = "SELECT M_“X•Ü." & apstrTable & "CD,M_" & apstrTable & "." & apstrTable & "–¼Ì,M_“X•Ü.“X•ÜCD,M_“X•Ü.“X•Ü–¼Ì,M_“X•Ü.È” "
	agstrSql = agstrSql & "FROM M_“X•Ü INNER JOIN M_" & apstrTable & " ON M_“X•Ü.Šé‹ÆCD = M_" & apstrTable & ".Šé‹ÆCD "
	agstrSql = agstrSql & "AND M_“X•Ü." & apstrTable & "CD = M_" & apstrTable & "." & apstrTable & "CD "
	agstrSql = agstrSql & "WHERE M_“X•Ü.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND M_“X•Ü.“X•Ü‹æ•ª <>1 "
	agstrSql = agstrSql & "AND M_“X•Ü.“X•ÜCD In (" & agstrTenpoData & ") "	
	agstrSql = agstrSql & "ORDER BY M_“X•Ü." & apstrTable & "CD,M_“X•Ü.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		apintDataIdx = ubound(xTempTbl,2)
		redim apstrDataTbl(28,apintDataIdx)
		for i=0 to apintDataIdx
			apstrDataTbl(0,i) = xTempTbl(0,i)			'‹Æ‘ÔCD‚Ü‚½‚Í’n‹æCD
			apstrDataTbl(1,i) = xTempTbl(1,i)			'‹Æ‘Ô–¼Ì‚Ü‚½‚Í’n‹æ–¼Ì
			apstrDataTbl(2,i) = xTempTbl(2,i)			'“X•ÜCD
			apstrDataTbl(3,i) = xTempTbl(3,i)			'“X•Ü–¼Ì
			apstrDataTbl(4,i) = 0						'”„ã—\Z
			apstrDataTbl(5,i) = 0						'”„ãÀÑ
			apstrDataTbl(6,i) = 0						'—\Z”ä
			apstrDataTbl(7,i) = 0						'‹q”
			apstrDataTbl(8,i) = 0						'‹q’P‰¿
			apstrDataTbl(9,i) = 0						'l¶Y«
			apstrDataTbl(10,i) = 0						'‰ñ“]—¦
			apstrDataTbl(11,i) = 0						'—İŒv”„ã—\Z
			apstrDataTbl(12,i) = 0						'—İŒv”„ãÀÑ
			apstrDataTbl(13,i) = 0						'—İŒv—\Z”ä
			apstrDataTbl(14,i) = 0						'—İŒv•½‹Ï”„ã
			apstrDataTbl(15,i) = 0						'—İŒv‘O”NÀÑ
			apstrDataTbl(16,i) = 0						'—İŒv‘O”N”ä
			apstrDataTbl(17,i) = 0						'—İŒv‹q”
			apstrDataTbl(18,i) = 0						'—İŒv‹q’P‰¿
			apstrDataTbl(19,i) = 0						'—İŒvl¶Y«
			apstrDataTbl(20,i) = 0						'—İŒv‰ñ“]—¦	
			apstrDataTbl(21,i) = xTempTbl(4,i)			'È”(‰ñ“]—¦ŒvZ‚Ég—p)	
			apstrDataTbl(22,i) = 0						'”„ãƒtƒ@ƒCƒ‹Œ”	
			apstrDataTbl(23,i) = 0						'À˜J“­ŠÔ	
			apstrDataTbl(24,i) = 0						'”„ãƒtƒ@ƒCƒ‹Œ”	—İŒv	
			apstrDataTbl(25,i) = 0						'À˜J“­ŠÔ—İŒv
			if apstrZenRuikeiDateF >= xTempTbl(5,i) AND agstrRuikeiDateT <= xTempTbl(6,i) then
				apstrDataTbl(26,i) = 0					'V“XÌ×¸Ş(Šù‘¶“X)
			else
				apstrDataTbl(26,i) = 1					'V“XÌ×¸Ş(V“X)
			end if
			apstrDataTbl(27,i) = 0						'‹Î‘Ó—\’èŠÔ
			apstrDataTbl(28,i) = 0						'‹Î‘Ó—\’èŠÔ—İŒv
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ‚Í‚ ‚è‚¦‚È‚¢
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	'A_“ú•Ê”„ã—\ZF‚©‚çæ“¾(”„ã—\Z)
	agstrSql = "SELECT A_“ú•Ê”„ã—\ZF.“X•ÜCD,SUM(A_“ú•Ê”„ã—\ZF.‹àŠz) FROM A_“ú•Ê”„ã—\ZF INNER JOIN M_“X•Ü"
	agstrSql = agstrSql & " ON A_“ú•Ê”„ã—\ZF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD" 
	agstrSql = agstrSql & " AND A_“ú•Ê”„ã—\ZF.“X•ÜCD = M_“X•Ü.“X•ÜCD " 
	agstrSql = agstrSql & "WHERE A_“ú•Ê”„ã—\ZF.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND A_“ú•Ê”„ã—\ZF.”„ã“ú >= '" & agstrDateF & "' "
	agstrSql = agstrSql & "AND A_“ú•Ê”„ã—\ZF.”„ã“ú <= '" & agstrDateT & "' "
'	'ŠJ“X•ª‚Ì‚İ’Šo
'	agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú IS NOT NULL"
'	agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú <> ''"
'	agstrSql = agstrSql & " AND A_“ú•Ê”„ã—\ZF.”„ã“ú >= M_“X•Ü.ŠJ“X“ú"
'	agstrSql = agstrSql & " AND A_“ú•Ê”„ã—\ZF.”„ã“ú <= M_“X•Ü.•Â“X“ú"
	agstrSql = agstrSql & " GROUP BY A_“ú•Ê”„ã—\ZF.Šé‹ÆCD,A_“ú•Ê”„ã—\ZF.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
				'“o˜^
					apstrDataTbl(4,i) = xTempTbl(1,j)	'”„ã—\Z
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
		
	'A_“ú•Ê”„ãF‚©‚çæ“¾(”„ãÀÑ,‹q”,‰ñ“]—¦)
	agstrSql = "SELECT A_“ú•Ê”„ãF.“X•ÜCD,SUM(A_“ú•Ê”„ãF.ƒ”„ã),SUM(A_“ú•Ê”„ãF.‹q”),COUNT(*) FROM A_“ú•Ê”„ãF INNER JOIN M_“X•Ü"
	agstrSql = agstrSql & " ON A_“ú•Ê”„ãF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD" 
	agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.“X•ÜCD = M_“X•Ü.“X•ÜCD " 
	agstrSql = agstrSql & "WHERE A_“ú•Ê”„ãF.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND A_“ú•Ê”„ãF.”„ã“ú >= '" & agstrDateF & "' "
	agstrSql = agstrSql & "AND A_“ú•Ê”„ãF.”„ã“ú <= '" & agstrDateT & "' "
	'ŠJ“X•ª‚Ì‚İ’Šo
'	agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú IS NOT NULL"
'	agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú <> ''"
'	agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.”„ã“ú >= M_“X•Ü.ŠJ“X“ú"
'	agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.”„ã“ú <= M_“X•Ü.•Â“X“ú"
	agstrSql = agstrSql & " GROUP BY A_“ú•Ê”„ãF.Šé‹ÆCD,A_“ú•Ê”„ãF.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
				'“o˜^
					apstrDataTbl(5,i) = xTempTbl(1,j)	'”„ãÀÑ
					apstrDataTbl(7,i) = xTempTbl(2,j)	'‹q”
					'apstrDataTbl(22,i) = ccur(xTempTbl(3,j))*ccur(apstrDataTbl(21,i))	'”„ãƒtƒ@ƒCƒ‹Œ”
					apstrDataTbl(22,i) = ccur(xTempTbl(3,j))	'”„ãƒtƒ@ƒCƒ‹Œ”
					'—\Z”ä
					if apstrDataTbl(4,i) <> "0" then
						'apstrDataTbl(6,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(4,i)) * 100,1)
						apstrDataTbl(6,i) = ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(4,i)) * 100
					end if
					'‹q’P‰¿
					if xTempTbl(2,j) <> "0" then
						'apstrDataTbl(8,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j)),1)
						apstrDataTbl(8,i) = ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j))
					end if
					'‰ñ“]—¦
					if xTempTbl(3,j) <> "0" and apstrDataTbl(21,i) <> "0" then
						apstrDataTbl(10,i) = (ccur(xTempTbl(2,j)) / ccur(xTempTbl(3,j))) / ccur(apstrDataTbl(21,i))
					end if
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	'B_“ú•ÊÀ“­ŠÔF‚©‚çæ“¾(l¶Y«)
'***** Rev 1.1.1 Begin 2002/01/10 By J.Y
'	agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM B_“ú•ÊÀ“­ŠÔF "
	agstrSql = "SELECT VA_“ú•ÊÀ“­ŠÔ.“X•ÜCD,SUM(VA_“ú•ÊÀ“­ŠÔ.À˜J“­ŠÔ) FROM VA_“ú•ÊÀ“­ŠÔ INNER JOIN M_“X•Ü"
	agstrSql = agstrSql & " ON VA_“ú•ÊÀ“­ŠÔ.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD" 
	agstrSql = agstrSql & " AND VA_“ú•ÊÀ“­ŠÔ.“X•ÜCD = M_“X•Ü.“X•ÜCD " 

'***** Rev 1.1.1 End 
	agstrSql = agstrSql & "WHERE VA_“ú•ÊÀ“­ŠÔ.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú >= '" & agstrDateF & "' "
	agstrSql = agstrSql & "AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú <= '" & agstrDateT & "' "
	'ŠJ“X•ª‚Ì‚İ’Šo
'	agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú IS NOT NULL"
'	agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú <> ''"
'	agstrSql = agstrSql & " AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú >= M_“X•Ü.ŠJ“X“ú"
'	agstrSql = agstrSql & " AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú <= M_“X•Ü.•Â“X“ú"
	agstrSql = agstrSql & " GROUP BY VA_“ú•ÊÀ“­ŠÔ.Šé‹ÆCD,VA_“ú•ÊÀ“­ŠÔ.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
				'“o˜^
					apstrdatatbl(23,i) = xTempTbl(1,j)	'À˜J“­ŠÔ
					'l¶Y«
					if xTempTbl(1,j) <> "0" then
						'apstrDataTbl(9,i) = cfRoundNumber(ccur(apstrDataTbl(5,i)) / ccur(xTempTbl(1,j)),1)
						apstrDataTbl(9,i) = ccur(apstrDataTbl(5,i)) / ccur(xTempTbl(1,j))
					end if
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	
	'*********************—İŒv‚ÌŒvZ*********************************
	'—İŒv•\¦‚ ‚è
	if agintRuikei = 1 then
	
		'A_“ú•Ê”„ã—\ZF‚©‚çæ“¾(”„ã—\Z)
		agstrSql = "SELECT A_“ú•Ê”„ã—\ZF.“X•ÜCD,SUM(A_“ú•Ê”„ã—\ZF.‹àŠz) FROM A_“ú•Ê”„ã—\ZF INNER JOIN M_“X•Ü"
		agstrSql = agstrSql & " ON A_“ú•Ê”„ã—\ZF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD" 
		agstrSql = agstrSql & " AND A_“ú•Ê”„ã—\ZF.“X•ÜCD = M_“X•Ü.“X•ÜCD " 
		agstrSql = agstrSql & "WHERE A_“ú•Ê”„ã—\ZF.Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND A_“ú•Ê”„ã—\ZF.”„ã“ú >= '" & agstrRuikeiDateF & "' "
		agstrSql = agstrSql & "AND A_“ú•Ê”„ã—\ZF.”„ã“ú <= '" & agstrRuikeiDateT & "' "
'		'ŠJ“X•ª‚Ì‚İ’Šo
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú IS NOT NULL"
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú <> ''"
'		agstrSql = agstrSql & " AND A_“ú•Ê”„ã—\ZF.”„ã“ú >= M_“X•Ü.ŠJ“X“ú"
'		agstrSql = agstrSql & " AND A_“ú•Ê”„ã—\ZF.”„ã“ú <= M_“X•Ü.•Â“X“ú"

		agstrSql = agstrSql & " GROUP BY A_“ú•Ê”„ã—\ZF.Šé‹ÆCD,A_“ú•Ê”„ã—\ZF.“X•ÜCD"
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(11,i) = xTempTbl(1,j)	'”„ã—\Z
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
			
		'A_“ú•Ê”„ãF‚©‚çæ“¾(”„ãÀÑ,‹q”,‰ñ“]—¦)
		agstrSql = "SELECT A_“ú•Ê”„ãF.“X•ÜCD,SUM(A_“ú•Ê”„ãF.ƒ”„ã),SUM(A_“ú•Ê”„ãF.‹q”),COUNT(*) FROM A_“ú•Ê”„ãF INNER JOIN M_“X•Ü"
		agstrSql = agstrSql & " ON A_“ú•Ê”„ãF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD" 
		agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.“X•ÜCD = M_“X•Ü.“X•ÜCD " 
		agstrSql = agstrSql & "WHERE A_“ú•Ê”„ãF.Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND A_“ú•Ê”„ãF.”„ã“ú >= '" & agstrRuikeiDateF & "' "
		agstrSql = agstrSql & "AND A_“ú•Ê”„ãF.”„ã“ú <= '" & agstrRuikeiDateT & "' "
		'ŠJ“X•ª‚Ì‚İ’Šo
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú IS NOT NULL"
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú <> ''"
'		agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.”„ã“ú >= M_“X•Ü.ŠJ“X“ú"
'		agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.”„ã“ú <= M_“X•Ü.•Â“X“ú"
		agstrSql = agstrSql & " GROUP BY A_“ú•Ê”„ãF.Šé‹ÆCD,A_“ú•Ê”„ãF.“X•ÜCD"
		
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(12,i) = xTempTbl(1,j)	'”„ãÀÑ
						apstrDataTbl(17,i) = xTempTbl(2,j)	'‹q”
						'apstrDataTbl(24,i) = ccur(xTempTbl(3,j))*ccur(apstrDataTbl(21,i))	'”„ãƒtƒ@ƒCƒ‹Œ”
						apstrDataTbl(24,i) = ccur(xTempTbl(3,j))	'”„ãƒtƒ@ƒCƒ‹Œ”
						'—\Z”ä
						if apstrDataTbl(11,i) <> "0" then
							'apstrDataTbl(13,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(11,i)) * 100,1)
							apstrDataTbl(13,i) = ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(11,i)) * 100
						end if
						'‹q’P‰¿
						if xTempTbl(2,j) <> "0" then
							'apstrDataTbl(18,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j)),1)
							apstrDataTbl(18,i) = ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j))
						end if
						'‰ñ“]—¦
						if xTempTbl(3,j) <> "0" and apstrDataTbl(21,i) <> "0" then
							apstrDataTbl(20,i) = (ccur(xTempTbl(2,j)) / ccur(xTempTbl(3,j))) / ccur(apstrDataTbl(21,i))
						end if
						'•½‹Ï”„ã
						if xTempTbl(3,j) <> "0" then
							'apstrDataTbl(14,i) = cfRoundNumber(ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(3,j)),1)
							apstrDataTbl(14,i) = ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(3,j))
						end if
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
	
		'B_“ú•ÊÀ“­ŠÔF‚©‚çæ“¾(l¶Y«)
'***** Rev 1.1.1 Begin 2002/01/10 By J.Y
'		agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM B_“ú•ÊÀ“­ŠÔF "
		agstrSql = "SELECT VA_“ú•ÊÀ“­ŠÔ.“X•ÜCD,SUM(VA_“ú•ÊÀ“­ŠÔ.À˜J“­ŠÔ) FROM VA_“ú•ÊÀ“­ŠÔ INNER JOIN M_“X•Ü"
		agstrSql = agstrSql & " ON VA_“ú•ÊÀ“­ŠÔ.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD" 
		agstrSql = agstrSql & " AND VA_“ú•ÊÀ“­ŠÔ.“X•ÜCD = M_“X•Ü.“X•ÜCD " 
'***** Rev 1.1.1 End
		agstrSql = agstrSql & "WHERE VA_“ú•ÊÀ“­ŠÔ.Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú >= '" & agstrRuikeiDateF & "' "
		agstrSql = agstrSql & "AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú <= '" & agstrRuikeiDateT & "' "
		'ŠJ“X•ª‚Ì‚İ’Šo
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú IS NOT NULL"
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú <> ''"
'		agstrSql = agstrSql & " AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú >= M_“X•Ü.ŠJ“X“ú"
'		agstrSql = agstrSql & " AND VA_“ú•ÊÀ“­ŠÔ.”NŒ“ú <= M_“X•Ü.•Â“X“ú"
		agstrSql = agstrSql & " GROUP BY VA_“ú•ÊÀ“­ŠÔ.Šé‹ÆCD,VA_“ú•ÊÀ“­ŠÔ.“X•ÜCD"
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(25,i) = xTempTbl(1,j)	'À˜J“­ŠÔ
						'l¶Y«
						if xTempTbl(1,j) <> "0" then
							'apstrDataTbl(19,i) = cfRoundNumber(ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j)),1)
							apstrDataTbl(19,i) = ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j))
						end if
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
	
		'A_“ú•Ê”„ãF‚©‚çæ“¾(‘O”NÀÑ)
		agstrSql = "SELECT A_“ú•Ê”„ãF.“X•ÜCD,SUM(A_“ú•Ê”„ãF.ƒ”„ã) FROM A_“ú•Ê”„ãF INNER JOIN M_“X•Ü"
		agstrSql = agstrSql & " ON A_“ú•Ê”„ãF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD" 
		agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.“X•ÜCD = M_“X•Ü.“X•ÜCD " 
		agstrSql = agstrSql & "WHERE A_“ú•Ê”„ãF.Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND A_“ú•Ê”„ãF.”„ã“ú >= '" & apstrZenRuikeiDateF & "' "
		agstrSql = agstrSql & "AND A_“ú•Ê”„ãF.”„ã“ú <= '" & apstrZenRuikeiDateT & "' "
		'ŠJ“X•ª‚Ì‚İ’Šo
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú IS NOT NULL"
'		agstrSql = agstrSql & " AND M_“X•Ü.ŠJ“X“ú <> ''"
'		agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.”„ã“ú >= M_“X•Ü.ŠJ“X“ú"
'		agstrSql = agstrSql & " AND A_“ú•Ê”„ãF.”„ã“ú <= M_“X•Ü.•Â“X“ú"
		agstrSql = agstrSql & " GROUP BY A_“ú•Ê”„ãF.Šé‹ÆCD,A_“ú•Ê”„ãF.“X•ÜCD"
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(15,i) = xTempTbl(1,j)	'‘O”NÀÑ
						'‘O”N”ä
						if xTempTbl(1,j) <> "0" then
							'apstrDataTbl(16,i) = cfRoundNumber(ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j)) * 100,1)
							apstrDataTbl(16,i) = ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j)) * 100
						end if
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
	end if

	'B_‹Î‘Ó—\’èÃŞ°À‚©‚çæ“¾
	agstrSql = "SELECT “X•ÜCD,SUM(ĞˆõH+PAH) FROM B_‹Î‘Ó—\’èÃŞ°À "
	agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND ”NŒ“ú >= '" & agstrDateF & "' "
	agstrSql = agstrSql & "AND ”NŒ“ú <= '" & agstrDateT & "' "
	agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"

	agstrSql = "SELECT “X•ÜCD,SUM(˜J“­ŠÔ) FROM E_lˆõ”z’uF "
	agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND ”NŒ“ú >= '" & agstrDateF & "' "
	agstrSql = agstrSql & "AND ”NŒ“ú <= '" & agstrDateT & "' "
	agstrSql = agstrSql & " GROUP BY Šé‹ÆCD,“X•ÜCD"

	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
				'“o˜^
					apstrDataTbl(27,i) = xTempTbl(1,j)	'‹Î‘Ó—\’è
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	'V‹K“X”»’f
	agstrSql = "SELECT A_Œ•Ê”„ãF.Šé‹ÆCD,A_Œ•Ê”„ãF.“X•ÜCD FROM A_Œ•Ê”„ãF "
	agstrSql = agstrSql & "WHERE A_Œ•Ê”„ãF.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND A_Œ•Ê”„ãF.”„ã”NŒ < '" & apstrZenMonth & "' "
	agstrSql = agstrSql & " GROUP BY A_Œ•Ê”„ãF.Šé‹ÆCD,A_Œ•Ê”„ãF.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(1,j)) then
				'“o˜^
					if isNull(xTempTbl(1,j)) then
						apstrDataTbl(26,i) = 0
					end if
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	
	'ƒ[ƒN‚É“o˜^
	for i=0 to apintDataIdx
		agstrSql = "INSERT INTO WA_”„ã•ñ‘(Šé‹ÆCD,SESSIONID,ì¬“ú,‹Æ‘ÔCD,‹Æ‘Ô–¼Ì,“X•ÜCD,“X•Ü–¼Ì,"
		agstrSql = agstrSql & "”„ã—\Z,”„ãÀÑ,—\Z”ä,‹q”,‹q’P‰¿,l¶Y«,‰ñ“]—¦,"
		agstrSql = agstrSql & "—İŒv”„ã—\Z,—İŒv”„ãÀÑ,—İŒv—\Z”ä,—İŒv•½‹Ï”„ã,—İŒv‘O”NÀÑ,—İŒv‘O”N”ä,"
		agstrSql = agstrSql & "—İŒv‹q”,—İŒv‹q’P‰¿,—İŒvl¶Y«,—İŒv‰ñ“]—¦,"
		agstrSql = agstrSql & "È”,Œ”,À˜J“­ŠÔ,Œ”—İŒv,À˜J“­ŠÔ—İŒv,V“XÌ×¸Ş,—\’è˜J“­ŠÔ,—İŒv—\’è˜J“­ŠÔ) VALUES"
		agstrSql = agstrSql & "(" & aglngKigyoCd & ",'" & agstrSessionID & "','" & agstrSystemDate & "'"
		agstrSql = agstrSql & "," & apstrDataTbl(0,i) & ",'" & apstrDataTbl(1,i) & "'"
		agstrSql = agstrSql & "," & apstrDataTbl(2,i) & ",'" & apstrDataTbl(3,i) & "'"
		for j=4 to 28
			agstrSql = agstrSql & "," & apstrDataTbl(j,i)
		next
		agstrSql = agstrSql & ")"
		if cfExecSql(agstrSql) = false then 
			call asErrorHTML(SQL_NG)
			exit function
		end if
	next
	
	 
	'‘ÎÛ“ú‚ª1“ú‚Ì‚Í—j“ú‚Ìæ“¾
	if cstr(agstrDateF) = cstr(agstrDateT) then
		agstrYoubi = "(" & weekdayname(weekday(agstrDateF),true) & ")"
	end if
	
	call cfCloseDatabase
	
	'ƒŒƒ|[ƒg•\¦SQL
'	agstrSql = "SELECT ‹Æ‘ÔCD AS ‘ÎÛCD,‹Æ‘Ô–¼Ì AS ‘ÎÛ–¼Ì,“X•ÜCD,“X•Ü–¼Ì,"
'	agstrSql = agstrSql & "”„ã—\Z AS ‹àŠz‚Ì‡Œv,”„ãÀÑ AS ƒ”„ã‚Ì‡Œv,—\Z”ä,‹q” AS ‹q”‚Ì‡Œv,"
'	agstrSql = agstrSql & "‹q’P‰¿,l¶Y«,‰ñ“]—¦,"
'	agstrSql = agstrSql & "—İŒv”„ã—\Z AS —İŒv‹àŠz,—İŒv”„ãÀÑ AS —İŒvƒ”„ã,—İŒv—\Z”ä,"
'	agstrSql = agstrSql & "—İŒv•½‹Ï”„ã,—İŒv‘O”NÀÑ AS ‘O”Nƒ”„ã,—İŒv‘O”N”ä,"
'	agstrSql = agstrSql & "—İŒv‹q” AS —İŒv‹q”,—İŒv‹q’P‰¿,—İŒvl¶Y«,—İŒv‰ñ“]—¦,"
'	agstrSql = agstrSql & "È”,Œ”,À˜J“­ŠÔ,Œ”—İŒv,À˜J“­ŠÔ—İŒv "
'	agstrSql = agstrSql & "FROM WA_”„ã•ñ‘ "
'	agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " AND SESSIONID = '" & agstrSessionID & "' "
'	agstrSql = agstrSql & "AND ì¬“ú = '" & agstrSystemDate & "' "
'	agstrSql = agstrSql & "ORDER BY ‹Æ‘ÔCD,“X•ÜCD"

	agstrSql = "SELECT * FROM WA_”„ã•ñ‘ "
	agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " AND SESSIONID = '" & agstrSessionID & "' "
	agstrSql = agstrSql & "AND ì¬“ú = '" & agstrSystemDate & "' "
	agstrSql = agstrSql & "ORDER BY ‹Æ‘ÔCD,“X•ÜCD"
	
	asMakeSqlHi = true
End function
%>

<%
function asMakeSqlTuki()
'************************************************************************
'*  ŠÖ”–¼@@: function asMakeSqlTuki()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: SQLì¬(Œ•Ê&”N•Ê)
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2001/09/07 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by u“¡
'************************************************************************
	Dim apstrZenRuikeiDateF		'‘O”N—İŒvFROM
	Dim apstrZenRuikeiDateT		'‘O”N—İŒvTO
	Dim apstrTable
	Dim xTemp
	Dim apstrDataTbl()
	Dim apintDataIdx
	Dim i
	Dim j
	Dim xTempTbl()
	
	asMakeSqlTuki = false
	
	
	'‘O”N—İŒvFROM`TO
	apstrZenRuikeiDateF = Left(cstr(dateadd("yyyy",-1,agstrRuikeiDateF)),7)
	apstrZenRuikeiDateT = Left(cstr(dateadd("yyyy",-1,agstrRuikeiDateT)),7)

	if agintSort = "1" then
		apstrTable = "‹Æ‘Ô"
	else
		apstrTable = "’n‹æ"
	end if
	
	'M_“X•Ü‚©‚çæ“¾
	agstrSql = "SELECT M_“X•Ü." & apstrTable & "CD,M_" & apstrTable & "." & apstrTable & "–¼Ì,M_“X•Ü.“X•ÜCD,M_“X•Ü.“X•Ü–¼Ì,M_“X•Ü.È” "
'æ“¾€–Ú’Ç‰Á 2003/11/20 yamamura -s
	agstrSql = agstrSql & ",IsNull(M_“X•ÜÚ×.ASPITÃŞ°ÀŠJn“ú•t,'') AS ŠJn“ú, IsNull(M_“X•ÜÚ×.ASPITÃŞ°ÀI—¹“ú•t,'9999/99/99') AS I—¹“ú•t "
'æ“¾€–Ú’Ç‰Á 2003/11/20 yamamura -e
	agstrSql = agstrSql & "FROM M_“X•Ü INNER JOIN M_" & apstrTable & " ON M_“X•Ü.Šé‹ÆCD = M_" & apstrTable & ".Šé‹ÆCD "
	agstrSql = agstrSql & "AND M_“X•Ü." & apstrTable & "CD = M_" & apstrTable & "." & apstrTable & "CD "
'JOIN’Ç‰Á 2003/11/20 yamamura -s
	agstrSql = agstrSql & "LEFT JOIN M_“X•ÜÚ× ON M_“X•Ü.Šé‹ÆCD=M_“X•ÜÚ×.Šé‹ÆCD AND M_“X•Ü.“X•ÜCD=M_“X•ÜÚ×.“X•ÜCD "
'JOIN’Ç‰Á 2003/11/20 yamamura -e
	agstrSql = agstrSql & "WHERE M_“X•Ü.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND M_“X•Ü.“X•Ü‹æ•ª <>1 "
	agstrSql = agstrSql & "AND M_“X•Ü.“X•ÜCD In (" & agstrTenpoData & ") "
	agstrSql = agstrSql & "ORDER BY M_“X•Ü." & apstrTable & "CD,M_“X•Ü.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		apintDataIdx = ubound(xTempTbl,2)
		redim apstrDataTbl(26,apintDataIdx)
		for i=0 to apintDataIdx
			apstrDataTbl(0,i) = xTempTbl(0,i)			'‹Æ‘ÔCD‚Ü‚½‚Í’n‹æCD
			apstrDataTbl(1,i) = xTempTbl(1,i)			'‹Æ‘Ô–¼Ì‚Ü‚½‚Í’n‹æ–¼Ì
			apstrDataTbl(2,i) = xTempTbl(2,i)			'“X•ÜCD
			apstrDataTbl(3,i) = xTempTbl(3,i)			'“X•Ü–¼Ì
			apstrDataTbl(4,i) = 0						'”„ã—\Z
			apstrDataTbl(5,i) = 0						'”„ãÀÑ
			apstrDataTbl(6,i) = 0						'—\Z”ä
			apstrDataTbl(7,i) = 0						'‹q”
			apstrDataTbl(8,i) = 0						'‹q’P‰¿
			apstrDataTbl(9,i) = 0						'l¶Y«
			apstrDataTbl(10,i) = 0						'‰ñ“]—¦
			apstrDataTbl(11,i) = 0						'—İŒv”„ã—\Z
			apstrDataTbl(12,i) = 0						'—İŒv”„ãÀÑ
			apstrDataTbl(13,i) = 0						'—İŒv—\Z”ä
			apstrDataTbl(14,i) = 0						'—İŒv•½‹Ï”„ã
			apstrDataTbl(15,i) = 0						'—İŒv‘O”NÀÑ
			apstrDataTbl(16,i) = 0						'—İŒv‘O”N”ä
			apstrDataTbl(17,i) = 0						'—İŒv‹q”
			apstrDataTbl(18,i) = 0						'—İŒv‹q’P‰¿
			apstrDataTbl(19,i) = 0						'—İŒvl¶Y«
			apstrDataTbl(20,i) = 0						'—İŒv‰ñ“]—¦	
			apstrDataTbl(21,i) = xTempTbl(4,i)			'È”(‰ñ“]—¦ŒvZ‚Ég—p)	
			apstrDataTbl(22,i) = 0						'”„ãƒtƒ@ƒCƒ‹Œ”	
			apstrDataTbl(23,i) = 0						'À˜J“­ŠÔ	
			apstrDataTbl(24,i) = 0						'”„ãƒtƒ@ƒCƒ‹Œ”	—İŒv	
			apstrDataTbl(25,i) = 0						'À˜J“­ŠÔ—İŒv
			apstrDataTbl(26,i) = 1						'À˜J“­ŠÔ—İŒv
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ‚Í‚ ‚è‚¦‚È‚¢
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	'A_Œ•Ê”„ã—\ZF‚©‚çæ“¾(”„ã—\Z)
	if agintJyoken = "1" then
	'”N•Ê
		agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_Œ•Ê”„ã—\ZF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”„ã”N“x >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”„ã”N“x <= '" & agstrDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
	'Œ•Ê
		agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_Œ•Ê”„ã—\ZF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & agstrDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
				'“o˜^
					apstrDataTbl(4,i) = xTempTbl(1,j)	'”„ã—\Z
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
		
	'A_Œ•Ê”„ãF‚©‚çæ“¾(”„ãÀÑ,‹q”,‰ñ“]—¦)
	if agintJyoken = "1" then
	'”N•Ê
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),SUM(”„ãŒ”) FROM A_Œ•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”„ã”N“x >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”„ã”N“x <= '" & agstrDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
	'Œ•Ê
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),SUM(”„ãŒ”) FROM A_Œ•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & agstrDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
				'“o˜^
					apstrDataTbl(5,i) = xTempTbl(1,j)	'”„ãÀÑ
					apstrDataTbl(7,i) = xTempTbl(2,j)	'‹q”
					apstrDataTbl(22,i) = xTempTbl(3,j)	'”„ãƒtƒ@ƒCƒ‹Œ”
					'—\Z”ä
					if apstrDataTbl(4,i) <> "0" then
						'apstrDataTbl(6,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(4,i)) * 100,1)
						apstrDataTbl(6,i) = ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(4,i)) * 100
					end if
					'‹q’P‰¿
					if xTempTbl(2,j) <> "0" then
						'apstrDataTbl(8,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j)),1)
						apstrDataTbl(8,i) = ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j))
					end if
					'‰ñ“]—¦
					if xTempTbl(3,j) <> "0" and apstrDataTbl(21,i) <> "0" then
						apstrDataTbl(10,i) = (ccur(xTempTbl(2,j)) / ccur(xTempTbl(3,j))) / ccur(apstrDataTbl(21,i))
					end if
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	'B_Œ•ÊÀ“­ŠÔF‚©‚çæ“¾(l¶Y«)
	if agintJyoken = "1" then
	'”N•Ê
		agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM B_Œ•ÊÀ“­ŠÔF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”N“x >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”N“x <= '" & agstrDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
	else
	'Œ•Ê
		agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM B_Œ•ÊÀ“­ŠÔF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”NŒ >= '" & agstrDateF & "' "
		agstrSql = agstrSql & "AND ”NŒ <= '" & agstrDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
	end if
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
				'“o˜^
					apstrDataTbl(23,i) = xTempTbl(1,j)	'À˜J“­ŠÔ
					'l¶Y«
					if xTempTbl(1,j) <> "0" then
						'apstrDataTbl(9,i) = cfRoundNumber(ccur(apstrDataTbl(5,i)) / ccur(xTempTbl(1,j)),1)
						apstrDataTbl(9,i) = ccur(apstrDataTbl(5,i)) / ccur(xTempTbl(1,j))
					end if
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
	
	'*********************—İŒv‚ÌŒvZ*********************************
	if agintJyoken <> "1" or agintRuikei = 1 then
	'”N•Ê‚Ì‚Æ‚«‚Í•s—v
	'—İŒv•\¦‚ ‚è
		'A_Œ•Ê”„ã—\ZF‚©‚çæ“¾(”„ã—\Z)
		agstrSql = "SELECT “X•ÜCD,SUM(‹àŠz) FROM A_Œ•Ê”„ã—\ZF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & agstrRuikeiDateF & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & agstrRuikeiDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(11,i) = xTempTbl(1,j)	'”„ã—\Z
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
			
		'A_Œ•Ê”„ãF‚©‚çæ“¾(”„ãÀÑ,‹q”,‰ñ“]—¦)
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã),SUM(‹q”),SUM(”„ãŒ”) FROM A_Œ•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & agstrRuikeiDateF & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & agstrRuikeiDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(12,i) = xTempTbl(1,j)	'”„ãÀÑ
						apstrDataTbl(17,i) = xTempTbl(2,j)	'‹q”
						apstrDataTbl(24,i) = xTempTbl(3,j)	'Œ”
						'—\Z”ä
						if apstrDataTbl(11,i) <> "0" then
							'apstrDataTbl(13,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(11,i)) * 100,1)
							apstrDataTbl(13,i) = ccur(xTempTbl(1,j)) / ccur(apstrDataTbl(11,i)) * 100
						end if
						'‹q’P‰¿
						if xTempTbl(2,j) <> "0" then
							'apstrDataTbl(18,i) = cfRoundNumber(ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j)),1)
							apstrDataTbl(18,i) = ccur(xTempTbl(1,j)) / ccur(xTempTbl(2,j))
						end if
						'‰ñ“]—¦
						if xTempTbl(3,j) <> "0" and apstrDataTbl(21,i) <> "0" then
							apstrDataTbl(20,i) = (ccur(xTempTbl(2,j)) / ccur(xTempTbl(3,j))) / ccur(apstrDataTbl(21,i))
						end if
						'•½‹Ï”„ã
						if xTempTbl(3,j) <> "0" then
							'apstrDataTbl(14,i) = cfRoundNumber(ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(3,j)),1)
							apstrDataTbl(14,i) = ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(3,j))
						end if
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
	
		'B_Œ•ÊÀ“­ŠÔF‚©‚çæ“¾(l¶Y«)
		agstrSql = "SELECT “X•ÜCD,SUM(À˜J“­ŠÔ) FROM B_Œ•ÊÀ“­ŠÔF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”NŒ >= '" & agstrRuikeiDateF & "' "
		agstrSql = agstrSql & "AND ”NŒ <= '" & agstrRuikeiDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(25,i) = xTempTbl(1,j)	'À˜J“­ŠÔ
						'l¶Y«
						if xTempTbl(1,j) <> "0" then
							'apstrDataTbl(19,i) = cfRoundNumber(ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j)),1)
							apstrDataTbl(19,i) = ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j))
						end if
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
	
		'A_Œ•Ê”„ãF‚©‚çæ“¾(‘O”NÀÑ)
		agstrSql = "SELECT “X•ÜCD,SUM(ƒ”„ã) FROM A_Œ•Ê”„ãF "
		agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " "
		agstrSql = agstrSql & "AND ”„ã”NŒ >= '" & apstrZenRuikeiDateF & "' "
		agstrSql = agstrSql & "AND ”„ã”NŒ <= '" & apstrZenRuikeiDateT & "' "
		agstrSql = agstrSql & "GROUP BY Šé‹ÆCD,“X•ÜCD"
		Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
		case SQL_SUCCESS
		'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
			for i=0 to apintDataIdx
				for j=0 to ubound(xTempTbl,2)
					if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(0,j)) then
					'“o˜^
						apstrDataTbl(15,i) = xTempTbl(1,j)	'‘O”NÀÑ
						'‘O”N”ä
						if xTempTbl(1,j) <> "0" then
							'apstrDataTbl(16,i) = cfRoundNumber(ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j)) * 100,1)
							apstrDataTbl(16,i) = ccur(apstrDataTbl(12,i)) / ccur(xTempTbl(1,j)) * 100
						end if
					end if
				next
			next
		case SQL_DATA_NONE
		'ŒŸõƒf[ƒ^–³‚µ
		case SQL_NG
		'ƒGƒ‰[
			call asErrorHTML(SQL_NG)
			exit function
		end select
	end if
	
	'V‹K“X”»’f
	agstrSql = "SELECT A_Œ•Ê”„ãF.Šé‹ÆCD,A_Œ•Ê”„ãF.“X•ÜCD FROM A_Œ•Ê”„ãF "
	agstrSql = agstrSql & "WHERE A_Œ•Ê”„ãF.Šé‹ÆCD = " & aglngKigyoCd & " "
	agstrSql = agstrSql & "AND A_Œ•Ê”„ãF.”„ã”NŒ < '" & apstrZenRuikeiDateF & "' "
	agstrSql = agstrSql & " GROUP BY A_Œ•Ê”„ãF.Šé‹ÆCD,A_Œ•Ê”„ãF.“X•ÜCD"
	Select case cfMkArraySearchData(agstrSql,xTemp,xTempTbl,false)
	case SQL_SUCCESS
	'ƒf[ƒ^“o˜^”z—ñ‚É“o˜^
		for i=0 to apintDataIdx
			for j=0 to ubound(xTempTbl,2)
				if cstr(apstrDataTbl(2,i)) = cstr(xTempTbl(1,j)) then
					apstrDataTbl(26,i) = 0
				end if
			next
		next
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
	case SQL_NG
	'ƒGƒ‰[
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
	'ƒ[ƒN‚É“o˜^
	for i=0 to apintDataIdx
		agstrSql = "INSERT INTO WA_”„ã•ñ‘(Šé‹ÆCD,SESSIONID,ì¬“ú,‹Æ‘ÔCD,‹Æ‘Ô–¼Ì,“X•ÜCD,“X•Ü–¼Ì,"
		agstrSql = agstrSql & "”„ã—\Z,”„ãÀÑ,—\Z”ä,‹q”,‹q’P‰¿,l¶Y«,‰ñ“]—¦,"
		agstrSql = agstrSql & "—İŒv”„ã—\Z,—İŒv”„ãÀÑ,—İŒv—\Z”ä,—İŒv•½‹Ï”„ã,—İŒv‘O”NÀÑ,—İŒv‘O”N”ä,"
		agstrSql = agstrSql & "—İŒv‹q”,—İŒv‹q’P‰¿,—İŒvl¶Y«,—İŒv‰ñ“]—¦,"
		agstrSql = agstrSql & "È”,Œ”,À˜J“­ŠÔ,Œ”—İŒv,À˜J“­ŠÔ—İŒv,V“XÌ×¸Ş) VALUES"
		agstrSql = agstrSql & "(" & aglngKigyoCd & ",'" & agstrSessionID & "','" & agstrSystemDate & "'"
		agstrSql = agstrSql & "," & apstrDataTbl(0,i) & ",'" & apstrDataTbl(1,i) & "'"
		agstrSql = agstrSql & "," & apstrDataTbl(2,i) & ",'" & apstrDataTbl(3,i) & "'"
		for j=4 to 26
			agstrSql = agstrSql & "," & apstrDataTbl(j,i)
		next
		agstrSql = agstrSql & ")"
		if cfExecSql(agstrSql) = false then 
			call asErrorHTML(SQL_NG)
			exit function
		end if
	next
	
	'‘ÎÛ“ú‚ª1“ú‚Ì‚Í—j“ú‚Ìæ“¾
'	if cstr(agstrDateF) = cstr(agstrDateT) then
'		agstrYoubi = "(" & weekdayname(weekday(agstrDateF),true) & ")"
'	end if
	
	
	'ƒŒƒ|[ƒg•\¦SQL
'	agstrSql = "SELECT ‹Æ‘ÔCD AS ‘ÎÛCD,‹Æ‘Ô–¼Ì AS ‘ÎÛ–¼Ì,“X•ÜCD,“X•Ü–¼Ì,"
'	agstrSql = agstrSql & "”„ã—\Z AS ‹àŠz‚Ì‡Œv,”„ãÀÑ AS ƒ”„ã‚Ì‡Œv,—\Z”ä,‹q” AS ‹q”‚Ì‡Œv,"
'	agstrSql = agstrSql & "‹q’P‰¿,l¶Y«,‰ñ“]—¦,"
'	agstrSql = agstrSql & "—İŒv”„ã—\Z AS —İŒv‹àŠz,—İŒv”„ãÀÑ AS —İŒvƒ”„ã,—İŒv—\Z”ä,"
'	agstrSql = agstrSql & "—İŒv•½‹Ï”„ã,—İŒv‘O”NÀÑ AS ‘O”Nƒ”„ã,—İŒv‘O”N”ä,"
'	agstrSql = agstrSql & "—İŒv‹q” AS —İŒv‹q”,—İŒv‹q’P‰¿,—İŒvl¶Y«,—İŒv‰ñ“]—¦,"
'	agstrSql = agstrSql & "È”,Œ”,À˜J“­ŠÔ,Œ”—İŒv,À˜J“­ŠÔ—İŒv "
'	agstrSql = agstrSql & "FROM WA_”„ã•ñ‘ "
'	agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " AND SESSIONID = '" & agstrSessionID & "' "
'	agstrSql = agstrSql & "AND ì¬“ú = '" & agstrSystemDate & "' "
'	agstrSql = agstrSql & "ORDER BY ‹Æ‘ÔCD,“X•ÜCD"
	
	agstrSql = "SELECT * FROM WA_”„ã•ñ‘ "
	agstrSql = agstrSql & "WHERE Šé‹ÆCD = " & aglngKigyoCd & " AND SESSIONID = '" & agstrSessionID & "' "
	agstrSql = agstrSql & "AND ì¬“ú = '" & agstrSystemDate & "' "
	agstrSql = agstrSql & "ORDER BY ‹Æ‘ÔCD,“X•ÜCD"
	
	asMakeSqlTuki = true
End function
%>
