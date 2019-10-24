<%@ Language=VBScript %>
<% option explicit%>
<%

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼@  : crw.asp
'*  ”Å”@@@@@: 002
'*  ‹@”\ŠT—v@@@:ƒvƒŒƒrƒ…[‰æ–Ê‚ğ•\¦
'*  ”õl@@@@@:
'*  XV—š—ğ@@@: 2010/04/16 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by “c’†
'*                : Rev 16.4.4 No.15_069 ŒÂlî•ñƒAƒNƒZƒXƒƒOæ“¾ ƒAƒNƒZƒXƒƒO‚Ìo—Í‚ğ’Ç‰Á by —Í‹v
'************************************************************************
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">

<script language="javascript">
<!--  
//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ğ–³Œø‰»
history.forward();
-->
</script>

<%

Dim agintError
Dim agstrSQL
Dim aglngKigyoCD
Dim agintKokyakuCD
Dim agintHoujinKojin
Dim agintBirthFY
Dim agintBirthFM
Dim agintBirthFD
Dim agstrBirthFrom
Dim agintBirthTY
Dim agintBirthTM
Dim agintBirthTD
Dim agstrBirthTo
Dim agintSeibetu
Dim agintSetai
Dim agintKinenFY
Dim agintKinenFM
Dim agintKinenFD
Dim agstrKinenFrom
Dim agintKinenTY
Dim agintKinenTM
Dim agintKinenTD
Dim agstrKinenTo
Dim agintTanjyoM
Dim agintKokyakukbn
Dim agintTantosyaCD
Dim agstrJyusyo
Dim agintTenpoCD
Dim agintSaishinY
Dim agintSaishinM
Dim agintSaishinD
Dim agstrSaishin
Dim aglngKaisu
Dim aglngKingaku
Dim aglngNinzu
Dim agintR
Dim agintF
Dim agintM
Dim agintRFM
Dim agTemp
Dim agarrtemp()
Dim agstrSyuturyokuKensu
Dim agintSort
Dim agintASort
Dim agintRaiten
Dim agintKokyakuTenpo

'20071031–í•xAdd_start
Dim apintUnit
Dim apstrSessionID
Dim apstrNowTime
Dim apintChgPage
Dim apChgKey
Dim apstrKigyoName
Dim apstrKyakusoCD
Dim apstrAreaCD
Dim apstrTiikiCD
Dim apstrSetteiCD

Dim apHyoujiMsg
Dim apstrSyuturyokujun
Dim apstrSyouKou
dim apstrPrcId
dim apTaisyoKigyo
dim apstrWhere
'20071031–í•xAdd_end
Dim agstrTenpoCd
Dim agstrKigyoKbn

call asMain

sub asMain()
'************************************************************************
'*  ŠÖ”–¼@@: Sub asMain() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒƒCƒ“ˆ—
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2002/01/21 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by ‚İ‚â‚¬
'*            : Rev 16.4.4 No.15_069 ŒÂlî•ñƒAƒNƒZƒXƒƒOæ“¾ ƒAƒNƒZƒXƒƒO‚Ìo—Í‚ğ’Ç‰Á by —Í‹v
'************************************************************************
    
    'ƒvƒŒƒrƒ…[‰Ÿ‰º
    If request("hidSakuseiNitiji") = "" Then
        'ƒf[ƒ^æ“¾ƒAƒNƒZƒXƒƒO‚Ìo—Í
        Call csWriteAccessLog("ŒÚ‹q‘ä’ ")
    End If

	'ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	if not cfSessionChk then exit sub

	call csSetPGSTATUS_H()
	apcntStatus = 20

	'ƒf[ƒ^ƒx[ƒXÚ‘±
	if not cfConnectDatabase then
		exit sub
	end if
	
'ƒvƒŒƒrƒ…[‰Ÿ‰º
if request("hidSakuseiNitiji") = "" then

	apstrNowTime = cfSetDatetime

	' ‘€ìŠÄ‹—š—ğ‚ÉŠJn‚ğ‹L˜^
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, apstrNowTime)
	end If

	aglngKigyoCD = Session("wk_ComCD") 
	agstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'“X•ÜCD
	agstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'Šé‹Æ‹æ•ª
	agintKokyakuCD = request("txtKokyakuCD")
	agintHoujinKojin = request("selHoujinKojin")
	
	if request("selFromNengo") <> "" then
		agintBirthFY = request("hidBirthYearFrom")
		agintBirthFM = request("selBirthMonthFrom")
		agintBirthFD = request("selBirthDayFrom")
		agstrBirthFrom = cstr(right("0000" & agintBirthFY,4)) & "/" & cstr(right("00" & agintBirthFM,2)) & "/" & cstr(right("00" & agintBirthFD,2))
	end if
	if request("selToNengo") <> "" then
		agintBirthTY = request("hidBirthYearTo")
		agintBirthTM = request("selBirthMonthTo")
		agintBirthTD = request("selBirthDayTo")
		agstrBirthTo = cstr(right("0000" & agintBirthTY,4)) & "/" & cstr(right("00" & agintBirthTM,2)) & "/" & cstr(right("00" & agintBirthTD,2))
	end if
	agintSeibetu = request("selSeibetu")
	agintSetai = request("selSetai")
	
	agintKinenFM = request("selKinenMonthFrom")
	agintKinenFD = request("selKinenDayFrom")
	agstrKinenFrom = cstr(right("00" & agintKinenFM,2)) & "/" & cstr(right("00" & agintKinenFD,2))
	
	agintKinenTM = request("selKinenMonthTo")
	agintKinenTD = request("selKinenDayTo")
	agstrKinenTo = cstr(right("00" & agintKinenTM,2)) & "/" & cstr(right("00" & agintKinenTD,2))
	agintTanjyoM = request("selTanjyoMonth")
	agintTantosyaCD = request("txtTantosyaCD")
	agstrJyusyo = request("txtJyusyo")
	agintTenpoCD = request("selTenpo")
	agintSaishinY = request("selSaishinYear")
	agintSaishinM = request("selSaishinMonth")
	agintSaishinD = request("selSaishinDay")
	agstrSaishin = cstr(right("0000" & agintSaishinY,4)) & "/" & cstr(right("00" & agintSaishinM,2)) & "/" & cstr(right("00" & agintSaishinD,2))
	aglngKaisu = request("txtKaisu")
	aglngKingaku = request("txtKingaku")
	aglngNinzu = request("txtNinzu")
	agintR = request("selRrank")
	agintF = request("selFrank")
	agintM = request("selMrank")
	agintRFm = request("selRFMrank")
	
	agintSort = request("rdoSort")
	agintASort = request("rdoAsort")
	agintRaiten = request("selDaisyo")
	agintKokyakuTenpo = request("selKokyakuTenpo")

'20071031–í•xAdd_start
	apintUnit = request("rdoUnit")
	apstrSessionID = session.SessionID 'ƒZƒbƒVƒ‡ƒ“ID

	apintChgPage = request("selPage")
	apstrKigyoName = Session("wk_ComName")
	if request("selKyakuso") ="" then
		apstrKyakusoCD = "NOSELECT"
	else
		apstrKyakusoCD = request("selKyakuso")
	end if
	if request("selArea") = "" then
		apstrAreaCD = "NOSELECT"
	else
		apstrAreaCD = request("selArea")
	end if 
	if request("selTiiki") = "" then
		apstrTiikiCD = "NOSELECT"
	else
		apstrTiikiCD = request("selTiiki")
	end if
	if request("selSettei") = "" then
		apstrSetteiCD = "NOSELECT"
	else
		apstrSetteiCD = request("selSettei")
	end if	

	select case agintASort
	case 0
		apstrSyouKou = "¸‡"
	case 1
		apstrSyouKou = "~‡"
	end select
	select case agintSort
	case 0
		apstrSyuturyokujun = "–¼‡"
	case 1
		apstrSyuturyokujun = "‚q‡"
	case 2
		apstrSyuturyokujun = "‚e‡"
	case 3
		apstrSyuturyokujun = "‚l‡"
	case 4
		apstrSyuturyokujun = "‘‡‡"
	end select	

'20071031–í•xAdd_end

	'SQLì¬
	if afSetSQL = false then 
		exit sub
	end if
	
	'L_ŒÚ‹qî•ñ‘€ìŠÇ—F@“o˜^
	call asInsLogKokyaku(apstrNowTime,apstrWhere) 

	if afInsWork = false then 
'		apHyoujiMsg = "ƒ[ƒNƒe[ƒuƒ‹“o˜^‚É¸”s‚µ‚Ü‚µ‚½B"
		call asHyoujiHTML
		exit sub	
	end if

	if PG_KANSHI = "ON" Then
		' ‘€ìŠÄ‹—š—ğˆÓI—¹‚ğo—Í
		call cfSrchWriteEndLog(false, apstrNowTime)
	end If

'İ’èuŠm”Fvƒ{ƒ^ƒ“‰Ÿ‰º
else
	apstrSessionID = session.SessionID 'ƒZƒbƒVƒ‡ƒ“ID
	apstrNowTime = request("hidSakuseiNitiji")
	apintChgPage = request("selPage")
	agintSort = request("rdoSort")
	agintASort = request("rdoAsort")
	apintUnit = request("rdoUnit")
end if

	call afOpenRpt()
	
end sub

function afSetSQL()
'************************************************************************
'*  ŠÖ”–¼@@: function afSetSQL() 
'*  ”Å”@@@: 002
'*  ‹@”\ŠT—v@: SQL•¶ì¬
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2002/01/21 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by ‚İ‚â‚¬
'************************************************************************
Dim apSelect
Dim xSQL
Dim xTemp
Dim xSetteiNo
Dim xIdx

'20071031–í•xAdd_start
Dim xIdxKyakuso
Dim xIdxArea
Dim xIdxTiiki
Dim xIdxSettei
Dim xKobetuSql
'20071031–í•xAdd_End

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim xlngJskTenpoCnt
Dim xarrJskTenpoTbl()

	afSetSQL = false

on error resume next
	'----------------------------------------------
	'@’ •[•\¦İ’è‚ğæ“¾
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCD, agstrTenpoCd, agstrKigyoKbn, "I_ŒÚ‹q", "Šé‹ÆCD", "“X•ÜCD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'ƒGƒ‰[
		Call csOutputLogTxt(err.number, "afSetSQL(crw.asp):’ •[•\¦İ’èæ“¾ƒGƒ‰[(" & err.Description & ")", "Error",SESSION("PROCID"))
		apHyoujiMsg = "ƒf[ƒ^ƒx[ƒXƒGƒ‰[iŠÇ—Ò‚ÉŠm”F‚µ‚Ä‚­‚¾‚³‚¢j"
		call asHyoujiHTML()
		Exit Function
	End If
	
	'ŒÂ•Êİ’è’Šo—psql@‘I‘ğ‚³‚ê‚½‚à‚Ì‚Ì‚¤‚¿‚ÅAİ’ècd‚Ìˆê”Ô¬‚³‚¢‚à‚Ì‚Æjoin
	if instr(apstrSetteiCD,"NOSELECT") = 0 Then

		xTemp = Split(apstrSetteiCD,", ")
	
		for xIdx = 0 to ubound(xTemp)
			xKobetuSql = xKobetuSql & " when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è" & xTemp(xIdx) & "=1 then " & xTemp(xIdx)    
		next 

	else '‘I‘ğ–³‚µ
		
		for xIdx = 1 to 10
			xKobetuSql = xKobetuSql & " when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è" & xIdx & "=1 then " &  xIdx    
		next 

	end if
	
	
'20071031–í•xMod_start
	apSelect = "select "
	apSelect = apSelect & "'" & apstrSessionID & "'as SESSIONID, "
	apSelect = apSelect & "'" & apstrNowTime & "'as ì¬“ú"
	apSelect = apSelect & ",I_ŒÚ‹q.Šé‹ÆCD"
	apSelect = apSelect & ",I_ŒÚ‹q.“X•ÜCD"
	apSelect = apSelect & ", " & xstrItemTenpoNM & " AS “X•Ü–¼Ì "
	apSelect = apSelect & ",'" & apstrSyuturyokujun & "'as o—Í‡,'" & apstrSyouKou & "' as ¸‡~‡ "
	apSelect = apSelect & ",I_ŒÚ‹q.ŒÚ‹qCD as ŒÚ‹q”Ô†,I_ŒÚ‹q.¶Å–¼ "
	apSelect = apSelect & ",case when I_ŒÚ‹q.–¼= '' or  I_ŒÚ‹q.–¼ is null then I_ŒÚ‹q.¶Å–¼ else I_ŒÚ‹q.–¼ end "
	apSelect = apSelect & ",CASE WHEN I_ŒÚ‹q.«•Ê = 0 THEN '’j«' when I_ŒÚ‹q.«•Ê = 1 THEN '—«' else '' END AS «•Ê "
	apSelect = apSelect & ",I_ŒÚ‹q.¶”NŒ“ú,CASE WHEN I_ŒÚ‹q.¢‘Ñå‹æ•ª = 0 THEN '' ELSE '¢‘Ñå' END AS '¢‘Ñå‹æ•ª' "
	apSelect = apSelect & ",M_‹q‘w.‹q‘w–¼Ì as ‹q‘w,I_ŒÚ‹q.“d˜b”Ô†,case when I_ŒÚ‹q.‹L”O“ú = '99/99' then '99/99' else I_ŒÚ‹q.‹L”O“ú end as ‹L”O“ú "
	apSelect = apSelect & ",I_ŒÚ‹q.—X•Ö”Ô†,I_ŒÚ‹q.ZŠ "
	apSelect = apSelect & ",I_ŒÚ‹q.‰ïĞ–¼,I_ŒÚ‹q.•”,I_ŒÚ‹q.Œ¨‘,I_ŒÚ‹q.Ò°Ù±ÄŞÚ½,M_Ğˆõ.–¼ as ’S“–Ò–¼ "
	apSelect = apSelect & ",M_“X•Ü.“X•Ü–¼Ì,I_ŒÚ‹qÀÑ.—ˆ“X“ú,I_ŒÚ‹qÀÑ.—ˆ“Xl”—İŒv "
	apSelect = apSelect & ",I_ŒÚ‹qÀÑ.R×İ¸ as ‚q,I_ŒÚ‹qÀÑ.F×İ¸ as ‚e,I_ŒÚ‹qÀÑ.M×İ¸ as ‚l,I_ŒÚ‹qÀÑ.RFM‘‡×İ¸ as ‘‡ "
	apSelect = apSelect & ",isnull(M_ŒÚ‹q•ªÍŒÂ•Êİ’è.•ªÍİ’è–¼Ì,M_ŒÚ‹q•ªÍŒÂ•Êİ’è_–{•”.•ªÍİ’è–¼Ì) as •ªÍİ’è–¼Ì "
	apSelect = apSelect & ",I_ŒÚ‹q.ÒÓ "
	apSelect = apSelect & ",M_“X•ÜZŠ.´Ø±CD as ´Ø±CD,M_“X•ÜZŠ.´Ø±–¼Ì as ´Ø±–¼Ì ,M_“X•ÜZŠ.’nˆæCD as ’nˆæCD ,M_“X•ÜZŠ.’nˆæ–¼Ì as ’nˆæ–¼Ì "
	
	apSelect = apSelect & ", " & xstrItemKigyoCD_L   & " AS Šé‹ÆCDL "
	apSelect = apSelect & ", " & xstrItemKigyoNM_L   & " AS Šé‹Æ–¼ÌL "
	apSelect = apSelect & ", " & xstrItemKigyoDisp_R & " AS Šé‹Æ•\¦R "
'20071031–í•xMod_end

	agstrSQL = apSelect & "from (select I_ŒÚ‹q.*,M_“X•Ü.“X•Ü–¼Ì from I_ŒÚ‹q left join M_“X•Ü on I_ŒÚ‹q.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD and I_ŒÚ‹q.“X•ÜCD = M_“X•Ü.“X•ÜCD) as I_ŒÚ‹q "
	agstrSQL = agstrSQL & "left join I_ŒÚ‹qÀÑ "
	agstrSQL = agstrSQL & "  on  I_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹qÀÑ.Šé‹ÆCD " 
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q.“X•ÜCD = I_ŒÚ‹qÀÑ.“X•ÜCD "
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q.ŒÚ‹qCD = I_ŒÚ‹qÀÑ.ŒÚ‹qCD "
	agstrSQL = agstrSQL & "left join M_“X•Ü "
	agstrSQL = agstrSQL & "  on  I_ŒÚ‹qÀÑ.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD "
	agstrSQL = agstrSQL & "  and I_ŒÚ‹qÀÑ.—ˆ“X“X•Ü = M_“X•Ü.“X•ÜCD " 
	agstrSQL = agstrSQL & "left join M_Ğˆõ "
	agstrSQL = agstrSQL & "  on  I_ŒÚ‹q.Šé‹ÆCD = M_Ğˆõ.Šé‹ÆCD "
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q.’S“–ÒCD = M_Ğˆõ.ĞˆõCD " 
	agstrSQL = agstrSQL & "left join M_Šé‹Æ "
	agstrSQL = agstrSQL & "  on I_ŒÚ‹q.Šé‹ÆCD = M_Šé‹Æ.Šé‹ÆCD "
	
	'‹q‘wjoin
	agstrSQL = agstrSQL & "left join "
	agstrSQL = agstrSQL & "   (select I_ŒÚ‹q.Šé‹ÆCD,I_ŒÚ‹q.“X•ÜCD,I_ŒÚ‹q.ŒÚ‹qCD,"
	agstrSQL = agstrSQL & "    min(I_ŒÚ‹q‹q‘w.‹q‘wCD) as ‹q‘wCD from I_ŒÚ‹q"
	agstrSQL = agstrSQL & "    left join I_ŒÚ‹q‹q‘w"
	agstrSQL = agstrSQL & "      on  I_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹q‹q‘w.Šé‹ÆCD "
    agstrSQL = agstrSQL & "      and I_ŒÚ‹q.“X•ÜCD = I_ŒÚ‹q‹q‘w.“X•ÜCD "
    agstrSQL = agstrSQL & "      and I_ŒÚ‹q.ŒÚ‹qCD = I_ŒÚ‹q‹q‘w.ŒÚ‹qCD "
    
    if instr(apstrKyakusoCD,"NOSELECT")	 = 0 Then '‹q‘wi‚İ—L‚è
		agstrSQL = agstrSQL & "        where I_ŒÚ‹q‹q‘w.‹q‘wCD in (" & apstrKyakusoCD & ") "
	end if
	agstrSQL = agstrSQL & "    group by I_ŒÚ‹q.Šé‹ÆCD,I_ŒÚ‹q.“X•Ücd,I_ŒÚ‹q.ŒÚ‹qCD "
	agstrSQL = agstrSQL & "    ) I_ŒÚ‹q‹q‘w "
	agstrSQL = agstrSQL & "  on  I_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹q‹q‘w.Šé‹ÆCD "
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q.“X•ÜCD = I_ŒÚ‹q‹q‘w.“X•ÜCD "
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q.ŒÚ‹qCD = I_ŒÚ‹q‹q‘w.ŒÚ‹qCD "
	agstrSQL = agstrSQL & "left join M_‹q‘w "
	agstrSQL = agstrSQL & "  on  I_ŒÚ‹q‹q‘w.Šé‹ÆCD = M_‹q‘w.Šé‹ÆCD " 
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q‹q‘w.‹q‘wCD=M_‹q‘w.‹q‘wCD "
	
	'ZŠjoin
	agstrSQL = agstrSQL & "left join "
	agstrSQL = agstrSQL & "   (SELECT M_“X•ÜZŠ.*,M_´Ø±.´Ø±–¼Ì FROM M_“X•ÜZŠ "
	agstrSQL = agstrSQL & "          left join M_´Ø± on M_“X•ÜZŠ.Šé‹ÆCD = M_´Ø±.Šé‹ÆCD "
	agstrSQL = agstrSQL & "               AND M_“X•ÜZŠ.“X•ÜCD = M_´Ø±.“X•ÜCD "
	agstrSQL = agstrSQL & "               and M_“X•ÜZŠ.´Ø±CD = M_´Ø±.´Ø±CD) M_“X•ÜZŠ "
	agstrSQL = agstrSQL & "  on  I_ŒÚ‹q.Šé‹ÆCD = M_“X•ÜZŠ.Šé‹ÆCD " 
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q.“X•ÜCD = M_“X•ÜZŠ.“X•ÜCD "
	agstrSQL = agstrSQL & "  and I_ŒÚ‹q.’nˆæCD = M_“X•ÜZŠ.’nˆæCD "

	'ŒÂ•Êİ’èjoin
	agstrSQL = agstrSQL & "left join M_ŒÚ‹q•ªÍŒÂ•Êİ’è "
	agstrSQL = agstrSQL & "  on I_ŒÚ‹qÀÑ.Šé‹ÆCD = M_ŒÚ‹q•ªÍŒÂ•Êİ’è.Šé‹ÆCD "
	agstrSQL = agstrSQL & "  and I_ŒÚ‹qÀÑ.“X•ÜCD = M_ŒÚ‹q•ªÍŒÂ•Êİ’è.“X•ÜCD "
	agstrSQL = agstrSQL & "  and M_ŒÚ‹q•ªÍŒÂ•Êİ’è.İ’è”Ô† = case " & xKobetuSql & " end "
	
	agstrSQL = agstrSQL & "left join M_ŒÚ‹q•ªÍŒÂ•Êİ’è M_ŒÚ‹q•ªÍŒÂ•Êİ’è_–{•” "
	agstrSQL = agstrSQL & "  on I_ŒÚ‹qÀÑ.Šé‹ÆCD = M_ŒÚ‹q•ªÍŒÂ•Êİ’è_–{•”.Šé‹ÆCD "
	agstrSQL = agstrSQL & "  and M_ŒÚ‹q•ªÍŒÂ•Êİ’è_–{•”.“X•ÜCD =1 "
	agstrSQL = agstrSQL & "  and M_ŒÚ‹q•ªÍŒÂ•Êİ’è_–{•”.İ’è”Ô† = case " & xKobetuSql & " end "

	agstrSQL = agstrSQL & xstrJoinSql
	
	if agintKokyakuTenpo = "0" then

		agstrSQL = agstrSQL & " inner join (select * from M_SVR’S“–“X•Ü where M_SVR’S“–“X•Ü.Û¸Ş²İŠé‹ÆCD = " & aglngKigyoCD
		agstrSQL = agstrSQL & "            and M_SVR’S“–“X•Ü.Û¸Ş²İÕ°»ŞID = '" & Session("LogonID") & "') AS M_SVR"
		agstrSQL = agstrSQL & "    ON I_ŒÚ‹q.Šé‹ÆCD = M_SVR.Šé‹ÆCD "
		agstrSQL = agstrSQL & "   AND I_ŒÚ‹q.“X•ÜCD = M_SVR.“X•ÜCD "
		
	end if
'	agstrSQL = apSelect & "from (select I_ŒÚ‹q.*,M_“X•Ü.“X•Ü–¼Ì from I_ŒÚ‹q left join M_“X•Ü on I_ŒÚ‹q.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD and I_ŒÚ‹q.“X•ÜCD = M_“X•Ü.“X•ÜCD) as I_ŒÚ‹q "
'	agstrSQL = agstrSQL & "left join ( select "
'	agstrSQL = agstrSQL & "I_ŒÚ‹qÀÑ.* ,M_ŒÚ‹q•ªÍŒÂ•Êİ’è.İ’è”Ô† as İ’è”Ô† ,M_ŒÚ‹q•ªÍŒÂ•Êİ’è.•ªÍİ’è–¼Ì as •ªÍİ’è–¼Ì from I_ŒÚ‹qÀÑ "
'	agstrSQL = agstrSQL & "left join M_ŒÚ‹q•ªÍŒÂ•Êİ’è on "
'	agstrSQL = agstrSQL & "I_ŒÚ‹qÀÑ.Šé‹ÆCD = M_ŒÚ‹q•ªÍŒÂ•Êİ’è.Šé‹ÆCD and I_ŒÚ‹qÀÑ.“X•ÜCD = M_ŒÚ‹q•ªÍŒÂ•Êİ’è.“X•ÜCD "
'	agstrSQL = agstrSQL & "WHERE M_ŒÚ‹q•ªÍŒÂ•Êİ’è.İ’è”Ô† = "
'	agstrSQL = agstrSQL & "case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è1 = 1 then 1 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è2 = 1 then 2 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è3 = 1 then 3 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è4 = 1 then 4 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è5 = 1 then 5 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è6 = 1 then 6 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è7 = 1 then 7 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è8 = 1 then 8 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è9 = 1 then 9 "
'	agstrSQL = agstrSQL & "else case when I_ŒÚ‹qÀÑ.ŒÂ•Ê•ªÍİ’è10 = 1 then 10 "
'	agstrSQL = agstrSQL & "end end end end end end end end end end ) "
'	agstrSQL = agstrSQL & "I_ŒÚ‹qÀÑ on I_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹qÀÑ.Šé‹ÆCD and I_ŒÚ‹q.“X•ÜCD = I_ŒÚ‹qÀÑ.“X•ÜCD and I_ŒÚ‹q.ŒÚ‹qCD = I_ŒÚ‹qÀÑ.ŒÚ‹qCD "
'	agstrSQL = agstrSQL & "left join M_“X•Ü on I_ŒÚ‹qÀÑ.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD and I_ŒÚ‹qÀÑ.—ˆ“X“X•Ü = M_“X•Ü.“X•ÜCD "
'	agstrSQL = agstrSQL & "left join M_Ğˆõ on I_ŒÚ‹q.Šé‹ÆCD = M_Ğˆõ.Šé‹ÆCD AND I_ŒÚ‹q.’S“–ÒCD = M_Ğˆõ.ĞˆõCD "
'20071031–í•xAdd_start
'	agstrSQL = agstrSQL & "left join M_Šé‹Æ on I_ŒÚ‹q.Šé‹ÆCD = M_Šé‹Æ.Šé‹ÆCD "
'	agstrSQL = agstrSQL & "left join (select I_ŒÚ‹q‹q‘w.* ,M_‹q‘w.‹q‘w–¼Ì from I_ŒÚ‹q‹q‘w left join M_‹q‘w on I_ŒÚ‹q‹q‘w.Šé‹ÆCD = M_‹q‘w.Šé‹ÆCD and I_ŒÚ‹q‹q‘w.‹q‘wCD = M_‹q‘w.‹q‘wCD) I_ŒÚ‹q‹q‘w "
'	agstrSQL = agstrSQL & "on I_ŒÚ‹q.Šé‹ÆCD = I_ŒÚ‹q‹q‘w.Šé‹ÆCD and I_ŒÚ‹q.“X•ÜCD = I_ŒÚ‹q‹q‘w.“X•ÜCD and I_ŒÚ‹q.ŒÚ‹qCD = I_ŒÚ‹q‹q‘w.ŒÚ‹qCD "
'	agstrSQL = agstrSQL & "left join (select M_“X•ÜZŠ.* ,M_´Ø±.´Ø±–¼Ì from M_“X•ÜZŠ left join M_´Ø± on M_“X•ÜZŠ.Šé‹ÆCD = M_´Ø±.Šé‹ÆCD and M_“X•ÜZŠ.“X•ÜCD = M_´Ø±.“X•ÜCD and M_“X•ÜZŠ.´Ø±CD = M_´Ø±.´Ø±CD) M_“X•ÜZŠ "
'	agstrSQL = agstrSQL & "on I_ŒÚ‹q.Šé‹ÆCD = M_“X•ÜZŠ.Šé‹ÆCD and I_ŒÚ‹q.“X•ÜCD = M_“X•ÜZŠ.“X•ÜCD and I_ŒÚ‹q.’nˆæCD = M_“X•ÜZŠ.’nˆæCD "

'20071031–í•xAdd_end
	apstrWhere = apstrWhere & " where 1 = 1"

	if agintKokyakuCD <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.ŒÚ‹qCD = " & agintKokyakuCD
	end if
	if cstr(agintHoujinKojin) <> "NOSELECT" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.–@lŒÂl‹æ•ª = " & agintHoujinKojin
	end if
	if IsDate(agstrBirthFrom) = true and request("txtBirthYearFrom") <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.¶”NŒ“ú >= '" & agstrBirthfrom & "'"
		apstrWhere = apstrWhere & " and I_ŒÚ‹q.¶”NŒ“ú <> '9999/99/99' "
	end if
	if IsDate(agstrBirthTo) = true and request("txtBirthYearTo") <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.¶”NŒ“ú <= '" & agstrBirthTo & "'"
	end if
	if agintSeibetu <> "NOSELECT" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.«•Ê = " & agintSeibetu
	end if
	if agintSetai <> 0 then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.¢‘Ñå‹æ•ª = " & agintSetai
	end if

	'‹L”O“ú
	if agstrKinenFrom <> "00/00" and agstrKinenTo <> "00/00" Then
		if agstrKinenFrom > agstrKinenTo Then

		apstrWhere = apstrWhere & " AND (I_ŒÚ‹q.‹L”O“ú between '" & agstrKinenFrom & "' and '12/31'"
		'agstrSQL = agstrSQL & " OR I_ŒÚ‹q.Šé‹ÆCD = " & aglngKigyoCD
		apstrWhere = apstrWhere & "   or I_ŒÚ‹q.‹L”O“ú between '01/01' and '" & agstrKinenTo & "')"

		else 
		
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.‹L”O“ú between '" & agstrKinenFrom & "' and '" & agstrKinenTo & "'"
		'agstrSQL = agstrSQL & " AND I_ŒÚ‹q.‹L”O“ú <= '" & agstrKinenTo & "'"

		end if
	else
		if agstrKinenFrom <> "00/00" then
			apstrWhere = apstrWhere & " AND I_ŒÚ‹q.‹L”O“ú between '" & agstrKinenFrom & "' and '12/31'"
			'agstrSQL = agstrSQL & " AND I_ŒÚ‹q.‹L”O“ú >= '" & agstrKinenFrom & "'"
		end if
		if agstrKinenTo <> "00/00" then
			apstrWhere = apstrWhere & " AND I_ŒÚ‹q.‹L”O“ú <= '" & agstrKinenTo & "'"
			
		end if
	end if

	if agintTanjyoM <> 0 then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.¶”NŒ“ú LIKE '%/" & right("00" & agintTanJyoM,2) & "/%'"
	end if
	if agintTantosyaCD <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.’S“–ÒCD = " & agintTantosyaCD
	end if
	if agintKokyakuTenpo <> "0" then
'		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.“X•ÜCD = " & agintKokyakuTenpo
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.Šé‹ÆCD = " & Clng(left(trim(agintKokyakuTenpo),8))
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.“X•ÜCD = " & clng(right(trim(agintKokyakuTenpo),4))
	else
		
	end if
	if agstrJyusyo <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q.ZŠ LIKE '%" & agstrJyusyo & "%'"
	end if
	if agintTenpoCD <> "0" then
'		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.—ˆ“X“X•Ü = " & agintTenpoCD
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.Šé‹ÆCD = " & Clng(left(trim(agintTenpoCD),8))
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.—ˆ“X“X•Ü = " & clng(right(trim(agintTenpoCD),4))
	end if
	
	if IsDate(agstrSaishin) = true then
		if agintRaiten = 0 then
			apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.—ˆ“X“ú < '" & agstrSaishin & "'"
		else
			apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.—ˆ“X“ú >= '" & agstrSaishin & "'"
		end if
	end if
	
	if aglngKaisu <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.‰ñ” >= " & aglngKaisu
	end if
	if aglngKingaku <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.‹àŠz >= " & aglngKingaku
	end if
	if aglngNinzu <> "" then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.—ˆ“XÅ‘ål” >= " & aglngNinzu
	end if
	if agintR <> 0 then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.R×İ¸ >= " & agintR
	end if
	if agintF <> 0 then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.F×İ¸ >= " & agintF
	end if
	if agintM <> 0 then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.M×İ¸ >= " & agintM
	end if
	if agintRFm <> 0 then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹qÀÑ.RFM‘‡×İ¸ >= " & agintRFM
	end if

'20071031–í•xAdd_start
	'if aglngKigyoCD <> 0 Then
	'	agstrSQL = agstrSQL & " AND I_ŒÚ‹q.Šé‹ÆCD = " & aglngKigyoCD
	'end if

	'‹q‘wğŒ
	if instr(apstrKyakusoCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND I_ŒÚ‹q‹q‘w.‹q‘wCD in (" & apstrKyakusoCD & ") "
	end if
	'if apstrKyakusoCD(0) <> "0" Then
	'		agstrSQL = agstrSQL & " AND I_ŒÚ‹q‹q‘w.‹q‘wCD = " & apstrKyakusoCD(0)
	'end if
	'if Ubound(apstrKyakusoCD) > "0" Then
	'	for xIdxKyakuso = 1 to Ubound(apstrKyakusoCD)
	'		if apstrKyakusoCD(xIdxKyakuso) <> "0" Then
	'			agstrSQL = agstrSQL & " OR I_ŒÚ‹q‹q‘w.‹q‘wCD = " & apstrKyakusoCD(xIdxKyakuso)
	'		end if
	'	next
	'end if

	'ƒGƒŠƒAğŒ
	if instr(apstrAreaCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND M_“X•ÜZŠ.´Ø±CD in (" & apstrAreaCD & ") "
	end if
'	if Ubound(apstrAreaCD) > "0" Then
'		for xIdxArea = 1 to Ubound(apstrAreaCD)
'			if apstrAreaCD(xIdxArea) <> "0" Then
'				agstrSQL = agstrSQL & " OR M_“X•ÜZŠ.´Ø±CD = " & apstrAreaCD(xIdxArea)
'			end if
'		next
'	end if

	'’nˆæğŒ
	if instr(apstrTiikiCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND M_“X•ÜZŠ.’nˆæCD in (" & apstrTiikiCD & ") "
	end if
'	if apstrTiikiCD(0) <> "0" Then
'		agstrSQL = agstrSQL & " AND M_“X•ÜZŠ.’nˆæCD = " & apstrTiikiCD(0)
'	end if
'	if Ubound(apstrTiikiCD) > "0" Then
'		for xIdxTiiki = 1 to Ubound(apstrTiikiCD)
'			if apstrTiikiCD(xIdxTiiki) <> "0" Then
'				agstrSQL = agstrSQL & " OR M_“X•ÜZŠ.’nˆæCD = " & apstrTiikiCD(xIdxTiiki)
'			end if
'		next
'	end if

	'İ’èğŒ
	if instr(apstrSetteiCD,"NOSELECT") = 0 Then
		apstrWhere = apstrWhere & " AND case when M_ŒÚ‹q•ªÍŒÂ•Êİ’è.İ’è”Ô† is not null "
		apstrWhere = apstrWhere & "          then M_ŒÚ‹q•ªÍŒÂ•Êİ’è.İ’è”Ô† "
		apstrWhere = apstrWhere & "			 else M_ŒÚ‹q•ªÍŒÂ•Êİ’è_–{•”.İ’è”Ô† end"
		apstrWhere = apstrWhere & "     in (" & apstrSetteiCD & ") "
	end if
	
	agstrSQL = agstrSQL & apstrWhere
	'if apstrSetteiCD(0) <> "0" and apstrSetteiCD(0) <> "NOSELECT" Then
	'	agstrSQL = agstrSQL & " AND İ’è”Ô† = " & apstrSetteiCD(0)
	'else
	'	for xIdxSettei = 1 to Ubound(apstrSetteiCD)
	'		if apstrSetteiCD(xIdxSettei) <> "0" Then
	'			agstrSQL = agstrSQL & " AND İ’è”Ô† = " & apstrSetteiCD(xIdxSettei)
	'			exit for
	'		end if
	'	next
	'end if


'	select case apintUnit
'	case 0
'		agstrSQL = agstrSQL & " order by “X•ÜCD "
'	case 1
'		agstrSQL = agstrSQL & " order by “X•ÜCD ,´Ø±CD "
'	case 2
'		agstrSQL = agstrSQL & " order by “X•ÜCD ,´Ø±CD ,’nˆæCD "
'	end select
'20071031–í•xAdd_end

'	select case agintSort
'	case 0
'		agstrSQL = agstrSQL & " , ¶Å–¼ "
'	case 1
'		agstrSQL = agstrSQL & " , R×İ¸ "
'	case 2
'		agstrSQL = agstrSQL & " , F×İ¸ "
'	case 3
'		agstrSQL = agstrSQL & " , M×İ¸ "
'	case 4
'		agstrSQL = agstrSQL & " , RFM‘‡×İ¸ "
'	end select
	
'	select case agintASort
'	case 0
'		agstrSQL = agstrSQL & " asc"
'	case 1
'		agstrSQL = agstrSQL & " desc"
'	end select
	

	
	'–³‘Ê‚Èˆ×Aíœ yamamura--s
	'select case cfMkArraySearchData(agstrSQL,agTemp,agarrtemp,True)	
	'case SQL_NG
	'	exit function
	'case SQL_DATA_NONE	
'		exit function
	'end select
	'–³‘Ê‚Èˆ×Aíœ yamamura--e
	afSetSQL = true
	
end function

function afInsWork()
'************************************************************************
'*  ŠÖ”–¼@@: function afInsWork() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒ[ƒN‘}“ü
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: True:¬Œ÷,False:¸”s
'*  ”õl@@@:
'*  XV—š—ğ@: 2007/10/31 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by –í•x
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xFCKigyoCd	'FCŠé‹ÆCD
	Dim xCnt        'ˆ—Œ”

On error Resume Next

'objConn.BeginTrans
	afInsWork = false
	xSql = "INSERT INTO SVI_ŒÚ‹q‘ä’  ([SESSIONID],[ì¬“ú],[Šé‹ÆCD],[“X•ÜCD],[“X•Ü–¼Ì],[o—Í‡],[¸‡~‡],[ŒÚ‹q”Ô†],"
	xSql = xSql & "[¶Å–¼],[–¼],[«•Ê],[¶”NŒ“ú],[¢‘Ñå‹æ•ª],"
	xSql = xSql & "[‹q‘w],[“d˜b”Ô†],[‹L”O“ú],[—X•Ö”Ô†],[ZŠ],[‰ïĞ–¼],"
	xSql = xSql & "[•”],[Œ¨‘],[Ò°Ù±ÄŞÚ½],[’S“–Ò],[ÅV—ˆ“X“X•Ü],"
	xSql = xSql & "[ÅV—ˆ“X“ú],[l”—İŒv],[‚q],[‚e],[‚l],"
	xSql = xSql & "[‘‡],[ŒÂ•Êİ’è],[”õl],[´Ø±CD],[´Ø±–¼Ì],"
	xSql = xSql & "[’nˆæCD],[’nˆæ–¼Ì], "
	xSql = xSql & "[Šé‹ÆCDL],[Šé‹Æ–¼ÌL],[Šé‹Æ–¼ÌR]) "

	
	xSql = xSql & agstrSQL
'	xCnt=0 '‰Šú‰»
	'SqlÀs
	objConn.execute xSql,xCnt

	'ƒGƒ‰[
	if ERR.NUMBER = 0 then
		if xCnt = 0 then
			apHyoujiMsg = "ŠY“–ƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½"
			exit function
		end if
	else
		'´×°Û¸Ş
'		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "ySQLz" & xSql, "Error", SESSION("PROCID"))
		'ƒf[ƒ^ƒx[ƒXÚ‘±‰ğœ
'		call cfCloseDatabase
		apHyoujiMsg = "ˆ—‚ªƒ^ƒCƒ€ƒAƒEƒg‚É‚È‚è‚Ü‚µ‚½ŠÔ‚ğ‚¨‚¢‚ÄÄ“xÀs‚µ‚Ä‚­‚¾‚³‚¢"
'		call asHyoujiHTML()
		exit function
	end if
	
	'ºĞ¯Ä
'	objConn.CommitTrans	

	afInsWork = True

end function

sub afOpenRpt()
'************************************************************************
'*  ŠÖ”–¼@@: function afOpenRpt() 
'*  ”Å”@@@: 002
'*  ‹@”\ŠT—v@: ƒŒƒ|[ƒg•\¦
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2002/01/21 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by ‚İ‚â‚¬
'*          @: Rev 16.4.4 No.15_069 ŒÂlî•ñƒAƒNƒZƒXƒƒOæ“¾ ƒAƒNƒZƒXƒƒO‚Ìo—Í‚ğ’Ç‰Á by —Í‹v
'************************************************************************
Dim xSql
Dim xobjSvf					'’ •[ƒGƒ“ƒWƒ“
	
	select case apintChgPage
	case 0
		apChgKey = "“X•ÜCD"
	case 1
		apChgKey = "´Ø±CD"
	case 2
		apChgKey = "’nˆæCD"
	end select

	on error resume next

	'ƒ[ƒN’Šo‚r‚p‚k
	xSql = "SELECT *"
	select case apintChgPage
	case 0
		xSql = xSql & ", RIGHT('0000000' + CONVERT(VARCHAR,Šé‹ÆCD),8)+RIGHT('000' + CONVERT(VARCHAR,“X•ÜCD),4) AS ‰üƒy[ƒWƒL["
	case 1
		xSql = xSql & ", ´Ø±CD AS ‰üƒy[ƒWƒL["
	case 2
		xSql = xSql & ", ’nˆæCD AS ‰üƒy[ƒWƒL["
	end select
	xSql = xSql & " FROM SVI_ŒÚ‹q‘ä’  "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND ì¬“ú = '" & apstrNowTime & "'"
	
	dim xSort
	select case agintASort
	case 0
		xSort = " asc "
	case 1
		xSort = " desc "
	end select
	
	
	select case apintUnit
	case 0
		xSql = xSql & " order by “X•ÜCD "
	case 1
		xSql = xSql & " order by “X•ÜCD,´Ø±CD "
	case 2
		xSql = xSql & " order by “X•ÜCD,´Ø±CD,’nˆæCD"
	end select

	select case agintSort
	case 0
		xSql = xSql & " , ¶Å–¼" & xSort
	case 1
		xSql = xSql & " , ‚q " & xSort
	case 2
		xSql = xSql & " , ‚e " & xSort
	case 3
		xSql = xSql & " , ‚l " & xSort
	case 4
		xSql = xSql & " , ‘‡" & xSort
	end select
	
		objRS.Open xSql,objConn
		if err<>0 then
			call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "ySQLz" & xSql, "Error",SESSION("PROCID"))
			apHyoujiMsg = "ˆ—‚ªƒ^ƒCƒ€ƒAƒEƒg‚É‚È‚è‚Ü‚µ‚½ŠÔ‚ğ‚¨‚¢‚ÄÄ“xÀs‚µ‚Ä‚­‚¾‚³‚¢"
			call asHyoujiHTML()
			call cfCloseDatabase  
			exit sub
		end if	
		if objRS.eof or objRS.bof then
			objRs.close			  'ŠY“–ƒf[ƒ^–³‚µ
			apHyoujiMsg = "ŒŸõƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½"
			call asHyoujiHTML()
			call cfCloseDatabase  
			exit sub
		end if
	
	call csSetPGSTATUS_Bar(10)

	
	Set xobjSvf = New SvfAccessor
	
	'ƒŒƒCƒAƒEƒgƒtƒ@ƒCƒ‹–¼
	xobjSvf.pLayoutFileName = "gir250.xml"
	xobjSvf.AddItemAssign "‰ü•Å‹æ•ª", apintChgPage

	'ƒf[ƒ^’ŠoSQL
	xobjSvf.pSql = xSql
	'o—ÍŒ`®(ƒy[ƒW,“ú•t,ŠÔ)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'’ •[o—Íˆ—Às
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'ƒIƒuƒWƒFƒNƒg‚Ì”jŠü
	Set xobjSvf = Nothing
	
	'‘€ìŠÄ‹—š—ğ(ŒŸõI—¹)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'’ •[•\¦HTML‚Ì¶¬
	If bRunSuccess Then
		Call SendActiveXHTML_PDF_gir253(True,"frmKakunin.submit();")
        'ƒvƒŒƒrƒ…[‰Ÿ‰º
        If request("hidSakuseiNitiji") = "" Then
            'ƒf[ƒ^æ“¾¬Œ÷ƒAƒNƒZƒXƒƒO‚Ìo—Í
            Call csWriteAccessLogSuccessCount("ŒÚ‹q‘ä’ ", objRS.RecordCount)
        End If
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

'    'šššš‚±‚±‚Ü‚Åššššš

	'DBÚ‘±‰ğœ
	call cfCloseDatabase

end sub


Sub asInsLogKokyaku(vSysTime,vSyori) 
'************************************************************************
'*  ŠÖ”–¼      : asInsLogKokyaku()
'*  ”Å”        : 001
'*  ‹@”\ŠT—v    : L_ŒÚ‹qî•ñ‘€ìŠÇ—F“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : –³‚µ
'*  ”õl        :
'*  XV—š—ğ@@: 2008/02/19 Rev 7.11.30 V‹Kì¬ by ‘å’ë
'************************************************************************
Dim xSql
dim xShori
dim xCnt

on error resume next

	xShori = replace(replace(replace(vSyori,"'","$"),", ",","),"  "," ")
	xShori = leftb(xShori,2000)

	xSql = "INSERT INTO L_ŒÚ‹qî•ñ‘€ìŠÇ—F"
	xSql = xSql & " (SESSIONID,‘€ì“ú,ÊßÀ°İID,ProgramID,Šé‹ÆCD,Õ°»ŞID,‘€ì“à—e,ˆ—“à—e,ÊßÀ°İ–¼Ì,ÀŞ³İÛ°ÄŞÌ§²Ù–¼) "
	xSql = xSql & " VALUES ("
	xSql = xSql & "'" & session.SessionID & "'"
	xSql = xSql & ",'" & vSysTime & "'"
	xSql = xSql & ",0"
	xSql = xSql & ",'" & Session("PROCID") & "'"
	xSql = xSql & "," & Session("ComCD") 
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'ŒÚ‹q‘ä’ •\¦'"
	xSql = xSql & ",'" & xShori & "'"
	xSql = xSql & ",''"
	xSql = xSql & ",'')"

	objConn.execute xSql,xCnt
	
	if ERR.NUMBER<>0 then
		call csOutputLogTxt(err.number, "asInsLogKokyaku(crw.asp):" & err.Description & "ySQLz" & xSql , "Error", Session("PROCID"))
		on error goto 0
		exit sub
	end if
	
end sub

'***********************************************
' ActiveX Viewer ƒRƒ“ƒgƒ[ƒ‹—p‚ÌƒR[ƒh‚ğHTML‚É‘—‚è‚Ü‚·B(‹¤’ÊASPg—p”Å)SVF‘Î‰
'***********************************************
Sub SendActiveXHTML_PDF_gir253(apSubwin,apProc)
	Dim s

	call csSetCookie	'ƒNƒbƒL[ì¬ŠÖ”‚ÌŒÄ‚Ño‚µ
	call csGetCookie	'ƒNƒbƒL[æ“¾ŠÖ”‚ÌŒÄ‚Ño‚µ
	call csMakeConfigActiveX(apProc)	'’ •[İ’è‰æ–Ê‚Ìì¬
	
	s = s + "<body>"
	'ì¬“ú‚ğƒZƒbƒg
	s = s + "<form name = frmKakunin target = _self action = crw.asp method = post>"
	s = s + "<input type = hidden name = hidSakuseiNitiji value = '" & apstrNowTime & "'>"	
	s = s + "<input type = hidden name = selPage value = '" & apintChgPage & "'>"       	
	s = s + "</form>"		

	if apSubwin then
		s = s + "<input type=button value='•Â‚¶‚é' style='WIDTH: 90px' onclick='parent.close()' id=button1 name=button1>"
	end if
	if apProc <> "" then
		s = s + "<div id=ss align=right>"
		s = s + "<span id=divconf align=right>"
		s = s + "<a href='javascript:makeConfig();initSyori();'>İ@’è</a></span></div>"
	end if
	s = s + "<OBJECT ID='arv' WIDTH=100% HEIGHT=95%"
	s = s + " CLASSID='CLSID:CA8A9780-280D-11CF-A24D-444553540000'"
	s = s + "data=""" + "/temprdf/" + fname + Chr(34) + Chr(13) & Chr(10)
	s = s + "</OBJECT>"
	s = s + "</DIV>"
	s = s + "<P>" + Chr(13) & Chr(10)

	s = s + "<SCRIPT LANGUAGE='VBScript'>" + Chr(13) & Chr(10)
	s = s + "<!--" + Chr(13) & Chr(10)
	s = s + "Sub window_onLoad()" + Chr(13) & Chr(10)
	s = s + "arv.Printer.RenderMode = 1" + Chr(13) & Chr(10)
	s = s + "End Sub" + Chr(13) & Chr(10)
	s = s + "-->" + Chr(13) & Chr(10)
	s = s + "</SCRIPT>" + Chr(13) & Chr(10) + Chr(13) & Chr(10)

	Call Response.Write(s)


End Sub

Sub asHyoujiHTML()
'************************************************************************
'*  ŠÖ”–¼@@: Sub asDataNone_HTML() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ŒŸõƒf[ƒ^–³‚µ‚ÌHTML•¶ì¬
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2002/01/21 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by ‚İ‚â‚¬
'************************************************************************
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()


	'HTMLì¬
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
	<strong><font color="red"><%=apHyoujiMsg%></font></strong>
	<p>
	<form target="RptFrame" id=form1 name=form1>
	<input type="button" value="•Â‚¶‚é" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD>
	</TR>
	</TABLE>
	</body>
	</html>
	<%
end sub
%>

<script language="javascript">
function asCloseWin()
    {
        top.window.close();
    }
</script>
