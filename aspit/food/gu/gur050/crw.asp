<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼@  : crw.asp
'*  ‹@”\ŠT—v@@@: –¾×‰æ–Ê‚ğ•\¦
'*  ”õl@@@@@:
'*  XV—š—ğ@@@: 2004/04/15 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yamamura
'*  @@@@@@@: 2009/10/15 Rev 9.10.15 ‹àŠz•\¦‹æ•ª‚ÌØ‘Ö‹@”\’Ç‰Á by —é–Ø
'*  @@@@@@@: 2010/04/23 Rev 10.4.23 SVF’ •[‰»‘Î‰ by ”ó–ì
'*  @@@@@@@: 2010/07/01 Rev 10.7.1 ÀsŒ‹‰Ê‚ªlongŒ^ˆÈã‚Ì”’l‚Ìê‡‚ÉƒGƒ‰[‚É‚È‚éƒoƒOC³ by yamamura
'*  @@@@@@@: 2011/09/16 Rev 11.9.16 ‹àŠz”ñ•\¦A’ •[ƒ^ƒCƒgƒ‹‘I‘ğ’Ç‰Á‘Î‰ by y.ikematsu
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Selling_StyleSheet %>">

<script language="javascript">
<!--
//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ğ–³Œø‰»
history.forward();

    
//-->
</script>
<%

Dim xSQL

Dim aglngKigyoCd				'd“üæƒR[ƒh
Dim aglngEigyoCd				'‰c‹ÆŠƒR[ƒh
Dim agstrSessionID				'ƒZƒbƒVƒ‡ƒ“ID
Dim apstrSysDate				'¼½ÃÑ“ú•t

call main

Sub Main()
'************************************************************************
'*  ŠÖ”–¼@@: Sub asMain() 
'*  ‹@”\ŠT—v@: ƒƒCƒ“ˆ—
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2004/04/15 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yamamura 
'************************************************************************

	'ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	if not cfSessionChk then exit sub

	'ƒf[ƒ^ƒx[ƒXÚ‘±
	if not(cfConnectDatabase) then
		call asDataNoneHTML(99)
		exit sub
	end if
	
	'’ •[•\¦
	call afOpenRpt
	
    'ƒf[ƒ^ƒx[ƒXÚ‘±‰ğœ
	call cfCloseDatabase

end sub


function afOpenRpt()
'************************************************************************
'*  ŠÖ”–¼@@: function afOpenRpt() 
'*  ‹@”\ŠT—v@: ƒŒƒ|[ƒg•\¦
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2004/04/15 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yamamura
'*  @@@@@: 2009/10/15 Ver 002 ‹àŠz•\¦‹æ•ª‚ÌØ‘Ö‹@”\’Ç‰Á by —é–Ø
'*  @@@@@: 2010/04/23 Ver 003 SVF’ •[‰»‘Î‰ by ”ó–ì
'*  @@@@@: 2011/09/16 Rev 11.9.16 ‹àŠz”ñ•\¦A’ •[ƒ^ƒCƒgƒ‹‘I‘ğ’Ç‰Á‘Î‰ by y.ikematsu
'************************************************************************
Dim xSelKigyo		'‘I‘ğŠé‹Æƒf[ƒ^
Dim xDateF			'”„ã“úFROM
Dim xDateT			'”„ã“úTO
Dim xDateFT			'”„ã“úFROM-TO
Dim xrdoDisp		'•\¦‹æ•ª
Dim xDispMoneyKbn	'‹àŠz•\¦‹æ•ª
Dim xselMeisai		'o—Í’PˆÊ
Dim xKurikosi		'ŒJ‰zc‚•\¦
Dim xEigyoSel		'‰c‹ÆŠ‘I‘ğ
Dim xListTitle		'’ •[ƒ^ƒCƒgƒ‹(”„Š|Œ³’ or¿‹‘)  --- add Rev 11.9.16

Dim xSql			'SQL
Dim xCnt			'Œ”

Dim xTemp
Dim xTmpTable()
Dim xTmpShime()
Dim xZandaka()
Dim xShiharai()
Dim xIdx
Dim xResult
Dim xobjSvf			'’ •[ƒGƒ“ƒWƒ“

On error Resume Next

'™™™@Satus•\¦@™™™™
	apcntStatus=20
	call csSetPGSTATUS_H()
'™™™@Satus•\¦@™™™™

	'ƒVƒXƒeƒ€“ú•tæ“¾(yyyy/mm/dd)
	apstrSysDate = cfSetDatetime()
	
	'‘€ìŠÄ‹—š—ğ(ŒŸõŠJn)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if

'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
	
	agstrSessionID	= Session.SessionID			'¾¯¼®İID
	aglngKigyoCd	= Session("WK_ComCD")		'd“üæCD(ó’Šé‹Æ)
	aglngEigyoCd	= Request("selEigyo")		'‰c‹ÆŠCD

	'–¾×ƒZƒbƒg
	xSelKigyo = Request("selKigyo")
	xDateF    = Request("TaishoFrom_Year") & "/" & right("00" & Request("TaishoFrom_Month"),2) & "/" & right("00" & Request("TaishoFrom_Day"),2)
	xDateT    = Request("TaishoTo_Year") & "/" & right("00" & Request("TaishoTo_Month"),2) & "/" & right("00" & Request("TaishoTo_Day"),2)

	xDateFT   = Request("TaishoFrom_Year") & "”N" & right("00" & Request("TaishoFrom_Month"),2) & "Œ" & right("00" & Request("TaishoFrom_Day"),2) & "“ú ` " & _
                Request("TaishoTo_Year")   & "”N" & right("00" & Request("TaishoTo_Month"),2)   & "Œ" & right("00" & Request("TaishoTo_Day"),2)   & "“ú"
	
	xrdoDisp      = CStr(Request("rdoDisp"))			'•\¦‹æ•ª
	xDispMoneyKbn = CStr(Request("rdoDispMoneyKbn"))	'‹àŠz•\¦‹æ•ª
	xselMeisai	  = CStr(Request("selMeisai"))			'o—Í’PˆÊ
	If Request("rdoDisp") = "0" And aglngEigyoCd = "NOSELECT" Then 
		xKurikosi = 1
	Else
		xKurikosi = 0
	End If
	If aglngEigyoCd = "NOSELECT" Then 
		xEigyoSel = 0
	Else
		xEigyoSel = 1
	End If
' --- add sta Rev 11.9.16 ---
	xListTitle = CStr(Request("rdoListTitle"))			'’ •[ƒ^ƒCƒgƒ‹(0:”„Š|Œ³’ /1:¿‹‘)
' --- add end Rev 11.9.16 ---

'*********************************** add-start Ver002 By —é–Ø
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM SVU_”„Š|Œ³’ "
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND ì¬“ú  = '" & apstrSysDate & "'"
	If cfExecSql(xSql) = False Then
		Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "ySQLz" & xSql, "Error",Session("PROCID"))
		Call asDataNoneHTML(99)
		Exit Function
	End If
'*********************************** add-end   Ver002 By —é–Ø

	'™ ”„ã“`•[ŠY“–ƒf[ƒ^‘¶İƒ`ƒFƒbƒN
	xSql = ""
	xSql = xSql & "INSERT INTO SVU_”„Š|Œ³’ "
	xSql = xSql & "     ( d“üæCD"
	xSql = xSql & "     , d“üæ–¼"
	xSql = xSql & "     , SESSIONID"
	xSql = xSql & "     , ì¬“ú"
	xSql = xSql & "     , Šé‹ÆCD"
	xSql = xSql & "     , Šé‹Æ–¼"
	xSql = xSql & "     , ‰È–ÚCD"
	xSql = xSql & "     , ‰È–Ú–¼"
	xSql = xSql & "     , “X•ÜCD"
	xSql = xSql & "     , “X•Ü–¼"
	xSql = xSql & "     , ”„Š|“ú"
	xSql = xSql & "     , ”„ã“ú"
	xSql = xSql & "     , d“ü‹æ•ª"
	xSql = xSql & "     , “`•[”Ô†"
	xSql = xSql & "     , “`•[‹æ•ª"
	xSql = xSql & "     , s”Ô†"
	xSql = xSql & "     , ¤•i”Ô†"
	xSql = xSql & "     , ¤•i–¼"
	xSql = xSql & "     , ”ƒŠ|’P‰¿"
	xSql = xSql & "     , ”ƒŠ|”—Ê"
	xSql = xSql & "     , d“ü‹àŠz"
	xSql = xSql & "     , Á”ïÅŠz"
	xSql = xSql & "     , x•¥‹àŠz"
	xSql = xSql & "     , c‚‹àŠz"
	xSql = xSql & "     , ”„ã‹àŠz"
	xSql = xSql & "     , ”„Š|’P‰¿"
	xSql = xSql & "     , ”„Š|”—Ê"
	xSql = xSql & "     , ”ƒŠ|–¾×‹àŠz"
	xSql = xSql & "     , ”„Š|–¾×‹àŠz"
	xSql = xSql & "     , •\¦‹æ•ª"
	xSql = xSql & "     , ‹àŠz•\¦‹æ•ª"
	xSql = xSql & "     , ŒJ‰zc‚•\¦"
	xSql = xSql & "     , o—Í’PˆÊ"
	xSql = xSql & "     , ‰c‹ÆŠ‘I‘ğ"
' --- upd sta Rev 11.9.16 ---
	'xSql = xSql & "     , ‘ÎÛŠúŠÔ)"
	xSql = xSql & "     , ‘ÎÛŠúŠÔ"
	xSql = xSql & "     , “X•Üd“ü’P‰¿İ’è‹æ•ª)"
' --- upd end Rev 11.9.16 ---
	
	If Request("selMeisai")<>"1" Then
		'–¾×•\¦–³‚µ
		xSql = xSql & "SELECT WK_”„Š|.d“üæCD"
		xSql = xSql & "     , d“üæ—ªÌ"
		xSql = xSql & "     , '" & agstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , WK_”„Š|.Šé‹ÆCD"
		xSql = xSql & "     , Šé‹Æ—ªÌ"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , WK_”„Š|.“X•ÜCD"
		xSql = xSql & "     , “X•Ü–¼Ì"
		xSql = xSql & "     , IsNull(¸Zd“ü“ú,”„ã“ú)"
		xSql = xSql & "     , CASE WHEN ¸Zd“ü“ú Is Null THEN '9999/99/99' ELSE IsNull(”„ã“ú,'9999/99/99') END"
		xSql = xSql & "     , d“ü‹æ•ª"
		xSql = xSql & "     , Šé‹Æ“`•[”Ô†"
		xSql = xSql & "     , CASE WHEN “`•[‹æ•ª=2 THEN '’[”' WHEN “`•[‹æ•ª=1 THEN '•Ô•i' ELSE '' END"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , “`•[‡Œv‹àŠz"
		xSql = xSql & "     , “`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & "     , x•¥‹àŠz"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ”„ã‹àŠz"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , '" & xrdoDisp & "'"
		xSql = xSql & "     , '" & xDispMoneyKbn & "'"
		xSql = xSql & "     , '" & xKurikosi & "'"
		xSql = xSql & "     , '" & xselMeisai & "'"
		xSql = xSql & "     , '" & xEigyoSel & "'"
		xSql = xSql & "     , '" & xDateFT & "'"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "     , WK_”„Š|.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
		xSql = xSql & "  FROM (SELECT S_d“ü“`•[HF.Šé‹ÆCD"
		xSql = xSql & "             , S_d“ü“`•[HF.d“üæCD"
		xSql = xSql & "             , IsNull(S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD,S_d“ü“`•[HF.d“üæ‰c‹ÆŠCD) AS d“üæ‰c‹ÆŠCD"
		xSql = xSql & "             , S_d“ü“`•[HF.“X•ÜCD"
		xSql = xSql & "             , ¸Zd“ü“ú"
		xSql = xSql & "             , ”„ã“ú"
		xSql = xSql & "             , S_d“ü“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "             , S_d“ü“`•[HF.“`•[‹æ•ª"
		xSql = xSql & "             , S_d“ü“`•[HF.x•¥‹æ•ª"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -S_d“ü“`•[HF.“`•[‡Œv‹àŠz ELSE S_d“ü“`•[HF.“`•[‡Œv‹àŠz END “`•[‡Œv‹àŠz"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz ELSE S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz END “`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_”„ã“`•[HF.“`•[‡Œv‹àŠz,0) ELSE IsNull(S_”„ã“`•[HF.“`•[‡Œv‹àŠz,0) END ”„ã‹àŠz"
		xSql = xSql & "             , 0 x•¥‹àŠz"
		xSql = xSql & "             , 0 d“ü‹æ•ª"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "				, M_Šé‹Æd“üæ.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
		xSql = xSql & "          FROM S_d“ü“`•[HF"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_Šé‹Æd“üæ" 
		xSql = xSql & "            ON S_d“ü“`•[HF.Šé‹ÆCD = M_Šé‹Æd“üæ.Šé‹ÆCD"
		xSql = xSql & "           AND S_d“ü“`•[HF.d“üæCD = M_Šé‹Æd“üæ.d“üæCD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_”„ã“`•[HF"
		xSql = xSql & "            ON S_d“ü“`•[HF.Šé‹ÆCD = S_”„ã“`•[HF.Šé‹ÆCD"
		xSql = xSql & "           AND S_d“ü“`•[HF.Šé‹Æ“`•[”Ô† = S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "           AND (CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_d“ü“`•[HF.¸Zd“ü“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_d“ü“`•[HF.¸Zd“ü“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_d“ü“`•[HF.¸Zd“ü“ú),111),7)"
		xSql = xSql & "                 END ="
		xSql = xSql & "                CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_”„ã“`•[HF.”„ã“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_”„ã“`•[HF.”„ã“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_”„ã“`•[HF.”„ã“ú),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "         WHERE S_d“ü“`•[HF.d“üæCD=" & aglngKigyoCd 
		xSql = xSql & "           AND S_d“ü“`•[HF.¸Zd“ü“ú >= '" & xDateF & "'" 
		xSql = xSql & "           AND S_d“ü“`•[HF.¸Zd“ü“ú <= '" & xDateT & "'" 
		xSql = xSql & "           AND S_d“ü“`•[HF.x•¥‹æ•ª = 0 "
		If CStr(xSelKigyo) <> "0" Then
			'Šé‹Ææ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND S_d“ü“`•[HF.Šé‹ÆCD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'‰c‹ÆŠ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND IsNull(S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD,S_d“ü“`•[HF.d“üæ‰c‹ÆŠCD) =" & aglngEigyoCd 
		End If
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT S_”„ã“`•[HF.Šé‹ÆCD"
		xSql = xSql & "             , S_”„ã“`•[HF.d“üæCD"
		xSql = xSql & "             , S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD"
		xSql = xSql & "             , S_”„ã“`•[HF.“X•ÜCD"
		xSql = xSql & "             , ¸Zd“ü“ú,”„ã“ú"
		xSql = xSql & "             , S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "             , S_”„ã“`•[HF.“`•[‹æ•ª"
		xSql = xSql & "             , S_”„ã“`•[HF.x•¥‹æ•ª"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_d“ü“`•[HF.“`•[‡Œv‹àŠz,0) ELSE IsNull(S_d“ü“`•[HF.“`•[‡Œv‹àŠz,0) END “`•[‡Œv‹àŠz"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz,0) ELSE IsNull(S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz,0) END “`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & "             , CASE WHEN S_”„ã“`•[HF.“`•[‹æ•ª=1 THEN -S_”„ã“`•[HF.“`•[‡Œv‹àŠz ELSE S_”„ã“`•[HF.“`•[‡Œv‹àŠz END ”„ã‹àŠz"
		xSql = xSql & "             , 0 x•¥‹àŠz"
		xSql = xSql & "             , 0 d“ü‹æ•ª"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "				, M_Šé‹Æd“üæ.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
		xSql = xSql & "          FROM S_”„ã“`•[HF"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_Šé‹Æd“üæ" 
		xSql = xSql & "            ON S_”„ã“`•[HF.Šé‹ÆCD = M_Šé‹Æd“üæ.Šé‹ÆCD"
		xSql = xSql & "           AND S_”„ã“`•[HF.d“üæCD = M_Šé‹Æd“üæ.d“üæCD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_d“ü“`•[HF"
		xSql = xSql & "            ON S_”„ã“`•[HF.Šé‹ÆCD = S_d“ü“`•[HF.Šé‹ÆCD"
		xSql = xSql & "           AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† = S_d“ü“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "           AND (CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_”„ã“`•[HF.”„ã“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_”„ã“`•[HF.”„ã“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_”„ã“`•[HF.”„ã“ú),111),7)"
		xSql = xSql & "                 END ="
		xSql = xSql & "                CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_d“ü“`•[HF.¸Zd“ü“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_d“ü“`•[HF.¸Zd“ü“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_d“ü“`•[HF.¸Zd“ü“ú),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "         WHERE S_”„ã“`•[HF.d“üæCD=" & aglngKigyoCd 
		xSql = xSql & "           AND IsNull(S_d“ü“`•[HF.¸Zd“ü“ú,S_”„ã“`•[HF.”„ã“ú) >= '" & xDateF & "'" 
		xSql = xSql & "           AND IsNull(S_d“ü“`•[HF.¸Zd“ü“ú,S_”„ã“`•[HF.”„ã“ú) <= '" & xDateT & "'" 
		xSql = xSql & "           AND S_”„ã“`•[HF.x•¥‹æ•ª = 0 "
		If CStr(xSelKigyo) <> "0" Then
			'Šé‹Ææ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND S_”„ã“`•[HF.Šé‹ÆCD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'‰c‹ÆŠ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD =" & aglngEigyoCd 
		End If
		If Request("rdoDisp") = "0" And aglngEigyoCd = "NOSELECT" Then 
			'•\¦‹æ•ª‚ªc‚‹àŠz‚©‚ÂA‰c‹ÆŠ‘I‘ğ‚ª‘I‘ğ–³‚µ‚Ìê‡
			xSql = xSql & "         UNION "
			xSql = xSql & "        SELECT K_x•¥“`•[HF.Šé‹ÆCD"
			xSql = xSql & "             , K_x•¥“`•[HF.d“üæCD"
			xSql = xSql & "             , 0 d“üæ‰c‹ÆŠCD"
			xSql = xSql & "             , 0 “X•ÜCD"
			xSql = xSql & "             , K_x•¥“`•[HF.x•¥“ú"
			xSql = xSql & "             , K_x•¥“`•[HF.x•¥“ú"
			xSql = xSql & "             , K_x•¥“`•[HF.“`•[”Ô†"
			xSql = xSql & "             , 3 “`•[‹æ•ª"
			xSql = xSql & "             , 0 x•¥‹æ•ª"
			xSql = xSql & "             , 0 “`•[‡Œv‹àŠz"
			xSql = xSql & "             , 0 “`•[ŠOÅÁ”ïÅ‹àŠz"
			xSql = xSql & "             , 0 ”„ã‹àŠz"
			xSql = xSql & "             , “`•[‡Œv‹àŠz"
			xSql = xSql & "             , 1 d“ü‹æ•ª"
' --- add sta Rev 11.9.16 ---
			xSql = xSql & "				, M_Šé‹Æd“üæ.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
			xSql = xSql & "          FROM K_x•¥“`•[HF "
' --- add sta Rev 11.9.16 ---
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_Šé‹Æd“üæ"
			xSql = xSql & "            ON K_x•¥“`•[HF.Šé‹ÆCD = M_Šé‹Æd“üæ.Šé‹ÆCD"
			xSql = xSql & "           AND K_x•¥“`•[HF.d“üæCD = M_Šé‹Æd“üæ.d“üæCD"
' --- add end Rev 11.9.16 ---
			xSql = xSql & "         WHERE K_x•¥“`•[HF.d“üæCD = " & aglngKigyoCd 
			xSql = xSql & "           AND K_x•¥“`•[HF.x•¥“ú >= '" & xDateF & "'" 
			xSql = xSql & "           AND K_x•¥“`•[HF.x•¥“ú <= '" & xDateT & "'" 
			If CStr(xSelKigyo) <> "0" Then
				'Šé‹Ææ‘I‘ğ‚ ‚è
				xSql = xSql & "           AND K_x•¥“`•[HF.Šé‹ÆCD IN (" & xSelKigyo & ")"
			End If 
		End If
		xSql = xSql & "       ) WK_”„Š|"
	Else
		'–¾×•\¦‚ ‚è
		xSql = xSql & "SELECT WK_”„Š|.d“üæCD"
		xSql = xSql & "     , d“üæ—ªÌ"
		xSql = xSql & "     , '" & agstrSessionID & "'"
		xSql = xSql & "     , '" & apstrSysDate & "'"
		xSql = xSql & "     , WK_”„Š|.Šé‹ÆCD"
		xSql = xSql & "     , Šé‹Æ—ªÌ"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , WK_”„Š|.“X•ÜCD"
		xSql = xSql & "     , M_“X•Ü.“X•Ü–¼Ì"
		xSql = xSql & "     , IsNull(¸Zd“ü“ú,”„ã“ú)"
		xSql = xSql & "     , CASE WHEN ¸Zd“ü“ú Is Null THEN '9999/99/99' ELSE IsNull(”„ã“ú,'9999/99/99') END"
		xSql = xSql & "     , WK_”„Š|.d“ü‹æ•ª"
		xSql = xSql & "     , Šé‹Æ“`•[”Ô†"
		xSql = xSql & "     , CASE WHEN “`•[‹æ•ª=2 THEN '’[”' WHEN “`•[‹æ•ª=1 THEN '•Ô•i' ELSE '' END"
		xSql = xSql & "     , s”Ô†"
		xSql = xSql & "     , WK_”„Š|.‹ÆÒHŞCD"
		xSql = xSql & "     , CASE WHEN VM_Šé‹Æ“X•ÜHŞ.Vd“üæŠJn“ú > IsNull(¸Zd“ü“ú,”„ã“ú) THEN VM_Šé‹Æ“X•ÜHŞ.‹ÆÒHŞ–¼Ì ELSE VM_Šé‹Æ“X•ÜHŞ.V‹ÆÒHŞ–¼Ì END"
		xSql = xSql & "     , d“ü’P‰¿"
		xSql = xSql & "     , d“ü”—Ê"
		xSql = xSql & "     , “`•[‡Œv‹àŠz"
		xSql = xSql & "     , “`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & "     , x•¥‹àŠz"
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ”„ã‹àŠz"
		xSql = xSql & "     , ”„ã’P‰¿"
		xSql = xSql & "     , o‰×”—Ê"
		xSql = xSql & "     , d“ü‹àŠz"
		xSql = xSql & "     , ”„ã–¾×‹àŠz"
		xSql = xSql & "     , '" & xrdoDisp & "'"
		xSql = xSql & "     , '" & xDispMoneyKbn & "'"
		xSql = xSql & "     , '" & xKurikosi & "'"
		xSql = xSql & "     , '" & xselMeisai & "'"
		xSql = xSql & "     , '" & xEigyoSel & "'"
		xSql = xSql & "     , '" & xDateFT & "'"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "		, WK_”„Š|.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
		xSql = xSql & "  FROM (SELECT S_d“ü“`•[HF.Šé‹ÆCD"
		xSql = xSql & "             , S_d“ü“`•[HF.d“üæCD"
		xSql = xSql & "             , IsNull(S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD,S_d“ü“`•[HF.d“üæ‰c‹ÆŠCD) AS d“üæ‰c‹ÆŠCD"
		xSql = xSql & "             , S_d“ü“`•[HF.“X•ÜCD"
		xSql = xSql & "             , ¸Zd“ü“ú"
		xSql = xSql & "             , ”„ã“ú"
		xSql = xSql & "             , S_d“ü“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "             , S_d“ü“`•[HF.“`•[‹æ•ª"
		xSql = xSql & "             , S_d“ü“`•[HF.x•¥‹æ•ª"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -S_d“ü“`•[HF.“`•[‡Œv‹àŠz ELSE S_d“ü“`•[HF.“`•[‡Œv‹àŠz END “`•[‡Œv‹àŠz"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz ELSE S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz END “`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_”„ã“`•[HF.“`•[‡Œv‹àŠz,0) ELSE IsNull(S_”„ã“`•[HF.“`•[‡Œv‹àŠz,0) END ”„ã‹àŠz"
		xSql = xSql & "             , 0 x•¥‹àŠz"
		xSql = xSql & "             , 0 d“ü‹æ•ª"
		xSql = xSql & "             , S_d“ü“`•[MF.s”Ô†"
		xSql = xSql & "             , S_d“ü“`•[MF.‹ÆÒHŞCD"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -S_d“ü“`•[MF.d“ü”—Ê ELSE S_d“ü“`•[MF.d“ü”—Ê END d“ü”—Ê"
		xSql = xSql & "             , S_d“ü“`•[MF.d“ü’P‰¿ AS d“ü’P‰¿"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -S_d“ü“`•[MF.d“ü‹àŠz ELSE S_d“ü“`•[MF.d“ü‹àŠz END d“ü‹àŠz"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_”„ã“`•[MF.o‰×”—Ê,0) ELSE IsNull(S_”„ã“`•[MF.o‰×”—Ê,0) END o‰×”—Ê"
		xSql = xSql & "             , IsNull(S_”„ã“`•[MF.”„ã’P‰¿,0) ”„ã’P‰¿"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_”„ã“`•[MF.”„ã‹àŠz,0) ELSE IsNull(S_”„ã“`•[MF.”„ã‹àŠz,0) END ”„ã–¾×‹àŠz"
		xSql = xSql & "             , S_d“ü“`•[MF.Šé‹ÆHŞCD"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "				, M_Šé‹Æd“üæ.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
		xSql = xSql & "          FROM S_d“ü“`•[HF"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_Šé‹Æd“üæ"
		xSql = xSql & "            ON S_d“ü“`•[HF.Šé‹ÆCD = M_Šé‹Æd“üæ.Šé‹ÆCD"
		xSql = xSql & "           AND S_d“ü“`•[HF.d“üæCD = M_Šé‹Æd“üæ.d“üæCD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_”„ã“`•[HF"
		xSql = xSql & "            ON S_d“ü“`•[HF.Šé‹ÆCD = S_”„ã“`•[HF.Šé‹ÆCD"
		xSql = xSql & "           AND S_d“ü“`•[HF.Šé‹Æ“`•[”Ô† = S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "           AND (CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_d“ü“`•[HF.¸Zd“ü“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_d“ü“`•[HF.¸Zd“ü“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_d“ü“`•[HF.¸Zd“ü“ú),111),7)"
		xSql = xSql & "                 END = "
		xSql = xSql & "                CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_”„ã“`•[HF.”„ã“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_”„ã“`•[HF.”„ã“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_”„ã“`•[HF.”„ã“ú),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_d“ü“`•[MF"
		xSql = xSql & "            ON S_d“ü“`•[HF.Šé‹ÆCD = S_d“ü“`•[MF.Šé‹ÆCD"
		xSql = xSql & "           AND S_d“ü“`•[HF.Šé‹Æ“`•[”Ô† = S_d“ü“`•[MF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_”„ã“`•[MF"
		xSql = xSql & "            ON S_”„ã“`•[HF.Šé‹ÆCD = S_”„ã“`•[MF.Šé‹ÆCD"
		xSql = xSql & "           AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† = S_”„ã“`•[MF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "           AND S_”„ã“`•[MF.s”Ô† = S_d“ü“`•[MF.s”Ô†"
		xSql = xSql & "         WHERE S_d“ü“`•[HF.d“üæCD=" & aglngKigyoCd 
		xSql = xSql & "           AND S_d“ü“`•[HF.¸Zd“ü“ú >= '" & xDateF & "'" 
		xSql = xSql & "           AND S_d“ü“`•[HF.¸Zd“ü“ú <= '" & xDateT & "'" 
		xSql = xSql & "           AND S_d“ü“`•[HF.x•¥‹æ•ª = 0 "
		If CStr(xSelKigyo)<>"0" Then
			'Šé‹Ææ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND S_d“ü“`•[HF.Šé‹ÆCD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'‰c‹ÆŠ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND IsNull(S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD,S_d“ü“`•[HF.d“üæ‰c‹ÆŠCD) =" & aglngEigyoCd 
		End If
		xSql = xSql & "         UNION "
		xSql = xSql & "        SELECT S_”„ã“`•[HF.Šé‹ÆCD"
		xSql = xSql & "             , S_”„ã“`•[HF.d“üæCD"
		xSql = xSql & "             , S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD"
		xSql = xSql & "             , S_”„ã“`•[HF.“X•ÜCD"
		xSql = xSql & "             , ¸Zd“ü“ú"
		xSql = xSql & "             , ”„ã“ú"
		xSql = xSql & "             , S_”„ã“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "             , S_”„ã“`•[HF.“`•[‹æ•ª"
		xSql = xSql & "             , S_”„ã“`•[HF.x•¥‹æ•ª"
		xSql = xSql & "             , CASE WHEN S_d“ü“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_d“ü“`•[HF.“`•[‡Œv‹àŠz,0) ELSE IsNull(S_d“ü“`•[HF.“`•[‡Œv‹àŠz,0) END “`•[‡Œv‹àŠz"
		xSql = xSql & "             , CASE WHEN S_”„ã“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz,0) ELSE IsNull(S_d“ü“`•[HF.“`•[ŠOÅÁ”ïÅ‹àŠz,0) END “`•[ŠOÅÁ”ïÅ‹àŠz"
		xSql = xSql & "             , CASE WHEN S_”„ã“`•[HF.“`•[‹æ•ª=1 THEN -S_”„ã“`•[HF.“`•[‡Œv‹àŠz ELSE S_”„ã“`•[HF.“`•[‡Œv‹àŠz END ”„ã‹àŠz"
		xSql = xSql & "             , 0 x•¥‹àŠz"
		xSql = xSql & "             , 0 d“ü‹æ•ª"
		xSql = xSql & "             , S_”„ã“`•[MF.s”Ô†"
		xSql = xSql & "             , S_”„ã“`•[MF.‹ÆÒHŞCD"
		xSql = xSql & "             , CASE WHEN S_”„ã“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_d“ü“`•[MF.d“ü”—Ê,0) ELSE IsNull(S_d“ü“`•[MF.d“ü”—Ê,0) END d“ü”—Ê"
		xSql = xSql & "             , IsNull(S_d“ü“`•[MF.d“ü’P‰¿,0) AS d“ü’P‰¿"
		xSql = xSql & "             , CASE WHEN S_”„ã“`•[HF.“`•[‹æ•ª=1 THEN -IsNull(S_d“ü“`•[MF.d“ü‹àŠz,0) ELSE IsNull(S_d“ü“`•[MF.d“ü‹àŠz,0) END d“ü‹àŠz"
		xSql = xSql & "             , CASE WHEN S_”„ã“`•[HF.“`•[‹æ•ª=1 THEN -S_”„ã“`•[MF.o‰×”—Ê ELSE S_”„ã“`•[MF.o‰×”—Ê END o‰×”—Ê"
		xSql = xSql & "             , S_”„ã“`•[MF.”„ã’P‰¿"
		xSql = xSql & "             , CASE WHEN S_”„ã“`•[HF.“`•[‹æ•ª=1 THEN -S_”„ã“`•[MF.”„ã‹àŠz ELSE S_”„ã“`•[MF.”„ã‹àŠz END ”„ã–¾×‹àŠz"
		xSql = xSql & "             , S_”„ã“`•[MF.Šé‹ÆHŞCD"
' --- add sta Rev 11.9.16 ---
		xSql = xSql & "				, M_Šé‹Æd“üæ.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
		xSql = xSql & "          FROM S_”„ã“`•[HF"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_Šé‹Æd“üæ"
		xSql = xSql & "            ON S_”„ã“`•[HF.Šé‹ÆCD = M_Šé‹Æd“üæ.Šé‹ÆCD"
		xSql = xSql & "           AND S_”„ã“`•[HF.d“üæCD = M_Šé‹Æd“üæ.d“üæCD"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_d“ü“`•[HF"
		xSql = xSql & "            ON S_”„ã“`•[HF.Šé‹ÆCD = S_d“ü“`•[HF.Šé‹ÆCD"
		xSql = xSql & "           AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† = S_d“ü“`•[HF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "           AND (CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_”„ã“`•[HF.”„ã“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_”„ã“`•[HF.”„ã“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_”„ã“`•[HF.”„ã“ú),111),7)"
		xSql = xSql & "                 END = "
		xSql = xSql & "                CASE WHEN (M_Šé‹Æd“üæ.’÷“ú >= RIGHT(S_d“ü“`•[HF.¸Zd“ü“ú,2))"
		xSql = xSql & "                     THEN LEFT(S_d“ü“`•[HF.¸Zd“ü“ú,7)"
		xSql = xSql & "                     ELSE LEFT(CONVERT(varchar,DATEADD(mm,1,S_d“ü“`•[HF.¸Zd“ü“ú),111),7)"
		xSql = xSql & "                 END )"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_”„ã“`•[MF"
		xSql = xSql & "            ON S_”„ã“`•[HF.Šé‹ÆCD = S_”„ã“`•[MF.Šé‹ÆCD"
		xSql = xSql & "           AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† = S_”„ã“`•[MF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               S_d“ü“`•[MF"
		xSql = xSql & "            ON S_”„ã“`•[HF.Šé‹ÆCD = S_d“ü“`•[MF.Šé‹ÆCD"
		xSql = xSql & "           AND S_”„ã“`•[HF.Šé‹Æ“`•[”Ô† = S_d“ü“`•[MF.Šé‹Æ“`•[”Ô†"
		xSql = xSql & "           AND S_”„ã“`•[MF.s”Ô† = S_d“ü“`•[MF.s”Ô†"
		xSql = xSql & "         WHERE S_”„ã“`•[HF.d“üæCD=" & aglngKigyoCd 
		xSql = xSql & "           AND IsNull(S_d“ü“`•[HF.¸Zd“ü“ú,S_”„ã“`•[HF.”„ã“ú) >= '" & xDateF & "'" 
		xSql = xSql & "           AND IsNull(S_d“ü“`•[HF.¸Zd“ü“ú,S_”„ã“`•[HF.”„ã“ú) <= '" & xDateT & "'" 
		xSql = xSql & "           AND S_”„ã“`•[HF.x•¥‹æ•ª = 0 "
		If CStr(xSelKigyo)<>"0" Then
			'Šé‹Ææ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND S_”„ã“`•[HF.Šé‹ÆCD IN (" & xSelKigyo & ")"
		End If 
		If aglngEigyoCd<>"NOSELECT" Then
			'‰c‹ÆŠ‘I‘ğ‚ ‚è
			xSql = xSql & "           AND S_”„ã“`•[HF.d“üæ‰c‹ÆŠCD =" & aglngEigyoCd 
		End If
		If Request("rdoDisp") = "0" And aglngEigyoCd="NOSELECT" Then
			'•\¦‹æ•ª‚ªc‚‹àŠz‚©‚ÂA‰c‹ÆŠ‘I‘ğ‚ª‘I‘ğ–³‚µ‚Ìê‡
			xSql = xSql & "         UNION "
			xSql = xSql & "        SELECT K_x•¥“`•[HF.Šé‹ÆCD"
			xSql = xSql & "             , K_x•¥“`•[HF.d“üæCD"
			xSql = xSql & "             , 0 d“üæ‰c‹ÆŠCD"
			xSql = xSql & "             , 0 “X•ÜCD"
			xSql = xSql & "             , K_x•¥“`•[HF.x•¥“ú"
			xSql = xSql & "             , K_x•¥“`•[HF.x•¥“ú"
			xSql = xSql & "             , K_x•¥“`•[HF.“`•[”Ô†"
			xSql = xSql & "             , 3 “`•[‹æ•ª"
			xSql = xSql & "             , 0 x•¥‹æ•ª"
			xSql = xSql & "             , 0 “`•[‡Œv‹àŠz"
			xSql = xSql & "             , 0 “`•[ŠOÅÁ”ïÅ‹àŠz"
			xSql = xSql & "             , 0 ”„ã‹àŠz"
			xSql = xSql & "             , “`•[‡Œv‹àŠz"
			xSql = xSql & "             , 1 d“ü‹æ•ª"
			xSql = xSql & "             , 1"
			xSql = xSql & "             , ''"
			xSql = xSql & "             , 0"
			xSql = xSql & "             , 0"
			xSql = xSql & "             , 0"
			xSql = xSql & "             , 0"
			xSql = xSql & "             , 0"
			xSql = xSql & "             , 0"
			xSql = xSql & "             , ''"
' --- add sta Rev 11.9.16 ---
			xSql = xSql & "				, M_Šé‹Æd“üæ.“X•Üd“ü’P‰¿İ’è‹æ•ª" 
' --- add end Rev 11.9.16 ---
			xSql = xSql & "          FROM K_x•¥“`•[HF "
' --- add sta Rev 11.9.16 ---
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_Šé‹Æd“üæ"
			xSql = xSql & "            ON K_x•¥“`•[HF.Šé‹ÆCD = M_Šé‹Æd“üæ.Šé‹ÆCD"
			xSql = xSql & "           AND K_x•¥“`•[HF.d“üæCD = M_Šé‹Æd“üæ.d“üæCD"
' --- add end Rev 11.9.16 ---
			xSql = xSql & "         WHERE K_x•¥“`•[HF.d“üæCD=" & aglngKigyoCd 
			xSql = xSql & "           AND K_x•¥“`•[HF.x•¥“ú >= '" & xDateF & "'" 
			xSql = xSql & "           AND K_x•¥“`•[HF.x•¥“ú <= '" & xDateT & "'" 
			If CStr(xSelKigyo)<>"0" Then
			'Šé‹Ææ‘I‘ğ‚ ‚è
				xSql = xSql & "           AND K_x•¥“`•[HF.Šé‹ÆCD IN (" & xSelKigyo & ")"
			End If 
		End If
		xSql = xSql & "       ) WK_”„Š|"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       VM_Šé‹Æ“X•ÜHŞ"
		xSql = xSql & "	   ON VM_Šé‹Æ“X•ÜHŞ.Šé‹ÆCD = WK_”„Š|.Šé‹ÆCD"
		xSql = xSql & "   AND VM_Šé‹Æ“X•ÜHŞ.“X•ÜCD = WK_”„Š|.“X•ÜCD" 
		xSql = xSql & "   AND VM_Šé‹Æ“X•ÜHŞ.Šé‹ÆHŞCD = WK_”„Š|.Šé‹ÆHŞCD" 
	End If
	xSql = xSql & "  LEFT JOIN M_“X•Ü ON WK_”„Š|.Šé‹ÆCD=M_“X•Ü.Šé‹ÆCD AND WK_”„Š|.“X•ÜCD=M_“X•Ü.“X•ÜCD"
	xSql = xSql & "  LEFT JOIN M_Šé‹Æ ON WK_”„Š|.Šé‹ÆCD=M_Šé‹Æ.Šé‹ÆCD"
	xSql = xSql & "  LEFT JOIN M_d“üæ ON WK_”„Š|.d“üæCD=M_d“üæ.d“üæCD"
	
'	if Request("rdoDisp")="0" AND aglngEigyoCd="NOSELECT" then 
		
	'c‚•\¦‚ ‚è
'		xSql = xSql & " LEFT JOIN "
'		xSql = xSql & "  (SELECT S_”ƒŠ|’÷F.Šé‹ÆCD,S_”ƒŠ|’÷F.d“üæCD,S_”ƒŠ|’÷F.”ƒŠ|’÷”NŒ“ú,“–Œ”ƒŠ|c‚ FROM S_”ƒŠ|’÷F"
'		xSql = xSql & "     LEFT JOIN (SELECT MAX(”ƒŠ|’÷”NŒ“ú) AS ”ƒŠ|’÷”NŒ“ú,Šé‹ÆCD,d“üæCD FROM S_”ƒŠ|’÷F"
'		xSql = xSql & "                WHERE d“üæCD=" & aglngKigyoCd & " AND ”ƒŠ|’÷”NŒ“ú<'" & xDateF & "' GROUP BY Šé‹ÆCD,d“üæCD) WK_’¼‹ß’÷"
'		xSql = xSql & "     ON S_”ƒŠ|’÷F.Šé‹ÆCD=WK_’¼‹ß’÷.Šé‹ÆCD"
'		xSql = xSql & "     AND S_”ƒŠ|’÷F.d“üæCD=WK_’¼‹ß’÷.d“üæCD"
'		xSql = xSql & "     AND S_”ƒŠ|’÷F.”ƒŠ|’÷”NŒ“ú=WK_’¼‹ß’÷.”ƒŠ|’÷”NŒ“ú"
'		xSql = xSql & "   WHERE WK_’¼‹ß’÷.”ƒŠ|’÷”NŒ“ú is not Null) WK_c‚"
'		xSql = xSql & "   ON WK_”„Š|.Šé‹ÆCD = WK_c‚.Šé‹ÆCD "
'		xSql = xSql & "  AND WK_”„Š|.d“üæCD = WK_c‚.d“üæCD "

'		xSql = xSql & " LEFT JOIN "
'		xSql = xSql & "  (SELECT WK_c“`•[.Šé‹ÆCD,WK_c“`•[.d“üæCD,SUM(WK_c“`•[.”ƒŠ|c) ”ƒŠ|c"
'		xSql = xSql & "   FROM (SELECT CASE WHEN “`•[‹æ•ª=1 THEN -(“`•[‡Œv‹àŠz+“`•[ŠOÅÁ”ïÅ‹àŠz) ELSE “`•[‡Œv‹àŠz+“`•[ŠOÅÁ”ïÅ‹àŠz END ”ƒŠ|c"
'		xSql = xSql & "         ,¸Zd“ü“ú,Šé‹ÆCD,d“üæCD FROM S_d“ü“`•[HF"
'		xSql = xSql & "         WHERE d“üæCD=" & aglngKigyoCd & " AND ¸Zd“ü“ú<'" & xDateF & "'"
'		xSql = xSql & "         UNION SELECT -“`•[‡Œv‹àŠz,x•¥“ú,Šé‹ÆCD,d“üæCD FROM K_x•¥“`•[HF"
'		xSql = xSql & "         WHERE d“üæCD=" & aglngKigyoCd & " AND x•¥“ú<'" & xDateF & "') WK_c“`•["
'		xSql = xSql & "     LEFT JOIN (SELECT MAX(”ƒŠ|’÷”NŒ“ú) AS ”ƒŠ|’÷”NŒ“ú,Šé‹ÆCD,d“üæCD FROM S_”ƒŠ|’÷F"
'		xSql = xSql & "                WHERE d“üæCD=" & aglngKigyoCd & " AND ”ƒŠ|’÷”NŒ“ú<'" & xDateF & "' GROUP BY Šé‹ÆCD,d“üæCD) WK_’¼‹ß’÷"
'		xSql = xSql & "     ON WK_c“`•[.Šé‹ÆCD=WK_’¼‹ß’÷.Šé‹ÆCD"
'		xSql = xSql & "     AND WK_c“`•[.d“üæCD=WK_’¼‹ß’÷.d“üæCD"
'		xSql = xSql & "   WHERE WK_c“`•[.¸Zd“ü“ú>isNull(WK_’¼‹ß’÷.”ƒŠ|’÷”NŒ“ú,'')"
'		xSql = xSql & "   GROUP BY WK_c“`•[.Šé‹ÆCD,WK_c“`•[.d“üæCD) WK_”ƒŠ|c"
'		xSql = xSql & "   ON WK_”„Š|.Šé‹ÆCD = WK_”ƒŠ|c.Šé‹ÆCD "
'		xSql = xSql & "  AND WK_”„Š|.d“üæCD = WK_”ƒŠ|c.d“üæCD "
			
'	end if		
	If Request("rdoDisp") = "2" Then
		'•\¦‹æ•ª‚ª·ˆÙ“`•[‚Ì‚İ‚Ìê‡
		xSql = xSql & " WHERE WK_”„Š|.”„ã‹àŠz <> “`•[‡Œv‹àŠz"
		xSql = xSql & "   AND WK_”„Š|.“`•[‹æ•ª <> 2"
	End If
	
'*********************************** add-start Ver002 By —é–Ø ‹àŠz•\¦‹æ•ª‚ÌØ‘Ö‹@”\’Ç‰Á
	If CStr(Request("rdoDispMoneyKbn")) = "1" Then
		'“X•Ü’P‰¿•\¦‚Ìê‡Ag—p‚·‚é—ñ–¼‚ğ“X•Ü’P‰¿‚Ì‚à‚Ì‚É•ÏX
		xSql = Replace(xSql, "HF.“`•[‡Œv‹àŠz", "HF.“X•Ü“`•[‡Œv‹àŠz")
		xSql = Replace(xSql, "HF.“`•[ŠOÅÁ”ïÅ‹àŠz", "HF.“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz")
		xSql = Replace(xSql, "MF.d“ü’P‰¿", "MF.“X•Üd“ü’P‰¿")
		xSql = Replace(xSql, "MF.d“ü‹àŠz", "MF.“X•Üd“ü‹àŠz")
		xSql = Replace(xSql, "MF.”„ã’P‰¿", "MF.“X•Ü”„ã’P‰¿")
		xSql = Replace(xSql, "MF.”„ã‹àŠz", "MF.“X•Ü”„ã‹àŠz")
	End If
'*********************************** add-end   Ver002 By —é–Ø
	
	xCnt=1
	'™ ”„ã“`•[ŠY“–ƒf[ƒ^‘¶İƒ`ƒFƒbƒN
	objConn.commandTimeout=90
	objConn.execute xSql,xCnt
	
	'ÀsŒ‹‰Ê‚ªlongŒ^‚ğ’´‚¦‚½ê‡‚ÍƒGƒ‰[(ƒGƒ‰[ƒR[ƒhF-2147352566)‚Æ‚¹‚¸A³íˆ—‚Æ‚µ‚Äˆµ‚¤
	if err<>0 and err<>-2147352566 then
		Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "ySQLz" & xSql, "Error",Session("PROCID"))
		call asDataNoneHTML(99)
		exit function
	end if
			
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(2)
'™™™@Satus•\¦@™™™™

	if xCnt=0 then
		call asDataNoneHTML(1)
		exit function
	end if		

	if Request("rdoDisp")="0" AND aglngEigyoCd="NOSELECT" then 
	'c‚•\¦‚ ‚è
		xSql = " SELECT Šé‹ÆCD FROM SVU_”„Š|Œ³’  WITH (NOLOCK)"    
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND ì¬“ú='" & apstrSysDate & "'" 
		xSql = xSql & " GROUP BY Šé‹ÆCD"
		xSql = xSql & " ORDER BY Šé‹ÆCD"
		xResult = cfMkArraySearchData(xSql, xCnt, xTmpTable, false)
		if xResult<>SQL_SUCCESS then
			Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "ySQLz" & xSql, "Error",Session("PROCID"))
			call asDataNoneHTML(99)
			exit function
		end if

		for xIdx=0 to ubound(xTmpTable,2)
		
			erase xTmpShime
			erase xZandaka
		
			xSql = " SELECT MAX(”ƒŠ|’÷”NŒ“ú),“–Œ”ƒŠ|c‚ FROM S_”ƒŠ|’÷F"
			xSql = xSql & " WHERE Šé‹ÆCD=" & xTmpTable(0,xIdx) 
			xSql = xSql & " AND d“üæCD=" & aglngKigyoCd 
			xSql = xSql & " AND ”ƒŠ|’÷”NŒ“ú<'" & xDateF & "'"
			xSql = xSql & " GROUP BY Šé‹ÆCD,d“üæCD,“–Œ”ƒŠ|c‚"
			xResult = cfMkArraySearchData(xSql, xCnt, xTmpShime, false)
			select case xResult
			case SQL_NG
				Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "ySQLz" & xSql, "Error",Session("PROCID"))
				call asDataNoneHTML(99)
				exit function
			case SQL_DATA_NONE
				redim Preserve xTmpShime(1,0)
				xTmpShime(0,0)=""
				xTmpShime(1,0)=0
			end select
			
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
		
			xSql = " SELECT SUM(CASE WHEN “`•[‹æ•ª=1 THEN -(“`•[‡Œv‹àŠz+“`•[ŠOÅÁ”ïÅ‹àŠz) ELSE “`•[‡Œv‹àŠz+“`•[ŠOÅÁ”ïÅ‹àŠz END)"
			xSql = xSql & " FROM S_d“ü“`•[HF"
			xSql = xSql & " WHERE Šé‹ÆCD=" & xTmpTable(0,xIdx)
			xSql = xSql & " AND d“üæCD=" & aglngKigyoCd
			xSql = xSql & " AND ¸Zd“ü“ú<'" & xDateF & "'"
			xSql = xSql & " AND ¸Zd“ü“ú>'" & xTmpShime(0,0) & "'"
			xSql = xSql & " AND x•¥‹æ•ª=0"
'*********************************** add-start Ver002 By —é–Ø ‹àŠz•\¦‹æ•ª‚ÌØ‘Ö‹@”\’Ç‰Á
			If CStr(Request("rdoDispMoneyKbn")) = "1" Then
				'“X•Ü’P‰¿•\¦‚Ìê‡Ag—p‚·‚é—ñ–¼‚ğ“X•Ü’P‰¿‚Ì‚à‚Ì‚É•ÏX
				xSql = Replace(xSql, "“`•[‡Œv‹àŠz", "“X•Ü“`•[‡Œv‹àŠz")
				xSql = Replace(xSql, "“`•[ŠOÅÁ”ïÅ‹àŠz", "“X•Ü“`•[ŠOÅÁ”ïÅ‹àŠz")
			End If
'*********************************** add-end   Ver002 By —é–Ø
			xResult = cfMkArraySearchData(xSql, xCnt, xZandaka, false)
			select case xResult
			case SQL_NG
				Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "ySQLz" & xSql, "Error",Session("PROCID"))
				call asDataNoneHTML(99)
				exit function
			case SQL_DATA_NONE
				redim Preserve xZandaka(0,0)
				xZandaka(0,0)=0
			case SQL_SUCCESS
				if isNull(xZandaka(0,0)) then
					xZandaka(0,0)=0
				end if
			end select
			
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_Bar(1)
'™™™@Satus•\¦@™™™™
			
			xSql = " SELECT SUM(“`•[‡Œv‹àŠz)"
			xSql = xSql & " FROM K_x•¥“`•[HF"
			xSql = xSql & " WHERE Šé‹ÆCD=" & xTmpTable(0,xIdx)
			xSql = xSql & " AND d“üæCD=" & aglngKigyoCd
			xSql = xSql & " AND x•¥“ú<'" & xDateF & "'"
			xSql = xSql & " AND x•¥“ú>'" & xTmpShime(0,0) & "'"
			xResult = cfMkArraySearchData(xSql, xCnt, xShiharai, false)
			select case xResult
			case SQL_NG
				Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "ySQLz" & xSql, "Error",Session("PROCID"))
				call asDataNoneHTML(99)
			Response.Write xSql
				exit function
			case SQL_DATA_NONE
				redim Preserve xShiharai(0,0)
				xShiharai(0,0)=0
			case SQL_SUCCESS
				if isNull(xShiharai(0,0)) then
					xShiharai(0,0)=0
				end if
			end select
			
			xSql = " UPDATE SVU_”„Š|Œ³’ "
			xSql = xSql & " SET c‚‹àŠz=" & ccur(xTmpShime(1,0)) + ccur(xZandaka(0,0)) - ccur(xShiharai(0,0))
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "' AND ì¬“ú='" & apstrSysDate & "'" 
			xSql = xSql & " AND Šé‹ÆCD=" & xTmpTable(0,xIdx) & " AND d“üæCD=" & aglngKigyoCd

			objConn.execute xSql
	
			if err<>0 then
				Call csOutputLogTxt(Err.number, "afOpenRpt(crw.asp):" & Err.Description & "ySQLz" & xSql, "Error",Session("PROCID"))
				call asDataNoneHTML(99)
				exit function
			end if
		
		next
	end if
	
'™™™@Satus•\¦@™™™™
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'™™™@Satus•\¦@™™™™


	'’ •[ƒf[ƒ^‚Ì‘¶İƒ`ƒFƒbƒN
	xSql  =  "SELECT  * "
	xSql  =  xSql  & "     , RIGHT('00000000' + CONVERT(Varchar,d“üæCD), 8) + RIGHT('00000000' + CONVERT(Varchar,Šé‹ÆCD), 8) AS ‰üƒy[ƒWƒL["
	xSql  =  xSql  & "     , " & CStr(Request("rdoDispMoneyKbn")) & " AS ’P‰¿•\¦‹æ•ª"
	xSql  =  xSql  & " FROM  SVU_”„Š|Œ³’  "
	xSql  =  xSql  & " WHERE  SESSIONID = '" & agstrSessionID & "'  AND  ì¬“ú = '" & apstrSysDate & "'"
	xSql  =  xSql  & " ORDER  BY   Šé‹ÆCD,“X•ÜCD,”„Š|“ú,“`•[”Ô†,s”Ô†	"
'	Select Case csIsReportDataExist(xSQL, false)
'		Case SQL_NG
'			'SQLƒGƒ‰[
'			call asDataNoneHTML(99)
'			call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "ySQLz" & xSql, "Error","gur050")
'			Exit Function
'		Case SQL_DATA_NONE
			'ƒf[ƒ^–³‚µ
'			call asDataNoneHTML(1)
'			Exit Function
'	End Select				
			
	'SVF’ •[ì¬
	'šššš‚±‚±‚©‚çššššš

		'’ •[ƒGƒ“ƒWƒ“‚ÌƒIƒuƒWƒFƒNƒg¶¬
		set xobjSvf = New SvfAccessor
		
		'ƒŒƒCƒAƒEƒgƒtƒ@ƒCƒ‹–¼
		Select Case xselMeisai
		case  0	
			'o—Í’PˆÊ=“`•[’PˆÊ‘I‘ğ
			xobjSvf.pLayoutFileName  = "gur050_1.xml"
		case  1		
			'o—Í’PˆÊ=“`•[–¾×’PˆÊ‘I‘ğ
			xobjSvf.pLayoutFileName  = "gur050_2.xml"
		case  2		
			'o—Í’PˆÊ=“X•Ü‡Œv‘I‘ğ
			xobjSvf.pLayoutFileName  = "gur050_3.xml"			
		End Select
		
		'ƒf[ƒ^’ŠoSQL
		xobjSvf.pSql = xSql
		'o—ÍŒ`®(ƒy[ƒW,“ú•t,ŠÔ)
		xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
		
' --- add sta Rev 11.9.16 ---
		'’¼Úİ’è(’ •[ƒ^ƒCƒgƒ‹)
		If xListTitle = "0" Then
			xobjSvf.AddItemAssign "’ •[ƒ^ƒCƒgƒ‹" , "”„Š|Œ³’ "
		Else
			xobjSvf.AddItemAssign "’ •[ƒ^ƒCƒgƒ‹" , "¿‹‘"
		End If
' --- add end Rev 11.9.16 ---
		
		'’ •[o—Íˆ—Às
		fName = xobjSvf.Execute()
		bRunSuccess = (fName <> "")
		
		'ƒIƒuƒWƒFƒNƒg‚Ì”jŠü
		Set xobjSvf = Nothing
	
		'‘€ìŠÄ‹—š—ğ(ŒŸõI—¹)
		if (bRunSuccess and PG_KANSHI="ON") then
			call cfSrchWriteEndLog(true, apstrSysDate)
		end if

		
'*********************************** add-start Ver002 By —é–Ø ‹àŠz•\¦‹æ•ª‚ÌØ‘Ö‹@”\’Ç‰Á
'		if CStr(Request("rdoDispMoneyKbn")) = "1" then  
'			rptServer.gur050_DispMoneyKbn = 1
'		else
'			rptServer.gur050_DispMoneyKbn = 0
'		end if
'*********************************** add-end   Ver002 By —é–Ø

%>
<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.disabled=false;
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
//-->
</script>
<%	
		'‘€ìŠÄ‹—š—ğ(ŒŸõI—¹)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
		

		'’ •[•\¦HTML‚Ì¶¬
		if bRunSuccess then
			call SendActiveXHTML_PDF(false, "parent.fraCommand.afPreview();")
		else
			call SendRunReportError()
		end if
		call CloseAndCleanup()

	'šššš‚±‚±‚Ü‚Åššššš

	
end function

%>

<%
Sub asDataNoneHTML(pPhase)
'************************************************************************
'*  ŠÖ”–¼@@: Sub asDataNone_HTML() 
'*  ‹@”\ŠT—v@: ŒŸõƒf[ƒ^–³‚µ‚ÌHTML•¶ì¬
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2004/04/15 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yamamura 
'************************************************************************
Dim xMsg

	if cint(pPhase)<>99 then
		'‘€ìŠÄ‹—š—ğ(ŒŸõI—¹)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if
	
	select case cint(pPhase)
	case 1
		xMsg = "ŒŸõƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½"
	case 99
		xMsg = "ˆ—‚ªƒ^ƒCƒ€ƒAƒEƒg‚É‚È‚è‚Ü‚µ‚½<br>ŠÔ‚ğ‚¨‚¢‚ÄÄ“xÀs‚µ‚Ä‚­‚¾‚³‚¢"
	end select
	
'™™™@Satus•\¦@™™™™
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'™™™@Satus•\¦@™™™™
	
'HTMLì¬
%>

<body>
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
		<strong><font color="red"><%=xMsg%></font></strong>
	</TD></TR>
	</TABLE>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.disabled=false;
	parent.fraCommand.document.imgKensaku.src="../images/preview.gif";
//-->
</script>

<%
end sub
%>

