<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : crw.asp
'*  ‹@”\ŠT—v    : ƒŒƒ|[ƒg•\¦
'*  ”õl        :
'*  XV—š—ğ    : 2007/12/01 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yumiyama
'*              : 2009/07/16 Rev9.7.16 “ú•Êo—Í‚É‘Î‰ by Seike
'*              : 2010/04/01 Rev 10.4.1 SVF‰»A¼Ş°/»Ş°/SVR‹@”\‘Î‰ by oisi
'*              : Rev 21.12.10 No.247 ASPIT”­’”ƒŠ|E‹Î‘ÓEƒVƒtƒg‹@”\‚Ìƒ}ƒ‹ƒ`ƒuƒ‰ƒEƒU‘Î‰i—Dæ“xF‚jis-1114jENo6 by ‹g‘º
'************************************************************************
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt 
Dim agintErrorType
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp" -->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script language="javascript">
<!--
//ƒuƒ‰ƒEƒU‚Ì–ß‚éƒ{ƒ^ƒ“‚ğ–³Œø‰»
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
-->
</script>
<%

Dim agvalTblData()		'ŒŸõŒ‹‰Êƒf[ƒ^
Dim agvalTblCnt			'ŒŸõŒ‹‰Êƒf[ƒ^

Dim agstrSessionID		'¾¯¼®İID
Dim agstrWkTime			'ì¬“ú
Dim agstrUserID			'Õ°»Ş°ID
Dim agintKigyoCd		'Šé‹ÆCD
Dim agintTenpoKbn		'“X•Ü‹æ•ªi0F“X•Ü 1:–{•”j

Dim agstrProcID			'ProcID

Dim agstrNengetu		'”NŒ
Dim agstrDateF			'“ú•tFROM
Dim agstrDateT			'“ú•tTO
Dim agstrMonth			'‘ÎÛŒ“x
Dim agstrSQL			'SQL•¶
Dim agstrSysDate		'¼½ÃÑ“ú•t
Dim agstrShimebi()		'’÷‚ß“ú
Dim aglngHasu			'’[”ˆ—
Dim agintBetu           'ŒŸõğŒ(0:‹Æ‘Ô•Ê 1:’n‹æ•Ê)
'Rev9.7.16 add
Dim agintOut            'o—Í’PˆÊ(0:ŠúŠÔWŒvo—Í 1:“ú•Êo—Í)
'by Seike
Dim agintJissekiKbn		'lŒ”ïiÀÑj(0:‹Î‘ÓÀÑ 1:Œo”ï)
Dim agintYosanKbn		'lŒ”ïi—\Zj(0:ƒVƒtƒg 1:Œo”ï)
Dim agintSiireKbn		'd“ü‹àŠz(0:–{•”‹àŠz 1:“X•Ü‹àŠz)
Dim agintMarumeKubun	'ŠÛ‚ß‹æ•ª(0:lÌŒÜ“ü 1:Ø‚èã‚° 2:ØÌ‚Ä)

Dim agstrNengetu_F		'”NŒ
Dim agstrNengetu_T		'”NŒ

Dim agstrKikan_F		'”NŒ
Dim agstrKikan_T		'”NŒ

Dim agstrMonth_F		'”NŒ
Dim agstrMonth_T		'”NŒ
Dim agstrKeihiYosan()	'Œo”ï—\Z‹àŠz

dim agintUserKigyoCd    'Šé‹Æº°ÄŞ

Dim agstrWk_Date		'WK“ú
Dim agstrWk_Month		'WKŒ

dim agintselTenpo		'“X•Üº°ÄŞ

Dim xIdxKigyo			'Šé‹Æ–ˆƒ‹[ƒv—pIdx
Dim xKigyoTenpoCdTbl	'(SV—p) ‘I‘ğ‚µ‚½Šé‹ÆCD+“X•ÜCD
Dim JikigyoFlg			'0:©Šé‹ÆˆÈŠO 1:©Šé‹Æ‚Ìê‡(Û¸Ş²İŠé‹Æ–¼Ì)	
Dim xOldKigyoCd			'WKŠé‹ÆCD
Dim agintDataFlg		'o—ÍÃŞ°À—pÌ×¸Ş
'Rev9.7.16
Dim agstrGetudoFrom		'ŠJnŒ“x
Dim agstrGetudoTo		'I—¹Œ“x
Dim agstrGetudoWk		'ˆ—Œ“x
Dim	agstrMatuzitu
Dim	aglngSyusei
dim xInt
Dim apcurZei

dim ZERflg					'ƒU[d•¡‰ñ”ğflg
'by Seike


	
	call Main
	
Sub Main()
'************************************************************************
'*  ŠÖ”–¼@@: Sub asMain() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒƒCƒ“ˆ—
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2007/12/01 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yumiyama
'*			@: 2009/07/16 Rev9.7.16 “ú•Êo—Í‚É‘Î‰ by Seike
'************************************************************************
	'ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	if not cfSessionChk then exit sub

	'’ •[ì¬ˆ—ŠJnÒ¯¾°¼Ş§ŒäŠÖ”
	apcntStatus = 20
	call csSetPGSTATUS_H()

	agstrSessionID	= Request("hidSessionId")	'¾¯¼®İID
	agstrWkTime		= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	agstrUserID		= Request("hidUserId")		'Õ°»Ş°ID
	agintUserKigyoCd = Request("hidKigyoCd")		'Šé‹ÆCD
	
	agstrProcID = SESSION("PROCID")		
	
	'Ì×¸Ş‚Ì‰Šú‰»
	agintDataFlg = 0

	agintTenpoKbn	= Request("hidTenpoKbn")	'“X•Ü‹æ•ª

	if (agintTenpoKbn = "1") then
		select case agstrProcID
		case "gfr110"
			agintKigyoCd	= Request("hidKigyoCd")		'Šé‹ÆCD
		case "gfr111","gfr112"	'FC¼Ş°—pEFC»Ş°—p
			'if InStr(Request("selKigyoList"), "NOSELECT") > 0 then
			if Request("selKigyoList")= 0 then
				'add Seike
				agintKigyoCd	= Request("selKigyoAll")
				if agstrProcID = "gfr112"then
					agintKigyoCd	= Request("hidAllKigyoCd")
				end if
			else
				agintKigyoCd = Request("selKigyoList")
			end if
		end select
	else
		agintKigyoCd = Request("hidKigyoCd")		'Šé‹ÆCD
	end if
	Call csSetPGSTATUS_Bar(1)

	'SV—p
	if agstrProcID = "gfr113" then
		if InStr(Request("selTenpo"), "NOSELECT") > 0 then '‘I‘ğ–³‚µ‚ğ‘I‘ğ ‘ÎÛ‚Ì‘SŠé‹Æ‚ğ’Šo
			xKigyoTenpoCdTbl = Split(Request("hidAllTenpoCd"),", ")
		else
			xKigyoTenpoCdTbl = Split(Request("selTenpo"),", ")
		end if
	end if

	if (Request("selTenpo")) <> "NOSELECT" then
		agintselTenpo = Request("selTenpo")
	else
		if (agintTenpoKbn = "1") then
			if len(Request("selTenpo")) > 4 then
				if InStr(Request("selTenpo"), "NOSELECT") > 0 then '‘I‘ğ–³‚µ‚ğ‘I‘ğ ‘ÎÛ‚Ì‘SŠé‹Æ‚ğ’Šo
					agintselTenpo	= "NOSELECT"
				else
					xKigyoTenpoCdTbl = Split(Request("selTenpo"),", ")
					xInt=0
					Do until xInt = ubound(xKigyoTenpoCdTbl)+1
						if xInt=0 then
							agintselTenpo=cint(right(xKigyoTenpoCdTbl(xInt),4))
						else
							agintselTenpo = agintselTenpo & "," &cint(right(xKigyoTenpoCdTbl(xInt),4))
						end if
						xInt=xInt+1
					loop		'“X•ÜƒR[ƒh
				end if
			else
				agintselTenpo = Request("selTenpo")
			end if
		else
			if len(Request("selTenpo")) > 4 then
				agintselTenpo	= Request("hidTenpoCd")	'“X•ÜƒR[ƒh
			else
				agintselTenpo = Request("hidTenpoCd")
			end if
		end if
	end if
	agstrNengetu_F	= Request("Taisho_Year_F") & "/" & Request("Taisho_Month_F") & "/" & Request("Taisho_Day_F")
	agstrNengetu_T	= Request("Taisho_Year_T") & "/" & Request("Taisho_Month_T") & "/" & Request("Taisho_Day_T")
	agintBetu       = request("hidBetu")		'ŒŸõğŒ

	apcurZei = cfGetZei(agstrNengetu_T)

	'Rev9.7.16 add
	agintOut = request("hidOut")		'o—ÍğŒ
	'by Seike

	agintJissekiKbn = Request("hidJissekiKbn")
	agintYosanKbn = Request("hidYosanKbn")

	'Rev9.7.16 update
	select case agstrProcID
	case "gfr110","gfr113"
		agintSiireKbn = Request("hidSiireKbn")
	case "gfr111","gfr112"
		agintSiireKbn = 0
	end select
	'select case agstrProcID
	'case "gfr110","gfr113","gfr112"
	'	agintSiireKbn = Request("hidSiireKbn")
	'case "gfr111"
	'	agintSiireKbn = 0
	'end select
	'by Seike

	agstrKikan_F	= Request("Taisho_Year_F") & "”N" & Request("Taisho_Month_F") & "Œ" & Request("Taisho_Day_F") & "“ú"
	agstrKikan_T	= Request("Taisho_Year_T") & "”N" & Request("Taisho_Month_T") & "Œ" & Request("Taisho_Day_T") & "“ú"

	agstrMonth_F	= Request("Taisho_Year_F") & "/" & Request("Taisho_Month_F")
	agstrMonth_T	= Request("Taisho_Year_T") & "/" & Request("Taisho_Month_T")

	Call cfConnectDatabase

	If PG_KANSHI = "ON" Then
		' ‘€ìŠÄ‹—š—ğ‚ÉŠJn‚ğ‹L˜^
		Call cfSrchWriteLog(False, agstrWkTime)
	End If

	'Rev9.7.16 add
	Call csSetPGSTATUS_Bar(1)

	'FCƒW[—p
	if agstrProcID = "gfr111" then
		if InStr(Request("selTenpo"), "NOSELECT") > 0 then '‘I‘ğ–³‚µ‚ğ‘I‘ğ ‘ÎÛ‚Ì‘SŠé‹Æ‚ğ’Šo
			xKigyoTenpoCdTbl = Split(Request("hidAllTenpoCd"),", ")
		else
			xKigyoTenpoCdTbl = Split(Request("selTenpo"),", ")
		end if
	end if
	'FCƒW[—p Šé‹ÆCDA“X•ÜCD‚Ìæ“¾
	if agstrProcID = "gfr111" then
		for xIdxKigyo=0 to Ubound(xKigyoTenpoCdTbl)
			JikigyoFlg = 0
			if xIdxKigyo=0 then
				xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				agintselTenpo=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
			else
				if xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))) then
					agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintselTenpo=agintselTenpo & "," & Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
				else
					if agintKigyoCd<>Clng(request("hidKigyoCd")) then
						JikigyoFlg = 1
					end if
						
					if InStr(Request("selTenpo"), "NOSELECT") = 0 and agintKigyoCd = 0 then '‘I‘ğ–³‚µ‚ğ‘I‘ğ‚µ‚Ä‚È‚¢0‚Í©Šé‹Æ
						agintKigyoCd = agintUserKigyoCd
					end if
					if InStr(Request("selTenpo"), "NOSELECT") > 0 then
						agintselTenpo = "NOSELECT"
					end if
						
					if cstr(agintKigyoCd) = Request("selKigyoList") or Request("selKigyoList") = "0" then
						'’÷“úæ“¾
						if not afGetShimebi then exit sub

						' ŠÛ‚ß‹æ•ª‚ğæ“¾
						If Not afGetSonekiKihon Then Exit Sub
						
						'SQLì¬
						
						If afGetData = False Then Exit Sub
					end if
						
					xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintselTenpo=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
				end if
			end if
		next
	end if
	Call csSetPGSTATUS_Bar(1)
	
	'FCƒU[—p
	if agstrProcID = "gfr112" then
		if InStr(Request("selTenpo"), "NOSELECT") > 0 then '‘I‘ğ–³‚µ‚ğ‘I‘ğ ‘ÎÛ‚Ì‘SŠé‹Æ‚ğ’Šo
			xKigyoTenpoCdTbl = Split(Request("hidAllTenpoCd"),", ")
		else
			xKigyoTenpoCdTbl = Split(Request("selTenpo"),", ")
		end if
	end if
	'FCƒU[—p Šé‹ÆCDA“X•ÜCD‚Ìæ“¾
	if agstrProcID = "gfr112" then
		ZERflg=0
		for xIdxKigyo=0 to Ubound(xKigyoTenpoCdTbl)
			JikigyoFlg = 0
			if xIdxKigyo=0 then
				xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				agintselTenpo=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
			else
				if xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))) then
					agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintselTenpo=agintselTenpo & "," & Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
				else
					if agintKigyoCd<>Clng(request("hidKigyoCd")) then
						JikigyoFlg = 1
					end if
					
					if InStr(Request("selTenpo"), "NOSELECT") = 0 and agintKigyoCd = 0 then '‘I‘ğ–³‚µ‚ğ‘I‘ğ‚µ‚Ä‚È‚¢0‚Í©Šé‹Æ
						agintKigyoCd = agintUserKigyoCd
					end if
					
					if cstr(agintKigyoCd) = agintUserKigyoCd or ZERflg = 1 then
						ZERflg=1
						if InStr(Request("selTenpo"), "NOSELECT") > 0 then
							agintselTenpo = "NOSELECT"
						end if
						
						if cstr(agintKigyoCd) = Request("selKigyoList") or Request("selKigyoList") = "0" then
							'’÷“úæ“¾
							if not afGetShimebi then exit sub
							
							' ŠÛ‚ß‹æ•ª‚ğæ“¾
							If Not afGetSonekiKihon Then Exit Sub
							
							'SQLì¬
							If afGetData = False Then Exit Sub
						end if
					end if
					
					xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintselTenpo=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
				end if
			end if
		next
		if InStr(Request("selTenpo"), "NOSELECT") = 0 and agintKigyoCd = 0 then '‘I‘ğ–³‚µ‚ğ‘I‘ğ‚µ‚Ä‚È‚¢0‚Í©Šé‹Æ
			agintKigyoCd = agintUserKigyoCd
		end if
	end if
	'by Seike
	Call csSetPGSTATUS_Bar(1)
	
	'SV—p Šé‹ÆCDA“X•ÜCD‚Ìæ“¾
	if agstrProcID = "gfr113" then
		for xIdxKigyo=0 to Ubound(xKigyoTenpoCdTbl)
			JikigyoFlg = 0
			if xIdxKigyo=0 then
				xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
				agintselTenpo=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
			else
				if xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8))) then
					agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintselTenpo=agintselTenpo & "," & Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
				else
					if agintKigyoCd<>Clng(request("hidKigyoCd")) then
						JikigyoFlg = 1
					end if
					
					if InStr(Request("selTenpo"), "NOSELECT") > 0 then
						agintselTenpo = "NOSELECT"
					end if
					
					'’÷“úæ“¾
					if not afGetShimebi then exit sub
					
					' ŠÛ‚ß‹æ•ª‚ğæ“¾
					If Not afGetSonekiKihon Then Exit Sub
					
					'SQLì¬
					If afGetData = False Then Exit Sub
					
					xOldKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintKigyoCd=Clng(Trim(left(xKigyoTenpoCdTbl(xIdxKigyo),8)))
					agintselTenpo=Cint(right(xKigyoTenpoCdTbl(xIdxKigyo),4))
				end if
			end if
		next
		if InStr(Request("selTenpo"), "NOSELECT") > 0 then
			agintselTenpo = "NOSELECT"
		end if
		
		'’÷“úæ“¾
		if not afGetShimebi then exit sub

		' ŠÛ‚ß‹æ•ª‚ğæ“¾
		If Not afGetSonekiKihon Then Exit Sub
						
		'SQLì¬
		If afGetData = False Then Exit Sub
		
	end if
	
	if InStr(Request("selTenpo"), "NOSELECT") > 0 then
		agintselTenpo = "NOSELECT"
	end if
	Call csSetPGSTATUS_Bar(1)
	
	if cstr(agintKigyoCd) = Request("selKigyoList") or Request("selKigyoList") = "0" then
		'’÷“úæ“¾
		if not afGetShimebi then exit sub

		' ŠÛ‚ß‹æ•ª‚ğæ“¾
		If Not afGetSonekiKihon Then Exit Sub
	
		'SQLì¬
		If afGetData = False Then Exit Sub
	end if
	
	'’ÊíˆÈŠO‚ÍÃŞ°À‚È‚µ‚Ìê‡‚ÍExitSub
	Call csSetPGSTATUS_Bar(1)
	
	If not agstrProcID = "gfr110" then
		if agintDataFlg = 0 then
			agintErrorType = 0 
			Call asMsgHTML("ŒŸõƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½","")
			Exit Sub
		end if
	else
				'’÷“úæ“¾
		if not afGetShimebi then exit sub

		' ŠÛ‚ß‹æ•ª‚ğæ“¾
		If Not afGetSonekiKihon Then Exit Sub

		'SQLì¬
		If afGetData = False Then Exit Sub
	End If
	
	Call afOpenRpt
end sub
%>

<%
Function afGetData()
'************************************************************************
'*  ŠÖ”–¼@@: Function afGetData()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: SQL•ªì¬
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: 
'*  ”õl@@@:
'*  XV—š—ğ@: 2007/12/01 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yumiyama
'*			@: 2009/07/16 Rev9.7.16 “ú•Êo—Í‚É‘Î‰ by Seike
'*			@: 2010/03/23 Rev10.3.23 SVF‘Î‰ by oisi
'************************************************************************
	Dim xCnt
	Dim apstrDateDiff
	
	Dim flg
	
	afGetData = False
	xCnt=0

	on error resume next
	'Rev9.7.16 add
	Dim xCntloop	'ƒf[ƒ^‘¶İƒtƒ‰ƒO
	dim xsql		'—\Z‚ÌŠî–{”NŒ“ú’Ç‰Á—pSQL
	'“X•ÜƒƒOƒCƒ“‚Ì•\¦‚ğ‹Æ‘Ô–¼‚É‚·‚é‚½‚ß
	if agintTenpoKbn=0 then
		agintBetu = 0
	end if
	
	xCntloop=0

		agstrSQL = "insert into SVF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\ "
		' Šî–{ƒf[ƒ^
		agstrSQL = agstrSQL & " select distinct "
		agstrSQL = agstrSQL & "		W_“X•ÜŠÈˆÕ‘¹‰v.SESSIONID, W_“X•ÜŠÈˆÕ‘¹‰v.ì¬“ú, W_“X•ÜŠÈˆÕ‘¹‰v.Šé‹ÆCD " 
		agstrSQL = agstrSQL & " 	, 0 as Šé‹ÆCDL , '' as Šé‹Æ–¼ÌL, '' as Šé‹Æ–¼ÌR "
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.¸ŞÙ°ÌßCD, W_“X•ÜŠÈˆÕ‘¹‰v.¸ŞÙ°Ìß–¼Ì "
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.“X•ÜCD , W_“X•ÜŠÈˆÕ‘¹‰v.“X•Ü–¼Ì "
		
		'Rev9.7.16 add “ú•Ê‚Ìƒpƒ‰ƒ[ƒ^’Ç‰Á
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.”NŒ“ú, W_“X•ÜŠÈˆÕ‘¹‰v.Œ, W_“X•ÜŠÈˆÕ‘¹‰v.“ú, W_“X•ÜŠÈˆÕ‘¹‰v.—j“ú ,  W_“X•ÜŠÈˆÕ‘¹‰v.“VŒó , W_“X•ÜŠÈˆÕ‘¹‰v.o—Í’PˆÊ "
		'by Seike
		
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.”„ã_—\Z , W_“X•ÜŠÈˆÕ‘¹‰v.”„ã_ÀÑ, W_“X•ÜŠÈˆÕ‘¹‰v.”„ã_—\Z”ä "
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.d“ü_—\Z , W_“X•ÜŠÈˆÕ‘¹‰v.d“ü_ÀÑ, W_“X•ÜŠÈˆÕ‘¹‰v.d“ü_—\Z”ä "
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_—\Z , W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_ÀÑ, W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_—\Z”ä "
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_—\Z , W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_ÀÑ, W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_—\Z”ä "
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_—\Z , W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_ÀÑ, W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_—\Z”ä "
		agstrSQL = agstrSQL & " 	, isnull(W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_—\Z, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_—\Z, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_—\Z, 0) as ‰c‹Æ—˜‰v_—\Z "
		agstrSQL = agstrSQL & " 	, isnull(W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_ÀÑ, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_ÀÑ, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_ÀÑ, 0) as ‰c‹Æ—˜‰v_ÀÑ "
		agstrSQL = agstrSQL & " 	, case when (isnull(W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_—\Z, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_—\Z, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_—\Z, 0)) = 0 then 0  else "
		agstrSQL = agstrSQL & " 	  round((isnull(W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_ÀÑ, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_ÀÑ, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_ÀÑ, 0)) "
		agstrSQL = agstrSQL & " 	/ (isnull(W_“X•ÜŠÈˆÕ‘¹‰v.‘e—˜_—\Z, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.lŒ”ï_—\Z, 0) - isnull(W_“X•ÜŠÈˆÕ‘¹‰v.Œo”ï_—\Z, 0)) * 100,1,0) "
		agstrSQL = agstrSQL & " 	  end  as ‰c‹Æ—˜‰v_—\Z”ä "
		agstrSQL = agstrSQL & " 	, W_“X•ÜŠÈˆÕ‘¹‰v.‘ÎÛŠúŠÔ "
		
		agstrSQL = agstrSQL & " from "
		agstrSQL = agstrSQL & "     ( "
		agstrSQL = agstrSQL & " select "
		agstrSQL = agstrSQL & " 	W_Šî–{.SESSIONID, W_Šî–{.ì¬“ú, W_Šî–{.Šé‹ÆCD, W_Šî–{.Šé‹Æ–¼Ì "
		agstrSQL = agstrSQL & " 	, W_Šî–{.¸ŞÙ°ÌßCD, W_Šî–{.¸ŞÙ°Ìß–¼Ì "
		
		'Rev9.7.16 add “ú•Ê‚Ìƒpƒ‰ƒ[ƒ^’Ç‰Á
		agstrSQL = agstrSQL & " 	, W_Šî–{.”NŒ“ú, W_Šî–{.Œ, W_Šî–{.“ú ,W_Šî–{.—j“ú,W_Šî–{.“VŒó"
		'by Seike
		
		agstrSQL = agstrSQL & " 	, W_Šî–{.“X•ÜCD, W_Šî–{.“X•Ü–¼Ì, W_Šî–{.o—Í’PˆÊ "
		agstrSQL = agstrSQL & " 	, isnull(W_”„ã_—\Z.”„ã_—\Z, 0) as ”„ã_—\Z "
		agstrSQL = agstrSQL & " 	, isnull(W_”„ã_ÀÑ.”„ã_ÀÑ, 0) as ”„ã_ÀÑ "
		agstrSQL = agstrSQL & " 	, case when (W_”„ã_—\Z.”„ã_—\Z) is null or (W_”„ã_—\Z.”„ã_—\Z) = 0 then 0 else "
		agstrSQL = agstrSQL & " 	  round(isnull(W_”„ã_ÀÑ.”„ã_ÀÑ, 0) / isnull(W_”„ã_—\Z.”„ã_—\Z, 0) * 100,1,0) "
		agstrSQL = agstrSQL & " 	  end  as ”„ã_—\Z”ä "
	
		agstrSQL = agstrSQL & " 	, isnull(W_d“ü_—\Z.d“ü_—\Z, 0) as d“ü_—\Z "
		agstrSQL = agstrSQL & " 	, (isnull(W_d“ü_ÀÑ.d“ü_ÀÑ, 0) "
		agstrSQL = agstrSQL & " 	- isnull(W_d“ü_ÀÑÏ²Å½.d“ü_ÀÑÏ²Å½,0) "
		agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_ÀÑÌß×½.d“ü_ÀÑÌß×½,0)) as d“ü_ÀÑ "
		agstrSQL = agstrSQL & " 	, case when (W_d“ü_—\Z.d“ü_—\Z) is null or (W_d“ü_—\Z.d“ü_—\Z) = 0 then 0 else "
		agstrSQL = agstrSQL & " 	  round((isnull(W_d“ü_ÀÑ.d“ü_ÀÑ, 0) "
		agstrSQL = agstrSQL & " 	- isnull(W_d“ü_ÀÑÏ²Å½.d“ü_ÀÑÏ²Å½,0) "
		agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_ÀÑÌß×½.d“ü_ÀÑÌß×½,0)) / isnull(W_d“ü_—\Z.d“ü_—\Z, 0) * 100,1,0) "
		agstrSQL = agstrSQL & " 	  end  as d“ü_—\Z”ä "
	
		agstrSQL = agstrSQL & " 	, isnull(W_”„ã_—\Z.”„ã_—\Z, 0) - isnull(W_d“ü_—\Z.d“ü_—\Z, 0) as ‘e—˜_—\Z "
		agstrSQL = agstrSQL & " 	, isnull(W_”„ã_ÀÑ.”„ã_ÀÑ, 0) - "
		agstrSQL = agstrSQL & " 	  (isnull(W_d“ü_ÀÑ.d“ü_ÀÑ, 0) "
		agstrSQL = agstrSQL & " 	- isnull(W_d“ü_ÀÑÏ²Å½.d“ü_ÀÑÏ²Å½,0) "
		agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_ÀÑÌß×½.d“ü_ÀÑÌß×½,0)) as ‘e—˜_ÀÑ "
		agstrSQL = agstrSQL & " 	, case when (isnull(W_”„ã_—\Z.”„ã_—\Z, 0) - isnull(W_d“ü_—\Z.d“ü_—\Z, 0)) = 0 then 0 else "
		agstrSQL = agstrSQL & " 	  round((isnull(W_”„ã_ÀÑ.”„ã_ÀÑ, 0) - "
		agstrSQL = agstrSQL & " 	  (isnull(W_d“ü_ÀÑ.d“ü_ÀÑ, 0) "
		agstrSQL = agstrSQL & " 	- isnull(W_d“ü_ÀÑÏ²Å½.d“ü_ÀÑÏ²Å½,0) "
		agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_ÀÑÌß×½.d“ü_ÀÑÌß×½,0))) / "
		agstrSQL = agstrSQL & " 	 (isnull(W_”„ã_—\Z.”„ã_—\Z, 0) - isnull(W_d“ü_—\Z.d“ü_—\Z, 0)) * 100,1,0) "
		agstrSQL = agstrSQL & " 	  end  as ‘e—˜_—\Z”ä "
	
		agstrSQL = agstrSQL & " 	, isnull(W_lŒ”ï_—\Z.lŒ”ï_—\Z, 0) as lŒ”ï_—\Z "
		agstrSQL = agstrSQL & " 	, isnull(W_lŒ”ï_ÀÑ.lŒ”ï_ÀÑ, 0) as lŒ”ï_ÀÑ "
		agstrSQL = agstrSQL & " 	, case when (W_lŒ”ï_—\Z.lŒ”ï_—\Z) is null or  (W_lŒ”ï_—\Z.lŒ”ï_—\Z) = 0 then 0 else "
		agstrSQL = agstrSQL & " 	  round(isnull(W_lŒ”ï_ÀÑ.lŒ”ï_ÀÑ, 0) / isnull(W_lŒ”ï_—\Z.lŒ”ï_—\Z, 0) * 100,1,0) "
		agstrSQL = agstrSQL & " 	  end  as lŒ”ï_—\Z”ä "
	
		agstrSQL = agstrSQL & " 	, isnull(W_Œo”ï_—\Z.Œo”ï_—\Z, 0) as Œo”ï_—\Z "
		agstrSQL = agstrSQL & " 	, isnull(W_Œo”ï_ÀÑ.Œo”ï_ÀÑ, 0) "
		agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_Œo”ï_ÀÑ.d“ü_Œo”ï_ÀÑ, 0) "
		'agstrSQL = agstrSQL & " 	- isnull(W_d“ü_ÀÑÏ²Å½.d“ü_ÀÑÏ²Å½,0) "
		'agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_ÀÑÌß×½.d“ü_ÀÑÌß×½,0) as Œo”ï_ÀÑ "
		agstrSQL = agstrSQL & "     as Œo”ï_ÀÑ "
	
		agstrSQL = agstrSQL & " 	, case when (W_Œo”ï_—\Z.Œo”ï_—\Z) is null or (W_Œo”ï_—\Z.Œo”ï_—\Z) = 0 then 0 else "
		agstrSQL = agstrSQL & " 	  round((isnull(W_Œo”ï_ÀÑ.Œo”ï_ÀÑ, 0) "
		agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_Œo”ï_ÀÑ.d“ü_Œo”ï_ÀÑ, 0) "
		agstrSQL = agstrSQL & " 	- isnull(W_d“ü_ÀÑÏ²Å½.d“ü_ÀÑÏ²Å½,0) "
		agstrSQL = agstrSQL & " 	+ isnull(W_d“ü_ÀÑÌß×½.d“ü_ÀÑÌß×½,0)) / isnull(W_Œo”ï_—\Z.Œo”ï_—\Z, 0) * 100,1,0) "
		agstrSQL = agstrSQL & " 	  end  as Œo”ï_—\Z”ä "
	
		agstrSQL = agstrSQL & " 	, W_Šî–{.‘ÎÛŠúŠÔ "
	
		agstrSQL = agstrSQL & " from "
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@Šî–{@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
		agstrSQL = agstrSQL & " ( "
		
		agstrSQL = agstrSQL & "	select '" & agstrSessionID & "' as SESSIONID, '" & agstrWkTime & "' as ì¬“ú, M_“X•Ü.Šé‹ÆCD"
		agstrSQL = agstrSQL & "	, M_Šé‹Æ.Šé‹Æ—ªÌ AS Šé‹Æ–¼Ì"
		
		'Rev9.7.16 add 
		if agintout=0 then
			agstrsql = agstrsql & " , '' as ”NŒ“ú,'' as Œ,''as “ú,''as —j“ú,''as “VŒó "
		else
			agstrsql = agstrsql & " , ”NŒ“ú, Œ, “ú, —j“ú, WTB”NŒ“ú.“VŒó "
		end if
		'by Seike 
		
		select case agstrProcID
		case "gfr113"
			agstrSQL = agstrSQL & " , M_“X•Ü.“X•ÜCD "
			agstrSQL = agstrSQL & " , CASE WHEN M_“X•Ü.Šé‹ÆCD = M_SVR’S“–“X•Ü.Û¸Ş²İŠé‹ÆCD " 
			agstrSQL = agstrSQL & "   THEN M_“X•Ü.“X•Ü–¼Ì "
			agstrSQL = agstrSQL & "   ELSE M_“X•Ü.“X•Ü–¼Ì + '(' +M_Šé‹Æ.Šé‹Æ—ªÌ+')' end as “X•Ü–¼Ì "
		case else
			agstrSQL = agstrSQL & " , M_“X•Ü.“X•ÜCD, M_“X•Ü.“X•Ü–¼Ì "
		end select
	
		If CLng(agintBetu) = 0 Then
			' ŒŸõğŒ‚Éu‹Æ‘Ô•Êv‚ªİ’è‚³‚ê‚Ä‚¢‚éê‡
			agstrSQL = agstrSQL & "		, M_‹Æ‘Ô.‹Æ‘ÔCD as ¸ŞÙ°ÌßCD, M_‹Æ‘Ô.‹Æ‘Ô–¼Ì as ¸ŞÙ°Ìß–¼Ì, '‹Æ‘Ô•Ê' as o—Í’PˆÊ "
		Else
			If CLng(agintBetu) = 1 Then
				' ŒŸõğŒ‚Éu’n‹æ•Êv‚ªİ’è‚³‚ê‚Ä‚¢‚éê‡
				agstrSQL = agstrSQL & "		, M_’n‹æ.’n‹æCD as ¸ŞÙ°ÌßCD, M_’n‹æ.’n‹æ–¼Ì as ¸ŞÙ°Ìß–¼Ì, '’n‹æ•Ê' as o—Í’PˆÊ "
			else
				' ŒŸõğŒ‚ÉuFC¼Ş°•Êv‚ªİ’è‚³‚ê‚Ä‚¢‚éê‡
				
				'Rev9.7.16 update (’¼‰c“X‚à•\¦@ƒOƒ‹[ƒvCD=0)
				agstrSQL = agstrSQL & "		, CASE WHEN M_Šé‹Æ1.Šé‹ÆCD = M_“X•Ü.FCµ°Å°Šé‹ÆCD"
				agstrSQL = agstrSQL & "		 THEN M_Šé‹Æ1.Šé‹ÆCD "
				agstrSQL = agstrSQL & "		 ELSE 0 end as ¸ŞÙ°ÌßCD"
				agstrSQL = agstrSQL & "		, CASE WHEN M_Šé‹Æ1.Šé‹ÆCD = M_“X•Ü.FCµ°Å°Šé‹ÆCD"
				agstrSQL = agstrSQL & "		 THEN M_Šé‹Æ1.Šé‹Æ—ªÌ "
				agstrSQL = agstrSQL & "		 ELSE '’¼‰c“X' end as ¸ŞÙ°Ìß–¼Ì"
				agstrSQL = agstrSQL & "		, 'FC¼Ş°•Ê' as o—Í’PˆÊ "
				'by Seike
				
			end if
		End If
	
		agstrSQL = agstrSQL & " 		, '" & agstrKikan_F & "`" & agstrKikan_T & "' as ‘ÎÛŠúŠÔ "
		agstrSQL = agstrSQL & " ,M_“X•Ü.FCµ°Å°Šé‹ÆCD"
		
		agstrSQL = agstrSQL & " 	from M_Šé‹Æ left join (select * from M_“X•Ü where “X•Ü‹æ•ª = 0 " 
		agstrSQL = agstrSQL & " 	and	M_“X•Ü.Šé‹ÆCD IN (" & agintKigyoCd & ")" 
		agstrSQL = agstrSQL & " 	and	M_“X•Ü.Šé‹ÆCD IN (" & agintKigyoCd & ")" 
		if InStr(agintselTenpo, "NOSELECT") > 0 then	'‘I‘ğ–³‚µ‚ğ‘I‘ğ ‘ÎÛ‚Ì‘SŠé‹Æ‚ğ’Šo
		else
			agstrSQL = agstrSQL & " 	and	M_“X•Ü.“X•ÜCD IN ( " & agintselTenpo & ")"
		end if
	
		agstrSQL = agstrSQL & " 		) as M_“X•Ü on "
		agstrSQL = agstrSQL & " 		M_Šé‹Æ.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD "
		
		agstrSQL = agstrSQL & " left join A_“ú•Ê”„ãF on A_“ú•Ê”„ãF.Šé‹ÆCD=M_Šé‹Æ.Šé‹ÆCD "
		If CLng(agintBetu) = 0 Then
			' ŒŸõğŒ‚Éu‹Æ‘Ô•Êv‚ªİ’è‚³‚ê‚Ä‚¢‚éê‡
			agstrSQL = agstrSQL & "	inner join M_‹Æ‘Ô on "
			agstrSQL = agstrSQL & "		M_“X•Ü.Šé‹ÆCD = M_‹Æ‘Ô.Šé‹ÆCD and M_“X•Ü.‹Æ‘ÔCD = M_‹Æ‘Ô.‹Æ‘ÔCD "
		Else
			If CLng(agintBetu) = 1 Then
				' ŒŸõğŒ‚Éu’n‹æ•Êv‚ªİ’è‚³‚ê‚Ä‚¢‚éê‡
				agstrSQL = agstrSQL & "	inner join M_’n‹æ on "
				agstrSQL = agstrSQL & "		M_“X•Ü.Šé‹ÆCD = M_’n‹æ.Šé‹ÆCD and M_“X•Ü.’n‹æCD = M_’n‹æ.’n‹æCD "
			else
				' ŒŸõğŒ‚ÉuFC¼Ş°•Êv‚ªİ’è‚³‚ê‚Ä‚¢‚éê‡
				agstrSQL = agstrSQL & "	inner join M_Šé‹Æ as M_Šé‹Æ1 on "
				
				'Rev9.7.16 update
				agstrSQL = agstrSQL & "		M_“X•Ü.FCµ°Å°Šé‹ÆCD = M_Šé‹Æ1.Šé‹ÆCD or (M_“X•Ü.FCµ°Å°Šé‹ÆCD = 0 and M_“X•Ü.Šé‹ÆCD = M_Šé‹Æ1.Šé‹ÆCD)"
				'by Seike
				
			end if
		End If
		
		'Rev9.7.16 add
		'Œ“xæ“¾
		call csGetGetudo(agstrNengetu_F,agstrShimebi(3,0),agstrShimebi(1,0),agstrGetudoFrom)
		call csGetGetudo(agstrNengetu_T,agstrShimebi(3,0),agstrShimebi(1,0),agstrGetudoTo)
		

		if not agintout=0 then
		
			agstrSQL = agstrSQL & "		left join "
			agstrSQL = agstrSQL & "	((	select Šé‹ÆCD ,“X•ÜCD, convert(varchar,“VŒó) as “VŒó , ”„ã“ú as ”NŒ“ú , SUBSTRING(”„ã“ú, 6, 2) as Œ ,SUBSTRING(”„ã“ú, 9, 2) as “ú ,DATEPART(weekday,”„ã“ú) as —j“ú "
			agstrSQL = agstrSQL & " from A_“ú•Ê”„ãF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( A_“ú•Ê”„ãF.”„ã“ú >= '" & agstrNengetu_F & "' and A_“ú•Ê”„ãF.”„ã“ú <= '" & agstrNengetu_T & "' )) "
			agstrSQL = agstrSQL & "		union ( select W_”NŒ“ú’Šo.Šé‹ÆCD,W_”NŒ“ú’Šo.“X•ÜCD,W_”NŒ“ú’Šo.“VŒó,W_”NŒ“ú’Šo.”NŒ“ú,W_”NŒ“ú’Šo.Œ,W_”NŒ“ú’Šo.“ú,W_”NŒ“ú’Šo.—j“ú "
			agstrSQL = agstrSQL & " from (select Šé‹ÆCD ,“X•ÜCD,  '' as “VŒó,  ”„ã“ú as ”NŒ“ú, SUBSTRING(”„ã“ú, 6, 2) as Œ ,SUBSTRING(”„ã“ú, 9, 2) as “ú ,DATEPART(weekday,”„ã“ú) as —j“ú "
			agstrSQL = agstrSQL & " from A_“ú•Ê”„ã—\ZF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( A_“ú•Ê”„ã—\ZF.”„ã“ú >= '" & agstrNengetu_F & "' and A_“ú•Ê”„ã—\ZF.”„ã“ú <= '" & agstrNengetu_T & "' ) union "
			agstrSQL = agstrSQL & "			select Šé‹ÆCD ,“X•ÜCD,  '' as “VŒó,  ”NŒ“ú , SUBSTRING(”NŒ“ú, 6, 2) as Œ ,SUBSTRING(”NŒ“ú, 9, 2) as “ú ,DATEPART(weekday,”NŒ“ú) as —j“ú "
			agstrSQL = agstrSQL & " from B_‹Î‘ÓF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( B_‹Î‘ÓF.”NŒ“ú >= '" & agstrNengetu_F & "' and B_‹Î‘ÓF.”NŒ“ú <= '" & agstrNengetu_T & "' ) union "
			agstrSQL = agstrSQL & "			select Šé‹ÆCD ,“X•ÜCD,  '' as “VŒó,  ”NŒ“ú , SUBSTRING(”NŒ“ú, 6, 2) as Œ ,SUBSTRING(”NŒ“ú, 9, 2) as “ú ,DATEPART(weekday,”NŒ“ú) as —j“ú "
			agstrSQL = agstrSQL & " from E_lˆõ”z’uF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( E_lˆõ”z’uF.”NŒ“ú >= '" & agstrNengetu_F & "' and E_lˆõ”z’uF.”NŒ“ú <= '" & agstrNengetu_T & "' ) union "
			agstrSQL = agstrSQL & "			select Šé‹ÆCD ,“X•ÜCD,  '' as “VŒó,  ”NŒ“ú , SUBSTRING(”NŒ“ú, 6, 2) as Œ ,SUBSTRING(”NŒ“ú, 9, 2) as “ú ,DATEPART(weekday,”NŒ“ú) as —j“ú "
			agstrSQL = agstrSQL & " from F_Œo”ïÀÑF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( F_Œo”ïÀÑF.”NŒ“ú >= '" & agstrNengetu_F & "' and F_Œo”ïÀÑF.”NŒ“ú <= '" & agstrNengetu_T & "' ) union "
			agstrSQL = agstrSQL & "			select Šé‹ÆCD ,U‘Öæ“X•ÜCD as “X•ÜCD,  '' as “VŒó,  U‘Ö“ú as ”NŒ“ú , SUBSTRING(U‘Ö“ú, 6, 2) as Œ ,SUBSTRING(U‘Ö“ú, 9, 2) as “ú ,DATEPART(weekday,U‘Ö“ú) as —j“ú "
			agstrSQL = agstrSQL & " from G_U‘ÖF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( G_U‘ÖF.U‘Ö“ú >= '" & agstrNengetu_F & "' and G_U‘ÖF.U‘Ö“ú <= '" & agstrNengetu_T & "' ) union "
			agstrSQL = agstrSQL & "			select Šé‹ÆCD ,“X•ÜCD,  '' as “VŒó,  ¸Zd“ü“ú as ”NŒ“ú , SUBSTRING(¸Zd“ü“ú, 6, 2) as Œ ,SUBSTRING(¸Zd“ü“ú, 9, 2) as “ú ,DATEPART(weekday,¸Zd“ü“ú) as —j“ú "
			agstrSQL = agstrSQL & " from S_d“ü“`•[HF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( S_d“ü“`•[HF.¸Zd“ü“ú >= '" & agstrNengetu_F & "' and S_d“ü“`•[HF.¸Zd“ü“ú <= '" & agstrNengetu_T & "' ) "
			'Œo”ï—\Z‚Ì”NŒ“ú‚ğXSQL‚É’Ç‰Á

			call afGetkeihinengetu(xSQL)

			agstrSQL = agstrSQL & xSQL & " ) as W_”NŒ“ú’Šo "
			agstrSQL = agstrSQL & "	left join (	select Šé‹ÆCD ,“X•ÜCD, convert(varchar,“VŒó) as “VŒó , ”„ã“ú as ”NŒ“ú , SUBSTRING(”„ã“ú, 6, 2) as Œ ,SUBSTRING(”„ã“ú, 9, 2) as “ú ,DATEPART(weekday,”„ã“ú) as —j“ú "
			agstrSQL = agstrSQL & " from A_“ú•Ê”„ãF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( A_“ú•Ê”„ãF.”„ã“ú >= '" & agstrNengetu_F & "' and A_“ú•Ê”„ãF.”„ã“ú <= '" & agstrNengetu_T & "' ) "
			agstrSQL = agstrSQL & " ) as W_”NŒ“ú’ŠoSUB on W_”NŒ“ú’Šo.Šé‹ÆCD = W_”NŒ“ú’ŠoSUB.Šé‹ÆCD and W_”NŒ“ú’Šo.“X•ÜCD = W_”NŒ“ú’ŠoSUB.“X•ÜCD and W_”NŒ“ú’Šo.”NŒ“ú = W_”NŒ“ú’ŠoSUB.”NŒ“ú where W_”NŒ“ú’ŠoSUB.Šé‹ÆCD is null "
			
			agstrSQL = agstrSQL & "	) ) as WTB”NŒ“ú on M_“X•Ü.Šé‹ÆCD = WTB”NŒ“ú.Šé‹ÆCD and M_“X•Ü.“X•ÜCD = WTB”NŒ“ú.“X•ÜCD "
			
		end if
		'by Seike 
		
		select case agstrProcID
			case "gfr110"
				agstrSQL = agstrSQL & " 	where	M_“X•Ü.Šé‹ÆCD IN (" & agintKigyoCd & ")"
				
			case "gfr111"
				agstrSQL = agstrSQL & " 	where	M_“X•Ü.Šé‹ÆCD IN (" & agintKigyoCd & ")"
				agstrSQL = agstrSQL & " 	and M_“X•Ü.FCµ°Å°Šé‹ÆCD IN (" & agintUserKigyoCd & ")" 
	
			case "gfr112"
				agstrSQL = agstrSQL & " 	where	M_“X•Ü.Šé‹ÆCD IN (" & agintKigyoCd & ")"
				agstrSQL = agstrSQL & " 	and (M_“X•Ü.FC»Ş°Šé‹ÆCD IN (" & agintUserKigyoCd & ") or M_“X•Ü.Šé‹ÆCD IN (" & agintUserKigyoCd & "))" 
	
			case "gfr113" 
				agstrSQL = agstrSQL & "		inner join "
				agstrSQL = agstrSQL & "		M_SVR’S“–“X•Ü on "
				agstrSQL = agstrSQL & "		M_“X•Ü.Šé‹ÆCD = M_SVR’S“–“X•Ü.Šé‹ÆCD "
				agstrSQL = agstrSQL & "		and M_“X•Ü.“X•ÜCD = M_SVR’S“–“X•Ü.“X•ÜCD "
				agstrSQL = agstrSQL & "		where	M_SVR’S“–“X•Ü.Û¸Ş²İŠé‹ÆCD IN (" & agintUserKigyoCd & ")"
				agstrSQL = agstrSQL & "		and	M_SVR’S“–“X•Ü.Šé‹ÆCD IN (" & agintKigyoCd & ") "
		end select

		agstrSQL = agstrSQL & " ) as W_Šî–{ "

		agstrSQL = agstrSQL & " left join "
	
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@”„ãi—\Zjƒf[ƒ^@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
		agstrSQL = agstrSQL & " ( "
		
		'Rev9.7.16 add 
		if agintout=0 then
			agstrSQL = agstrSQL & " 	select	 A_“ú•Ê”„ã—\ZF.Šé‹ÆCD, A_“ú•Ê”„ã—\ZF.“X•ÜCD, sum(A_“ú•Ê”„ã—\ZF.‹àŠz) as ”„ã_—\Z "
		else
			agstrSQL = agstrSQL & " 	select	 A_“ú•Ê”„ã—\ZF.Šé‹ÆCD, A_“ú•Ê”„ã—\ZF.“X•ÜCD, sum(A_“ú•Ê”„ã—\ZF.‹àŠz) as ”„ã_—\Z , A_“ú•Ê”„ã—\ZF.”„ã“ú"
		end if
		'by Seike 
		
		agstrSQL = agstrSQL & " 	from	 A_“ú•Ê”„ã—\ZF "
		agstrSQL = agstrSQL & " 	where Šé‹ÆCD IN (" & agintKigyoCd & ")"
		agstrSQL = agstrSQL & " 	and (”„ã“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
		
		'Rev9.7.16 add 
		if agintout=0 then
			agstrSQL = agstrSQL & " 	Group by A_“ú•Ê”„ã—\ZF.Šé‹ÆCD, A_“ú•Ê”„ã—\ZF.“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	Group by A_“ú•Ê”„ã—\ZF.Šé‹ÆCD, A_“ú•Ê”„ã—\ZF.“X•ÜCD , A_“ú•Ê”„ã—\ZF.”„ã“ú "
		end if
		'by Seike 
		
		agstrSQL = agstrSQL & " ) as W_”„ã_—\Z on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_”„ã_—\Z.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_”„ã_—\Z.“X•ÜCD "
		
		'Rev9.7.16 add 
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_”„ã_—\Z.”„ã“ú  "
		end if
		'by Seike 
		
		agstrSQL = agstrSQL & " left join "
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@”„ãiÀÑjƒf[ƒ^@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡

		agstrSQL = agstrSQL & " ( "
		
		'Rev9.7.16 add 
		if agintout=0 then
			agstrSQL = agstrSQL & " 	select	A_“ú•Ê”„ãF.Šé‹ÆCD, A_“ú•Ê”„ãF.“X•ÜCD, sum(A_“ú•Ê”„ãF.ƒ”„ã) as ”„ã_ÀÑ "
		else
			agstrSQL = agstrSQL & " 	select	A_“ú•Ê”„ãF.Šé‹ÆCD, A_“ú•Ê”„ãF.“X•ÜCD, sum(A_“ú•Ê”„ãF.ƒ”„ã) as ”„ã_ÀÑ , A_“ú•Ê”„ãF.”„ã“ú "
		end if
		'by Seike 
		
		agstrSQL = agstrSQL & " 	from	A_“ú•Ê”„ãF "
		agstrSQL = agstrSQL & " 	where Šé‹ÆCD IN (" & agintKigyoCd & ")"
		agstrSQL = agstrSQL & " 	and (”„ã“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
		
		'Rev9.7.16 add 
		if agintout=0 then
			agstrSQL = agstrSQL & " 	Group by A_“ú•Ê”„ãF.Šé‹ÆCD, A_“ú•Ê”„ãF.“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	Group by A_“ú•Ê”„ãF.Šé‹ÆCD, A_“ú•Ê”„ãF.“X•ÜCD ,A_“ú•Ê”„ãF.”„ã“ú"
		end if
		'by Seike 
		
		agstrSQL = agstrSQL & " ) as W_”„ã_ÀÑ on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_”„ã_ÀÑ.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_”„ã_ÀÑ.“X•ÜCD  "
		
		'Rev9.7.16 add 
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_”„ã_ÀÑ.”„ã“ú  "
		end if
		'by Seike 
				
		agstrSQL = agstrSQL & " left join "
		
		
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@d“üi—\Zjƒf[ƒ^@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡

		agstrSQL = agstrSQL & " ( "
	
		''d“üi—\Zjƒf[ƒ^
		agstrGetudoWk = agstrGetudoFrom
		'ˆ—‚·‚éŒ“x‚ªˆê‚È‚ç
		if agstrGetudoTo = agstrGetudoFrom then

			call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
			
			' ˆ—‘ÎÛ“ú‚ª‚PƒJŒ‚ÅŠúŠÔWŒv‘I‘ğ‚È‚ç‚Î
			
			If agstrNengetu_T = agstrDateT and agstrNengetu_F = agstrDateF and agintout =0 Then
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as d“ü_—\Z "	
			else
				'ˆ—‘ÎÛ“ú‚ªŒ––“úˆÈŠO‚Ì“ú•t‚ÌA‚à‚µ‚­‚Í“ú•ÊWŒv‚Ìê‡
				apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
				If CLng(agintMarumeKubun) = 0 Then
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
						agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
					Else
						' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
						agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				if agintout=0 then
					agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrNengetu_T))+1
				end if
				agstrMatuzitu = agstrDateT
				agstrSQL = agstrSQL & " 	end as d“ü_—\Z "
			End If
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and Œo”ï‹æ•ª = 2  "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  "
		'ˆ—‚·‚éŒ“x‚ªˆÙ‚È‚é‚È‚ç(if not agstrGetudoTo = agstrGetudoFrom)
		else
			
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select	wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD ,sum(wk_F_Œo”ï—\ZF.d“ü_—\Z) as d“ü_—\Z "
			else
				agstrSQL = agstrSQL & " 	select	wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD ,sum(wk_F_Œo”ï—\ZF.d“ü_—\Z) as d“ü_—\Z ,wk_F_Œo”ï—\ZF.’÷‚ßŠJn, wk_F_Œo”ï—\ZF.’÷‚ßI—¹ "
			end if
			
			agstrSQL = agstrSQL & " 	from ( "
			
			call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
			apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  , '" & agstrDateF & "' as ’÷‚ßŠJn, '" & agstrDateT & "' as ’÷‚ßI—¹"
			end if
			if agstrDateF = agstrNengetu_F then
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as d“ü_—\Z "	
			else
				' ˆ—‘ÎÛ“ú‚ªŒ‰“úˆÈŠO‚Ì“ú•t‚Ìê‡
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				If CLng(agintMarumeKubun) = 0 Then
					' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
						agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
					Else
						' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
						agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
						' ‘ÎÛ“ú”‚ğæ“¾iŠJnŠúŠÔ`Œ––j
				'Rev9.7.16 update
				'agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrDateT)) + 1
				if agintout=0 then
					agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrDateT)) + 1
				end if
				agstrMatuzitu = agstrDateT
				agstrSQL = agstrSQL & " end as d“ü_—\Z " 
			end if
			agstrMatuzitu = agstrDateT
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and Œo”ï‹æ•ª = 2  "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  "
			
			agstrWk_Date = agstrNengetu_F
			
			Do 
				agstrWk_Date = DateAdd("m" , 1, agstrWk_Date)
			
				call csGetGetudo(agstrWk_Date,agstrShimebi(3,0),agstrShimebi(1,0),agstrGetudoWk)	'Œ“xæ“¾
				
				agstrSQL = agstrSQL & " 	Union ALL "
				
				if agstrGetudoWk = agstrGetudoTo then
					'Rev9.7.16 add

					'by Seike
					call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
					
					'‘ÎÛ“ú”‚ğæ“¾
					apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
					
					' Œo”ï—\Z‚©‚çlŒ”ï‚ğæ“¾
					'Rev9.7.16 update
					'agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					if agintout =0 then
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					else
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD , '" & agstrDateF & "' as ’÷‚ßŠJn, '" & agstrDateT & "' as ’÷‚ßI—¹"
					end if
					'by Seike
					If agstrNengetu_T = agstrDateT Then
						' ˆ—‘ÎÛ“ú‚ªŒ––“ú‚È‚ç‚Î
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as d“ü_—\Z "
					Else
						' ˆ—‘ÎÛ“ú‚ªŒ––“úˆÈŠO‚Ì“ú•t‚Ìê‡
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						If CLng(agintMarumeKubun) = 0 Then
							' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
							agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
						Else
							If CLng(agintMarumeKubun) = 1 Then
								' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
								agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
							Else
								' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
								agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
							End If
						End If
						' ‘ÎÛ“ú”‚ğæ“¾iŒ‰`I—¹ŠúŠÔj
						'Rev9.7.16 update
						'agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu_T)) + 1
						if agintout=0 then
							agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu_T)) + 1
						end if
						'by Seike

						agstrSQL = agstrSQL & " 	end as d“ü_—\Z "
					End If

					agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
					agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and Œo”ï‹æ•ª = 2  "
					agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
					agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
					agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
					agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
					'Rev9.7.16 update
					'agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					if agintout=0 then
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					else
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					end if
					'by Seike
				else	'“ú•Ê‚Ì‚Í’Ê‚ç‚È‚¢
						call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
						'‘ÎÛ“ú”‚ğæ“¾
						apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as d“ü_—\Z "
						agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
						agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and Œo”ï‹æ•ª = 2  "
						agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
						agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
						agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
						agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					
				end if

				'by Seike
			Loop While agstrGetudoWk <> agstrGetudoTo
			agstrSQL = agstrSQL & " 	) as wk_F_Œo”ï—\ZF "
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	group by wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD "
			if agintout = 0 then
				agstrSQL = agstrSQL & " 	group by wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	group by wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD ,wk_F_Œo”ï—\ZF.’÷‚ßŠJn,wk_F_Œo”ï—\ZF.’÷‚ßI—¹"
			end if
		end if
		agstrSQL = agstrSQL & " ) as W_d“ü_—\Z on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_d“ü_—\Z.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_d“ü_—\Z.“X•ÜCD "
		'Rev9.7.16 add
		if not agintout=0 then
			if not agstrGetudoTo = agstrGetudoFrom then
			agstrSQL = agstrSQL & " and	(W_Šî–{.”NŒ“ú >= W_d“ü_—\Z.’÷‚ßŠJn and W_Šî–{.”NŒ“ú <= W_d“ü_—\Z.’÷‚ßI—¹) "
			end if
		end if
		
		agstrSQL = agstrSQL & " left join "

'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@d“üiÀÑjƒf[ƒ^@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡

		agstrSQL = agstrSQL & " ( "
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	select	S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	select	S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	select	S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD ,S_d“ü“`•[HF.¸Zd“ü“ú "
		end if
		'by Seike
		'‹àŠz•\¦‹æ•ª=“X•Ü‹àŠz or gfr111(FC¼Ş°)‚Í“X•Ü“`•[‡Œv‹àŠz or ƒƒOƒCƒ“‚ª“X•Ü‚Ì
		''If CLng(agintSiireKbn) = 1 or agstrProcID = "gfr111" or agintTenpoKbn = 0 Then
		If CLng(agintSiireKbn) = 1 or (agstrProcID = "gfr111" and agstrProcID <> "gfr112") or agintTenpoKbn = 0 Then
			agstrSQL = agstrSQL & " 		, sum(case when S_d“ü“`•[HF.“`•[‹æ•ª = 1 then -1 else 1 end * "
			agstrSQL = agstrSQL & " 		  S_d“ü“`•[HF.“X•Ü“`•[‡Œv‹àŠz) as d“ü_ÀÑ "
		else
			agstrSQL = agstrSQL & " 		, sum(case when S_d“ü“`•[HF.“`•[‹æ•ª = 1 then -1 else 1 end * "
			agstrSQL = agstrSQL & " 			S_d“ü“`•[HF.“`•[‡Œv‹àŠz ) as d“ü_ÀÑ "
		end if
	
		agstrSQL = agstrSQL & " 	from	S_d“ü“`•[HF inner join ( "
		agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and Œo”ï‹æ•ª <> 1 "
		agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
		agstrSQL = agstrSQL & " 		S_d“ü“`•[HF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and S_d“ü“`•[HF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
		agstrSQL = agstrSQL & " 	left join M_“X•Ü on "
		agstrSQL = agstrSQL & " 		S_d“ü“`•[HF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD and S_d“ü“`•[HF.“X•ÜCD = M_“X•Ü.“X•ÜCD "
		agstrSQL = agstrSQL & " 	where S_d“ü“`•[HF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
		agstrSQL = agstrSQL & " 	and ( S_d“ü“`•[HF.¸Zd“ü“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	group by S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	group by S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	group by S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD, S_d“ü“`•[HF.¸Zd“ü“ú " '¸Zd“ü“ú
		end if
		'by Seike
		agstrSQL = agstrSQL & " ) as W_d“ü_ÀÑ on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_d“ü_ÀÑ.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_d“ü_ÀÑ.“X•ÜCD "
		'Rev9.7.16 add
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_d“ü_ÀÑ.¸Zd“ü“ú "
		end if
		'by Seike
		agstrSQL = agstrSQL & " left join "
			
		'' d“üiÀÑjƒf[ƒ^iG_U‘ÖÏ²Å½j
		agstrSQL = agstrSQL & " ( "
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & "		SELECT  Šé‹ÆCD, U‘ÖŒ³“X•ÜCD as “X•ÜCD,  sum(U‘Ö‹àŠz) as d“ü_ÀÑÏ²Å½ "
		if agintout=0 then
			agstrSQL = agstrSQL & "		SELECT  Šé‹ÆCD, U‘ÖŒ³“X•ÜCD as “X•ÜCD,  sum(U‘Ö‹àŠz) as d“ü_ÀÑÏ²Å½ "
		else
			agstrSQL = agstrSQL & "		SELECT  Šé‹ÆCD, U‘ÖŒ³“X•ÜCD as “X•ÜCD,  sum(U‘Ö‹àŠz) as d“ü_ÀÑÏ²Å½ , U‘Ö“ú "
		end if
		'by Seike
		agstrSQL = agstrSQL & " 	FROM    G_U‘ÖF "
		agstrSQL = agstrSQL & " 	where   Šé‹ÆCD IN (" & agintKigyoCd & ")"
		agstrSQL = agstrSQL & " 	and		(U‘Ö“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, U‘ÖŒ³“X•ÜCD "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, U‘ÖŒ³“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, U‘ÖŒ³“X•ÜCD , U‘Ö“ú "
		end if
		'by Seike
		agstrSQL = agstrSQL & " ) as W_d“ü_ÀÑÏ²Å½ on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_d“ü_ÀÑÏ²Å½.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_d“ü_ÀÑÏ²Å½.“X•ÜCD  "
		'Rev9.7.16 add
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_d“ü_ÀÑÏ²Å½.U‘Ö“ú "
		end if
		'by Seike
		agstrSQL = agstrSQL & " left join "
	
		' d“üiÀÑjƒf[ƒ^iG_U‘ÖÌß×½j
		agstrSQL = agstrSQL & " ( "
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	SELECT	Šé‹ÆCD, U‘Öæ“X•ÜCD as “X•ÜCD,  sum(U‘Ö‹àŠz) as d“ü_ÀÑÌß×½ "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	SELECT	Šé‹ÆCD, U‘Öæ“X•ÜCD as “X•ÜCD,  sum(U‘Ö‹àŠz) as d“ü_ÀÑÌß×½ "
		else
			agstrSQL = agstrSQL & " 	SELECT	Šé‹ÆCD, U‘Öæ“X•ÜCD as “X•ÜCD,  sum(U‘Ö‹àŠz) as d“ü_ÀÑÌß×½ , U‘Ö“ú"
		end if
		'by Seike

		agstrSQL = agstrSQL & " 	FROM    G_U‘ÖF "
		agstrSQL = agstrSQL & " 	where   Šé‹ÆCD IN (" & agintKigyoCd & ")"
		agstrSQL = agstrSQL & " 	and		(U‘Ö“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, U‘Öæ“X•ÜCD "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, U‘Öæ“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, U‘Öæ“X•ÜCD , U‘Ö“ú"
		end if
		'by Seike
		agstrSQL = agstrSQL & " ) as W_d“ü_ÀÑÌß×½ on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_d“ü_ÀÑÌß×½.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_d“ü_ÀÑÌß×½.“X•ÜCD "
		'Rev9.7.16 add
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_d“ü_ÀÑÌß×½.U‘Ö“ú "
		end if
		'by Seike
		

		agstrSQL = agstrSQL & " left join "

'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@lŒ”ïQ—\Z@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡	
		
		agstrSQL = agstrSQL & " ( "
		If CLng(agintYosanKbn) = 0 Then
			'' lŒ”ï—\Zi¼ÌÄj
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	SELECT	Šé‹ÆCD, “X•ÜCD,  sum(lŒ”ï) as lŒ”ï_—\Z  "
			if agintout=0 then
				agstrSQL = agstrSQL & " 	SELECT	Šé‹ÆCD, “X•ÜCD,  sum(lŒ”ï) as lŒ”ï_—\Z  "
			else
				agstrSQL = agstrSQL & " 	SELECT	Šé‹ÆCD, “X•ÜCD , sum(lŒ”ï) as lŒ”ï_—\Z , ”NŒ“ú "'”NŒ“ú
			end if
			'by Seike
			agstrSQL = agstrSQL & " 	FROM    E_lˆõ”z’uF "
			agstrSQL = agstrSQL & " 	where   Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and		(”NŒ“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, “X•ÜCD "
			if agintout=0 then
				agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, “X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	group by Šé‹ÆCD, “X•ÜCD  ,”NŒ“ú"'”NŒ“ú
			end if
			'by Seike
		else
		
		''lŒ”ï—\ZiŒo”ïj 
		agstrGetudoWk = agstrGetudoFrom
		'ˆ—‚·‚éŒ“x‚ªˆê‚È‚ç
		if agstrGetudoTo = agstrGetudoFrom then

			call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
			
			' ˆ—‘ÎÛ“ú‚ª‚PƒJŒ‚ÅŠúŠÔWŒv‘I‘ğ‚È‚ç‚Î
			
			If agstrNengetu_T = agstrDateT and agstrNengetu_F = agstrDateF and agintout =0 Then
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as lŒ”ï_—\Z "	
			else
				'ˆ—‘ÎÛ“ú‚ªŒ––“úˆÈŠO‚Ì“ú•t‚ÌA‚à‚µ‚­‚Í“ú•ÊWŒv‚Ìê‡
				apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
				If CLng(agintMarumeKubun) = 0 Then
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
						agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
					Else
						' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
						agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				if agintout=0 then
					agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrNengetu_T))+1
				end if
				agstrMatuzitu = agstrDateT
				agstrSQL = agstrSQL & " 	end as lŒ”ï_—\Z "
			End If
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 1 "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  "
		'ˆ—‚·‚éŒ“x‚ªˆÙ‚È‚é‚È‚ç(if not agstrGetudoTo = agstrGetudoFrom)
		else
			
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select	wk_F_lŒ”ï—\ZF.Šé‹ÆCD, wk_F_lŒ”ï—\ZF.“X•ÜCD ,sum(wk_F_lŒ”ï—\ZF.lŒ”ï_—\Z) as lŒ”ï_—\Z "
			else
				agstrSQL = agstrSQL & " 	select	wk_F_lŒ”ï—\ZF.Šé‹ÆCD, wk_F_lŒ”ï—\ZF.“X•ÜCD ,sum(wk_F_lŒ”ï—\ZF.lŒ”ï_—\Z) as lŒ”ï_—\Z ,wk_F_lŒ”ï—\ZF.’÷‚ßŠJn, wk_F_lŒ”ï—\ZF.’÷‚ßI—¹ "
			end if
			
			agstrSQL = agstrSQL & " 	from ( "
			
			call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
			apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  , '" & agstrDateF & "' as ’÷‚ßŠJn, '" & agstrDateT & "' as ’÷‚ßI—¹"
			end if
			if agstrDateF = agstrNengetu_F then
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as lŒ”ï_—\Z "	
			else
				' ˆ—‘ÎÛ“ú‚ªŒ‰“úˆÈŠO‚Ì“ú•t‚Ìê‡
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				If CLng(agintMarumeKubun) = 0 Then
					' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
						agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
					Else
						' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
						agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
						' ‘ÎÛ“ú”‚ğæ“¾iŠJnŠúŠÔ`Œ––j
				'Rev9.7.16 update
				'agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrDateT)) + 1
				if agintout=0 then
					agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrDateT)) + 1
				end if
				agstrMatuzitu = agstrDateT
				agstrSQL = agstrSQL & " end as lŒ”ï_—\Z " 
			end if
			
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 1 "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  "
			
			agstrWk_Date = agstrNengetu_F
			
			Do 
				agstrWk_Date = DateAdd("m" , 1, agstrWk_Date)
			
				call csGetGetudo(agstrWk_Date,agstrShimebi(3,0),agstrShimebi(1,0),agstrGetudoWk)	'Œ“xæ“¾
				
				agstrSQL = agstrSQL & " 	Union ALL "
				
				if agstrGetudoWk = agstrGetudoTo then
					'Rev9.7.16 add

					'by Seike
					call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
					
					'‘ÎÛ“ú”‚ğæ“¾
					apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
					
					' Œo”ï—\Z‚©‚çlŒ”ï‚ğæ“¾
					'Rev9.7.16 update
					'agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					if agintout =0 then
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					else
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD , '" & agstrDateF & "' as ’÷‚ßŠJn, '" & agstrDateT & "' as ’÷‚ßI—¹"
					end if
					'by Seike
					If agstrNengetu_T = agstrDateT Then
						' ˆ—‘ÎÛ“ú‚ªŒ––“ú‚È‚ç‚Î
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as lŒ”ï_—\Z "
					Else
						' ˆ—‘ÎÛ“ú‚ªŒ––“úˆÈŠO‚Ì“ú•t‚Ìê‡
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						If CLng(agintMarumeKubun) = 0 Then
							' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
							agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
						Else
							If CLng(agintMarumeKubun) = 1 Then
								' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
								agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
							Else
								' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
								agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
							End If
						End If
						' ‘ÎÛ“ú”‚ğæ“¾iŒ‰`I—¹ŠúŠÔj
						'Rev9.7.16 update
						'agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu_T)) + 1
						if agintout=0 then
							agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu_T)) + 1
						end if
						'by Seike
						agstrSQL = agstrSQL & " 	end as lŒ”ï_—\Z "
					End If
					agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
					agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 1 "
					agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
					agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
					agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
					agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
					'Rev9.7.16 update
					'agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					if agintout=0 then
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					else
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					end if
					'by Seike
				else	'“ú•Ê‚Ì‚Í’Ê‚ç‚È‚¢
						call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
						'‘ÎÛ“ú”‚ğæ“¾
						apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as lŒ”ï_—\Z "
						agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
						agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 1 "
						agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
						agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
						agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
						agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					
				end if

				'by Seike
			Loop While agstrGetudoWk <> agstrGetudoTo
			agstrSQL = agstrSQL & " 	) as wk_F_lŒ”ï—\ZF "
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	group by wk_F_lŒ”ï—\ZF.Šé‹ÆCD, wk_F_lŒ”ï—\ZF.“X•ÜCD "
			if agintout = 0 then
				agstrSQL = agstrSQL & " 	group by wk_F_lŒ”ï—\ZF.Šé‹ÆCD, wk_F_lŒ”ï—\ZF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	group by wk_F_lŒ”ï—\ZF.Šé‹ÆCD, wk_F_lŒ”ï—\ZF.“X•ÜCD ,wk_F_lŒ”ï—\ZF.’÷‚ßŠJn,wk_F_lŒ”ï—\ZF.’÷‚ßI—¹"
			end if
		end if
		end if
		agstrSQL = agstrSQL & " ) as W_lŒ”ï_—\Z on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_lŒ”ï_—\Z.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_lŒ”ï_—\Z.“X•ÜCD "
		'Rev9.7.16 add
		if not agintout=0 then
		
			If CLng(agintYosanKbn) = 0 Then
				agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_lŒ”ï_—\Z.”NŒ“ú "
			else
				if not agstrGetudoTo = agstrGetudoFrom then
					agstrSQL = agstrSQL & " and	(W_Šî–{.”NŒ“ú >= W_lŒ”ï_—\Z.’÷‚ßŠJn and W_Šî–{.”NŒ“ú <= W_lŒ”ï_—\Z.’÷‚ßI—¹) "
				end if
			end if
		end if
		'by Seike
		agstrSQL = agstrSQL & " left join "
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@lŒ”ïQÀÑ@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡	

		agstrSQL = agstrSQL & " ( "
		If CLng(agintJissekiKbn) = 0 Then
			''lŒ”ïÀÑi‹Î‘ÓÀÑ)
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	select B_“ú•ÊÀ“­ŠÔF.Šé‹ÆCD, B_“ú•ÊÀ“­ŠÔF.“X•ÜCD, sum(B_“ú•ÊÀ“­ŠÔF.lŒ”ï) as lŒ”ï_ÀÑ "
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select B_“ú•ÊÀ“­ŠÔF.Šé‹ÆCD, B_“ú•ÊÀ“­ŠÔF.“X•ÜCD, sum(B_“ú•ÊÀ“­ŠÔF.lŒ”ï) as lŒ”ï_ÀÑ "
			else
				agstrSQL = agstrSQL & " 	select B_“ú•ÊÀ“­ŠÔF.Šé‹ÆCD, B_“ú•ÊÀ“­ŠÔF.“X•ÜCD, sum(B_“ú•ÊÀ“­ŠÔF.lŒ”ï) as lŒ”ï_ÀÑ , B_“ú•ÊÀ“­ŠÔF.”NŒ“ú"
			end if
			'by Seike
			agstrSQL = agstrSQL & " 	from	B_“ú•ÊÀ“­ŠÔF "
			agstrSQL = agstrSQL & " 	where Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and (”NŒ“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	group by B_“ú•ÊÀ“­ŠÔF.Šé‹ÆCD, B_“ú•ÊÀ“­ŠÔF.“X•ÜCD "
			if agintout=0 then
				agstrSQL = agstrSQL & " 	group by B_“ú•ÊÀ“­ŠÔF.Šé‹ÆCD, B_“ú•ÊÀ“­ŠÔF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	group by B_“ú•ÊÀ“­ŠÔF.Šé‹ÆCD, B_“ú•ÊÀ“­ŠÔF.“X•ÜCD , B_“ú•ÊÀ“­ŠÔF.”NŒ“ú"
			end if
			'by Seike
		else
			'lŒ”ïÀÑiŒo”ïj
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	select	F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD, sum(F_Œo”ïÀÑF.ÀÑ‹àŠz) as lŒ”ï_ÀÑ " 
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select	F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD, sum(F_Œo”ïÀÑF.ÀÑ‹àŠz) as lŒ”ï_ÀÑ " 
			else
				agstrSQL = agstrSQL & " 	select	F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD, sum(F_Œo”ïÀÑF.ÀÑ‹àŠz) as lŒ”ï_ÀÑ ,F_Œo”ïÀÑF.”NŒ“ú" 
			end if
			'by Seike
			agstrSQL = agstrSQL & " 	from	F_Œo”ïÀÑF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 1 "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ïÀÑF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ïÀÑF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ïÀÑF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and (F_Œo”ïÀÑF.”NŒ“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	group by F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD "
			if agintout=0 then
				agstrSQL = agstrSQL & " 	group by F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	group by F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD, F_Œo”ïÀÑF.”NŒ“ú"
			end if
			'by Seike
		end if
		agstrSQL = agstrSQL & " ) as W_lŒ”ï_ÀÑ on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_lŒ”ï_ÀÑ.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_lŒ”ï_ÀÑ.“X•ÜCD  "
		'Rev9.7.16 add
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_lŒ”ï_ÀÑ.”NŒ“ú "
		end if
		'by Seike

		agstrSQL = agstrSQL & " left join "
	
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@Œo”ïQ—\Z@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡

		''d“üi—\Zjƒf[ƒ^
		agstrSQL = agstrSQL & " ( "
		agstrGetudoWk = agstrGetudoFrom
		'ˆ—‚·‚éŒ“x‚ªˆê‚È‚ç
		if agstrGetudoTo = agstrGetudoFrom then

			call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
			
			' ˆ—‘ÎÛ“ú‚ª‚PƒJŒ‚ÅŠúŠÔWŒv‘I‘ğ‚È‚ç‚Î
			
			If agstrNengetu_T = agstrDateT and agstrNengetu_F = agstrDateF and agintout =0 Then
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as Œo”ï_—\Z "	
			else
				'ˆ—‘ÎÛ“ú‚ªŒ––“úˆÈŠO‚Ì“ú•t‚ÌA‚à‚µ‚­‚Í“ú•ÊWŒv‚Ìê‡
				apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
				If CLng(agintMarumeKubun) = 0 Then
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
						agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
					Else
						' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
						agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				if agintout=0 then
					agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrNengetu_T))+1
				end if
				agstrMatuzitu = agstrDateT
				agstrSQL = agstrSQL & " 	end as Œo”ï_—\Z "
			End If
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 0 and Œo”ï‹æ•ª = 1 "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  "
		'ˆ—‚·‚éŒ“x‚ªˆÙ‚È‚é‚È‚ç(if not agstrGetudoTo = agstrGetudoFrom)
		else
			
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select	wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD ,sum(wk_F_Œo”ï—\ZF.Œo”ï_—\Z) as Œo”ï_—\Z "
			else
				agstrSQL = agstrSQL & " 	select	wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD ,sum(wk_F_Œo”ï—\ZF.Œo”ï_—\Z) as Œo”ï_—\Z ,wk_F_Œo”ï—\ZF.’÷‚ßŠJn, wk_F_Œo”ï—\ZF.’÷‚ßI—¹ "
			end if
			
			agstrSQL = agstrSQL & " 	from ( "
			
			call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
			apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
			if agintout=0 then
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  , '" & agstrDateF & "' as ’÷‚ßŠJn, '" & agstrDateT & "' as ’÷‚ßI—¹"
			end if
			if agstrDateF = agstrNengetu_F then
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as Œo”ï_—\Z "	
			else
				' ˆ—‘ÎÛ“ú‚ªŒ‰“úˆÈŠO‚Ì“ú•t‚Ìê‡
				agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
				If CLng(agintMarumeKubun) = 0 Then
					' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
						agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
					Else
						' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
						agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
						' ‘ÎÛ“ú”‚ğæ“¾iŠJnŠúŠÔ`Œ––j
				'Rev9.7.16 update
				'agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrDateT)) + 1
				if agintout=0 then
					agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrNengetu_F, agstrDateT)) + 1
				end if
				agstrMatuzitu = agstrDateT
				agstrSQL = agstrSQL & " end as Œo”ï_—\Z " 
			end if
			
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 0 and Œo”ï‹æ•ª = 1 "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD  "
			
			agstrWk_Date = agstrNengetu_F
			
			Do 
				agstrWk_Date = DateAdd("m" , 1, agstrWk_Date)
			
				call csGetGetudo(agstrWk_Date,agstrShimebi(3,0),agstrShimebi(1,0),agstrGetudoWk)	'Œ“xæ“¾
				
				agstrSQL = agstrSQL & " 	Union ALL "
				
				if agstrGetudoWk = agstrGetudoTo then
					'Rev9.7.16 add

					'by Seike
					call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
					
					'‘ÎÛ“ú”‚ğæ“¾
					apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
					
					' Œo”ï—\Z‚©‚çlŒ”ï‚ğæ“¾
					'Rev9.7.16 update
					'agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					if agintout =0 then
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					else
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD , '" & agstrDateF & "' as ’÷‚ßŠJn, '" & agstrDateT & "' as ’÷‚ßI—¹"
					end if
					'by Seike
					If agstrNengetu_T = agstrDateT Then
						' ˆ—‘ÎÛ“ú‚ªŒ––“ú‚È‚ç‚Î
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as Œo”ï_—\Z "
					Else
						' ˆ—‘ÎÛ“ú‚ªŒ––“úˆÈŠO‚Ì“ú•t‚Ìê‡
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						If CLng(agintMarumeKubun) = 0 Then
							' ŠÛ‚ß‹æ•ª‚ªlÌŒÜ“ü‚Ìê‡
							agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
						Else
							If CLng(agintMarumeKubun) = 1 Then
								' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
								agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
							Else
								' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
								agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
							End If
						End If
						' ‘ÎÛ“ú”‚ğæ“¾iŒ‰`I—¹ŠúŠÔj
						'Rev9.7.16 update
						'agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu_T)) + 1
						if agintout=0 then
							agstrSQL = agstrSQL & " * " & CLng(DateDiff("d", agstrDateF, agstrNengetu_T)) + 1
						end if
						'by Seike
						agstrSQL = agstrSQL & " 	end as Œo”ï_—\Z "
					End If
					agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
					agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 0 and Œo”ï‹æ•ª = 1 "
					agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
					agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
					agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
					agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
					'Rev9.7.16 update
					'agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					if agintout=0 then
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					else
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					end if
					'by Seike
				else	'“ú•Ê‚Ì‚Í’Ê‚ç‚È‚¢
						call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
						'‘ÎÛ“ú”‚ğæ“¾
						apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
						agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
						agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
						agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz) end as Œo”ï_—\Z "
						agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
						agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 0 and Œo”ï‹æ•ª = 1 "
						agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
						agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
						agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
						agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
						agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
					
				end if

				'by Seike
			Loop While agstrGetudoWk <> agstrGetudoTo
			agstrSQL = agstrSQL & " 	) as wk_F_Œo”ï—\ZF "
			'Rev9.7.16 update
			'agstrSQL = agstrSQL & " 	group by wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD "
			if agintout = 0 then
				agstrSQL = agstrSQL & " 	group by wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD "
			else
				agstrSQL = agstrSQL & " 	group by wk_F_Œo”ï—\ZF.Šé‹ÆCD, wk_F_Œo”ï—\ZF.“X•ÜCD ,wk_F_Œo”ï—\ZF.’÷‚ßŠJn,wk_F_Œo”ï—\ZF.’÷‚ßI—¹"
			end if
		end if
		agstrSQL = agstrSQL & " ) as W_Œo”ï_—\Z on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_Œo”ï_—\Z.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_Œo”ï_—\Z.“X•ÜCD "
		'Rev9.7.16 add
		if not agintout=0 then
			if not agstrGetudoTo = agstrGetudoFrom then
			agstrSQL = agstrSQL & " and	(W_Šî–{.”NŒ“ú >= W_Œo”ï_—\Z.’÷‚ßŠJn and W_Šî–{.”NŒ“ú <= W_Œo”ï_—\Z.’÷‚ßI—¹) "
			end if
		end if
		
		agstrSQL = agstrSQL & " left join "
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@Œo”ïQÀÑ@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
		''Œo”ï_ÀÑiŒo”ïÀÑj
		agstrSQL = agstrSQL & " ( "
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	select	F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD, sum(F_Œo”ïÀÑF.ÀÑ‹àŠz) as Œo”ï_ÀÑ "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	select	F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD, CASE WHEN sum(F_Œo”ïÀÑF.ÀÑ‹àŠz)<>Sum(o‹à–¾×.Á”ïÅ) THEN sum(F_Œo”ïÀÑF.ÀÑ‹àŠz) * 100 / (100+" & apcurZei & ") ELSE sum(F_Œo”ïÀÑF.ÀÑ‹àŠz)-Sum(o‹à–¾×.Á”ïÅ) END as Œo”ï_ÀÑ "
		else
			agstrSQL = agstrSQL & " 	select	F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD, Case when sum(F_Œo”ïÀÑF.ÀÑ‹àŠz)<>Sum(o‹à–¾×.Á”ïÅ) THEN sum(F_Œo”ïÀÑF.ÀÑ‹àŠz) * 100 / (100+" & apcurZei & ") ELSE sum(F_Œo”ïÀÑF.ÀÑ‹àŠz)-Sum(o‹à–¾×.Á”ïÅ) END as Œo”ï_ÀÑ , F_Œo”ïÀÑF.”NŒ“ú"
		end if
		'by Seike
		agstrSQL = agstrSQL & " 	from	F_Œo”ïÀÑF inner join ( "
		agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 0 and Œo”ï‹æ•ª = 1 "
		agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
		agstrSQL = agstrSQL & " 		F_Œo”ïÀÑF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ïÀÑF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
		agstrSQL = agstrSQL & "     LEFT JOIN (SELECT Šé‹ÆCD,“X•ÜCD,”NŒ“ú,‰È–ÚCD,•â•‰È–ÚCD,SUM(Á”ïÅ) Á”ïÅ,SUM(‹àŠz+Á”ïÅ) Å‹àŠz FROM P_o‹à–¾×F"
		agstrSQL = agstrSQL & "     GROUP BY Šé‹ÆCD,“X•ÜCD,”NŒ“ú,‰È–ÚCD,•â•‰È–ÚCD) o‹à–¾×"
		agstrSQL = agstrSQL & "     ON F_Œo”ïÀÑF.Šé‹ÆCD=o‹à–¾×.Šé‹ÆCD AND F_Œo”ïÀÑF.“X•ÜCD=o‹à–¾×.“X•ÜCD"
		agstrSQL = agstrSQL & "     AND F_Œo”ïÀÑF.”NŒ“ú=o‹à–¾×.”NŒ“ú"
		agstrSQL = agstrSQL & "     AND F_Œo”ïÀÑF.‰È–ÚCD=o‹à–¾×.‰È–ÚCD AND F_Œo”ïÀÑF.•â•‰È–ÚCD=o‹à–¾×.•â•‰È–ÚCD"
		agstrSQL = agstrSQL & " 	where	F_Œo”ïÀÑF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
		agstrSQL = agstrSQL & " 	and (F_Œo”ïÀÑF.”NŒ“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	group by F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	group by F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	group by F_Œo”ïÀÑF.Šé‹ÆCD, F_Œo”ïÀÑF.“X•ÜCD ,F_Œo”ïÀÑF.”NŒ“ú "
		end if
		'by Seike
		agstrSQL = agstrSQL & " ) as W_Œo”ï_ÀÑ on "
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_Œo”ï_ÀÑ.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_Œo”ï_ÀÑ.“X•ÜCD  "
		'Rev9.7.16 add
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_Œo”ï_ÀÑ.”NŒ“ú "
		end if
		'by Seike
		agstrSQL = agstrSQL & " left join "
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@Œo”ïQÀÑid“ü“`•[j@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
		'' Œo”ï_ÀÑid“ü“`•[j
		agstrSQL = agstrSQL & " ( "
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	select	S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	select	S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	select	S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD , S_d“ü“`•[HF.¸Zd“ü“ú "
		end if
		'by Seike
		'‹àŠz•\¦‹æ•ª=“X•Ü‹àŠz or gfr111(FC¼Ş°)‚Í“X•Ü“`•[‡Œv‹àŠz or ƒƒOƒCƒ“‚ª“X•Ü‚Ì
		If CLng(agintSiireKbn) = 1 or agstrProcID = "gfr111" or agintTenpoKbn = 0 Then
			agstrSQL = agstrSQL & " 		, sum(case when S_d“ü“`•[HF.“`•[‹æ•ª = 1 then -1 else 1 end * "
			agstrSQL = agstrSQL & " 		  S_d“ü“`•[HF.“X•Ü“`•[‡Œv‹àŠz) as d“ü_Œo”ï_ÀÑ "
		else
			agstrSQL = agstrSQL & " 		, sum(case when S_d“ü“`•[HF.“`•[‹æ•ª = 1 then -1 else 1 end * "
			'agstrSQL = agstrSQL & " 			case when M_“X•Ü.“X•Ü‹æ•ª = 0 then S_d“ü“`•[HF.“`•[‡Œv‹àŠz else S_d“ü“`•[HF.“X•Ü“`•[‡Œv‹àŠz end) as d“ü_Œo”ï_ÀÑ "
			agstrSQL = agstrSQL & " 			S_d“ü“`•[HF.“`•[‡Œv‹àŠz ) as d“ü_Œo”ï_ÀÑ "
		end if
		
		agstrSQL = agstrSQL & " 	from	S_d“ü“`•[HF inner join ( "
		agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 0 and Œo”ï‹æ•ª = 1 "
		agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
		agstrSQL = agstrSQL & " 		S_d“ü“`•[HF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and S_d“ü“`•[HF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
		agstrSQL = agstrSQL & " 	left join M_“X•Ü on "
		agstrSQL = agstrSQL & " 		S_d“ü“`•[HF.Šé‹ÆCD = M_“X•Ü.Šé‹ÆCD and S_d“ü“`•[HF.“X•ÜCD = M_“X•Ü.“X•ÜCD "
		agstrSQL = agstrSQL & " 	where S_d“ü“`•[HF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
		agstrSQL = agstrSQL & " 	and ( S_d“ü“`•[HF.¸Zd“ü“ú BETWEEN '" & agstrNengetu_F & "' and '" & agstrNengetu_T & "')"
		'Rev9.7.16 update
		'agstrSQL = agstrSQL & " 	group by S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		if agintout=0 then
			agstrSQL = agstrSQL & " 	group by S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD "
		else
			agstrSQL = agstrSQL & " 	group by S_d“ü“`•[HF.Šé‹ÆCD, S_d“ü“`•[HF.“X•ÜCD ,S_d“ü“`•[HF.¸Zd“ü“ú"
		end if
		'by Seike
		agstrSQL = agstrSQL & " ) as W_d“ü_Œo”ï_ÀÑ on "
		
		agstrSQL = agstrSQL & " 	W_Šî–{.Šé‹ÆCD = W_d“ü_Œo”ï_ÀÑ.Šé‹ÆCD and "
		agstrSQL = agstrSQL & " 	W_Šî–{.“X•ÜCD = W_d“ü_Œo”ï_ÀÑ.“X•ÜCD "
		'Rev9.7.16 add
		if not agintout=0 then
			agstrSQL = agstrSQL & " and	W_Šî–{.”NŒ“ú = W_d“ü_Œo”ï_ÀÑ.¸Zd“ü“ú "
		end if
		'by Seike
		agstrSQL = agstrSQL & " ) as W_“X•ÜŠÈˆÕ‘¹‰v "

		agstrSQL = agstrSQL & " Where (”„ã_—\Z>0 or ”„ã_ÀÑ>0 or d“ü_—\Z>0 or " 
		agstrSQL = agstrSQL & " d“ü_ÀÑ>0 or lŒ”ï_—\Z>0 or lŒ”ï_ÀÑ>0 or "
		agstrSQL = agstrSQL & " Œo”ï_—\Z>0 or Œo”ï_ÀÑ>0) "
'¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡@W_“X•ÜŠÈˆÕ‘¹‰v@¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡¡
		objConn.execute agstrSQL,xCnt
		xCntloop = xCntloop + xCnt
		
		
		'Rev9.7.16 add
		'1ƒ–Œ’PˆÊ‚Å‚Í‚È‚¢––“ú‚ªŠÜ‚Ü‚ê‚é—\Z‚É‚Â‚¢‚Ä’[”ˆ—‚ğs‚¤B
		if agstrMatuzitu >= agstrNengetu_F and agstrMatuzitu <= agstrNengetu_T then
		
			call csGetGetudo(agstrMatuzitu,agstrShimebi(3,0),agstrShimebi(1,0),agstrGetudoWk)	'Œ“xæ“¾
			call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
			apstrDateDiff = CLng(DateDiff("d", agstrDateF, agstrDateT)) + 1
			
			agstrSQL =			  " update WF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\ "
			
			agstrSQL = agstrSQL & " SET d“ü_—\Z = d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[” "
			agstrSQL = agstrSQL & " , d“ü_—\Z”ä = case when (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”) = 0 then 0 "
			agstrSQL = agstrSQL & " else  d“ü_ÀÑ / (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”) * 100 end "
			
			if agintYosanKbn = 1 then
				agstrSQL = agstrSQL & " , lŒ”ï_—\Z = lŒ”ï_—\Z + W_––“ú’[”ˆ—.lŒ”ï_—\Z’[” "
				agstrSQL = agstrSQL & " , lŒ”ï_—\Z”ä = case when (lŒ”ï_—\Z + W_––“ú’[”ˆ—.lŒ”ï_—\Z’[”) = 0 then 0 "
				agstrSQL = agstrSQL & " else  lŒ”ï_ÀÑ / (lŒ”ï_—\Z + W_––“ú’[”ˆ—.lŒ”ï_—\Z’[”)  * 100 end "
			end if
			agstrSQL = agstrSQL & " , Œo”ï_—\Z = Œo”ï_—\Z + W_––“ú’[”ˆ—.Œo”ï_—\Z’[” "
			agstrSQL = agstrSQL & " , Œo”ï_—\Z”ä = case when (Œo”ï_—\Z + W_––“ú’[”ˆ—.Œo”ï_—\Z’[”) = 0 then 0 "
			agstrSQL = agstrSQL & " else  Œo”ï_ÀÑ / (Œo”ï_—\Z + W_––“ú’[”ˆ—.Œo”ï_—\Z’[”)  * 100 end "
			
			agstrSQL = agstrSQL & " , ‘e—˜_—\Z = ”„ã_—\Z - (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”) "
			agstrSQL = agstrSQL & " , ‘e—˜_—\Z”ä = case when (”„ã_—\Z - (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”)) = 0 then 0 "
			agstrSQL = agstrSQL & " else  ‘e—˜_ÀÑ / (”„ã_—\Z - (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”))  * 100 end "
			
			agstrSQL = agstrSQL & " , ‰c‹Æ—˜‰v_—\Z = ”„ã_—\Z - (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”) - (lŒ”ï_—\Z + W_––“ú’[”ˆ—.lŒ”ï_—\Z’[”) - (Œo”ï_—\Z + W_––“ú’[”ˆ—.Œo”ï_—\Z’[”) "
			agstrSQL = agstrSQL & " , ‰c‹Æ—˜‰v_—\Z”ä = case when (”„ã_—\Z - (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”) - (lŒ”ï_—\Z + W_––“ú’[”ˆ—.lŒ”ï_—\Z’[”) - (Œo”ï_—\Z + W_––“ú’[”ˆ—.Œo”ï_—\Z’[”)) = 0 then 0 "
			agstrSQL = agstrSQL & " else ‰c‹Æ—˜‰v_ÀÑ / (”„ã_—\Z - (d“ü_—\Z + W_––“ú’[”ˆ—.d“ü_—\Z’[”) - (lŒ”ï_—\Z + W_––“ú’[”ˆ—.lŒ”ï_—\Z’[”) - (Œo”ï_—\Z + W_––“ú’[”ˆ—.Œo”ï_—\Z’[”)) * 100 end "

			agstrSQL = agstrSQL & " from "
			
			agstrSQL = agstrSQL & " ( select W_’[”Šî–{.sessionID "
			agstrSQL = agstrSQL & " , W_’[”Šî–{.ì¬“ú "
			agstrSQL = agstrSQL & " , W_’[”Šî–{.”NŒ“ú "
			agstrSQL = agstrSQL & " , W_’[”Šî–{.Šé‹ÆCD "
			agstrSQL = agstrSQL & " , W_’[”Šî–{.“X•ÜCD "
			agstrSQL = agstrSQL & " , isnull(W_d“ü—\Z’[”.d“ü_—\Z’[”,0) as d“ü_—\Z’[” "
			agstrSQL = agstrSQL & " , isnull(W_lŒ”ï—\Z’[”.lŒ”ï_—\Z’[”,0) as lŒ”ï_—\Z’[” "
			agstrSQL = agstrSQL & " , isnull(W_Œo”ï—\Z’[”.Œo”ï_—\Z’[”,0) as Œo”ï_—\Z’[” from "
			
			agstrSQL = agstrSQL & " (	select "
			agstrSQL = agstrSQL & " '" & agstrSessionID & "' as SESSIONID "
			agstrSQL = agstrSQL & " , '" & agstrWkTime & "'  as ì¬“ú  "
			agstrSQL = agstrSQL & " , '" & agstrMatuzitu & "'  as ”NŒ“ú  "
			agstrSQL = agstrSQL & " , F_Œo”ï—\ZF.Šé‹ÆCD ,  F_Œo”ï—\ZF.“X•ÜCD from F_Œo”ï—\ZF "
			agstrSQL = agstrSQL & " ) as W_’[”Šî–{	left join "
			
			agstrSQL = agstrSQL & " (	select F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
			agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz)  - "
			If CLng(agintMarumeKubun) = 0 Then
				agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
					agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
				Else
					' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " * " & apstrDateDiff & " end as d“ü_—\Z’[” "
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and Œo”ï‹æ•ª = 2  "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "

			agstrSQL = agstrSQL & " ) as W_d“ü—\Z’[”	on W_’[”Šî–{.Šé‹ÆCD = W_d“ü—\Z’[”.Šé‹ÆCD and W_’[”Šî–{.“X•ÜCD = W_d“ü—\Z’[”.“X•ÜCD"
			agstrSQL = agstrSQL & " left join ("	

			agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
			if agintYosanKbn = 1 then
				agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz)  - "
				If CLng(agintMarumeKubun) = 0 Then
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
				Else
					If CLng(agintMarumeKubun) = 1 Then
						' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
						agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
					Else
						' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
						agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
					End If
				End If
				agstrSQL = agstrSQL & " * " & apstrDateDiff  & " end as lŒ”ï_—\Z’[” "
			else
			agstrSQL = agstrSQL & " 0 end as lŒ”ï_—\Z’[” "
			end if
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 1 "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			
			agstrSQL = agstrSQL & " ) as W_lŒ”ï—\Z’[”	on W_’[”Šî–{.Šé‹ÆCD = W_lŒ”ï—\Z’[”.Šé‹ÆCD and W_’[”Šî–{.“X•ÜCD = W_lŒ”ï—\Z’[”.“X•ÜCD"
			agstrSQL = agstrSQL & " left join ("
			
			agstrSQL = agstrSQL & " 	select	F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			agstrSQL = agstrSQL & " 	, case when sum(F_Œo”ï—\ZF.—\Z‹àŠz) is null then 0 else "
			agstrSQL = agstrSQL & " 	sum(F_Œo”ï—\ZF.—\Z‹àŠz)  - "
			If CLng(agintMarumeKubun) = 0 Then
				agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 0) "
			Else
				If CLng(agintMarumeKubun) = 1 Then
					' ŠÛ‚ß‹æ•ª‚ªØ‚èã‚°‚Ìê‡
					agstrSQL = agstrSQL & " 	ceiling(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ") "
				Else
					' ŠÛ‚ß‹æ•ª‚ªØ‚èÌ‚Ä‚Ìê‡
					agstrSQL = agstrSQL & " 	round(sum(F_Œo”ï—\ZF.—\Z‹àŠz) / " & apstrDateDiff & ", 0, 1) "
				End If
			End If
			agstrSQL = agstrSQL & " * " & apstrDateDiff  & " end as Œo”ï_—\Z’[” "
			agstrSQL = agstrSQL & " 	from	F_Œo”ï—\ZF inner join ( "
			agstrSQL = agstrSQL & " 		select * from M_‰È–Ú where Šé‹ÆCD IN (" & agintKigyoCd & ")" & " and lŒ”ï‹æ•ª = 0 and Œo”ï‹æ•ª = 1 "
			agstrSQL = agstrSQL & " 	) as M_‰È–Ú on "
			agstrSQL = agstrSQL & " 		F_Œo”ï—\ZF.Šé‹ÆCD = M_‰È–Ú.Šé‹ÆCD and F_Œo”ï—\ZF.‰È–ÚCD = M_‰È–Ú.‰È–ÚCD "
			agstrSQL = agstrSQL & " 	where	F_Œo”ï—\ZF.Šé‹ÆCD IN (" & agintKigyoCd & ")"
			agstrSQL = agstrSQL & " 	and F_Œo”ï—\ZF.”NŒ = '" & agstrGetudoWk & "' "
			agstrSQL = agstrSQL & " 	group by F_Œo”ï—\ZF.Šé‹ÆCD, F_Œo”ï—\ZF.“X•ÜCD "
			agstrSQL = agstrSQL & " )  as W_Œo”ï—\Z’[” on W_’[”Šî–{.Šé‹ÆCD = W_Œo”ï—\Z’[”.Šé‹ÆCD and W_’[”Šî–{.“X•ÜCD = W_Œo”ï—\Z’[”.“X•ÜCD "
			agstrSQL = agstrSQL & " ) as W_––“ú’[”ˆ— "
			agstrSQL = agstrSQL & " WHERE WF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\.SESSIONID = W_––“ú’[”ˆ—.SESSIONID "
			agstrSQL = agstrSQL & " and WF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\.ì¬“ú = W_––“ú’[”ˆ—.ì¬“ú "
			if agintout=1 then
			agstrSQL = agstrSQL & " and WF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\.”NŒ“ú = W_––“ú’[”ˆ—.”NŒ“ú "
			end if
			agstrSQL = agstrSQL & " and WF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\.Šé‹ÆCD = W_––“ú’[”ˆ—.Šé‹ÆCD "
			agstrSQL = agstrSQL & " and WF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\.“X•ÜCD = W_––“ú’[”ˆ—.“X•ÜCD "
			
			objConn.execute agstrSQL,xCnt
		end if
		
		call afUpdateWorkDataDisplayName
		
	'by Seike
	If err<>0 Then
		agintErrorType = 99
		call csOutputLogTxt(err.number, "afGetData(crs.asp):" & err.Description, "Error","gfr110")
		Call asMsgHTML("ƒf[ƒ^ƒx[ƒXƒGƒ‰[(ŠÇ—Ò‚É–â‚¢‡‚í‚¹‚Ä‚­‚¾‚³‚¢)","")
		Exit Function
	end if
	'Rev9.7.16 update Œ³‚ÍxCnt
	If xCntloop=0 Then
	'by Seike
		'’ÊíˆÈŠO‚Ìê‡‚ÍA‚±‚±‚Å‚Í´×°•\¦‚³‚¹‚È‚¢i•¡”‰ñ’Ê‚éˆ×j
		If not agstrProcID = "gfr110" then
			afGetData = True
			Exit Function
		Else
			agintErrorType = 0
			Call asMsgHTML("ŒŸõƒf[ƒ^‚Í‚ ‚è‚Ü‚¹‚ñ‚Å‚µ‚½","")
			Exit Function
		End if
	End If
	
	agintDataFlg = 1
	
	afGetData = True
End Function

Function afUpdateWorkDataDisplayName()
'************************************************************************
'*  ŠÖ”–¼		: afUpdateWorkDataDisplayName() 
'*  ”Å”		: 001
'*  ‹@”\ŠT—v	: ƒ[ƒNƒf[ƒ^‚Ì•\¦Šé‹Æ/“X•Ü–¼‚ğXV
'*  ˆø”		: –³‚µ
'*  –ß‚è’l		: True:¬Œ÷ False:¸”s
'*  ”õl		:
'*				: 2010/03/23 Rev10.3.23 SVF‘Î‰ by oisi
'************************************************************************
	Dim xSqlCommon
	Dim xSql
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM

On Error Resume Next
	
	afUpdateWorkDataDisplayName = False
	
	'’ •[•\¦İ’è‚ğæ“¾
	If Not cfGetRptDispConf(agintUserKigyoCd, Session("wk_BrcCd"), Session("wk_ComType"), "SVF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\", "Šé‹ÆCD", "“X•ÜCD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'ƒGƒ‰[
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):’ •[•\¦İ’èæ“¾ƒGƒ‰[(" & err.Description & ")", "Error","gfr110")
		apintErrCd = 99
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "UPDATE SVF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\"
	xSql = xSql & "   SET Šé‹ÆCDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , Šé‹Æ–¼ÌL = " & xstrItemKigyoNM_L
	xSql = xSql & "     , “X•Ü–¼Ì  = " & xstrItemTenpoNM
	xSql = xSql & "     , Šé‹Æ–¼ÌR = " & xstrItemKigyoDisp_R
	xSql = xSql & "  FROM SVF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND ì¬“ú  = '" & agstrWkTime & "'"
	'SQLÀs
	objconn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "afUpdateWorkDataDisplayName(crw.asp):" & err.Description & "ySQLz" & xSql, "Error", "gfr110")
		apintErrCd = 99
		Exit Function
	End If
	
	'³íI—¹
	afUpdateWorkDataDisplayName = True
End Function

sub afOpenRpt()
'************************************************************************
'*  ŠÖ”–¼@@: sub afOpenRpt() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒŒƒ|[ƒg•\¦
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2007/12/01 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yumiyama
'*			@: 2009/07/16 Rev9.7.16 “ú•Êo—Í‚É‘Î‰ by Seike
'*			@: 2010/03/23 Rev10.3.23 SVF‘Î‰ by oisi
'************************************************************************
	Dim xobjSvf		'’ •[ƒGƒ“ƒWƒ“
	Dim apintPrevFlg
	
	apintPrevFlg = Request("rdoOut")

	agstrSQL = "select * , " & agintout & " as flg "
	agstrSQL = agstrSQL & "," & agintTenpoKbn & " as Tenpokubun "
	If (agstrProcID = "gfr113") Then
		agstrSQL = agstrSQL & ", 0 AS ‰üƒy[ƒWƒL[ "
	Else
		agstrSQL = agstrSQL & ", Šé‹ÆCD AS ‰üƒy[ƒWƒL[ "
	End If
    
    Call csSetPGSTATUS_Bar(1)
    
    '“VŒóæ“¾
	agstrSQL = agstrSQL & ",CASE “VŒó"
	agstrSQL = agstrSQL & " WHEN '0' THEN '–¢“ü—Í'"
	agstrSQL = agstrSQL & " WHEN '1' THEN '°'"
	agstrSQL = agstrSQL & " WHEN '2' THEN '“Ü'"
	agstrSQL = agstrSQL & " WHEN '3' THEN '‰J'"
	agstrSQL = agstrSQL & " WHEN '4' THEN 'á'"
	agstrSQL = agstrSQL & " WHEN '5' THEN '‚»‚Ì‘¼'"
	agstrSQL = agstrSQL & "	ELSE ''"
	agstrSQL = agstrSQL & " END as “VŒó–¼Ì "
	
	agstrSQL = agstrSQL & " from SVF_“X•Ü•ÊŠÈˆÕ‘¹‰v•\ "
	agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "' "
	agstrSQL = agstrSQL & " and ì¬“ú = '" & agstrWkTime & "' "
	agstrSQL = agstrSQL & " order by Šé‹ÆCD, ¸ŞÙ°ÌßCD, “X•ÜCD, ”NŒ“ú "
	Call csSetPGSTATUS_Bar(1)	
	
	'’ •[ƒGƒ“ƒWƒ“‚ÌƒIƒuƒWƒFƒNƒg¶¬
	Set xobjSvf = New SvfAccessor	
	'ƒŒƒCƒAƒEƒgƒtƒ@ƒCƒ‹–¼
	If apintPrevFlg = 0 Then
		xobjSvf.pLayoutFileName = "gfr110_1.xml"
	Else
		xobjSvf.pLayoutFileName = "gfr110_2.xml"
	END If
	'ƒf[ƒ^’ŠoSQL
	xobjSvf.pSql = agstrSQL
	'o—ÍŒ`®(ƒy[ƒW,“ú•t,ŠÔ)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'’ •[o—Íˆ—Às
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'ƒIƒuƒWƒFƒNƒg‚Ì”jŠü
	Set xobjSvf = Nothing
	
'™™™@Satus•\¦@™™™™
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'™™™@Satus•\¦@™™™™

%>
<script language="JavaScript">
<!-- 
	ajPrevOn();
//-->
</script>
<%
	'’ •[•\¦HTML‚Ì¶¬
	If bRunSuccess Then
		If PG_KANSHI = "ON" Then
			' ‘€ìŠÄ‹—š—ğ‚ÉI—¹‚ğ‹L˜^
			Call cfSrchWriteEndLog(False, agstrWkTime)
		End If

		'Call cfCloseDatabase
		'' ActiveX Control‚ÌƒR[ƒh‚ğ¶¬
		'Call SendActiveXHTML(False, "parent.fraCommand.afPreview();")
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview();")
	Else
		Call SendRunReportError()
	End If

	'Set rptServer = Nothing

	Call CloseAndCleanUp()
end sub

Function afGetSonekiKihon()
'************************************************************************
'*  ŠÖ”–¼@@: function afGetSonekiKihon() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ŒˆZ“úæ“¾
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: True:³íI—¹ False:ˆÙíI—¹
'*  ”õl@@@:
'*  XV—š—ğ@: 2007/12/01 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yumiyama
'************************************************************************
	Dim apstrSQL

	afGetSonekiKihon = False

	apstrSQL = " select ŠÛ‚ß‹æ•ª from M_‘¹‰vŠî–{ where Šé‹ÆCD IN (" & agintKigyoCd & ")"

	Select Case cfGetSearchData(apstrSQL, agintMarumeKubun, False)
		Case SQL_NG
			agintErrorType = 99
			Call asMsgHTML("ƒf[ƒ^ƒx[ƒXƒGƒ‰[(ŠÇ—Ò‚É–â‚¢‡‚í‚¹‚Ä‚­‚¾‚³‚¢)", "")
			Exit Function
		Case SQL_DATA_NONE
			' ‘¹‰vŠî–{ƒ}ƒXƒ^‚Éƒf[ƒ^‚ª–¢“o˜^‚È‚Ì‚ÅƒfƒtƒHƒ‹ƒg’l(lÌŒÜ“ü)‚ğÌ—p
			agintMarumeKubun = 0
	End Select

	afGetSonekiKihon = True
End Function

function afGetShimebi()
'************************************************************************
'*  ŠÖ”–¼@@: function afGetShimebi() 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ŒˆZ“úæ“¾
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ğ@: 2007/12/01 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yumiyama
'************************************************************************
Dim apstrSql
Dim apintRecCnt
Dim apintKessanM
Dim apintKessanD

Dim WK_agstrMonth_T

	afGetShimebi = false
	
	agstrSysDate = left(cfSetDatetime(),10) '¼½ÃÑ“ú•t	
	
	'‹Î‘ÓŠî–{ƒ}ƒXƒ^‚©‚çƒf[ƒ^æ“¾
	apstrSql = "SELECT ’÷“ú,Œ“xÌ×¸Ş,”N“xÌ×¸Ş,ŒˆZ“ú,ŒˆZŒ "
	apstrSql = apstrSql	& "FROM M_Šé‹Æ "
	if agintKigyoCd = 0 then
		apstrSql = apstrSql	& "WHERE Šé‹ÆCD IN (" & agintUserKigyoCd & ")"
	else
		apstrSql = apstrSql	& "WHERE Šé‹ÆCD IN (" & agintKigyoCd & ")"
	end if		 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,False)
	case SQL_NG
	'ƒGƒ‰[
		agintErrorType = 99
		call asMsgHTML("ƒf[ƒ^ƒx[ƒXƒGƒ‰[(ŠÇ—Ò‚É–â‚¢‡‚í‚¹‚Ä‚­‚¾‚³‚¢)","")
		exit function
		
	case SQL_DATA_NONE
	'ŒŸõƒf[ƒ^–³‚µ
		agintErrorType = 99
		call asMsgHTML("ŒˆZ“ú‚ªİ’è‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ","")
		exit function
		
	case SQL_SUCCESS
		if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
			agintErrorType = 99
			call asMsgHTML("ŒˆZ“ú‚ªİ’è‚³‚ê‚Ä‚¢‚Ü‚¹‚ñ","")
			exit function
		end if
	end select

	apintKessanM = right("0" & cstr(agstrShimebi(4,0)),2)
	
	apintKessanD = right("0" & cstr(agstrShimebi(3,0)),2)
	
	call csGetGetudo(agstrNengetu_T,agstrShimebi(0,0),agstrShimebi(1,0),agstrMonth_T)	'Œ“xæ“¾
	
	call csGetGetudoDate(agstrMonth_T,agstrShimebi(0,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
	
	'ŒˆZ“úƒƒVƒXƒeƒ€“ú•ti“új‚Ìê‡uagstrMonth_Tv‚ÌŒ‚ğ|‚Pƒ–Œ‚·‚é@‚½‚¾‚µ99‚Ìê‡‚Íœ‚­
	if right(agstrNengetu_T,2) < cstr(agstrShimebi(3,0)) AND cstr(agstrShimebi(3,0)) <> 99 then
		WK_agstrMonth_T = DateAdd("m" , 1, agstrMonth_T & "/01")
		agstrMonth_T = format(WK_agstrMonth_T,"YYYY/MM")
	end if
		
	afGetShimebi = true
End function

Function afGetkeihinengetu(xSQL)
'************************************************************************
'*  ŠÖ”–¼@@: function afGetkeihinengetu(xSQL)
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: F_Œo”ï—\Z‚É”NŒ‚ª‘¶İ‚·‚éê‡‚»‚ÌŒ‚Ì”NŒ“ú‚ğì¬
'*  ˆø”@@@: xSQL
'*  –ß‚è’l@@: 
'*  ”õl@@@:
'*  XV—š—ğ@: 2009/07/16 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by Seike
'************************************************************************

Dim xRcdCount
Dim xResultTbl()
Dim xDateloop
	
			'Œo”ï—\Zƒf[ƒ^ŒŸo
			xSQL = "select distinct ”NŒ from F_Œo”ï—\ZF where Šé‹ÆCD IN (" & agintKigyoCd & ") and ( ”NŒ >= '" & agstrGetudoFrom & "' and ”NŒ <= '" & agstrGetudoTo & "' ) " 
			'”NŒ“úì¬
			call cfMkArraySearchData(xSQL,xRcdCount,xResultTbl,false)
			'
			xSQL=""
			'“ú•Ê‚Ì‚İ‚Ìˆ—‚Ì‚½‚ßƒf[ƒ^–³‚µ‚©,1ƒ–Œ‚à‚µ‚­‚Í2ƒ–Œ‚µ‚©‚È‚¢B
			'ƒf[ƒ^‚ª‘¶İ‚·‚éŒ‚ª1ƒ–Œ‚È‚ç
			if xRcdCount = 1 then
			
				agstrGetudoWk=xResultTbl(0,0)
				call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
				
				xDateloop = cdate(agstrNengetu_F)

				Do until xDateloop > cdate(agstrNengetu_T)
					xSQL = xSQL & " union select Šé‹ÆCD,“X•ÜCD,''as“VŒó,'" & cstr(xDateloop) & "' as ”NŒ“ú, '" & cstr(mid(xDateloop,6,2)) & "' as Œ , '" & cstr(right(xDateloop,2)) & "' as “ú , '" & cint(weekday(xDateloop)) & "' as —j“ú "
					xSQL = xSQL & " from F_Œo”ï—\ZF where Šé‹ÆCD IN (" & agintKigyoCd & ")"
					xDateloop = dateadd("d",1,xDateloop)
				loop
			'ƒf[ƒ^‚ª‘¶İ‚·‚éŒ‚ª2ƒ–Œ‚È‚ç
			elseif xRcdCount = 2 then
			
				agstrGetudoWk=xResultTbl(0,0)
				call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
				xDateloop = cdate(agstrNengetu_F)
				
				Do until xDateloop > cdate(agstrDateT)
					xSQL = xSQL & " union select Šé‹ÆCD,“X•ÜCD,''as“VŒó,'" & cstr(xDateloop) & "' as ”NŒ“ú, '" & cstr(mid(xDateloop,6,2)) & "' as Œ , '" & cstr(right(xDateloop,2)) & "' as “ú , '" & cint(weekday(xDateloop)) & "' as —j“ú "
					xSQL = xSQL & " from F_Œo”ï—\ZF where Šé‹ÆCD IN (" & agintKigyoCd & ")"
					xDateloop = dateadd("d",1,xDateloop)
				loop
				agstrGetudoWk=xResultTbl(0,1)
				call csGetGetudoDate(agstrGetudoWk,agstrShimebi(3,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
				xDateloop = cdate(agstrDateF)
				
				Do until xDateloop > cdate(agstrNengetu_T)
					xSQL = xSQL & " union select Šé‹ÆCD,“X•ÜCD,''as“VŒó,'" & cstr(xDateloop) & "' as ”NŒ“ú, '" & cstr(mid(xDateloop,6,2)) & "' as Œ , '" & cstr(right(xDateloop,2)) & "' as “ú , '" & cint(weekday(xDateloop)) & "' as —j“ú "
					xSQL = xSQL & " from F_Œo”ï—\ZF where Šé‹ÆCD IN (" & agintKigyoCd & ")"
					xDateloop = dateadd("d",1,xDateloop)
				loop
			end if
End Function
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
'*  XV—š—ğ@: 2007/12/01 Ver 001 ”Å”‚ğ001‚Æ‚·‚é  by yumiyama
'************************************************************************

	If agintErrorType <> 99 Then
		' ˆÙíI—¹‚Í‘€ìŠÄ‹—š—ğ‚ÉI—¹‚ğ‹L˜^‚µ‚È‚¢
		If PG_KANSHI = "ON" Then
			' ‘€ìŠÄ‹—š—ğ‚ÉI—¹‚ğ‹L˜^
			Call cfSrchWriteEndLog(False, agstrWkTime)
		End If
	End If

	' ƒXƒe[ƒ^ƒX•\¦
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'HTMLì¬
	%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn();">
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

