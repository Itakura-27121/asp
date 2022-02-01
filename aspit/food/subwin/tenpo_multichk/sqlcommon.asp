<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : sqlcommon.asp
'*  ‹@”\ŠT—v    : ŒŸõŒ‹‰Ê‚ğ•\¦
'*  ”õl        :
'*              : Rev 22.2.1 No.213 ƒ|ƒPƒbƒgƒt[ƒY—lê—p‰æ–Êƒuƒ‰ƒEƒU‘Î‰is-1090jby ‰¡”ö
'************************************************************************
%>

<%
Function afBuildSQL() 
'************************************************************************
'*  ŠÖ”–¼      : Function afBuildSQL() 
'*  ‹@”\ŠT—v    : “X•ÜŒŸõSQL•¶ì¬
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : SQL•¶š—ñ
'*  ”õl        :
'*  XV—š—ğ    : Rev 22.2.1 No.213 ƒ|ƒPƒbƒgƒt[ƒY—lê—p‰æ–Êƒuƒ‰ƒEƒU‘Î‰is-1090jby ‰¡”ö
'************************************************************************

	dim apintTenpo_From		'ŒŸõğŒ(“X•ÜFROM)
	dim apintTenpo_To		'ŒŸõğŒ(“X•ÜTO)
	dim apstrTenpo_Nm		'ŒŸõğŒ(“X•Ü–¼Ì)
	dim apstrSQL			'SQL•¶Ši”[•Ï”

	if Request("txtFrom")="" then
		apintTenpo_From = 0
	else
		apintTenpo_From = cint(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintTenpo_To = 9999
	else
		apintTenpo_To = cint(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrTenpo_Nm = ""
	else
		apstrTenpo_Nm = Request("txtKana")
	end if
	
	if not Request.QueryString("apstrKigyo") = "NOSELECT" then
		apstrSQL = ""
		if Request.QueryString("apstrDataFmt") = "12" then	'Šé‹ÆCD•“X•ÜCD
			apstrSQL = apstrSQL & "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M“X•Ü.Šé‹ÆCD),8)+RIGHT('000' + CONVERT(VARCHAR,M“X•Ü.“X•ÜCD),4) as “X•ÜCD, "
		else
			apstrSQL = apstrSQL & "SELECT M“X•Ü.“X•ÜCD, "
		end if
		if Request.QueryString("apstrFcKbn") <> "3" then	'½°Êß°ÊŞ²»Ş°ˆÈŠO
			apstrSQL = apstrSQL & "       “X•Ü–¼Ì "
		else                                                '½°Êß°ÊŞ²»Ş° Û¸Ş²İÕ°»Ş‚ÌŠé‹ÆˆÈŠO‚ÍŠé‹Æ–¼‚à•\¦
			apstrSQL = apstrSQL & "       “X•Ü–¼Ì + CASE WHEN M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrKigyo") & " THEN '' ELSE '(' + Šé‹Æ—ªÌ + ')' END "
		end if
		if Request.QueryString("apstrDataFmt") = "12" then	'Šé‹ÆCD•“X•ÜCD
			apstrSQL = apstrSQL & " ,CASE WHEN M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrKigyo") & " THEN 0 ELSE 1 END AS ƒ\[ƒg‡ "
		end if
		apstrSQL = apstrSQL & "FROM M_“X•Ü M“X•Ü "
		if Request.QueryString("apstrFcKbn") = "3" then	'½°Êß°ÊŞ²»Ş°
			apstrSQL = apstrSQL & "INNER JOIN M_SVR’S“–“X•Ü MSVR’S“–“X•Ü "
			apstrSQL = apstrSQL & "ON M“X•Ü.Šé‹ÆCD = MSVR’S“–“X•Ü.Šé‹ÆCD "
			apstrSQL = apstrSQL & "AND M“X•Ü.“X•ÜCD = MSVR’S“–“X•Ü.“X•ÜCD "
			apstrSQL = apstrSQL & "INNER JOIN M_Šé‹Æ MŠé‹Æ "
			apstrSQL = apstrSQL & "ON MŠé‹Æ.Šé‹ÆCD = MSVR’S“–“X•Ü.Šé‹ÆCD "
		end if
		apstrSQL = apstrSQL & "LEFT JOIN M_“X•ÜÚ× M“X•ÜÚ× "
		apstrSQL = apstrSQL & "ON M“X•Ü.Šé‹ÆCD = M“X•ÜÚ×.Šé‹ÆCD "
		apstrSQL = apstrSQL & "AND M“X•Ü.“X•ÜCD = M“X•ÜÚ×.“X•ÜCD "
		apstrSQL = apstrSQL & "LEFT JOIN M_Šé‹ÆC³ MŠé‹ÆC³ "
		apstrSQL = apstrSQL & "ON M“X•Ü.Šé‹ÆCD = MŠé‹ÆC³.Šé‹ÆCD "
		if Request.QueryString("apstrFcKbn") = "1" then	'FC¼Ş°
			apstrSQL = apstrSQL & "WHERE M“X•Ü.FCµ°Å°Šé‹ÆCD = " & Request.QueryString("apstrKigyo") & " "
			if Request.QueryString("apstrFcKigyo") <> "" then
				apstrSQL = apstrSQL & "AND M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrFcKigyo") & " "
			end if
		elseif Request.QueryString("apstrFcKbn") = "2" then	'FC»Ş°
			if cstr(Request("apstrFcKigyo")) =  Request.QueryString("apstrKigyo") then
				apstrSQL = apstrSQL & "WHERE M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrKigyo") & " "
			else
				apstrSQL = apstrSQL & "WHERE (M“X•Ü.FC»Ş°Šé‹ÆCD = " & Request.QueryString("apstrKigyo") & " "
				if Request.QueryString("apstrFcKigyo") = "" then
					apstrSQL = apstrSQL & "OR M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrKigyo") & " "
				else
					apstrSQL = apstrSQL & "AND M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrFcKigyo") & " "
				end if
				apstrSQL = apstrSQL & ") "
			end if
		elseif Request.QueryString("apstrFcKbn") = "3" then	'½°Êß°ÊŞ²»Ş°
			apstrSQL = apstrSQL & "WHERE MSVR’S“–“X•Ü.Û¸Ş²İŠé‹ÆCD = " & Request.QueryString("apstrKigyo") & " "
			apstrSQL = apstrSQL & "AND MSVR’S“–“X•Ü.Û¸Ş²İÕ°»ŞID = '" & SESSION("LogonID") & "' "
			'«add-sta« 2010/02/02 By —é–Ø
			If Request.QueryString("apstrFcKigyo") <> "" Then
				apstrSQL = apstrSQL & "AND M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrFcKigyo") & " "
			End If
			'ªadd-endª 2010/02/02 By —é–Ø
		else	'’ÊíŠé‹Æ
			apstrSQL = apstrSQL & "WHERE M“X•Ü.Šé‹ÆCD = " & Request.QueryString("apstrKigyo") & " "
		end if
		'“X•ÜCDFrom
		if apintTenpo_From <> "" then
			apstrSQL = apstrSQL & "AND M“X•Ü.“X•ÜCD   >= " & apintTenpo_From & " "
		end if

		'“X•ÜCDTo
		if apintTenpo_To <> "" then
			apstrSQL = apstrSQL & "AND M“X•Ü.“X•ÜCD   <= " & apintTenpo_To & " "
		end if
			
		'“X•Ü–¼
		if apstrTenpo_Nm <> "" then
			apstrSQL = apstrSQL & "AND M“X•Ü.“X•Ü–¼Ì LIKE '%" & apstrTenpo_Nm & "%' "
		end if
	
		if Request.QueryString("apstrTenpoFlg") = "0" then	'“X•Ü
			apstrSQL = apstrSQL & "AND M“X•Ü.“X•Ü‹æ•ª = 0 "
		elseif Request.QueryString("apstrTenpoFlg") = "1" then	'“X•ÜE–{•”
			apstrSQL = apstrSQL & "AND (M“X•Ü.“X•Ü‹æ•ª = 0 OR M“X•Ü.“X•Ü‹æ•ª = 1) "
		elseif Request.QueryString("apstrTenpoFlg") = "2" then	'“X•ÜE”z‘—
			apstrSQL = apstrSQL & "AND (M“X•Ü.“X•Ü‹æ•ª = 0 OR M“X•Ü.“X•Ü‹æ•ª = 2) "
		elseif Request.QueryString("apstrTenpoFlg") = "3" then	'–{•”E”z‘—
			apstrSQL = apstrSQL & "AND (M“X•Ü.“X•Ü‹æ•ª = 1 OR M“X•Ü.“X•Ü‹æ•ª = 2) "
		end if
		apstrSQL = apstrSQL & "AND (CASE WHEN M“X•ÜÚ×.ASPITÃŞ°ÀI—¹“ú•t <> '9999/99/99' "
		apstrSQL = apstrSQL & "THEN CONVERT(VARCHAR,DATEADD(MONTH,MŠé‹ÆC³.I—¹“X•Ü•\¦ŠúŠÔ,M“X•ÜÚ×.ASPITÃŞ°ÀI—¹“ú•t),111) "
		apstrSQL = apstrSQL & "ELSE '9999/99/99' END) >= '" & cstr(Request("apstrBaseDate")) & "' "
		if Request.QueryString("apstrDataFmt") = "12" then	'Šé‹ÆCD•“X•ÜCD
			apstrSQL = apstrSQL & " ORDER BY ƒ\[ƒg‡, M“X•Ü.Šé‹ÆCD,M“X•Ü.“X•ÜCD"
		else
			apstrSQL = apstrSQL & " ORDER BY M“X•Ü.“X•ÜCD"
		end if
		
	
	end if	

	afBuildSQL = apstrSQL
	
End Function
%>
