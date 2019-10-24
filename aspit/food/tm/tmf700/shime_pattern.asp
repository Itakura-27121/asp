<!-- shime_pattern_select.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : shime_pattern_select.asp
'*  ‹@”\ŠT—v    : ŒŸõˆ—Žž‚Ìajaxˆ—
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.1.28 V‹Kì¬ by tamura
'************************************************************************
	
    Dim apintShimeSetteiHojoPatternCount	'ŒŸõŒ‹‰ÊƒŒƒR[ƒh”
	Dim aparrShimeSetteiHojoPatternData()	'’÷Ý’è•â•ƒpƒ^[ƒ“ƒf[ƒ^
	
	Dim aparrHachubi0				'”­’’÷“ú0(”z—ñ)
	Dim aparrHachubi1				'”­’’÷“ú1(”z—ñ)
	Dim aparrHachubi2				'”­’’÷“ú2(”z—ñ)
	Dim aparrHachubi3				'”­’’÷“ú3(”z—ñ)
	Dim aparrHachubi4				'”­’’÷“ú4(”z—ñ)
	Dim aparrHachubi5				'”­’’÷“ú5(”z—ñ)
	Dim aparrHachubi6				'”­’’÷“ú6(”z—ñ)
	Dim aparrHachujikan0			'”­’’÷ŽžŠÔ0(”z—ñ)
	Dim aparrHachujikan1			'”­’’÷ŽžŠÔ1(”z—ñ)
	Dim aparrHachujikan2			'”­’’÷ŽžŠÔ2(”z—ñ)
	Dim aparrHachujikan3			'”­’’÷ŽžŠÔ3(”z—ñ)
	Dim aparrHachujikan4			'”­’’÷ŽžŠÔ4(”z—ñ)
	Dim aparrHachujikan5			'”­’’÷ŽžŠÔ5(”z—ñ)
	Dim aparrHachujikan6			'”­’’÷ŽžŠÔ6(”z—ñ)
	Dim aparrSyukujituHachuNohin	'j“ú”­’”[•i(”z—ñ)
	
function afGetShimeSetteiHojoPattern()
'************************************************************************
'*	ƒtƒ@ƒCƒ‹–¼	: Sub afGetShimeSetteiHojoPattern
'*	”Å”		: 001
'*	‹@”\ŠT—v	: ’÷Ý’èƒpƒ^[ƒ“‚ðŽæ“¾
'*	”õl		:
'*  XV—š—ð    : Rev 14.1.28 V‹Kì¬ by tamura
'************************************************************************
    Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xReturnValue    

on error resume next

    afGetShimeSetteiHojoPattern = False
    
	Set xParameterList = New ParameterList

    xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "   ƒpƒ^[ƒ“CD "
	xSql = xSql & "  ,ƒpƒ^[ƒ“–¼Ì "
	xSql = xSql & "  ,ISNULL([ŒŽ—j”[•iƒŠ[ƒhƒ^ƒCƒ€],-1) "
	xSql = xSql & "  ,ISNULL([‰Î—j”[•iƒŠ[ƒhƒ^ƒCƒ€],-1) "
	xSql = xSql & "  ,ISNULL([…—j”[•iƒŠ[ƒhƒ^ƒCƒ€],-1) "
	xSql = xSql & "  ,ISNULL([–Ø—j”[•iƒŠ[ƒhƒ^ƒCƒ€],-1) "
	xSql = xSql & "  ,ISNULL([‹à—j”[•iƒŠ[ƒhƒ^ƒCƒ€],-1) "
	xSql = xSql & "  ,ISNULL([“y—j”[•iƒŠ[ƒhƒ^ƒCƒ€],-1) "
	xSql = xSql & "  ,ISNULL([“ú—j”[•iƒŠ[ƒhƒ^ƒCƒ€],-1) "
	xSql = xSql & " ,(CASE WHEN ISNULL(ŒŽ—j”­’’÷ŽžŠÔ,'') = '' THEN '' ELSE (CASE WHEN ŒŽ—j”­’’÷ŽžŠÔ > '04:00' THEN ŒŽ—j”­’’÷ŽžŠÔ ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(ŒŽ—j”­’’÷ŽžŠÔ,1,2)) + 24)) + SUBSTRING(ŒŽ—j”­’’÷ŽžŠÔ,3,3)  END) END) "	'ŒŽ—j”­’’÷ŽžŠÔ
	xSql = xSql & " ,(CASE WHEN ISNULL(‰Î—j”­’’÷ŽžŠÔ,'') = '' THEN '' ELSE (CASE WHEN ‰Î—j”­’’÷ŽžŠÔ > '04:00' THEN ‰Î—j”­’’÷ŽžŠÔ ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(‰Î—j”­’’÷ŽžŠÔ,1,2)) + 24)) + SUBSTRING(‰Î—j”­’’÷ŽžŠÔ,3,3)  END) END) "	'‰Î—j”­’’÷ŽžŠÔ
	xSql = xSql & " ,(CASE WHEN ISNULL(…—j”­’’÷ŽžŠÔ,'') = '' THEN '' ELSE (CASE WHEN …—j”­’’÷ŽžŠÔ > '04:00' THEN …—j”­’’÷ŽžŠÔ ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(…—j”­’’÷ŽžŠÔ,1,2)) + 24)) + SUBSTRING(…—j”­’’÷ŽžŠÔ,3,3)  END) END) "	'…—j”­’’÷ŽžŠÔ
	xSql = xSql & " ,(CASE WHEN ISNULL(–Ø—j”­’’÷ŽžŠÔ,'') = '' THEN '' ELSE (CASE WHEN –Ø—j”­’’÷ŽžŠÔ > '04:00' THEN –Ø—j”­’’÷ŽžŠÔ ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(–Ø—j”­’’÷ŽžŠÔ,1,2)) + 24)) + SUBSTRING(–Ø—j”­’’÷ŽžŠÔ,3,3)  END) END) "	'–Ø—j”­’’÷ŽžŠÔ
	xSql = xSql & " ,(CASE WHEN ISNULL(‹à—j”­’’÷ŽžŠÔ,'') = '' THEN '' ELSE (CASE WHEN ‹à—j”­’’÷ŽžŠÔ > '04:00' THEN ‹à—j”­’’÷ŽžŠÔ ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(‹à—j”­’’÷ŽžŠÔ,1,2)) + 24)) + SUBSTRING(‹à—j”­’’÷ŽžŠÔ,3,3)  END) END) "	'‹à—j”­’’÷ŽžŠÔ
	xSql = xSql & " ,(CASE WHEN ISNULL(“y—j”­’’÷ŽžŠÔ,'') = '' THEN '' ELSE (CASE WHEN “y—j”­’’÷ŽžŠÔ > '04:00' THEN “y—j”­’’÷ŽžŠÔ ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(“y—j”­’’÷ŽžŠÔ,1,2)) + 24)) + SUBSTRING(“y—j”­’’÷ŽžŠÔ,3,3)  END) END) "	'“y—j”­’’÷ŽžŠÔ
	xSql = xSql & " ,(CASE WHEN ISNULL(“ú—j”­’’÷ŽžŠÔ,'') = '' THEN '' ELSE (CASE WHEN “ú—j”­’’÷ŽžŠÔ > '04:00' THEN “ú—j”­’’÷ŽžŠÔ ELSE CONVERT(VARCHAR,(CONVERT(INT,SUBSTRING(“ú—j”­’’÷ŽžŠÔ,1,2)) + 24)) + SUBSTRING(“ú—j”­’’÷ŽžŠÔ,3,3)  END) END) "	'“ú—j”­’’÷ŽžŠÔ
	xSql = xSql & "  ,ISNULL([j“úŽó’”z‘—ƒtƒ‰ƒO],0) "
	xSql = xSql & "  FROM M_Žd“üæ”­’_’÷Ý’è•â•ƒpƒ^[ƒ“ "
	xSql = xSql & "  WHERE Žd“üæCD = ?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   'Žd“üæCD
	xSql = xSql & "   AND [‰c‹ÆŠCD] = ? "
    Call xParameterList.AddNumeric(session("wk_brccd"), 3, 0)   '‰c‹ÆŠCD
	xSql = xSql & "  ORDER BY ƒpƒ^[ƒ“CD"
	
    xReturnValue = cfMkArraySearchData_Param(xSql, xParameterList, apintShimeSetteiHojoPatternCount, aparrShimeSetteiHojoPatternData, "afGetShimeSetteiHojoPattern(meisai_ajax_search_vbs.asp)",apstrLogName,apblnConst_DebugMode)
	Set xParameterList = Nothing
	Select Case xReturnValue
	Case SQL_NG		
        xintKensaku = P_CON_MEISAI_KENSAKU_ERROR
        Exit Function
	Case SQL_DATA_NONE
	Case SQL_SUCCESS
	End Select

    afGetShimeSetteiHojoPattern = True
End Function
%>

<%
function asGetWeekDay(vIndex)
'************************************************************************
'*  ŠÖ”–¼@@: sub asGetWeekDay(vIndex) 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: —j“úŽæ“¾
'*  ˆø”@@@: apstrDate : “ú•t
'*  –ß‚è’l@@: —j“ú–¼
'*  ”õl@@@:
'*  XV—š—ð  : Rev 14.1.28 V‹Kì¬ by tamura
'************************************************************************
	
	if vIndex < 0 then
		if vIndex < -6 then
			vIndex = vIndex + 14
		else
			vIndex = vIndex + 7
		end if
	end if
	
	select case vIndex
	case 0
		asGetWeekDay = "“ú"
	case 1
		asGetWeekDay = "ŒŽ"
	case 2
		asGetWeekDay = "‰Î"
	case 3
		asGetWeekDay = "…"
	case 4
		asGetWeekDay = "–Ø"
	case 5
		asGetWeekDay = "‹à"
	case 6
		asGetWeekDay = "“y"
	case 7
		asGetWeekDay = "“ú"
	end select		

end function
%>

<%
function asGetHachuShimebiDisp(vIndex,vWeekIndex)
'************************************************************************
'*  ŠÖ”–¼@@: sub asGetHachuShimebiDisp(vIndex) 
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ”­’’÷“ú•\Ž¦“à—eŽæ“¾
'*  ˆø”@@@: vIndex
'*  –ß‚è’l@@: —j“ú–¼
'*  ”õl@@@:
'*  XV—š—ð  : Rev 14.1.28 V‹Kì¬ by tamura
'************************************************************************

	select case vIndex
	case -1
		asGetHachuShimebiDisp = "@"
	case 0
		asGetHachuShimebiDisp = "“–“ú" & "i" & asGetWeekDay(vWeekIndex) & "j"
	case 1
		asGetHachuShimebiDisp = "‘O“ú" & "i" & asGetWeekDay(vWeekIndex -1) & "j"
	case 2
		asGetHachuShimebiDisp = "‚Q“ú‘O" & "i" & asGetWeekDay(vWeekIndex -2) & "j"
	case 3
		asGetHachuShimebiDisp = "‚R“ú‘O" & "i" & asGetWeekDay(vWeekIndex -3) & "j"
	case 4
		asGetHachuShimebiDisp = "‚S“ú‘O" & "i" & asGetWeekDay(vWeekIndex -4) & "j"
	case 5
		asGetHachuShimebiDisp = "‚T“ú‘O" & "i" & asGetWeekDay(vWeekIndex -5) & "j"
	case 6
		asGetHachuShimebiDisp = "‚U“ú‘O" & "i" & asGetWeekDay(vWeekIndex -6) & "j"
	case 7
		asGetHachuShimebiDisp = "‚V“ú‘O" & "i" & asGetWeekDay(vWeekIndex -7) & "j"
	end select		

end function
%>