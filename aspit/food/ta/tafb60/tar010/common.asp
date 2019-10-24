<!-- common.asp Rev 16.10.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼@  : common.asp
'*  ‹@”\ŠT—v      : ‰Šú‰æ–Ê‚ğ•\¦
'*  ”õl          :
'*  XV—š—ğ      : Rev 16.10.7 V‹Kì¬ by ‹g‘º‚İ
'                 : Rev 19.8.29 No.18_015 ŒyŒ¸Å—¦‘Î‰‡E”„ãŠÇ— by œA£
'************************************************************************
        
    Dim aplngResultCode_tar010
    Dim aplngLogonKigyoCD_tar010                'ƒƒOƒIƒ“Šé‹ÆCD
    Dim aplngKigyoCD_tar010                     'Šé‹ÆCD
    Dim aplngTenpoCD_tar010                     '“X•ÜCD
    Dim apstrUriagebi_tar010                    '”„ã“ú
    Dim apstrHyojijouken_tar010                 '•\¦ğŒ
    Dim aplngFcMode_tar010                      'FCƒ‚[ƒh
    Dim apstrWorkCreateDate_tar010              'WTA_”„ã‘¬•ñ‚Ìì¬“ú
    Dim apstrServerName_tar010                  'ƒT[ƒo[–¼
    Dim apstrReducedTaxRateStartDate_tar010     'ŒyŒ¸Å—¦ŠJn“ú
    apstrServerName_tar010 = cfGetServerName()
    aplngResultCode_tar010 = G_CON_RESULT_CODE_SUCCESSFUL

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  ŠÖ”–¼      : Function afDeleteWork_MeisaiSearch
'*  ‹@”\ŠT—v    : ƒ[ƒNƒe[ƒuƒ‹“à‚Ìƒf[ƒ^–‘Oíœ
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 16.10.7 V‹Kì¬ by ‹g‘º‚İ
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteWork_MeisaiSearch = False

    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & " DELETE FROM [SVA_”„ã“ú•ñ]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“ú] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      'ì¬“ú, varchar(19)

    'DELETEÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsertWork_MeisaiSearch
'*  ‹@”\ŠT—v    : ŒŸõŒ‹‰Ê‚ğƒ[ƒNƒe[ƒuƒ‹‚É“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 16.10.7 V‹Kì¬ by ‹g‘º‚İ
'               : Rev 19.8.29 No.18_015 ŒyŒ¸Å—¦‘Î‰‡E”„ãŠÇ— by œA£
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_MeisaiSearch = False

    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_”„ã“ú•ñ] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[ì¬“ú]"'2
    xSql = xSql & ",[FCKEY]"'3
    xSql = xSql & ",[Šé‹ÆCD]"'4
    xSql = xSql & ",[Šé‹ÆCDL]"'5
    xSql = xSql & ",[Šé‹Æ–¼ÌL]"'6
    xSql = xSql & ",[“X•ÜCD]"'7
    xSql = xSql & ",[“VŒó]"'8
    xSql = xSql & ",[“X•Ü–¼Ì]"'9
    xSql = xSql & ",[‘”„ã]"'10
    xSql = xSql & ",[Š„ˆøŒ”]"'11
    xSql = xSql & ",[Š„ˆø‹àŠz]"'12
    xSql = xSql & ",[’lˆøŒ”]"'13
    xSql = xSql & ",[’lˆø‹àŠz]"'14
    xSql = xSql & ",[”Ì‘£Œ”Œ”]"'15
    xSql = xSql & ",[”Ì‘£Œ”‹àŠz]"'16
    xSql = xSql & ",[»°ËŞ½—¿]"'17
    xSql = xSql & ",[ƒ”„ã]"'18
    xSql = xSql & ",[ŠOÅ‘ÎÛ”„ã]"'19
    xSql = xSql & ",[“àÅ‘ÎÛ”„ã]"'20
    xSql = xSql & ",[”ñ‰ÛÅ‘ÎÛ”„ã]"'21
    xSql = xSql & ",[Á”ïÅ]"'22
    xSql = xSql & ",[“àÅÁ”ïÅ]"'23
    xSql = xSql & ",[’lŠ„ˆøÅ]"'24
    xSql = xSql & ",[‘g”]"'25
    xSql = xSql & ",[‹q”]"'26
    xSql = xSql & ",[Œ»‹à”„ãŒ”]"'27
    xSql = xSql & ",[Œ»‹à”„ã‹àŠz]"'28
    xSql = xSql & ",[¸Ú¼Ş¯Ä”„ãŒ”]"'29
    xSql = xSql & ",[¸Ú¼Ş¯Ä”„ã‹àŠz]"'30
    xSql = xSql & ",[‹àŒ””„ãŒ”]"'31
    xSql = xSql & ",[‹àŒ””„ã‹àŠz]"'32
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚ ‚èŒ”]"'33
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚ ‚è‹àŠz]"'34
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚È‚µŒ”]"'35
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚È‚µ‹àŠz]"'36
    xSql = xSql & ",[Š|”„”„ãŒ”]"'37
    xSql = xSql & ",[Š|”„”„ã‹àŠz]"'38
    xSql = xSql & ",[’[”’lˆøŒ”]"'39
    xSql = xSql & ",[’[”’lˆø‹àŠz]"'40
    xSql = xSql & ",[–ß‚µŒ”]"'41
    xSql = xSql & ",[–ß‚µ‹àŠz]"'42
    xSql = xSql & ",[’ù³Œ”]"'43
    xSql = xSql & ",[’ù³‹àŠz]"'44
    xSql = xSql & ",[ÊİÃŞ¨ÒÆ­°æÁŒ”]"'45
    xSql = xSql & ",[ÊİÃŞ¨ÒÆ­°æÁ‹àŠz]"'46
    xSql = xSql & ",[‰ïŒv‘OˆêŠ‡æÁŒ”]"'47
    xSql = xSql & ",[‰ïŒv‘OˆêŠ‡æÁ‹àŠz]"'48
    xSql = xSql & ",[’lˆøŒã”„ã]"'49
    xSql = xSql & ",[‡Œv]"'50
    xSql = xSql & ",[‘g’P‰¿]"'51
    xSql = xSql & ",[‹q’P‰¿]"'52
    xSql = xSql & ",[È‰ñ“]—¦]"'53
    xSql = xSql & ",[È’P‰¿]"'54
    xSql = xSql & ",[’Ø‰ñ“]—¦]"'55
    xSql = xSql & ",[’Ø’P‰¿]"'56
    xSql = xSql & ",[”„ã—\Z]"'57
    xSql = xSql & ",[”„ã—\Z”ä]"'58
    xSql = xSql & ",[‹q”—\Z]"'59
    xSql = xSql & ",[‹q”—\Z”ä]"'60
    xSql = xSql & ",[¸°Îßİ·Šz]"'61
    xSql = xSql & ",[Šé‹Æ–¼ÌR]"'62
    xSql = xSql & ",[‘ÎÛŠúŠÔ]"'63
    xSql = xSql & ",[ŠOÅ‘ÎÛ”„ã_•W€Å—¦•ª]"'64
    xSql = xSql & ",[ŠOÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]"'65
    xSql = xSql & ",[“àÅ‘ÎÛ”„ã_•W€Å—¦•ª]"'66
    xSql = xSql & ",[“àÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]"'67
    xSql = xSql & ",[Á”ïÅ_•W€Å—¦•ª]"'68
    xSql = xSql & ",[Á”ïÅ_ŒyŒ¸Å—¦•ª]"'69
    xSql = xSql & ",[“àÅÁ”ïÅ_•W€Å—¦•ª]"'70
    xSql = xSql & ",[“àÅÁ”ïÅ_ŒyŒ¸Å—¦•ª]"'71
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"'1
    xSql = xSql & ",? AS [ì¬“ú]"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      'ì¬“ú, varchar(19)
    xSql = xSql & ",RIGHT('000000000'+CONVERT(VARCHAR,[A_‘¬•ñ_“ú•Ê”„ãF].Šé‹ÆCD),9)+RIGHT('00000'+CONVERT(VARCHAR,[A_‘¬•ñ_“ú•Ê”„ãF].“X•ÜCD),5) AS FCKEY"'3
    xSql = xSql & ",[A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD]"'4
    xSql = xSql & ",[A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD]"'5
    xSql = xSql & ",[M_Šé‹Æ].[Šé‹Æ—ªÌ]"'6
    xSql = xSql & ",[A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD]"'7
    xSql = xSql & ",[A_‘¬•ñ_“ú•Ê”„ãF].[“VŒó]"'8
    xSql = xSql & ",[M_“X•Ü].[“X•Ü–¼Ì]"'9
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‘”„ã],0)"'10
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆøŒ”],0)"'11
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆø‹àŠz],0)"'12
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’lˆøŒ”],0)"'13
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’lˆø‹àŠz],0)"'14
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”Œ”],0)"'15
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”‹àŠz],0)"'16
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[»°ËŞ½—¿],0)"'17
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[ƒ”„ã],0)"'18
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[ŠOÅ‘ÎÛ”„ã],0)"'19
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅ‘ÎÛ”„ã],0)"'20
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[”ñ‰ÛÅ‘ÎÛ”„ã],0)"'21
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ],0)"'22
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅÁ”ïÅ],0)"'23
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’lŠ„ˆøÅ],0)"'24
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‘g”],0)"'25
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”],0)"'26
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Œ»‹à”„ãŒ”],0)"'27
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Œ»‹à”„ã‹àŠz],0)"'28
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[¸Ú¼Ş¯Ä”„ãŒ”],0)"'29
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[¸Ú¼Ş¯Ä”„ã‹àŠz],0)"'30
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‹àŒ””„ãŒ”],0)"'31
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‹àŒ””„ã‹àŠz],0)"'32
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚ ‚èŒ”],0)"'33
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚ ‚è‹àŠz],0)"'34
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚È‚µŒ”],0)"'35
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚È‚µ‹àŠz],0)"'36
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Š|”„”„ãŒ”],0)"'37
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Š|”„”„ã‹àŠz],0)"'38
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’[”’lˆøŒ”],0)"'39
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’[”’lˆø‹àŠz],0)"'40
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒvŒãˆêŠ‡æÁŒ”],0)"'41
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒvŒãˆêŠ‡æÁ‹àŠz],0)"'42
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[POSÒÆ­°æÁŒ”],0)"'43
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[POSÒÆ­°æÁ‹àŠz],0)"'44
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[ÊİÃŞ¨ÒÆ­°æÁŒ”],0)"'45
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[ÊİÃŞ¨ÒÆ­°æÁ‹àŠz],0)"'46
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒv‘OˆêŠ‡æÁŒ”],0)"'47
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒv‘OˆêŠ‡æÁ‹àŠz],0)"'48
    xSql = xSql & ",CASE WHEN [M_”„ãŠî–{].[’[”’lˆø‹æ•ª] = 0 THEN"'49
    xSql = xSql & " [A_‘¬•ñ_“ú•Ê”„ãF].[‘”„ã]-[A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆø‹àŠz]-[A_‘¬•ñ_“ú•Ê”„ãF].[’lˆø‹àŠz]-[A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”‹àŠz]"
    xSql = xSql & " ELSE [A_‘¬•ñ_“ú•Ê”„ãF].[‘”„ã]-[A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆø‹àŠz]-[A_‘¬•ñ_“ú•Ê”„ãF].[’lˆø‹àŠz]-[A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”‹àŠz]-[A_‘¬•ñ_“ú•Ê”„ãF].[’[”’lˆø‹àŠz] END"    
    xSql = xSql & ",[A_‘¬•ñ_“ú•Ê”„ãF].[ƒ”„ã]+[A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ]"'50
    xSql = xSql & ",[dbo].[fn_CalculateHasuu]([WTA_”„ã‘¬•ñ].[ŒvZ—ñ_‘g’P‰¿],1,1)"'51
    xSql = xSql & ",[dbo].[fn_CalculateHasuu]([WTA_”„ã‘¬•ñ].[ŒvZ—ñ_‹q’P‰¿],1,1)"'52
    xSql = xSql & ",CASE WHEN [M_“X•Ü].[È”] = 0 THEN 0"'53
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuuDecimal]([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”]/[M_“X•Ü].[È”],3,1) END"
    xSql = xSql & ",CASE WHEN [M_“X•Ü].[È”] = 0 THEN 0"'54
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuu](([WTA_”„ã‘¬•ñ].[”„ã‹àŠz]+[A_‘¬•ñ_“ú•Ê”„ãF].[–¢‰ïŒv‹àŠz])/[M_“X•Ü].[È”],1,1) END"
    xSql = xSql & ",CASE WHEN [M_“X•Ü].[’Ø”] = 0 THEN 0"'55
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuuDecimal]([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”]/[M_“X•Ü].[’Ø”],3,1) END"
    xSql = xSql & ",CASE WHEN [M_“X•Ü].[’Ø”] = 0 THEN 0"'56
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuu](([WTA_”„ã‘¬•ñ].[”„ã‹àŠz]+[A_‘¬•ñ_“ú•Ê”„ãF].[–¢‰ïŒv‹àŠz])/[M_“X•Ü].[’Ø”],1,1) END"  
    xSql = xSql & ",[A_“ú•Ê”„ã—\ZF].[‹àŠz]"'57
    xSql = xSql & ",CASE WHEN ISNULL([A_“ú•Ê”„ã—\ZF].[‹àŠz],0) = 0 THEN 0"'58
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuuDecimal](([WTA_”„ã‘¬•ñ].[”„ã‹àŠz]+[A_‘¬•ñ_“ú•Ê”„ãF].[–¢‰ïŒv‹àŠz])/[A_“ú•Ê”„ã—\ZF].[‹àŠz]*100,3,1) END"
    xSql = xSql & ",[A_“ú•Ê”„ã—\ZF].[‹q”]"'59
    xSql = xSql & ",CASE WHEN ISNULL([A_“ú•Ê”„ã—\ZF].[‹q”],0) = 0 THEN 0"'60
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuuDecimal]([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”]/[A_“ú•Ê”„ã—\ZF].[‹q”]*100,3,1) END"
    xSql = xSql & ",0"'61
    xSql = xSql & ",NULL"'62
	xSql = xSql & ",		CASE [A_‘¬•ñ_“ú•Ê”„ãF].[“VŒó] "
	xSql = xSql & "			WHEN 0 THEN ? + '@“VŒóF–¢“ü—Í'"
	xSql = xSql & "			WHEN 1 THEN ? + '@“VŒóF°'"
	xSql = xSql & "			WHEN 2 THEN ? + '@“VŒóF“Ü'"
	xSql = xSql & "			WHEN 3 THEN ? + '@“VŒóF‰J'"
	xSql = xSql & "			WHEN 4 THEN ? + '@“VŒóFá'"
	xSql = xSql & "			ELSE ? + '@@“VŒóF‚»‚Ì‘¼' END"'63
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[ŠOÅ‘ÎÛ”„ã_•W€Å—¦•ª],0)"'64
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[ŠOÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª],0)"'65
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅ‘ÎÛ”„ã_•W€Å—¦•ª],0)"'66
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª],0)"'67
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ_•W€Å—¦•ª],0)"'68
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ_ŒyŒ¸Å—¦•ª],0)"'69
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅÁ”ïÅ_•W€Å—¦•ª],0)"'70
    xSql = xSql & ",ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅÁ”ïÅ_ŒyŒ¸Å—¦•ª],0)"'71
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar010), 80)       '”„ã“ú, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar010), 80)       '”„ã“ú, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar010), 80)       '”„ã“ú, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar010), 80)       '”„ã“ú, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar010), 80)       '”„ã“ú, varchar(80)
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar010), 80)       '”„ã“ú, varchar(80)
    xSql = xSql & " FROM [A_‘¬•ñ_“ú•Ê”„ãF] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_Šé‹Æ] WITH(NOLOCK)"
    xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [M_Šé‹Æ].[Šé‹ÆCD]"
    xSql = xSql & " INNER JOIN [M_“X•Ü] WITH(NOLOCK)"
    xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [M_“X•Ü].[Šé‹ÆCD]"
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD] = [M_“X•Ü].[“X•ÜCD]"
    xSql = xSql & " LEFT JOIN [M_”„ãŠî–{] WITH(NOLOCK)"
    xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [M_”„ãŠî–{].[Šé‹ÆCD]"
    xSql = xSql & " LEFT JOIN [A_“ú•Ê”„ã—\ZF] WITH(NOLOCK)"
    xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [A_“ú•Ê”„ã—\ZF].[Šé‹ÆCD]"
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD] = [A_“ú•Ê”„ã—\ZF].[“X•ÜCD]"
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[”„ã“ú] = [A_“ú•Ê”„ã—\ZF].[”„ã“ú]"
    xSql = xSql & " INNER JOIN [WTA_”„ã‘¬•ñ]"
    xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [WTA_”„ã‘¬•ñ].[Šé‹ÆCD]"
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD] = [WTA_”„ã‘¬•ñ].[“X•ÜCD]"
    xSql = xSql & " AND [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“ú] = ?"
    xSql = xSql & " AND [ƒT[ƒo[–¼] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar010, 19)      'ì¬“ú, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar010, 20)          'ƒT[ƒo[–¼, varchar(20)
    xSql = xSql & " WHERE [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = ?"    
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD] = ?"    
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[”„ã“ú] = ?"
    Call xParameterList.AddNumeric(aplngKigyoCD_tar010, 8, 0)      'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar010, 5, 0)      '“X•ÜCD, numeric(5, 0)
    Call xParameterList.AddVarchar(apstrUriagebi_tar010, 19)       '”„ã“ú, varchar(19)

    'INSERTÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    '¸°Îßİ·Šz‚ğUPDATE
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "UPDATE [SVA_”„ã“ú•ñ] SET"
    xSql = xSql & " [¸°Îßİ·Šz] ="
    xSql = xSql & " SVA_”„ã“ú•ñ.‡Œv"
    xSql = xSql & " -(SVA_”„ã“ú•ñ.Œ»‹à”„ã‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.¸Ú¼Ş¯Ä”„ã‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.‹àŒ””„ã‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.¸°Îßİ”„ã’Ş‘K‚ ‚è‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.¸°Îßİ”„ã’Ş‘K‚È‚µ‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.Š|”„”„ã‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.x•¥1‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.x•¥2‹àŠz"
    xSql = xSql & " + SVA_”„ã“ú•ñ.‚»‚Ì‘¼‹àŠz)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“ú] = ?"
    xSql = xSql & " AND [Šé‹ÆCD] = ?"
    xSql = xSql & " AND [“X•ÜCD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar010, 8, 0)       'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar010, 5, 0)       '“X•ÜCD, numeric(5, 0)

    'UPDATEÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afInsertWork_MeisaiSearch_Goukei()
'************************************************************************
'*  ŠÖ”–¼      : Function afInsertWork_MeisaiSearch_Goukei
'*  ‹@”\ŠT—v    : ŒŸõŒ‹‰Ê‚Ì‡Œv‚ğƒ[ƒNƒe[ƒuƒ‹‚É“o˜^
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 16.10.7 V‹Kì¬ by ‹g‘º‚İ
'               : Rev 19.8.29 No.18_015 ŒyŒ¸Å—¦‘Î‰‡E”„ãŠÇ— by œA£
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_MeisaiSearch_Goukei = False

    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_”„ã“ú•ñ] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[ì¬“ú]"'2
    xSql = xSql & ",[FCKEY]"'3
    xSql = xSql & ",[Šé‹ÆCD]"'4
    xSql = xSql & ",[Šé‹ÆCDL]"'5
    xSql = xSql & ",[Šé‹Æ–¼ÌL]"'6
    xSql = xSql & ",[“X•ÜCD]"'7
    xSql = xSql & ",[“X•Ü–¼Ì]"'9
    xSql = xSql & ",[‘”„ã]"'10
    xSql = xSql & ",[Š„ˆøŒ”]"'11
    xSql = xSql & ",[Š„ˆø‹àŠz]"'12
    xSql = xSql & ",[’lˆøŒ”]"'13
    xSql = xSql & ",[’lˆø‹àŠz]"'14
    xSql = xSql & ",[”Ì‘£Œ”Œ”]"'15
    xSql = xSql & ",[”Ì‘£Œ”‹àŠz]"'16
    xSql = xSql & ",[»°ËŞ½—¿]"'17
    xSql = xSql & ",[ƒ”„ã]"'18
    xSql = xSql & ",[ŠOÅ‘ÎÛ”„ã]"'19
    xSql = xSql & ",[“àÅ‘ÎÛ”„ã]"'20
    xSql = xSql & ",[”ñ‰ÛÅ‘ÎÛ”„ã]"'21
    xSql = xSql & ",[Á”ïÅ]"'22
    xSql = xSql & ",[“àÅÁ”ïÅ]"'23
    xSql = xSql & ",[’lŠ„ˆøÅ]"'24
    xSql = xSql & ",[‘g”]"'25
    xSql = xSql & ",[‹q”]"'26
    xSql = xSql & ",[Œ»‹à”„ãŒ”]"'27
    xSql = xSql & ",[Œ»‹à”„ã‹àŠz]"'28
    xSql = xSql & ",[¸Ú¼Ş¯Ä”„ãŒ”]"'29
    xSql = xSql & ",[¸Ú¼Ş¯Ä”„ã‹àŠz]"'30
    xSql = xSql & ",[‹àŒ””„ãŒ”]"'31
    xSql = xSql & ",[‹àŒ””„ã‹àŠz]"'32
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚ ‚èŒ”]"'33
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚ ‚è‹àŠz]"'34
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚È‚µŒ”]"'35
    xSql = xSql & ",[¸°Îßİ”„ã’Ş‘K‚È‚µ‹àŠz]"'36
    xSql = xSql & ",[Š|”„”„ãŒ”]"'37
    xSql = xSql & ",[Š|”„”„ã‹àŠz]"'38
    xSql = xSql & ",[’[”’lˆøŒ”]"'39
    xSql = xSql & ",[’[”’lˆø‹àŠz]"'40
    xSql = xSql & ",[–ß‚µŒ”]"'41
    xSql = xSql & ",[–ß‚µ‹àŠz]"'42
    xSql = xSql & ",[’ù³Œ”]"'43
    xSql = xSql & ",[’ù³‹àŠz]"'44
    xSql = xSql & ",[ÊİÃŞ¨ÒÆ­°æÁŒ”]"'45
    xSql = xSql & ",[ÊİÃŞ¨ÒÆ­°æÁ‹àŠz]"'46
    xSql = xSql & ",[‰ïŒv‘OˆêŠ‡æÁŒ”]"'47
    xSql = xSql & ",[‰ïŒv‘OˆêŠ‡æÁ‹àŠz]"'48
    xSql = xSql & ",[’lˆøŒã”„ã]"'49
    xSql = xSql & ",[‡Œv]"'50
    xSql = xSql & ",[‘g’P‰¿]"'51
    xSql = xSql & ",[‹q’P‰¿]"'52
    xSql = xSql & ",[¸°Îßİ·Šz]"'53
    xSql = xSql & ",[‘ÎÛŠúŠÔ]"'54
    xSql = xSql & ",[”„ã—\Z]"'57
    xSql = xSql & ",[”„ã—\Z”ä]"'58
    xSql = xSql & ",[‹q”—\Z]"'59
    xSql = xSql & ",[‹q”—\Z”ä]"'60
    xSql = xSql & ",[ŠOÅ‘ÎÛ”„ã_•W€Å—¦•ª]"'61
    xSql = xSql & ",[ŠOÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]"'62
    xSql = xSql & ",[“àÅ‘ÎÛ”„ã_•W€Å—¦•ª]"'63
    xSql = xSql & ",[“àÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]"'64
    xSql = xSql & ",[Á”ïÅ_•W€Å—¦•ª]"'65
    xSql = xSql & ",[Á”ïÅ_ŒyŒ¸Å—¦•ª]"'66
    xSql = xSql & ",[“àÅÁ”ïÅ_•W€Å—¦•ª]"'67
    xSql = xSql & ",[“àÅÁ”ïÅ_ŒyŒ¸Å—¦•ª]"'68
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"'1
    xSql = xSql & ",? AS [ì¬“ú]"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      'ì¬“ú, varchar(19)
    xSql = xSql & ",99999999999999"'3
    xSql = xSql & ",99999999"'4
    xSql = xSql & ",?"'5
    Call xParameterList.AddNumeric(aplngLogonKigyoCD_tar010, 8, 0)      'ƒƒOƒIƒ“Šé‹ÆCD, numeric(8, 0)
    xSql = xSql & ",(SELECT [M_Šé‹Æ].[Šé‹Æ—ªÌ] FROM [M_Šé‹Æ] WHERE [M_Šé‹Æ].[Šé‹ÆCD] = ?)"'6
    Call xParameterList.AddNumeric(aplngLogonKigyoCD_tar010, 8, 0)      'ƒƒOƒIƒ“Šé‹ÆCD, numeric(8, 0)
    xSql = xSql & ",99999"'7
    xSql = xSql & ",'‘‡Œv'"'9
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‘”„ã]),0)"'10
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆøŒ”]),0)"'11
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆø‹àŠz]),0)"'12
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[’lˆøŒ”]),0)"'13
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[’lˆø‹àŠz]),0)"'14
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”Œ”]),0)"'15
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”‹àŠz]),0)"'16
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[»°ËŞ½—¿]),0)"'17
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[ƒ”„ã]),0)"'18
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[ŠOÅ‘ÎÛ”„ã]),0)"'19
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅ‘ÎÛ”„ã]),0)"'20
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[”ñ‰ÛÅ‘ÎÛ”„ã]),0)"'21
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ]),0)"'22
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅÁ”ïÅ]),0)"'23
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[’lŠ„ˆøÅ]),0)"'24
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‘g”]),0)"'25
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”]),0)"'26
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Œ»‹à”„ãŒ”]),0)"'27
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Œ»‹à”„ã‹àŠz]),0)"'28
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[¸Ú¼Ş¯Ä”„ãŒ”]),0)"'29
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[¸Ú¼Ş¯Ä”„ã‹àŠz]),0)"'30
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‹àŒ””„ãŒ”]),0)"'31
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‹àŒ””„ã‹àŠz]),0)"'32
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚ ‚èŒ”]),0)"'33
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚ ‚è‹àŠz]),0)"'34
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚È‚µŒ”]),0)"'35
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[¸°Îßİ”„ã’Ş‘K‚È‚µ‹àŠz]),0)"'36
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Š|”„”„ãŒ”]),0)"'37
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Š|”„”„ã‹àŠz]),0)"'38
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[’[”’lˆøŒ”]),0)"'39
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[’[”’lˆø‹àŠz]),0)"'40
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒvŒãˆêŠ‡æÁŒ”]),0)"'41
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒvŒãˆêŠ‡æÁ‹àŠz]),0)"'42
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[POSÒÆ­°æÁŒ”]),0)"'43
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[POSÒÆ­°æÁ‹àŠz]),0)"'44
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[ÊİÃŞ¨ÒÆ­°æÁŒ”]),0)"'45
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[ÊİÃŞ¨ÒÆ­°æÁ‹àŠz]),0)"'46
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒv‘OˆêŠ‡æÁŒ”]),0)"'47
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‰ïŒv‘OˆêŠ‡æÁ‹àŠz]),0)"'48
    xSql = xSql & ",SUM(CASE WHEN [M_”„ãŠî–{].[’[”’lˆø‹æ•ª] = 0 THEN"'49
    xSql = xSql & " ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‘”„ã],0)-ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆø‹àŠz],0)-ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’lˆø‹àŠz],0)-ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”‹àŠz],0)"
    xSql = xSql & " ELSE ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[‘”„ã],0)-ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[Š„ˆø‹àŠz],0)-ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’lˆø‹àŠz],0)-ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[”Ì‘£Œ”‹àŠz],0)-ISNULL([A_‘¬•ñ_“ú•Ê”„ãF].[’[”’lˆø‹àŠz],0) END)"
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[ƒ”„ã]),0)+ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ]),0)"'50
    xSql = xSql & ",CASE WHEN ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‘g”]),0) = 0 THEN 0"'51   
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuu](ISNULL(SUM([WTA_”„ã‘¬•ñ].[”„ã‹àŠz]),0)/ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‘g”]),0),1,1) END"
    xSql = xSql & ",CASE WHEN ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”]),0) = 0 THEN 0"'52
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuu](ISNULL(SUM([WTA_”„ã‘¬•ñ].[”„ã‹àŠz]),0)/ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”]),0),1,1) END"
    xSql = xSql & ",0"'53
	xSql = xSql & ",?"'54
    Call xParameterList.AddVarchar(afFormatShiteiKikan(apstrUriagebi_tar010), 80)       '”„ã“ú, varchar(80)
    xSql = xSql & ",ISNULL(SUM([A_“ú•Ê”„ã—\ZF].[‹àŠz]),0)"'57
    xSql = xSql & ",CASE WHEN ISNULL(SUM([A_“ú•Ê”„ã—\ZF].[‹àŠz]),0) = 0 THEN 0"'58
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuuDecimal]((ISNULL(SUM([WTA_”„ã‘¬•ñ].[”„ã‹àŠz]),0)+ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[–¢‰ïŒv‹àŠz]),0))/SUM([A_“ú•Ê”„ã—\ZF].[‹àŠz])*100,3,1) END"    
    xSql = xSql & ",ISNULL(SUM([A_“ú•Ê”„ã—\ZF].[‹q”]),0)"'59
    xSql = xSql & ",CASE WHEN ISNULL(SUM([A_“ú•Ê”„ã—\ZF].[‹q”]),0) = 0 THEN 0"'60
    xSql = xSql & " ELSE [dbo].[fn_CalculateHasuuDecimal](ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[‹q”]),0)/ISNULL(SUM([A_“ú•Ê”„ã—\ZF].[‹q”]),0)*100,3,1) END"    
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[ŠOÅ‘ÎÛ”„ã_•W€Å—¦•ª]),0)"'61
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[ŠOÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]),0)"'62
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅ‘ÎÛ”„ã_•W€Å—¦•ª]),0)"'63
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]),0)"'64
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ_•W€Å—¦•ª]),0)"'65
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[Á”ïÅ_ŒyŒ¸Å—¦•ª]),0)"'66
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅÁ”ïÅ_•W€Å—¦•ª]),0)"'67
    xSql = xSql & ",ISNULL(SUM([A_‘¬•ñ_“ú•Ê”„ãF].[“àÅÁ”ïÅ_ŒyŒ¸Å—¦•ª]),0)"'68
    xSql = xSql & " FROM [A_‘¬•ñ_“ú•Ê”„ãF] WITH(NOLOCK)"    
    xSql = xSql & " INNER JOIN [WTA_”„ã‘¬•ñ] WITH(NOLOCK)"
    xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [WTA_”„ã‘¬•ñ].[Šé‹ÆCD]" 
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD] = [WTA_”„ã‘¬•ñ].[“X•ÜCD]" 
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[”„ã“ú] = ?"
    xSql = xSql & " AND [WTA_”„ã‘¬•ñ].[SESSIONID] = ?"
    xSql = xSql & " AND [WTA_”„ã‘¬•ñ].[ì¬“ú] = ?"
    xSql = xSql & " AND [WTA_”„ã‘¬•ñ].[ƒT[ƒo[–¼] = ?"    
    Call xParameterList.AddVarchar(apstrUriagebi_tar010, 19)            '”„ã“ú, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar010, 19)      'WTA_”„ã‘¬•ñ‚Ìì¬“ú, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar010, 20)          'ƒT[ƒo[–¼, varchar(20)
    xSql = xSql & " LEFT JOIN [M_”„ãŠî–{] WITH(NOLOCK)"
    xSql = xSql & " ON [M_”„ãŠî–{].[Šé‹ÆCD] = [WTA_”„ã‘¬•ñ].[Šé‹ÆCD]"
    xSql = xSql & " LEFT JOIN [A_“ú•Ê”„ã—\ZF] WITH(NOLOCK)"
    xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [A_“ú•Ê”„ã—\ZF].[Šé‹ÆCD]" 
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD] = [A_“ú•Ê”„ã—\ZF].[“X•ÜCD]" 
    xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[”„ã“ú] = [A_“ú•Ê”„ã—\ZF].[”„ã“ú]"

    'INSERTÀs
    Set apMeisaiDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    '¸°Îßİ·Šz‚ğUPDATE
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "UPDATE [SVA_”„ã“ú•ñ] SET"
    xSql = xSql & " [¸°Îßİ·Šz] ="
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & " SUM(SVA_”„ã“ú•ñ.‡Œv)"
    xSql = xSql & " -(SUM(SVA_”„ã“ú•ñ.Œ»‹à”„ã‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.¸Ú¼Ş¯Ä”„ã‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.‹àŒ””„ã‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.¸°Îßİ”„ã’Ş‘K‚ ‚è‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.¸°Îßİ”„ã’Ş‘K‚È‚µ‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.Š|”„”„ã‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.x•¥1‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.x•¥2‹àŠz)"
    xSql = xSql & " + SUM(SVA_”„ã“ú•ñ.‚»‚Ì‘¼‹àŠz))"
    xSql = xSql & " FROM SVA_”„ã“ú•ñ"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“ú] = ?"
    xSql = xSql & " AND [Šé‹ÆCD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar010, 8, 0)       'Šé‹ÆCD, numeric(8, 0)
    xSql = xSql & " )"    
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“ú] = ?"
    xSql = xSql & " AND [Šé‹ÆCD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar010, 8, 0)       'Šé‹ÆCD, numeric(8, 0)

    'UPDATEÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Goukei = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afGetWorkDataList()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetWorkDataList
'*  ‹@”\ŠT—v    : –¾×•\¦—pƒf[ƒ^‚ğæ“¾
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 16.10.7 V‹Kì¬ by ‹g‘º‚İ
'               : Rev 19.8.29 No.18_015 ŒyŒ¸Å—¦‘Î‰‡E”„ãŠÇ— by œA£
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False
        
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVA_”„ã“ú•ñ].[‘”„ã]"'0:index
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Š„ˆøŒ”]"'1
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Š„ˆø‹àŠz]"'2
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’lˆøŒ”]"'3
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’lˆø‹àŠz]"'4
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[”Ì‘£Œ”Œ”]"'5
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[”Ì‘£Œ”‹àŠz]"'6
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’lˆøŒã”„ã]"'7
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[»°ËŞ½—¿]"'8
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[ƒ”„ã]"'9
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[ŠOÅ‘ÎÛ”„ã]"'10
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[“àÅ‘ÎÛ”„ã]"'11
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[”ñ‰ÛÅ‘ÎÛ”„ã]"'12
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Á”ïÅ]"'13
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[“àÅÁ”ïÅ]"'14
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’lŠ„ˆøÅ]"'15
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‡Œv]"'16
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‘g”]"'17
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‘g’P‰¿]"'18
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‹q”]"'19
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‹q’P‰¿]"'20
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[È‰ñ“]—¦]"'21
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[È’P‰¿]"'22
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’Ø‰ñ“]—¦]"'23
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’Ø’P‰¿]"'24
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[”„ã—\Z”ä]"'25
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[”„ã—\Z]"'26
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‹q”—\Z”ä]"'27
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‹q”—\Z]"'28
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Œ»‹à”„ãŒ”]"'29
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Œ»‹à”„ã‹àŠz]"'30    
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[¸Ú¼Ş¯Ä”„ãŒ”]"'31
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[¸Ú¼Ş¯Ä”„ã‹àŠz]"'32
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‹àŒ””„ãŒ”]"'33
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‹àŒ””„ã‹àŠz]"'34
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[¸°Îßİ”„ã’Ş‘K‚ ‚èŒ”]"'35
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[¸°Îßİ”„ã’Ş‘K‚ ‚è‹àŠz]"'36
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[¸°Îßİ”„ã’Ş‘K‚È‚µŒ”]"'37
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[¸°Îßİ”„ã’Ş‘K‚È‚µ‹àŠz]"'38
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Š|”„”„ãŒ”]"'39
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Š|”„”„ã‹àŠz]"'40
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‚»‚Ì‘¼‰ñ”]"'41
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‚»‚Ì‘¼‹àŠz]"'42
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’[”’lˆøŒ”]"'43
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’[”’lˆø‹àŠz]"'44
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[¸°Îßİ·Šz]"'45
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[ÊİÃŞ¨ÒÆ­°æÁŒ”]"'46
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[ÊİÃŞ¨ÒÆ­°æÁ‹àŠz]"'47
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’ù³Œ”]"'48
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[’ù³‹àŠz]"'49
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‰ïŒv‘OˆêŠ‡æÁŒ”]"'50
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‰ïŒv‘OˆêŠ‡æÁ‹àŠz]"'51
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[–ß‚µŒ”]"'52
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[–ß‚µ‹àŠz]"'53
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[“X•Ü–¼Ì]"'54
    xSql = xSql & ",[WTA_”„ã‘¬•ñ].[–¢‰ïŒvŒ”]"'55
    xSql = xSql & ",[WTA_”„ã‘¬•ñ].[–¢‰ïŒv‹àŠz]"'56
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[‘ÎÛŠúŠÔ]"'57
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Šé‹Æ–¼ÌL]"'58
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[ŠOÅ‘ÎÛ”„ã_•W€Å—¦•ª]"'59
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[ŠOÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]"'60
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[“àÅ‘ÎÛ”„ã_•W€Å—¦•ª]"'61
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[“àÅ‘ÎÛ”„ã_ŒyŒ¸Å—¦•ª]"'62
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Á”ïÅ_•W€Å—¦•ª]"'63
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[Á”ïÅ_ŒyŒ¸Å—¦•ª]"'64
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[“àÅÁ”ïÅ_•W€Å—¦•ª]"'65
    xSql = xSql & ",[SVA_”„ã“ú•ñ].[“àÅÁ”ïÅ_ŒyŒ¸Å—¦•ª]"'66
    If aplngTenpoCD_tar010 <> 99999 Then
        xSql = xSql & ",[A_‘¬•ñ_“ú•Ê”„ãF].[‘¬•ñÃŞ°Àì¬“ú]"'67
    End If            
    xSql = xSql & " FROM [SVA_”„ã“ú•ñ] WITH(NOLOCK)"
    If aplngTenpoCD_tar010 <> 99999 Then
        xSql = xSql & " INNER JOIN [A_‘¬•ñ_“ú•Ê”„ãF]"
        xSql = xSql & " ON [A_‘¬•ñ_“ú•Ê”„ãF].[Šé‹ÆCD] = [SVA_”„ã“ú•ñ].[Šé‹ÆCD]"
        xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[“X•ÜCD] = [SVA_”„ã“ú•ñ].[“X•ÜCD]"
        xSql = xSql & " AND [A_‘¬•ñ_“ú•Ê”„ãF].[”„ã“ú] = ?"    
        Call xParameterList.AddVarchar(apstrUriagebi_tar010, 19)    '”„ã“ú, varchar(19)
    End If
    xSql = xSql & " INNER JOIN [WTA_”„ã‘¬•ñ]"
    xSql = xSql & " ON [WTA_”„ã‘¬•ñ].[Šé‹ÆCD] = [SVA_”„ã“ú•ñ].[Šé‹ÆCD]"
    xSql = xSql & " AND [WTA_”„ã‘¬•ñ].[“X•ÜCD] = [SVA_”„ã“ú•ñ].[“X•ÜCD]"
    xSql = xSql & " AND [WTA_”„ã‘¬•ñ].[SESSIONID] = ?"
    xSql = xSql & " AND [WTA_”„ã‘¬•ñ].[ì¬“ú] = ?"
    xSql = xSql & " AND [WTA_”„ã‘¬•ñ].[ƒT[ƒo[–¼] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar010, 19)      'ì¬“ú, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar010, 20)          'ƒT[ƒo[–¼, varchar(20)
    xSql = xSql & " WHERE [SVA_”„ã“ú•ñ].[SESSIONID] = ?"
    xSql = xSql & " AND [SVA_”„ã“ú•ñ].[ì¬“ú] = ?"
    xSql = xSql & " AND [SVA_”„ã“ú•ñ].[Šé‹ÆCD] = ?"
    xSql = xSql & " AND [SVA_”„ã“ú•ñ].[“X•ÜCD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“ú, varchar(19)    
    Call xParameterList.AddNumeric(aplngKigyoCD_tar010, 8, 0)       'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar010, 5, 0)       '“X•ÜCD, numeric(5, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")

    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        afGetWorkDataList = True
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
End Function

Function afUpdateWork_Kigyo()
'************************************************************************
'*  ŠÖ”–¼      : Function afUpdateWork_Kigyo
'*  ‹@”\ŠT—v    : Šé‹Æî•ñ‚ğXV
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 16.10.7 V‹Kì¬ by ‹g‘º‚İ
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM

    afUpdateWork_Kigyo = False

	'’ •[•\¦İ’è‚ğæ“¾
	If Not cfGetRptDispConf(aplngLogonKigyoCD_tar010, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_”„ã“ú•ñ", "Šé‹ÆCD", "“X•ÜCD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'ƒGƒ‰[
        Call csOutputLogTxt(err.number, "afUpdateWork_Kigyo(common.asp):’ •[•\¦İ’èæ“¾ƒGƒ‰[:" , "Error", "tafb60")
        aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
		Exit Function
	End If
    
    Set xParameterList = New ParameterList        
    'SQL•¶
	xSql = ""
	xSql = xSql & "UPDATE SVA_”„ã“ú•ñ"
	xSql = xSql & "   SET Šé‹ÆCDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , Šé‹Æ–¼ÌL = " & xstrItemKigyoNM_L
    If aplngTenpoCD_tar010 <> 99999 Then
	    xSql = xSql & "     , “X•Ü–¼Ì  = " & xstrItemTenpoNM
	    xSql = xSql & "     , Šé‹Æ–¼ÌR = " & xstrItemKigyoDisp_R
    End If
	xSql = xSql & "  FROM SVA_”„ã“ú•ñ"
    If aplngTenpoCD_tar010 <> 99999 Then
	    xSql = xSql & xstrJoinSql
    Else
        xSql = xSql & " LEFT JOIN M_Šé‹Æ WK_Šé‹Æ_L" 
        xSql = xSql & " ON WK_Šé‹Æ_L.Šé‹ÆCD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCD_tar010, 8, 0)      'ƒƒOƒIƒ“Šé‹ÆCD, numeric(8, 0)
    End If
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND ì¬“ú  = '" & apstrWorkCreateDate & "'"

    'UPDATEÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Kigyo(common.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Kigyo = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afGetReducedTaxRateStartDate()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetReducedTaxRateStartDate
'*  ‹@”\ŠT—v    : ŒyŒ¸Å—¦ŠJn“ú‚ğæ“¾‚·‚é
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íAFalse:ˆÙí
'*  ”õl        :
'*  XV—š—ğ    : Rev 19.8.29 No.18_015 ŒyŒ¸Å—¦‘Î‰‡E”„ãŠÇ— by œA£
'************************************************************************
    Dim xSql
    Dim xResultCode

	afGetReducedTaxRateStartDate = False

	xSql = " SELECT ŒyŒ¸Å—¦ŠJn“ú FROM M_ºİÄÛ°Ù WITH(NOLOCK) WHERE ID = 1"

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, apstrReducedTaxRateStartDate_tar010, "afGetReducedTaxRateStartDate(common.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        afGetReducedTaxRateStartDate = True
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar010 = G_CON_RESULT_CODE_NG
        End If
		Exit Function
    End Select

End Function
%>

