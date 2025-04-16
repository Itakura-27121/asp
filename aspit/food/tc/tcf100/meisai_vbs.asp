<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : meisai_vbs.asp
'*  ‹@”\ŠT—v    : •ÏX—š—ð–¾×‰æ–Ê‚ÌVBScript
'*  ”õl        : 
'*  XV—š—ð    : Rev 16.1.16 No.16_059 ƒŒƒVƒsPJ(’²—H’ö•\) V‹Kì¬ byXì
'*              : Rev 23.4.27  V2A9-98 H‚ÌˆÀSî•ñƒT[ƒrƒX@ƒŠƒjƒ…[ƒAƒ‹is-1162j by ”’…
'*              : Rev 25.1.22  V2A9-1156 H‚ÌˆÀSî•ñƒT[ƒrƒX‹@”\Šg’£‚ÌŒis-1371j by ‹g‘º
'************************************************************************

Sub asInitialize_Meisai()
'************************************************************************
'*  ŠÖ”–¼      : Function asInitialize_Meisai()
'*  ‹@”\ŠT—v    : •ÏX—š—ð–¾×‰æ–Ê‚Ì‰Šúˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.16 No.16_059 ƒŒƒVƒsPJ(’²—H’ö•\) V‹Kì¬ byXì
'************************************************************************
    Dim xIdx
    
    Call csCollectOperationLog("‰Šú•\Ž¦")
    Call csWriteDebugLog("asInitialize_Meisai(meisai_vbs.asp)", "–¾×‰æ–Ê")
    
    '--------------------------------------------------
    '•Ï”‰Šú‰»ˆ—i’²—H’ö•\ˆê——(tcf080)‚©‚ç‚ÌPOST’l‚ðŽæ“¾j
    '--------------------------------------------------
    apstrChouriKouteihyoId = apRequestDataMap.GetStrNullToDefault("hidKouteihyoId","0")
    aplngChouriKouteiKubun = apRequestDataMap.GetLng("hidChouriKouteiKubun",P_CON_CHOURI_KOUTEI_KUBUN_HANSEIHIN)
    apblnIsExistTenpoMenu  = apRequestDataMap.GetBool("hidIsExistTenpoMenu")
    
    '‰Šú’l‚ÌƒZƒbƒg
    apstrWorkCreateDate = cfSetDatetime()
    aplngCompareGeneration = 1
    apstrRirekiKoukaiDatetime_0 = ""
    apstrRirekiKoukaiDatetime_1 = ""
    apstrRirekiKoukaiDatetime_2 = ""
    
    
    
    '--------------------------------------------------
    '‘ÎÛ‚Ì’²—H’ö•\‚Ì’¼‹ß‚R¢‘ã‚Ìƒf[ƒ^‚ðƒ[ƒN‚É“o˜^
    '--------------------------------------------------
    
    
    '’¼‹ß3¢‘ã•ª‚Ì—š—ðƒf[ƒ^î•ñ‚ðŽæ“¾
    If Not afGetRirekiInfo_3Generations() Then
        Exit Sub
    End If
    
    ' ƒ[ƒNƒe[ƒuƒ‹“à‚Ìƒf[ƒ^Ž–‘Oíœ
    If Not afDeleteWork_MeisaiSearch() Then
        Exit Sub
    End If
    
    ' ŒŸõŒ‹‰Ê‚ð‘S‚Äƒ[ƒNƒe[ƒuƒ‹‚É“o˜^(1¢‘ã•ª‚¸‚Âƒ‹[ƒv‚µ‚Ä“o˜^)
    For xIdx = 0 To apRirekiInfoDBResult.RecordCnt - 1
        If Not afInsertWork_MeisaiSearch(xIdx) Then
            Exit Sub
        End If
    Next

    'ƒJƒeƒSƒŠ”Ô†‚ðUPDATE
    If Not afUpdateWorkData_CategoryNumber() Then
        Exit Sub
    End If

    '[M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×]‚©‚çŽæ“¾‚Å‚«‚È‚¢ƒŒƒCƒAƒEƒgî•ñ‚ðUPDATE
    If Not afUpdateWorkData_LayoutInfo_ByContentsId() Then
        Exit Sub
    End If


    
    '--------------------------------------------------
    'ƒ[ƒNƒe[ƒuƒ‹‚©‚ç•\Ž¦‘ÎÛƒf[ƒ^‚ðŽæ“¾
    '--------------------------------------------------
    
    If Not afGetWorkDataList(aplngCompareGeneration) Then
        Exit Sub
    End If
    
    
End Sub

Function afGetRirekiInfo_3Generations()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetRirekiInfo_3Generations
'*  ‹@”\ŠT—v    : ’¼‹ß3¢‘ã•ª‚Ì—š—ðƒf[ƒ^î•ñ‚ðŽæ“¾
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.16 No.16_059 ƒŒƒVƒsPJ(’²—H’ö•\) V‹Kì¬ byXì
'************************************************************************

    Dim xSql
    Dim xParameterList
    
    afGetRirekiInfo_3Generations = False
    
    
    Set xParameterList = New ParameterList
    
    'SQL•¶
    xSql = ""
    xSql = xSql & " SELECT TOP 3"
    xSql = xSql & "  [C_—š—ð_’²—H’ö•\].[ŒöŠJ“úŽž]"
    xSql = xSql & " ,[C_—š—ð_’²—H’ö•\].[’²—H’ö•\—š—ðID]"
    xSql = xSql & " ,[C_—š—ð_’²—H’ö•\].[’²—H’ö•\ID]"
    xSql = xSql & " FROM [C_—š—ð_’²—H’ö•\]"

    'Û¸Þ²Ýî•ñ‚ÆA’²—H’ö‹æ•ª‚É‚æ‚èŽæ“¾ðŒ‚ð•ªŠò
    If Not apblnIsTenpo Then
        'Ÿ–{•”ƒƒOƒCƒ“Žž
        Select Case aplngChouriKouteiKubun
        Case P_CON_CHOURI_KOUTEI_KUBUN_TENPOMENU
            '“X•ÜÒÆ­°
            xSql = xSql & " WHERE [C_—š—ð_’²—H’ö•\].[’²—H’ö•\ID] = ?"
            Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '’²—H’ö•\ID, Numeric(32, 0)
        Case Else
            '‹Æ‘ÔÒÆ­° or ”¼»•i
            xSql = xSql & " WHERE [C_—š—ð_’²—H’ö•\].[’²—H’ö•\ID] = ?"
            Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '’²—H’ö•\ID, Numeric(32, 0)
            xSql = xSql & " AND ([C_—š—ð_’²—H’ö•\].[“X•ÜCD] = 0 AND [C_—š—ð_’²—H’ö•\].[ŒÂ•Ê“X•Ü—p“X•ÜCD] = 0)"
        End Select
        
    Else
        'Ÿ“X•ÜƒƒOƒCƒ“Žž
        Select Case aplngChouriKouteiKubun
        Case P_CON_CHOURI_KOUTEI_KUBUN_HANSEIHIN
            '”¼»•i:“¯ˆêŒöŠJ“úŽž‚ÉƒƒOƒCƒ““X•Ü‚ÌŒÂ•Ê“X•Ü—p‚Ìƒf[ƒ^‚ª‚ ‚ê‚Î‚»‚¿‚ç‚ð—Dæ‚·‚é
            xSql = xSql & " WHERE [C_—š—ð_’²—H’ö•\].[’²—H’ö•\ID] = ?"
            Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '’²—H’ö•\ID, Numeric(32, 0)
            xSql = xSql & "  AND EXISTS( "
            xSql = xSql & "    SELECT"
            xSql = xSql & "      * "
            xSql = xSql & "    FROM ("
            xSql = xSql & "        SELECT"
            xSql = xSql & "          ŒöŠJ“úŽž"
            xSql = xSql & "          , MAX(ŒÂ•Ê“X•Ü—p“X•ÜCD) AS ŒÂ•Ê“X•Ü—p“X•ÜCD "
            xSql = xSql & "        FROM [C_—š—ð_’²—H’ö•\] "
            xSql = xSql & "        WHERE"
            xSql = xSql & "          ’²—H’ö•\ID = ? "
            xSql = xSql & "          AND ŒÂ•Ê“X•Ü—p“X•ÜCD in (0, ?) "
            xSql = xSql & "        GROUP BY"
            xSql = xSql & "          ŒöŠJ“úŽž"
            xSql = xSql & "      ) AS TMP "
            xSql = xSql & "    WHERE"
            xSql = xSql & "      TMP.ŒÂ•Ê“X•Ü—p“X•ÜCD = [C_—š—ð_’²—H’ö•\].ŒÂ•Ê“X•Ü—p“X•ÜCD "
            xSql = xSql & "      AND TMP.ŒöŠJ“úŽž = [C_—š—ð_’²—H’ö•\].ŒöŠJ“úŽž"
            xSql = xSql & "  ) "
            Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '’²—H’ö•\ID, Numeric(32, 0)
            Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '“X•ÜCD, Numeric(4, 0)
            
        Case Else
            '‹Æ‘ÔÒÆ­° or “X•ÜÒÆ­°
            If Not apblnIsExistTenpoMenu Then
                '[M_“X•ÜÒÆ­°]‚ª‘¶Ý‚µ‚È‚¢“X•Ü‚Ìê‡
                xSql = xSql & " WHERE [C_—š—ð_’²—H’ö•\].[’²—H’ö•\ID] = ?"
                Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '’²—H’ö•\ID, Numeric(32, 0)
                xSql = xSql & " AND ([C_—š—ð_’²—H’ö•\].[“X•ÜCD] = 0 AND [C_—š—ð_’²—H’ö•\].[ŒÂ•Ê“X•Ü—p“X•ÜCD] = 0)"
            Else
                '[M_“X•ÜÒÆ­°]‚ª‘¶Ý‚·‚é“X•Ü‚Ìê‡FˆøŒp’l‚Ì’²—H’ö•\ID‚Æ“¯‚¶ƒƒjƒ…[‚Ì’²—H’ö•\ƒf[ƒ^‚ð‘ÎÛ‚Æ‚·‚é
                xSql = xSql & " WHERE EXISTS ("
                xSql = xSql & "     SELECT * "
                xSql = xSql & "    FROM [C_—š—ð_’²—H’ö•\] AS TMP "
                xSql = xSql & "    WHERE"
                xSql = xSql & "      [’²—H’ö•\ID] = ? "
                xSql = xSql & "      AND TMP.[Šé‹ÆCD] = [C_—š—ð_’²—H’ö•\].[Šé‹ÆCD] "
                xSql = xSql & "      AND TMP.[ÒÆ­°‹æ•ª] = [C_—š—ð_’²—H’ö•\].[ÒÆ­°‹æ•ª] "
                xSql = xSql & "      AND TMP.[ÒÆ­°CD] = [C_—š—ð_’²—H’ö•\].[ÒÆ­°CD] "
                xSql = xSql & "      AND TMP.[V‹Œ‹æ•ª] = [C_—š—ð_’²—H’ö•\].[V‹Œ‹æ•ª] "
                xSql = xSql & "  ) "
                xSql = xSql & " AND ("
                xSql = xSql & " [C_—š—ð_’²—H’ö•\].[“X•ÜCD] = ?"
                xSql = xSql & " OR ([C_—š—ð_’²—H’ö•\].[‹Æ‘ÔCD] = (SELECT ‹Æ‘ÔCD FROM M_“X•Ü WHERE Šé‹ÆCD = ? AND “X•ÜCD = ?) AND [C_—š—ð_’²—H’ö•\].[ŒÂ•Ê“X•Ü—p“X•ÜCD] = ?)"
                xSql = xSql & " )"
                Call xParameterList.AddNumeric(apstrChouriKouteihyoId, 32, 0)   '’²—H’ö•\ID, Numeric(32, 0)
                Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '“X•ÜCD, Numeric(4, 0)
                Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   'Šé‹ÆCD, Numeric(8, 0)                
                Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '“X•ÜCD, Numeric(4, 0)
                Call xParameterList.AddNumeric(aplngLogonTenpoCd, 4, 0)   '“X•ÜCD, Numeric(4, 0)
            End If

        End Select
    End If


    xSql = xSql & " ORDER BY [C_—š—ð_’²—H’ö•\].[ŒöŠJ“úŽž] DESC"

    Set apRirekiInfoDBResult = cfSelectArrayData(xSql, xParameterList, "afGetRirekiInfo_3Generations(meisai_vbs.asp)")
    Select Case apRirekiInfoDBResult.Code
    Case SQL_SUCCESS
        If apRirekiInfoDBResult.RecordCnt = 1 Then
            '—š—ðƒf[ƒ^‚ª1Œ‚Ìê‡
            '¦‚±‚Ìê‡‚Í’²—H’ö•\ˆê——(tcf080)‚©‚ç‚±‚Ì‰æ–Ê(tcf100)‚ªŒÄ‚Ño‚³‚ê‚È‚¢‚Ì‚ÅŠî–{‚Í‚ ‚è“¾‚È‚¢ƒpƒ^[ƒ“
            Call csOutputSqlLogError_Param("afGetRirekiInfo_3Generations(meisai_vbs.asp):”äŠrƒf[ƒ^–³‚µ", xSql, xParameterList)
            aplngErrorCode = G_CON_RESULT_CODE_NO_DATA
        Else
            afGetRirekiInfo_3Generations = True
            '¢‘ãØ‘ÖŽž‚Ì–¾×Ä•\Ž¦—p‚É3¢‘ã•ª‚ÌŒöŠJ“ú•t‚ð•ÛŽ(3¢‘ã–Ú‚Í‚ ‚ê‚Î)
            apstrRirekiKoukaiDatetime_0 = cfTryCStr(apRirekiInfoDBResult.RecordTbl(P_CON_IDX_RIREKI_KOUKAI_DATETIME, 0))
            apstrRirekiKoukaiDatetime_1 = cfTryCStr(apRirekiInfoDBResult.RecordTbl(P_CON_IDX_RIREKI_KOUKAI_DATETIME, 1))
            If apRirekiInfoDBResult.RecordCnt = 3 Then
                apstrRirekiKoukaiDatetime_2 = cfTryCStr(apRirekiInfoDBResult.RecordTbl(P_CON_IDX_RIREKI_KOUKAI_DATETIME, 2))
            End If
        End If
        
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetRirekiInfo_3Generations(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        aplngErrorCode = G_CON_RESULT_CODE_NO_DATA
    Case Else
        'SQL_NG
        If apRirekiInfoDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  ŠÖ”–¼      : Function afDeleteWork_MeisaiSearch
'*  ‹@”\ŠT—v    : ƒ[ƒNƒe[ƒuƒ‹“à‚Ìƒf[ƒ^Ž–‘Oíœ
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.16 No.16_059 ƒŒƒVƒsPJ(’²—H’ö•\) V‹Kì¬ byXì
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "DELETE FROM [WC_’²—H’ö•\•ÏX—š—ð] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“úŽž] = ?"
    xSql = xSql & " AND [ƒT[ƒo[–¼] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) 'ì¬“úŽž, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ƒT[ƒo[–¼, varchar(20)
    
    'DELETEŽÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afDeleteWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch(ByVal vlngGeneration)
'************************************************************************
'*  ŠÖ”–¼      : Function afInsertWork_MeisaiSearch
'*  ‹@”\ŠT—v    : ŒŸõŒ‹‰Ê‚ðƒ[ƒNƒe[ƒuƒ‹‚É“o˜^
'*  ˆø”        : ByVal vlngGeneration    : ¢‘ã(IN)i0:ÅV 1:1¢‘ã‘O 2:2¢‘ã‘Oj
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.16 No.16_059 ƒŒƒVƒsPJ(’²—H’ö•\) V‹Kì¬ byXì
'*              : Rev 23.4.27  V2A9-98 H‚ÌˆÀSî•ñƒT[ƒrƒX@ƒŠƒjƒ…[ƒAƒ‹is-1162j by ”’…
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_MeisaiSearch = False
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [WC_’²—H’ö•\•ÏX—š—ð] ( "
    xSql = xSql & "  [SESSIONID]"
    xSql = xSql & "  , [ì¬“úŽž]"
    xSql = xSql & "  , [ƒT[ƒo[–¼]"
    xSql = xSql & "  , [’²—H’ö•\ID]"
    xSql = xSql & "  , [ŒÂ•Ê“X•Ü—p“X•ÜCD]"
    xSql = xSql & "  , [’²—H’ö•\—š—ðID]"
    'xSql = xSql & "  , [ƒJƒeƒSƒŠ”Ô†]"   'Œã‚ÅUPDATE‚·‚é
    xSql = xSql & "  , [€–ÚNo]"
    xSql = xSql & "  , [’ •[€–ÚID]"
    xSql = xSql & "  , [•\Ž¦“à—eID]"
    xSql = xSql & "  , [Ž}”Ô]"
    xSql = xSql & "  , [’ •[€–Ú–¼]"
    xSql = xSql & "  , [¢‘ã]"
    xSql = xSql & "  , [ŒöŠJ“úŽž]"
    xSql = xSql & "  , [‘I‘ðƒŒƒCƒAƒEƒgCD]"
    xSql = xSql & "  , [“ü—Í’l]"
    xSql = xSql & "  , [’[”ˆ—‹æ•ª]"
    xSql = xSql & "  , [’[”ˆ——LŒøŒ…”]"
    xSql = xSql & "  , [o—Í‘Ž®]"
    xSql = xSql & "  , [€–Ú”ñ•\Ž¦‰»]"
    xSql = xSql & "  , [“X•Ü”ñ•\Ž¦‰»]"
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & "   ? AS [SESSIONID]"
    xSql = xSql & "  ,? AS [ì¬“úŽž]"
    xSql = xSql & "  ,? AS [ƒT[ƒo[–¼]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         'ì¬“úŽž, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'ƒT[ƒo[–¼, varchar(20)
    xSql = xSql & "  , [C_—š—ð_’²—H’ö•\].[’²—H’ö•\ID]"
    xSql = xSql & "  , [C_—š—ð_’²—H’ö•\].[ŒÂ•Ê“X•Ü—p“X•ÜCD]"
    xSql = xSql & "  , [C_—š—ð_’²—H’ö•\].[’²—H’ö•\—š—ðID]"
    xSql = xSql & "  , ISNULL([M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[€–ÚNo], 99)"
    xSql = xSql & "  , [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] "
    '¢‘ã=0(ÅV)‚Ì’²—H’ö•\ID‚É•R‚Ã‚­ƒŒƒCƒAƒEƒg‚Ì•\Ž¦“à—eID‚ÌŽæ“¾iƒAƒŒƒ‹ƒQƒ“î•ñ‚Í“o˜^‚ª–³‚¢‚Ì‚Å—š—ðƒf[ƒ^‚©‚çŽæ“¾j
    xSql = xSql & "  , CASE "
    xSql = xSql & "    WHEN [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "' "
    xSql = xSql & "    THEN ISNULL(ƒAƒŒƒ‹ƒQƒ“.[•\Ž¦“à—eID],[MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID]) "
    xSql = xSql & "    WHEN [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] BETWEEN 'R11_N01' AND 'R11_N06' "
    xSql = xSql & "    THEN ISNULL(‰h—{¬•ª.[•\Ž¦“à—eID],[MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID]) "
    xSql = xSql & "    ELSE [M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[•\Ž¦“à—eID] "
    xSql = xSql & "    END AS •\Ž¦“à—eID"
    xSql = xSql & "  , ISNULL(’²—H’ö•\Ú×.[Ž}”Ô], 0)"
    xSql = xSql & "  , ISNULL([M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[’ •[€–Ú–¼], '') AS ’ •[€–Ú–¼"
    xSql = xSql & "  , ? AS ¢‘ã"
    Call xParameterList.AddNumeric(vlngGeneration, 1, 0)         '¢‘ã, Numeric(1, 0)
    xSql = xSql & "  , [C_—š—ð_’²—H’ö•\].[ŒöŠJ“úŽž]"
    xSql = xSql & "  , [C_’²—H’ö•\].[‘I‘ðƒŒƒCƒAƒEƒgCD]"
    xSql = xSql & "  , CASE "
    xSql = xSql & "    WHEN [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "' "
    xSql = xSql & "    THEN ISNULL(ƒAƒŒƒ‹ƒQƒ“.[“ü—Í’l],0) "
    xSql = xSql & "    WHEN [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] BETWEEN 'R11_N01' AND 'R11_N06' "
    xSql = xSql & "    THEN ISNULL(‰h—{¬•ª.[“ü—Í’l],'') "
    xSql = xSql & "    ELSE ISNULL(’²—H’ö•\Ú×.[“ü—Í’l],'') "
    xSql = xSql & "    END AS “ü—Í’l"
    xSql = xSql & "  , ISNULL([M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[’[”ˆ—‹æ•ª], 9) AS ’[”ˆ—‹æ•ª"
    xSql = xSql & "  , ISNULL([M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[’[”ˆ——LŒøŒ…”], 0) AS ’[”ˆ——LŒøŒ…”"
    xSql = xSql & "  , ISNULL([M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[o—Í‘Ž®], 0) AS o—Í‘Ž®"
    xSql = xSql & "  , ISNULL([M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[€–Ú”ñ•\Ž¦‰»], 0) AS €–Ú”ñ•\Ž¦‰»"
    xSql = xSql & "  , ISNULL([M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[“X•Ü”ñ•\Ž¦‰»], 0) AS “X•Ü”ñ•\Ž¦‰» "
    
    xSql = xSql & "FROM  [MNT_’²—H’ö•\_’ •[€–ÚID] WITH(NOLOCK)"
    
    '¢‘ã=0(ÅV)‚Ì’²—H’ö•\ID‚É•R‚Ã‚­ƒŒƒCƒAƒEƒgî•ñ‚ðŽæ“¾‚·‚é
    xSql = xSql & "  INNER JOIN [C_’²—H’ö•\]"
    xSql = xSql & "    ON [C_’²—H’ö•\].[’²—H’ö•\ID] = ?"
    Call xParameterList.AddNumeric(apRirekiInfoDBResult.RecordTbl(P_CON_IDX_RIREKI_KOUTEIHYO_ID, 0), 32, 0)   '’²—H’ö•\ID, Numeric(32, 0)
    xSql = xSql & "  LEFT JOIN [M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×] WITH (NOLOCK) "
    xSql = xSql & "    ON [M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[ƒŒƒCƒAƒEƒgCD] = [C_’²—H’ö•\].[‘I‘ðƒŒƒCƒAƒEƒgCD] "
    xSql = xSql & "    AND [M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[’ •[€–ÚID] = [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] "

    '—š—ðƒf[ƒ^‚ÌŽæ“¾
    xSql = xSql & "  LEFT JOIN [C_—š—ð_’²—H’ö•\] WITH (NOLOCK) "
    xSql = xSql & "    ON [C_—š—ð_’²—H’ö•\].[’²—H’ö•\—š—ðID] = ? "
    Call xParameterList.AddNumeric(apRirekiInfoDBResult.RecordTbl(P_CON_IDX_RIREKI_KOUTEIHYO_RIREKI_ID, vlngGeneration), 32, 0)   '’²—H’ö•\—š—ðID, Numeric(32, 0)

    xSql = xSql & "  LEFT JOIN [C_—š—ð_’²—H’ö•\Ú×] AS ’²—H’ö•\Ú× WITH (NOLOCK) "
    xSql = xSql & "    ON ’²—H’ö•\Ú×.[’²—H’ö•\—š—ðID] = [C_—š—ð_’²—H’ö•\].[’²—H’ö•\—š—ðID] "
    xSql = xSql & "    AND ’²—H’ö•\Ú×.[•\Ž¦“à—eID] = [M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×].[•\Ž¦“à—eID] "
    xSql = xSql & "  LEFT JOIN [C_—š—ð_’²—H’ö•\Ú×] AS ƒAƒŒƒ‹ƒQƒ“ WITH (NOLOCK) "
    xSql = xSql & "    ON ƒAƒŒƒ‹ƒQƒ“.[’²—H’ö•\—š—ðID] = [C_—š—ð_’²—H’ö•\].[’²—H’ö•\—š—ðID] "
    xSql = xSql & "    AND ƒAƒŒƒ‹ƒQƒ“.[•\Ž¦“à—eID] = [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] "
    xSql = xSql & "    AND ƒAƒŒƒ‹ƒQƒ“.[•\Ž¦“à—eID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "' "
    xSql = xSql & "  LEFT JOIN [C_—š—ð_’²—H’ö•\Ú×] AS ‰h—{¬•ª WITH (NOLOCK) "
    xSql = xSql & "    ON ‰h—{¬•ª.[’²—H’ö•\—š—ðID] = [C_—š—ð_’²—H’ö•\].[’²—H’ö•\—š—ðID] "
    xSql = xSql & "    AND ‰h—{¬•ª.[•\Ž¦“à—eID] = [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] "
    xSql = xSql & "    AND ‰h—{¬•ª.[•\Ž¦“à—eID] BETWEEN 'R11_N01' AND 'R11_N06' "
    
    '—š—ðƒf[ƒ^‚É“o˜^‚Ì‚ ‚é‚à‚Ì or ƒAƒŒƒ‹ƒQƒ“ƒJƒeƒSƒŠ‚Ìî•ñ‚ÅižiƒAƒŒƒ‹ƒQƒ“ƒJƒeƒSƒŠ‚Ì•\Ž¦§Œä‚ÍUPDATE‚Ås‚¤j
    xSql = xSql & "WHERE ’²—H’ö•\Ú×.•\Ž¦“à—eID IS NOT NULL "
    xSql = xSql & "   OR ƒAƒŒƒ‹ƒQƒ“.•\Ž¦“à—eID IS NOT NULL "
    xSql = xSql & "   OR ‰h—{¬•ª.•\Ž¦“à—eID IS NOT NULL "
    xSql = xSql & "   OR [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] in ('R11_A00','R11_N00')"
    xSql = xSql & "   OR [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] BETWEEN 'R11_A01' AND 'R11_A" & P_CON_ALLERGEN_COUNT_MAX & "'"
    xSql = xSql & "   OR [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] BETWEEN 'R11_N01' AND 'R11_N06'"

    'INSERTŽÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_"& vlngGeneration & "(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWorkData_CategoryNumber()
'************************************************************************
'*  ŠÖ”–¼      : Function afUpdateWorkData_CategoryNumber
'*  ‹@”\ŠT—v    : ƒ[ƒNƒf[ƒ^‚Ì[ƒJƒeƒSƒŠ”Ô†]‚ðƒZƒbƒg
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.16 No.16_059 ƒŒƒVƒsPJ(’²—H’ö•\) V‹Kì¬ byXì
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWorkData_CategoryNumber = False
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "UPDATE [WC_’²—H’ö•\•ÏX—š—ð] "
    xSql = xSql & "SET"
    xSql = xSql & "  [ƒJƒeƒSƒŠ”Ô†] = CASE "
    xSql = xSql & "    WHEN [’ •[€–ÚID] in ("& P_CON_COLUMN_ID_KIHON_CATEGORY & ") "
    xSql = xSql & "     THEN " & P_CON_CATEGORY_NUMBER_KIHON
    xSql = xSql & "    WHEN [’ •[€–ÚID] in ("& P_CON_COLUMN_ID_SHOKUZAI_CATEGORY & ") "
    xSql = xSql & "     THEN " & P_CON_CATEGORY_NUMBER_USE_SHOKUZAI
    xSql = xSql & "    WHEN [’ •[€–ÚID] in ("& P_CON_COLUMN_ID_KOUTEI_CATEGORY & ") "
    xSql = xSql & "     THEN " & P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI
    xSql = xSql & "    WHEN [’ •[€–ÚID] in ("& P_CON_COLUMN_ID_ALLERGEN_CATEGORY & ") "
    xSql = xSql & "     THEN " & P_CON_CATEGORY_NUMBER_ALLERGEN
    xSql = xSql & "    ELSE 9 "
    xSql = xSql & "    END "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“úŽž] = ?"
    xSql = xSql & " AND [ƒT[ƒo[–¼] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) 'ì¬“úŽž, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ƒT[ƒo[–¼, varchar(20)
    
    'UPDATEŽÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkData_CategoryNumber(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkData_CategoryNumber = True
    Case Else
        'SQL_NG
        afUpdateWorkData_CategoryNumber = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWorkData_LayoutInfo_ByContentsId()
'************************************************************************
'*  ŠÖ”–¼      : Function afUpdateWorkData_LayoutInfo_ByContentsId
'*  ‹@”\ŠT—v    : [M_’²—H’ö’ •[ƒŒƒCƒAƒEƒgÚ×]‚©‚çŽæ“¾‚Å‚«‚È‚¢ƒŒƒCƒAƒEƒgî•ñ‚ðUPDATE
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : •\Ž¦“à—eID‚©‚ç”»’f‚·‚é
'*              : ƒAƒŒƒ‹ƒQƒ“î•ñƒJƒeƒSƒŠ‚Ì•\Ž¦‡‚Ì’²®‚às‚¤
'*  XV—š—ð    : Rev 16.1.16 No.16_059 ƒŒƒVƒsPJ(’²—H’ö•\) V‹Kì¬ byXì
'*              : Rev 23.4.27  V2A9-98 H‚ÌˆÀSî•ñƒT[ƒrƒX@ƒŠƒjƒ…[ƒAƒ‹is-1162j by ”’…
'*              : Rev 25.1.22  V2A9-1156 H‚ÌˆÀSî•ñƒT[ƒrƒX‹@”\Šg’£‚ÌŒis-1371j by ‹g‘º
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBSelectResult
    Dim xDBResult
    Dim xAllergenInfoDBResult   'ƒAƒŒƒ‹ƒQƒ“î•ñŠi”[—p
    Dim xIdx_A   'ƒAƒŒƒ‹ƒQƒ“”z—ñ—pƒCƒ“ƒfƒbƒNƒX
    Dim xIdx_N   '‰h—{¬•ª”z—ñ—pƒCƒ“ƒfƒbƒNƒX
    Dim xarrIdx     '”ñ•\Ž¦‚Æ‚È‚é[•\Ž¦“à—eID]ƒŠƒXƒgì¬—pƒCƒ“ƒfƒbƒNƒX

    Dim xblnAllergenInfoDispFlg     'ƒAƒŒƒ‹ƒQƒ“î•ñ‚ð•\Ž¦‚·‚é‚©”Û‚©
    Dim xblnNutritionalInfoDispFlg  '‰h—{¬•ªî•ñ‚ð•\Ž¦‚·‚é‚©”Û‚©
    Dim xlngAllergenCount           'ƒAƒŒƒ‹ƒQƒ“•i–Ú”i8:ƒAƒŒƒ‹ƒQƒ“8•i–Ú 29:ƒAƒŒƒ‹ƒQƒ“29•i–Új
    Dim xstrNotDisplayContentsIdList    '”ñ•\Ž¦‚Æ‚È‚é[•\Ž¦“à—eID]‚ÌƒŠƒXƒgiƒJƒ“ƒ}‹æØ‚èj    

    ReDim Preserve xarrAllergenInfo(2 ,P_CON_ALLERGEN_COUNT_MAX)      'ƒAƒŒƒ‹ƒQƒ“î•ñŠi”[”z—ñ
    Dim xarrNutritionalInfo(1,5)    '‰h—{¬•ªî•ñŠi”[”z—ñ


    '--‰h—{¬•ªî•ñ‚ÌƒZƒbƒg--
    xarrNutritionalInfo(0,0) = "'R11_N01'"
    xarrNutritionalInfo(1,0) = "'”M—Ê(kcal)'"
    
    xarrNutritionalInfo(0,1) = "'R11_N02'"
    xarrNutritionalInfo(1,1) = "'‚½‚ñ‚Ï‚­Ž¿(g)'"
    
    xarrNutritionalInfo(0,2) = "'R11_N03'"
    xarrNutritionalInfo(1,2) = "'Ž‰Ž¿(g)'"
    
    xarrNutritionalInfo(0,3) = "'R11_N04'"
    xarrNutritionalInfo(1,3) = "'’Y…‰»•¨(g)'"
    
    xarrNutritionalInfo(0,4) = "'R11_N05'"
    xarrNutritionalInfo(1,4) = "'ƒiƒgƒŠƒEƒ€(mg)'"
    
    xarrNutritionalInfo(0,5) = "'R11_N06'"
    xarrNutritionalInfo(1,5) = "'H‰–‘Š“–—Ê(g)'"
    '---------
    
    afUpdateWorkData_LayoutInfo_ByContentsId = False

    '--------------------------------------------------
    'ÅVƒŒƒCƒAƒEƒg‚ÌƒAƒŒƒ‹ƒQƒ“•\Ž¦“à—e‚ðŽæ“¾
    '--------------------------------------------------
    Set xParameterList = New ParameterList

    'SQL•¶
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] AS ’ •[€–ÚID"
    xSql = xSql & "   , ISNULL([WC_’²—H’ö•\•ÏX—š—ð].[€–Ú”ñ•\Ž¦‰»], 1) AS €–Ú”ñ•\Ž¦‰» "
    xSql = xSql & "   , CASE ISNULL([WC_’²—H’ö•\•ÏX—š—ð].[•\Ž¦“à—eID], '') "
    xSql = xSql & "     WHEN 'R11_A001' THEN " & P_CON_ALLERGEN_REQUIRED_COUNT
    xSql = xSql & "     WHEN 'R11_A002' THEN " & P_CON_TOTAL_ALLERGEN_CATEGORY
    xSql = xSql & "     ELSE 0 "
    xSql = xSql & "     END AS ƒAƒŒƒ‹ƒQƒ“•i–Ú”"
    xSql = xSql & " FROM [MNT_’²—H’ö•\_’ •[€–ÚID] WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN [WC_’²—H’ö•\•ÏX—š—ð] WITH (NOLOCK) "
    xSql = xSql & "    ON [WC_’²—H’ö•\•ÏX—š—ð].[SESSIONID] = ? "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[ì¬“úŽž] = ? "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[ƒT[ƒo[–¼] = ? "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[¢‘ã] = 0 "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[’ •[€–ÚID] = [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] "
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) 'ì¬“úŽž, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ƒT[ƒo[–¼, varchar(20)
    xSql = xSql & " WHERE [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] = 'R11_A00' "
    xSql = xSql & " UNION ALL"
    xSql = xSql & " SELECT"
    xSql = xSql & "   [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] AS ’ •[€–ÚID"
    xSql = xSql & "   , ISNULL([WC_’²—H’ö•\•ÏX—š—ð].[€–Ú”ñ•\Ž¦‰»], 1) AS €–Ú”ñ•\Ž¦‰» "
    xSql = xSql & "   , 0 AS ƒAƒŒƒ‹ƒQƒ“•i–Ú”"
    xSql = xSql & " FROM [MNT_’²—H’ö•\_’ •[€–ÚID] WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN [WC_’²—H’ö•\•ÏX—š—ð] WITH (NOLOCK) "
    xSql = xSql & "    ON [WC_’²—H’ö•\•ÏX—š—ð].[SESSIONID] = ? "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[ì¬“úŽž] = ? "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[ƒT[ƒo[–¼] = ? "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[¢‘ã] = 0 "
    xSql = xSql & "   AND [WC_’²—H’ö•\•ÏX—š—ð].[’ •[€–ÚID] = [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID]"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) 'ì¬“úŽž, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ƒT[ƒo[–¼, varchar(20)
    xSql = xSql & " WHERE [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] = 'R11_N00' "
    xSql = xSql & " ORDER BY ’ •[€–ÚID"

    Set xDBSelectResult = cfSelectArrayData(xSql, xParameterList, "afUpdateWorkData_LayoutInfo_ByContentsId(meisai_vbs.asp)")
    Select Case xDBSelectResult.Code
    Case SQL_SUCCESS
        xblnAllergenInfoDispFlg     = (xDBSelectResult.RecordTbl(1, 0) = 0)
        xblnNutritionalInfoDispFlg  = (xDBSelectResult.RecordTbl(1, 1) = 0)
        xlngAllergenCount           = CLng(xDBSelectResult.RecordTbl(2, 0))
        
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afUpdateWorkData_LayoutInfo_ByContentsId(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBSelectResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

        '--------------------------------------------------
    'ƒAƒŒƒ‹ƒQƒ“î•ñ‚ðŽæ“¾
    '--------------------------------------------------

    'SQL•¶
    xSql = ""
    xSql = xSql & " SELECT DISTINCT"
    xSql = xSql & "  [WC_’²—H’ö•\•ÏX—š—ð].[•\Ž¦“à—eID]"
    xSql = xSql & " ,[MNT_’²—H’ö•\_’ •[€–ÚID].[•W€“à—e]"
    xSql = xSql & " ,[MNT_’²—H’ö•\_’ •[€–ÚID_ƒAƒŒƒ‹ƒQƒ“€–Ú].[•\Ž¦‡]"
    xSql = xSql & " FROM [WC_’²—H’ö•\•ÏX—š—ð]"
    xSql = xSql & " INNER JOIN [MNT_’²—H’ö•\_’ •[€–ÚID] WITH (NOLOCK) "
    xSql = xSql & "    ON [WC_’²—H’ö•\•ÏX—š—ð].[’ •[€–ÚID] = [MNT_’²—H’ö•\_’ •[€–ÚID].[’ •[€–ÚID] "
    xSql = xSql & " INNER JOIN [MNT_’²—H’ö•\_’ •[€–ÚID_ƒAƒŒƒ‹ƒQƒ“€–Ú] WITH (NOLOCK) "
    xSql = xSql & "    ON [WC_’²—H’ö•\•ÏX—š—ð].[’ •[€–ÚID] = [MNT_’²—H’ö•\_’ •[€–ÚID_ƒAƒŒƒ‹ƒQƒ“€–Ú].[’ •[€–ÚID] "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“úŽž] = ?"
    xSql = xSql & " AND [ƒT[ƒo[–¼] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) 'ì¬“úŽž, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ƒT[ƒo[–¼, varchar(20)
    xSql = xSql & " ORDER BY [MNT_’²—H’ö•\_’ •[€–ÚID_ƒAƒŒƒ‹ƒQƒ“€–Ú].[•\Ž¦‡] "

    Set xAllergenInfoDBResult = cfSelectArrayData(xSql, xParameterList, "afUpdateWorkData_LayoutInfo_ByContentsId(meisai_vbs.asp)")
    Select Case xAllergenInfoDBResult.Code
    Case SQL_SUCCESS
        For xIdx_A = 0 To xAllergenInfoDBResult.RecordCnt - 1
            xarrAllergenInfo(0, xIdx_A) = "'" & Cstr(xAllergenInfoDBResult.RecordTbl(0, xIdx_A)) & "'"
            xarrAllergenInfo(1, xIdx_A) = "'" & Cstr(xAllergenInfoDBResult.RecordTbl(1, xIdx_A)) & "'"
            xarrAllergenInfo(2, xIdx_A) = xAllergenInfoDBResult.RecordTbl(2, xIdx_A)
        Next
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afUpdateWorkData_LayoutInfo_ByContentsId(meisai_vbs.asp):SQL_DATA_NONE", xSql, xParameterList)
        aplngErrorCode = G_CON_RESULT_CODE_NG
        Exit Function
    Case Else
        'SQL_NG
        If xAllergenInfoDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Function
    End Select
    xParameterList.Clear()

    '--------------------------------------------------
    '”ñ•\Ž¦‚Æ‚È‚é[•\Ž¦“à—eID]‚ðƒJƒ“ƒ}‹æØ‚è‚ÅƒZƒbƒgiSQL‚ÌIN‹å‚ÅŽg—p‚·‚éj
    '--------------------------------------------------
    xstrNotDisplayContentsIdList = ""
    '”ñ•\Ž¦‚Æ‚È‚éƒAƒŒƒ‹ƒQƒ“î•ñ
    If Not xblnAllergenInfoDispFlg Then
        '€–Ú”ñ•\Ž¦‚Ìê‡Ë‘S‚Ä”ñ•\Ž¦
        xarrIdx = 0
    Else
        '€–Ú•\Ž¦‚Ìê‡ËƒAƒŒƒ‹ƒQƒ“•i–Ú”‚É‰ž‚¶‚½Index‚ðƒZƒbƒgiˆÈ~‚Ì•i–Ú‚ð”ñ•\Ž¦‚Æ‚·‚éj
        xarrIdx = xlngAllergenCount
    End If

    For xIdx_A = xarrIdx To xAllergenInfoDBResult.RecordCnt - 1
        If xstrNotDisplayContentsIdList = "" Then
            xstrNotDisplayContentsIdList = xarrAllergenInfo(0, xIdx_A)
        Else
            xstrNotDisplayContentsIdList = xstrNotDisplayContentsIdList & "," & xarrAllergenInfo(0, xIdx_A)
        End If
    Next

    '”ñ•\Ž¦‚Æ‚È‚é‰h—{¬•ªî•ñ
    If Not xblnNutritionalInfoDispFlg Then
        For xIdx_N = 0 To UBound(xarrNutritionalInfo,2)
            If xstrNotDisplayContentsIdList = "" Then
                xstrNotDisplayContentsIdList = xarrNutritionalInfo(0, xIdx_N)
            Else
                xstrNotDisplayContentsIdList = xstrNotDisplayContentsIdList & "," & xarrNutritionalInfo(0, xIdx_N)
            End If
        Next
    End If


    '--------------------------------------------------
    'Žæ“¾‚µ‚½î•ñ‚ðŒ³‚Éƒ[ƒNƒe[ƒuƒ‹‚ðXV
    '--------------------------------------------------

    'SQL•¶
    xSql = ""
    xSql = xSql & "UPDATE [WC_’²—H’ö•\•ÏX—š—ð] "
    xSql = xSql & "SET"
    xSql = xSql & "  [’ •[€–Ú–¼] = CASE "
    '’²—H’öŠÖ˜A‚Ì€–Ú–¼‚ðƒZƒbƒg
    xSql = xSql & "    WHEN [•\Ž¦“à—eID] = 'R09_010'"
    xSql = xSql & "     THEN 'H’öŽÊ^'"
    xSql = xSql & "    WHEN [•\Ž¦“à—eID] = 'R09_020'"
    xSql = xSql & "     THEN 'H’ö“à—e'"
    If xblnAllergenInfoDispFlg Then
        'ƒAƒŒƒ‹ƒQƒ“î•ñ‚ÌƒZƒbƒg
        For xIdx_A = 0 To xlngAllergenCount - 1
            xSql = xSql & "    WHEN [•\Ž¦“à—eID] =  "& xarrAllergenInfo(0, xIdx_A)
            xSql = xSql & "     THEN " & xarrAllergenInfo(1, xIdx_A)
        Next
    End If
    If xblnNutritionalInfoDispFlg Then
        '‰h—{¬•ªî•ñ‚ÌƒZƒbƒg
        For xIdx_N = 0 To UBound(xarrNutritionalInfo,2)
            xSql = xSql & "    WHEN [•\Ž¦“à—eID] = "& xarrNutritionalInfo(0, xIdx_N)
            xSql = xSql & "     THEN " & xarrNutritionalInfo(1, xIdx_N)
        Next
    End If
    xSql = xSql & "    ELSE [’ •[€–Ú–¼] "
    xSql = xSql & "    END "
    If xstrNotDisplayContentsIdList <> "" Then
        xSql = xSql & "  ,[€–Ú”ñ•\Ž¦‰»] = CASE "
        xSql = xSql & "    WHEN [•\Ž¦“à—eID] in (" & xstrNotDisplayContentsIdList & ")"
        xSql = xSql & "     THEN 1"
        xSql = xSql & "     ELSE [€–Ú”ñ•\Ž¦‰»]"
        xSql = xSql & "     END "
    End If
    xSql = xSql & "  ,[€–ÚNo] = CASE "
    'ƒAƒŒƒ‹ƒQƒ“î•ñ‚ÌƒZƒbƒg
    xSql = xSql & "    WHEN [•\Ž¦“à—eID] = 'R11_N001' "
    xSql = xSql & "     THEN 99 "
    xSql = xSql & "    WHEN [•\Ž¦“à—eID] IN ('R11_A001','R11_A002') "
    xSql = xSql & "     THEN 0 "
    For xIdx_A = 0 To xlngAllergenCount - 1
        xSql = xSql & "    WHEN [•\Ž¦“à—eID] = " & xarrAllergenInfo(0, xIdx_A)
        xSql = xSql & "     THEN " & xarrAllergenInfo(2,xIdx_A)
    Next
    xSql = xSql & "     ELSE [€–ÚNo]"
    xSql = xSql & "     END "
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [ì¬“úŽž] = ?"
    xSql = xSql & " AND [ƒT[ƒo[–¼] = ?"
    xSql = xSql & " AND [ƒJƒeƒSƒŠ”Ô†] in (" & P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI & " ," & P_CON_CATEGORY_NUMBER_ALLERGEN & ")"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) 'ì¬“úŽž, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'ƒT[ƒo[–¼, varchar(20)

    'UPDATEŽÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkData_LayoutInfo_ByContentsId(meisai_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkData_LayoutInfo_ByContentsId = True
    Case Else
        'SQL_NG
        afUpdateWorkData_LayoutInfo_ByContentsId = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function
%>
