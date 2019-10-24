<!-- kensaku_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : kensaku_vbs.asp
'*  ‹@”\ŠT—v    : ŒŸõ‰æ–Ê‚ÌVBScript
'*  ”õl        : 
'*  XV—š—ð    : Rev 16.1.8   No.15_021 ¶ŽYŠÇ—(ƒx[ƒJƒŠ[“X•Ü“àŒü‚¯) V‹Kì¬ by Žð“õ
'************************************************************************

Sub asInitialize_Kensaku()
'************************************************************************
'*  ŠÖ”–¼      : Function asInitialize_Kensaku()
'*  ‹@”\ŠT—v    : ŒŸõ‰æ–Ê‚Ì‰Šúˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.8   No.15_021 ¶ŽYŠÇ—(ƒx[ƒJƒŠ[“X•Ü“àŒü‚¯) V‹Kì¬ by Žð“õ
'************************************************************************
    Dim xDBResult 

    Call csCollectOperationLog("‰Šú•\Ž¦")
    Call csWriteDebugLog("asInitialize_Kensaku(kensaku_vbs.asp)", "ŒŸõ‰æ–Ê")
    
    '--------------------------------------------------
    '•Ï”‰Šú‰»ˆ—
    '--------------------------------------------------
    apstrTenpoCodeFrom          = ""
    apstrTenpoCodeTo            = ""
    aplngTenpoCodeMethod        = G_CON_SHITEI_METHOD_VALUE
    apstrTenpoName              = ""
    aplngTenpoNameMethod        = G_CON_NAME_SHITEI_METHOD_FUZZY_SEARCH
    aplngSetteiUmu              = P_CON_SETTEI_ALL
    aplngOrderBy                = P_CON_ORDERBY_GYOTAICODE
    apintDisplayCount           = P_CON_MAX_COUNT_DEFAULT
    
    
    'MNT_¶ŽYŠÇ—ºÝÄÛ°Ù‚Ì“o˜^‚ª‘¶Ý‚·‚é‚©ƒ`ƒFƒbƒN
    Set xDBResult = afExistsMSeisanControl()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngErrorCode = 104
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    '¶ŽYŽžŠÔ‘Ñƒ}ƒXƒ^‚ÉŠé‹ÆŠî–{Ý’è‚Ì“o˜^‚ª‘¶Ý‚·‚é‚©ƒ`ƒFƒbƒN
    Set xDBResult = afExistsMSeisanJikantai()
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apblnKigyoKihonSetteiFlag = True
    Case SQL_DATA_NONE
        apblnKigyoKihonSetteiFlag = False
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    '“X•ÜƒƒOƒCƒ“Žž
    If apblnIsTenpo = True Then
        'Šé‹ÆŠî–{Šî–{Ý’è‚Ì–¢“o˜^Žž‚ÍƒGƒ‰[
        If apblnKigyoKihonSetteiFlag = False Then
            Call csWriteErrorLog("asInitialize_Kensaku(kensaku_vbs.asp)", "Šé‹ÆŠî–{Ý’è‚ª“o˜^‚³‚ê‚Ä‚¢‚Ü‚¹‚ñB")
            aplngErrorCode = 103
            Exit Sub
        End If
        '“X•ÜA‹Æ‘Ôî•ñŽæ“¾
        If Not afGetTenpoGyotaiInfo() Then
            Exit Sub
        End If
    End If
    
    
    '--------------------------------------------------
    'ƒ}ƒXƒ^‚©‚ç‹N“_“úŽæ“¾
    '--------------------------------------------------
    '•\Ž¦“X•Üˆê——‚Ìƒ}ƒXƒ^ƒe[ƒuƒ‹‚ðƒ`ƒFƒbƒN
    If Not cfCheckSelectBoxMaster_Param(aplngFcMode, aplngLogonKigyoCd, apstrLogonUserId, agblnDebugMode) Then
        aplngErrorCode = P_CON_RESULT_CODE_TENPO_MASTER_NONE
        Exit Sub
    End If
    
    'ŒˆŽZ“ú•ŒŽ“xÌ×¸Þ‚ðŽæ“¾
    If Not(afGetKessanDayGatsudoFlg(cfIIf(aplngFcMode = G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, 0), aplngKessanDay, aplngGatsudoFlg)) Then
        aplngErrorCode = 101
        Exit Sub
    End If
    
    'ŒŽ“xŠJŽn“ú‚ðŽæ“¾
    Call csGetGetudo(cfSetDatetime, aplngKessanDay, aplngGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, aplngKessanDay, aplngGatsudoFlg, apstrKitenDay, apstrEndDay)
    
End Sub

Function afExistsMSeisanControl()
'************************************************************************
'*  ŠÖ”–¼      : Function afExistsMSeisanControl
'*  ‹@”\ŠT—v    : MNT_¶ŽYŠÇ—ºÝÄÛ°Ù‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : DBResultƒIƒuƒWƒFƒNƒg
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.8   No.15_021 ¶ŽYŠÇ—(ƒx[ƒJƒŠ[“X•Ü“àŒü‚¯) V‹Kì¬ by Žð“õ
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "SELECT * FROM [MNT_¶ŽYŠÇ—ºÝÄÛ°Ù] WITH(NOLOCK)"
    xSql = xSql & " WHERE [Šé‹ÆCD] = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   'Šé‹ÆCD:Numeric(8, 0)
    
    Set afExistsMSeisanControl = cfIsExistData(xSql, xParameterList, "afExistsMSeisanControl(kensaku_vbs.asp)")
    Set xParameterList = Nothing
    
End Function
    
Function afExistsMSeisanJikantai()
'************************************************************************
'*  ŠÖ”–¼      : Function afExistsMSeisanJikantai
'*  ‹@”\ŠT—v    : ¶ŽYŽžŠÔ‘Ñƒ}ƒXƒ^‘¶Ýƒ`ƒFƒbƒN
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : DBResultƒIƒuƒWƒFƒNƒg
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.8   No.15_021 ¶ŽYŠÇ—(ƒx[ƒJƒŠ[“X•Ü“àŒü‚¯) V‹Kì¬ by Žð“õ
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "SELECT * FROM [M_¶ŽYŽžŠÔ‘Ñ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [Šé‹ÆCD] = ?"
    xSql = xSql & " AND [‹Æ‘ÔCD] = 0"
    xSql = xSql & " AND [“X•ÜCD] = 0"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)   'Šé‹ÆCD:Numeric(8, 0)
    
    Set afExistsMSeisanJikantai = cfIsExistData(xSql, xParameterList, "afExistsMSeisanJikantai(kensaku_vbs.asp)")
    Set xParameterList = Nothing
    
End Function


Function afGetTenpoGyotaiInfo()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetTenpoGyotaiInfo
'*  ‹@”\ŠT—v    : “X•ÜA‹Æ‘Ôî•ñŽæ“¾(“X•ÜƒƒOƒCƒ“Žž)
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        :
'*  XV—š—ð    : Rev 16.1.8   No.15_021 ¶ŽYŠÇ—(ƒx[ƒJƒŠ[“X•Ü“àŒü‚¯) V‹Kì¬ by Žð“õ
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTenpoGyotaiInfo = False
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "SELECT M_“X•Ü.“X•Ü–¼Ì"
    xSql = xSql & ",M_“X•Ü.‹Æ‘ÔCD"
    xSql = xSql & ",M_‹Æ‘Ô.‹Æ‘Ô–¼Ì"
    xSql = xSql & ",CASE WHEN M_¶ŽYŽžŠÔ‘Ñ_“X•Ü.Šé‹ÆCD IS NULL THEN '' ELSE '—L' END AS “X•ÜÝ’èƒtƒ‰ƒO " 
    xSql = xSql & ",CASE WHEN M_¶ŽYŽžŠÔ‘Ñ_‹Æ‘Ô.Šé‹ÆCD IS NULL THEN '' ELSE '—L' END AS ‹Æ‘ÔÝ’èƒtƒ‰ƒO " 
    xSql = xSql & " FROM [M_“X•Ü] WITH(NOLOCK)"
    xSql = xSql & " LEFT JOIN [M_‹Æ‘Ô] "
    xSql = xSql & "   ON  M_“X•Ü.Šé‹ÆCD = M_‹Æ‘Ô.Šé‹ÆCD"
    xSql = xSql & "   AND M_“X•Ü.‹Æ‘ÔCD = M_‹Æ‘Ô.‹Æ‘ÔCD"
    xSql = xSql & " LEFT JOIN [M_¶ŽYŽžŠÔ‘Ñ] AS M_¶ŽYŽžŠÔ‘Ñ_“X•Ü"
    xSql = xSql & "   ON  M_“X•Ü.Šé‹ÆCD = M_¶ŽYŽžŠÔ‘Ñ_“X•Ü.Šé‹ÆCD"
    xSql = xSql & "   AND M_“X•Ü.“X•ÜCD = M_¶ŽYŽžŠÔ‘Ñ_“X•Ü.“X•ÜCD"
    xSql = xSql & "   AND M_¶ŽYŽžŠÔ‘Ñ_“X•Ü.‹Æ‘ÔCD = 0"
    xSql = xSql & " LEFT JOIN [M_¶ŽYŽžŠÔ‘Ñ] AS M_¶ŽYŽžŠÔ‘Ñ_‹Æ‘Ô"
    xSql = xSql & "   ON  M_“X•Ü.Šé‹ÆCD = M_¶ŽYŽžŠÔ‘Ñ_‹Æ‘Ô.Šé‹ÆCD"
    xSql = xSql & "   AND M_“X•Ü.‹Æ‘ÔCD = M_¶ŽYŽžŠÔ‘Ñ_‹Æ‘Ô.‹Æ‘ÔCD"
    xSql = xSql & "   AND M_¶ŽYŽžŠÔ‘Ñ_‹Æ‘Ô.“X•ÜCD = 0"
    xSql = xSql & " WHERE M_“X•Ü.Šé‹ÆCD=? "
    xSql = xSql & "   AND M_“X•Ü.“X•ÜCD=?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)                 'Šé‹ÆCD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngLogonTenpoCd, 8, 0)                 'Šé‹ÆCD, numeric(8, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetTenpoGyotaiInfo(kensaku_vbs.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrTenpoName    = xDBResult.RecordTbl(0,0)
        aplngGyotaiCode   = xDBResult.RecordTbl(1,0)
        apstrGyotaiName   = xDBResult.RecordTbl(2,0)
        aplngTenpoSettei  = xDBResult.RecordTbl(3,0)
        aplngGyotaiSettei   = xDBResult.RecordTbl(4,0)
    Case SQL_DATA_NONE
        aplngErrorCode = 102
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngErrorCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngErrorCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afGetTenpoGyotaiInfo = True
    
End Function

%>
