<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.asp‚ÆsvfAccessor.asp‚Æformat.asp‚ÆŒÂ•ÊINCLUDE‚ð‹LÚ‚·‚é‚±‚Æ)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfd90/include_ajax.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"--> <% 'SVF’ •[‘€ìƒNƒ‰ƒXƒtƒ@ƒCƒ‹ %>
<!--#INCLUDE FILE="../../../food/common/format.asp"-->      <% 'svfAccessor.asp“à‚Å•K{ %>
<%
Response.Clear()
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : kensakuAjax_preview.asp
'*  ‹@”\ŠT—v    : ’ •[o—Íˆ—Žž‚Ìajaxˆ—
'*  ”õl        : ‚±‚ÌƒTƒ“ƒvƒ‹‚Å‚Í‚Q‚Â‚Ì’ •[‚ð‚P‚Â‚ÌASP‚É‚Ü‚Æ‚ß‚Ä‚¢‚é‚ªA
'*              : ’ •[‚²‚Æ‚ÉASP‚ð•ªŠ„‚µ‚Ä‚à‚æ‚¢B
'*  XV—š—ð    : Rev 17.3.23 No.16_074 ŽæˆøÝ’èƒ}ƒXƒ^‚Ì‰üC  V‹Kì¬ by ‰v“c
'************************************************************************
    
    '--------------------------------------------------------
    ' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
    '--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
    
    '--------------------------------------------------------
    ' POST‚³‚ê‚½’l‚ðŽæ“¾
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName        = apRequestDataMap.GetStr("strLogName")
    apstrPdfType        = apRequestDataMap.GetStr("strPdfType")
    apstrPdfName        = ""
    apstrWorkCreateDate = cfSetDatetime()
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    
    Call csCollectOperationLog("’ •[o—Í")
    Call csWriteDebugLog("(kensakuAjax_preview.asp)", "apstrPdfTypey" & apstrPdfType & "z")
    
    
    '--------------------------------------------------
    ' ƒƒCƒ“ˆ—
    '--------------------------------------------------
    'DBÚ‘±
    If cfConnectDatabase Then
        '‘€ìŠÄŽ‹—š—ðì¬ˆ—iŠJŽnj
        Call cfSrchWriteLog_Param(apstrWorkCreateDate)
        
        'ƒƒCƒ“ˆ—ŒÄ‚Ño‚µ
        Call asAjaxMain()
        
        '‘€ìŠÄŽ‹—š—ðì¬ˆ—iI—¹j
        Call cfSrchWriteEndLog_Param(apstrWorkCreateDate)
        
        'DBÚ‘±‰ðœ
        Call cfCloseDatabase
    Else
        'DBÚ‘±ƒGƒ‰[
        aplngResultCode = G_CON_RESULT_CODE_NG
    End If
    
    
    '--------------------------------------------------------
    ' •Ô‹pƒf[ƒ^ì¬
    '--------------------------------------------------------
    Call asCreateJSON()
    Set apRequestDataMap = Nothing
    
Sub asAjaxMain()
'************************************************************************
'*  ŠÖ”–¼      : Sub asAjaxMain()
'*  ‹@”\ŠT—v    : ƒƒCƒ“ˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ð    : Rev 17.3.23 No.16_074 ŽæˆøÝ’èƒ}ƒXƒ^‚Ì‰üC  V‹Kì¬ by ‰v“c
'************************************************************************
    Dim xSql
    Dim xDBResult
    Dim xWhichRpt
    Dim xobjSvfAccessor
    
    '--------------------------------------------------------
    ' ƒ[ƒNì¬
    '--------------------------------------------------------
    If Not(afCreateWork_ForPDF()) Then
        Exit Sub
    End If
    
    '--------------------------------------------------------
    ' ƒ[ƒN’Šo‚r‚p‚k\’z
    ' y’ˆÓz
    '   ƒ[ƒN’ŠoSQL‚ÍSVF‚É“n‚·‚½‚ßAƒpƒ‰ƒ[ƒ^‰»ƒNƒGƒŠ‚ðŽg‚í‚È‚¢B
    '   ‚Ü‚½ASQL‚ª’·‚·‚¬‚é‚ÆƒGƒ‰[‚Æ‚È‚é‚½‚ß"*"‚ðŠˆ—p‚·‚é‚±‚ÆB
    '--------------------------------------------------------
    xSql = afGetSQL_ForPDF()
    
    '--------------------------------------------------------
    ' ƒf[ƒ^‘¶Ýƒ`ƒFƒbƒN
    '--------------------------------------------------------
    Set xDBResult = cfIsExistData(xSql, Nothing, "asAjaxMain(kensakuAjax_preview.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
        Exit Sub
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Exit Sub
    End Select
    
    '--------------------------------------------------------
    ' ’ •[o—Íˆ—ŽÀs
    '--------------------------------------------------------
    Set xobjSvfAccessor = New SvfAccessor
    xobjSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
    xobjSvfAccessor.pSql = xSql
    xobjSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
    Select Case apstrPdfType
    Case "sample_1"
        '’¼Ú•ÒW‚È‚µ
    Case "sample_2"
        '’¼Ú•ÒW
        xobjSvfAccessor.AddItemAssign "”z‘—ÊßÀ°Ýo—ÍÌ×¸Þ" , 0
    End Select
    apstrPdfName = xobjSvfAccessor.Execute()
    xWhichRpt = CLng(Request.QueryString("cboReport"))
    Call csWriteDebugLog("asAjaxMain(kensakuAjax_preview.asp)", "apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt)
    Set xobjSvfAccessor = Nothing
    
    If apstrPdfName = "" Then
        'o—ÍƒGƒ‰[
        aplngResultCode = G_CON_RESULT_CODE_REPORT_SERVER_ERROR
        Call csInsErrRepLog(err.Description,err.number)
        Call csInsErrLog(1,err.Description)
    Else
        '³íI—¹
    End If
    
End Sub


Function afCreateWork_ForPDF()
'************************************************************************
'*  ŠÖ”–¼      : Function afCreateWork_ForPDF()
'*  ‹@”\ŠT—v    : ’ •[o—Í—p‚Ìƒ[ƒNì¬
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : 
'*  XV—š—ð    : Rev 17.3.23 No.16_074 ŽæˆøÝ’èƒ}ƒXƒ^‚Ì‰üC  V‹Kì¬ by ‰v“c
'************************************************************************
    
    afCreateWork_ForPDF = False
    
    Select Case apstrPdfType
    Case "sample_1"
        If Not(afCreateWork_Sample1()) Then
            Exit Function
        End If
    Case "sample_2"
        If Not(afCreateWork_Sample2()) Then
            Exit Function
        End If
    End Select
    
    afCreateWork_ForPDF = True
    
End Function


Function afCreateWork_Sample1()
'************************************************************************
'*  ŠÖ”–¼      : Function afCreateWork_Sample1()
'*  ‹@”\ŠT—v    : [SVC_¶ŽYŒv‰æ”­’Ø½Ä]ì¬
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : ƒTƒ“ƒvƒ‹‚È‚Ì‚Å‚×‚½‚×‚½‚ÉŒÅ’è’l
'*  XV—š—ð    : Rev 17.3.23 No.16_074 ŽæˆøÝ’èƒ}ƒXƒ^‚Ì‰üC  V‹Kì¬ by ‰v“c
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afCreateWork_Sample1 = False
    
    Set xParameterList = New ParameterList
    For xIdx = 1 To 50
        'SQL•¶
        xSql = ""
        xSql = xSql & "INSERT INTO [SVC_¶ŽYŒv‰æ”­’Ø½Ä] "
        xSql = xSql & "([SESSIONID]"
        xSql = xSql & ",[ì¬“úŽž]"
        xSql = xSql & ",[ƒT[ƒo[–¼]"
        xSql = xSql & ",[Šé‹ÆCD]"
        xSql = xSql & ",[Šé‹ÆCDL]"
        xSql = xSql & ",[Šé‹Æ–¼ÌL]"
        xSql = xSql & ",[Šé‹Æ–¼ÌR]"
        xSql = xSql & ",[“X•ÜCD]"
        xSql = xSql & ",[“X•Ü–¼Ì]"
        xSql = xSql & ",[‘ÎÛŠúŠÔ]"
        xSql = xSql & ",[Žd“üæCD]"
        xSql = xSql & ",[”z‘—•”–åCD]"
        xSql = xSql & ",[Žd“üæ–¼Ì]"
        xSql = xSql & ",[ÒÆ­°CD]"
        xSql = xSql & ",[Šé‹ÆHÞCD]"
        xSql = xSql & ",[Šé‹ÆHÞ–¼Ì]"
        xSql = xSql & ",[‹ÆŽÒHÞCD]"
        xSql = xSql & ",[“ü”]"
        xSql = xSql & ",[HÞ’²——˜—p—Ê]"
        xSql = xSql & ",[ŠJŽn“ú]"
        xSql = xSql & ",[I—¹“ú]"
        xSql = xSql & ",[Õ°»ÞID]"
        xSql = xSql & ",[”[•i“ú1]"
        xSql = xSql & ",[”[•i“ú2]"
        xSql = xSql & ",[”[•i“ú3]"
        xSql = xSql & ",[”[•i“ú4]"
        xSql = xSql & ",[”[•i“ú5]"
        xSql = xSql & ",[”[•i“ú6]"
        xSql = xSql & ",[”[•i“ú7]"
        xSql = xSql & ",[”[•i—j“ú1]"
        xSql = xSql & ",[”[•i—j“ú2]"
        xSql = xSql & ",[”[•i—j“ú3]"
        xSql = xSql & ",[”[•i—j“ú4]"
        xSql = xSql & ",[”[•i—j“ú5]"
        xSql = xSql & ",[”[•i—j“ú6]"
        xSql = xSql & ",[”[•i—j“ú7]"
        xSql = xSql & ",[”­’”1]"
        xSql = xSql & ",[”­’”2]"
        xSql = xSql & ",[”­’”3]"
        xSql = xSql & ",[”­’”4]"
        xSql = xSql & ",[”­’”5]"
        xSql = xSql & ",[”­’”6]"
        xSql = xSql & ",[”­’”7]"
        xSql = xSql & ") "
        xSql = xSql & "SELECT"
        xSql = xSql & " ? AS [SESSIONID]"
        xSql = xSql & ",? AS [ì¬“úŽž]"
        xSql = xSql & ",? AS [ƒT[ƒo[–¼]"
        Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ì¬“úŽž, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName, 20)         'ƒT[ƒo[–¼, varchar(20)
        xSql = xSql & ",99999999 AS [Šé‹ÆCD]"
        xSql = xSql & ",0 AS [Šé‹ÆCDL]"
        xSql = xSql & ",'Šé‹Æ–¼ÌL_—¤Ž¿ŽJ‹èEˆë“óŽQãæŒÞ—¤Ž¿ŽJ‹è“ùˆë“óŽQãæŒÞ' AS [Šé‹Æ–¼ÌL]"
        xSql = xSql & ",'Šé‹Æ–¼ÌR' AS [Šé‹Æ–¼ÌR]"
        xSql = xSql & ",9999 AS [“X•ÜCD]"
        xSql = xSql & ",'“X•Ü–¼Ì__—¤Ž¿ŽJ‹èEˆë“óŽQãæŒÞ—¤Ž¿ŽJ‹è“ùˆë“óŽQãæŒÞ' AS [“X•Ü–¼Ì]"
        xSql = xSql & ",'yyyy/MM/dd(‚m) ` yyyy/MM/dd(‚m)' AS [‘ÎÛŠúŠÔ]"
        xSql = xSql & "," & cfRoundFormatNumber(10000000 + (xIdx / 10) - 0.5, 0) & " AS [Žd“üæCD]"
        xSql = xSql & ",0 AS [”z‘—•”–åCD]"
        xSql = xSql & ",'Žd“üæ–¼Ì__Ž¿ŽJ‹èEˆë“óŽQãæŒÞ—¤Ž¿ŽJ‹è“ùˆë“óŽQãæŒÞ' AS [Žd“üæ–¼Ì]"
        xSql = xSql & ",'0' AS [ÒÆ­°CD]"
        xSql = xSql & ",'" & CStr(1000000000000 + xIdx) & "' AS [Šé‹ÆHÞCD]"
        xSql = xSql & ",'Šé‹ÆHÞ–¼Ì__ŽJ‹èEˆë“óŽQãæŒÞ—¤Ž¿ŽJ‹è“ùˆë“óŽQãæŒÞ' AS [Šé‹ÆHÞ–¼Ì]"
        xSql = xSql & ",'0' AS [‹ÆŽÒŠé‹ÆHÞCD]"
        xSql = xSql & ",99.99 AS [“ü”]"
        xSql = xSql & ",0 AS [HÞ—¿——˜—p—Ê]"
        xSql = xSql & ",'0000/00/00' AS [ŠJŽn“ú]"
        xSql = xSql & ",'9999/99/99' AS [I—¹“ú]"
        xSql = xSql & ",? AS [Õ°»ÞID]"
        Call xParameterList.AddVarchar(apstrLogonUserId, 8)     'Õ°»ÞID, varchar(8)
        xSql = xSql & ",'99/99' AS [”[•i“ú1]"
        xSql = xSql & ",'99/99' AS [”[•i“ú2]"
        xSql = xSql & ",'99/99' AS [”[•i“ú3]"
        xSql = xSql & ",'99/99' AS [”[•i“ú4]"
        xSql = xSql & ",'99/99' AS [”[•i“ú5]"
        xSql = xSql & ",'99/99' AS [”[•i“ú6]"
        xSql = xSql & ",'99/99' AS [”[•i“ú7]"
        xSql = xSql & ",'i“új' AS [”[•i—j“ú1]"
        xSql = xSql & ",'iŒŽj' AS [”[•i—j“ú2]"
        xSql = xSql & ",'i‰Îj' AS [”[•i—j“ú3]"
        xSql = xSql & ",'i…j' AS [”[•i—j“ú4]"
        xSql = xSql & ",'i–Øj' AS [”[•i—j“ú5]"
        xSql = xSql & ",'i‹àj' AS [”[•i—j“ú6]"
        xSql = xSql & ",'i“yj' AS [”[•i—j“ú7]"
        xSql = xSql & ",9999.9 AS [”­’”1]"
        xSql = xSql & ",9999.9 AS [”­’”2]"
        xSql = xSql & ",9999.9 AS [”­’”3]"
        xSql = xSql & ",9999.9 AS [”­’”4]"
        xSql = xSql & ",9999.9 AS [”­’”5]"
        xSql = xSql & ",9999.9 AS [”­’”6]"
        xSql = xSql & ",9999.9 AS [”­’”7]"
        
        'INSERTŽÀs
        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_Sample1(preview_ajax.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
            Set xParameterList = Nothing
            Exit Function
        End Select
        xParameterList.Clear()
    Next
    Set xParameterList = Nothing
    
    afCreateWork_Sample1 = True
    
End Function

Function afCreateWork_Sample2()
'************************************************************************
'*  ŠÖ”–¼      : Function afCreateWork_Sample2()
'*  ‹@”\ŠT—v    : [SVJ_”[•i–¾×‘_’Êí“`•[]ì¬
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : ƒTƒ“ƒvƒ‹‚È‚Ì‚Å‚×‚½‚×‚½‚ÉŒÅ’è’l
'*  XV—š—ð    : Rev 17.3.23 No.16_074 ŽæˆøÝ’èƒ}ƒXƒ^‚Ì‰üC  V‹Kì¬ by ‰v“c
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afCreateWork_Sample2 = False
    
    Set xParameterList = New ParameterList
    'SQL•¶
    xSql = ""
    xSql = xSql & "INSERT INTO [SVJ_”[•i–¾×‘_’Êí“`•[]"
    xSql = xSql & "([SESSIONID]"
    xSql = xSql & ",[ì¬“úŽž]"
    xSql = xSql & ",[Šé‹ÆCD]"
    xSql = xSql & ",[Šé‹Æ–¼]"
    xSql = xSql & ",[FCµ°Å°Šé‹Æ—DæÌ×¸Þ]"
    xSql = xSql & ",[FCµ°Å°Šé‹ÆCD]"
    xSql = xSql & ",[FCµ°Å°Šé‹Æ–¼]"
    xSql = xSql & ",[“X•ÜCD]"
    xSql = xSql & ",[“X•Ü–¼]"
    xSql = xSql & ",[•”–åCD]"
    xSql = xSql & ",[•”–å–¼Ì]"
    xSql = xSql & ",[“`•[”Ô†]"
    xSql = xSql & ",[“`•[‹æ•ª]"
    xSql = xSql & ",[Žd“üæCD]"
    xSql = xSql & ",[Žd“üæ–¼]"
    xSql = xSql & ",[‰c‹ÆŠCD]"
    xSql = xSql & ",[‰c‹ÆŠ–¼]"
    xSql = xSql & ",[”„ã“ú]"
    xSql = xSql & ",[”­’“ú]"
    xSql = xSql & ",[”[•i“ú]"
    xSql = xSql & ",[s”Ô†]"
    xSql = xSql & ",[Šé‹ÆHÞCD]"
    xSql = xSql & ",[Šé‹ÆHÞ–¼Ì]"
    xSql = xSql & ",[‹ÆŽÒHÞCD]"
    xSql = xSql & ",[‹ÆŽÒHÞ–¼Ì]"
    xSql = xSql & ",[‹KŠi]"
    xSql = xSql & ",[“ü”]"
    xSql = xSql & ",[”­’”—Ê]"
    xSql = xSql & ",[”­’’PˆÊ]"
    xSql = xSql & ",[’PˆÊ]"
    xSql = xSql & ",[”[•i”—Ê]"
    xSql = xSql & ",[’P‰¿]"
    xSql = xSql & ",[HÞ‡Œv‹àŠz]"
    xSql = xSql & ",[“`•[”»’è‹æ•ª]"
    xSql = xSql & ",[“`•[•„†]"
    xSql = xSql & ",[Åo—Í‹æ•ª]"
    xSql = xSql & ",[ŠOÅ‘ÎÛ‹àŠz]"
    xSql = xSql & ",[Á”ïÅ]"
    xSql = xSql & ",[‡Œv‹àŠz]"
    xSql = xSql & ",[“`•[‹àŠz]"
    xSql = xSql & ",[“X•ÜŽd“ü’P‰¿Ý’è‹æ•ª]"
    xSql = xSql & ",[‘I‘ðÌ×¸Þ]"
    xSql = xSql & ",[”[•iæCD]"
    xSql = xSql & ",[”[•iæ–¼Ì]"
    xSql = xSql & ",[”[•iæZŠ]"
    xSql = xSql & ",[“`•[”­s‹æ•ª]"
    xSql = xSql & ",[XVÌ×¸Þ]"
    xSql = xSql & ",[“E—v•¶Œ¾]"
    xSql = xSql & ",[”z‘—ÊßÀ°ÝCD]"
    xSql = xSql & ",[”z‘—ÊßÀ°Ý–¼Ì]"
    xSql = xSql & ")"
    xSql = xSql & " VALUES "
    xSql = xSql & "(?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    xSql = xSql & ",?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     'ì¬“úŽž, varchar(19)
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",''"
    xSql = xSql & ",''"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"
    xSql = xSql & ",0"      '‡Œv‹àŠz
    xSql = xSql & ",0"      '“`•[‹àŠz
    xSql = xSql & ",0"      '“X•ÜŽd“ü’P‰¿Ý’è‹æ•ª
    xSql = xSql & ",1"      '‘I‘ðÌ×¸Þ
    xSql = xSql & ",''"     '”[•iæCD
    xSql = xSql & ",''"     '”[•iæ–¼Ì
    xSql = xSql & ",''"     '”[•iæZŠ
    xSql = xSql & ",0"      '“`•[”­s‹æ•ª
    xSql = xSql & ",0"      'XVÌ×¸Þ
    xSql = xSql & ",''"     '“E—v•¶Œ¾
    xSql = xSql & ",0"      '”z‘—ÊßÀ°ÝCD
    xSql = xSql & ",''"     '”z‘—ÊßÀ°Ý–¼Ì
    xSql = xSql & ")"
    
    'INSERTŽÀs
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afCreateWork_Sample2(preview_ajax.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afCreateWork_Sample2 = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetSQL_ForPDF()
'************************************************************************
'*  ŠÖ”–¼      : Function afGetSQL_ForPDF()
'*  ‹@”\ŠT—v    : ƒ[ƒN’Šo‚r‚p‚k\’z
'*  ˆø”        : –³‚µ
'*  –ß‚è’l      : ƒ[ƒN’Šo‚r‚p‚k
'*  ”õl        : ƒ[ƒN’ŠoSQL‚ÍSVF‚É“n‚·‚½‚ßAƒpƒ‰ƒ[ƒ^‰»ƒNƒGƒŠ‚ðŽg‚í‚È‚¢B
'*              : ‚Ü‚½ASQL‚ª’·‚·‚¬‚é‚ÆƒGƒ‰[‚Æ‚È‚é‚½‚ß"*"‚ðŠˆ—p‚·‚é‚±‚ÆB
'*              : ¦"sample_1"‚Í’·‚¢‚ªA“®ìŠm”F‚µ‚½Œ‹‰ÊƒZ[ƒt
'*  XV—š—ð    : Rev 17.3.23 No.16_074 ŽæˆøÝ’èƒ}ƒXƒ^‚Ì‰üC  V‹Kì¬ by ‰v“c
'************************************************************************
    Dim xSql
    xSql = ""
    Select Case apstrPdfType
    Case "sample_1"
        xSql = xSql & "SELECT"
        xSql = xSql & " *"
        xSql = xSql & ",(CASE WHEN RANK() OVER "
        xSql = xSql & "(PARTITION BY"
        xSql = xSql & " [Žd“üæCD]"
        xSql = xSql & ",[”z‘—•”–åCD]"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [Šé‹ÆHÞCD]"
        xSql = xSql & ",”­’”1 DESC"
        xSql = xSql & ",”­’”2 DESC"
        xSql = xSql & ",”­’”3 DESC"
        xSql = xSql & ",”­’”4 DESC"
        xSql = xSql & ",”­’”5 DESC"
        xSql = xSql & ",”­’”6 DESC"
        xSql = xSql & ",”­’”7 DESC"
        xSql = xSql & ") % 3 = 0 THEN 1 ELSE 0 END) AS –¾×Œrüo—Í"
        xSql = xSql & " FROM "
        xSql = xSql & "(SELECT"
        xSql = xSql & " [Šé‹ÆCD]"
        xSql = xSql & ",[Šé‹Æ–¼ÌL]"
        xSql = xSql & ",[“X•ÜCD]"
        xSql = xSql & ",[“X•Ü–¼Ì]"
        xSql = xSql & ",[‘ÎÛŠúŠÔ]"
        xSql = xSql & ",[Žd“üæCD]"
        xSql = xSql & ",[”z‘—•”–åCD]"
        xSql = xSql & ",CASE WHEN [Žd“üæCD] = 0 THEN [”z‘—•”–åCD] ELSE [Žd“üæCD] END AS Žd“üæ”z‘—•”–åCD"
        xSql = xSql & ",[Žd“üæ–¼Ì] AS Žd“üæ”z‘—•”–å–¼Ì"
        xSql = xSql & ",[Šé‹ÆHÞCD]"
        xSql = xSql & ",[Šé‹ÆHÞ–¼Ì]"
        xSql = xSql & ",[“ü”]"
        xSql = xSql & ",[”[•i“ú1]"
        xSql = xSql & ",[”[•i“ú2]"
        xSql = xSql & ",[”[•i“ú3]"
        xSql = xSql & ",[”[•i“ú4]"
        xSql = xSql & ",[”[•i“ú5]"
        xSql = xSql & ",[”[•i“ú6]"
        xSql = xSql & ",[”[•i“ú7]"
        xSql = xSql & ",[”[•i—j“ú1]"
        xSql = xSql & ",[”[•i—j“ú2]"
        xSql = xSql & ",[”[•i—j“ú3]"
        xSql = xSql & ",[”[•i—j“ú4]"
        xSql = xSql & ",[”[•i—j“ú5]"
        xSql = xSql & ",[”[•i—j“ú6]"
        xSql = xSql & ",[”[•i—j“ú7]"
        xSql = xSql & ",SUM([”­’”1]) AS ”­’”1"
        xSql = xSql & ",SUM([”­’”2]) AS ”­’”2"
        xSql = xSql & ",SUM([”­’”3]) AS ”­’”3"
        xSql = xSql & ",SUM([”­’”4]) AS ”­’”4"
        xSql = xSql & ",SUM([”­’”5]) AS ”­’”5"
        xSql = xSql & ",SUM([”­’”6]) AS ”­’”6"
        xSql = xSql & ",SUM([”­’”7]) AS ”­’”7"
        xSql = xSql & " FROM [SVC_¶ŽYŒv‰æ”­’Ø½Ä] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [ì¬“úŽž] = '" & apstrWorkCreateDate & "'"
        xSql = xSql & " AND [ƒT[ƒo[–¼] = '" & apstrServerName & "'"
        xSql = xSql & " GROUP BY"
        xSql = xSql & " [Šé‹ÆCD]"
        xSql = xSql & ",[Šé‹Æ–¼ÌL]"
        xSql = xSql & ",[“X•ÜCD]"
        xSql = xSql & ",[“X•Ü–¼Ì]"
        xSql = xSql & ",[‘ÎÛŠúŠÔ]"
        xSql = xSql & ",[Žd“üæCD]"
        xSql = xSql & ",[”z‘—•”–åCD]"
        xSql = xSql & ",[Žd“üæ–¼Ì]"
        xSql = xSql & ",[Šé‹ÆHÞCD]"
        xSql = xSql & ",[Šé‹ÆHÞ–¼Ì]"
        xSql = xSql & ",[“ü”]"
        xSql = xSql & ",[”[•i“ú1]"
        xSql = xSql & ",[”[•i“ú2]"
        xSql = xSql & ",[”[•i“ú3]"
        xSql = xSql & ",[”[•i“ú4]"
        xSql = xSql & ",[”[•i“ú5]"
        xSql = xSql & ",[”[•i“ú6]"
        xSql = xSql & ",[”[•i“ú7]"
        xSql = xSql & ",[”[•i—j“ú1]"
        xSql = xSql & ",[”[•i—j“ú2]"
        xSql = xSql & ",[”[•i—j“ú3]"
        xSql = xSql & ",[”[•i—j“ú4]"
        xSql = xSql & ",[”[•i—j“ú5]"
        xSql = xSql & ",[”[•i—j“ú6]"
        xSql = xSql & ",[”[•i—j“ú7]"
        xSql = xSql & ") AS TMP "
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [Žd“üæCD]"
        xSql = xSql & ",[”z‘—•”–åCD]"
        xSql = xSql & ",[Šé‹ÆHÞCD]"
        xSql = xSql & ",”­’”1 DESC"
        xSql = xSql & ",”­’”2 DESC"
        xSql = xSql & ",”­’”3 DESC"
        xSql = xSql & ",”­’”4 DESC"
        xSql = xSql & ",”­’”5 DESC"
        xSql = xSql & ",”­’”6 DESC"
        xSql = xSql & ",”­’”7 DESC"
    Case "sample_2"
        xSql = xSql & "SELECT"
        xSql = xSql & " [SVJ_”[•i–¾×‘_’Êí“`•[].*"
        xSql = xSql & ",CASE WHEN [FCµ°Å°Šé‹Æ—DæÌ×¸Þ] = '1'"
        xSql = xSql & " THEN (CASE WHEN [FCµ°Å°Šé‹ÆCD] = '0' THEN [Šé‹ÆCD] ELSE ISNULL([FCµ°Å°Šé‹ÆCD],[Šé‹ÆCD]) END)"
        xSql = xSql & " ELSE [Šé‹ÆCD]"
        xSql = xSql & " END AS •\Ž¦Šé‹ÆCD"
        xSql = xSql & ",CASE WHEN [FCµ°Å°Šé‹Æ—DæÌ×¸Þ] = '1'"
        xSql = xSql & " THEN (CASE WHEN [FCµ°Å°Šé‹ÆCD] = '0' THEN [Šé‹Æ–¼] ELSE ISNULL([FCµ°Å°Šé‹Æ–¼],[Šé‹Æ–¼]) END)"
        xSql = xSql & " ELSE [Šé‹Æ–¼]"
        xSql = xSql & " END AS •\Ž¦Šé‹Æ–¼"
        xSql = xSql & " FROM [SVJ_”[•i–¾×‘_’Êí“`•[] WITH(NOLOCK)"
        xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
        xSql = xSql & " AND [ì¬“úŽž] = '" & apstrWorkCreateDate & "'"
        xSql = xSql & " AND [‘I‘ðÌ×¸Þ] = 1"
        xSql = xSql & " ORDER BY"
        xSql = xSql & " [Šé‹ÆCD]"
        xSql = xSql & ",[“`•[”Ô†]"
        xSql = xSql & ",[”[•i“ú]"
        xSql = xSql & ",[s”Ô†]"
    End Select
    
    afGetSQL_ForPDF = xSql
    
End Function


Sub asCreateJSON()
'************************************************************************
'*  ŠÖ”–¼      : Sub asCreateJSON()
'*  ‹@”\ŠT—v    : Œ‹‰ÊJSON•Ô‹pˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ð    : Rev 17.3.23 No.16_074 ŽæˆøÝ’èƒ}ƒXƒ^‚Ì‰üC  V‹Kì¬ by ‰v“c
'************************************************************************
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
{
 "lngResultCode"    : <% cwStr(aplngResultCode) %>
,"strResultMessage" : "<% Response.Write afGetMessage(aplngResultCode) %>"
,"strPdfType"       : "<% cwStr(apstrPdfType) %>"
,"strPdfName"       : "<% cwStr(apstrPdfName) %>"
}
<%
End Sub
%>
