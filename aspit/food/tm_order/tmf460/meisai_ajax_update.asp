<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf460/const.asp"-->

<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : meisai_ajax_update.asp
'*  ‹@”\ŠT—v    : XVˆ—Žž‚Ìajaxˆ—
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.3.13 V‹Kì¬ by Œ´“c
'*  XV—š—ð    : Rev 14.9.18 Žd“üæ‘¤‚ÌƒoƒOC³ by “yˆä
'*              : Rev 16.5.23 ‰c‹ÆŠCD=0‚Ìƒf[ƒ^‚ª“o˜^‚³‚ê‚È‚¢‚æ‚¤C³ by Xì
'************************************************************************
	'¡•Ï”éŒ¾		
		
	Dim apintUpdate		    'ŒŸõˆ—Œ‹‰Ê	
	Dim apstrDateTime       'ì¬“úŽž	
	'Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xTempCnt
	Dim xIdx
		
	'POST‚³‚ê‚½’l‚ðŽæ“¾
	'¦JavaScript‚ÌAjaxŒÄoŽž‚ÉuafAjaxSearch_EscapeSJISv‚Å•ÏŠ·‚µ‚½€–Ú‚ÍobjBASP‚ðŽg—p‚·‚é•K—v‚ª‚ ‚è‚Ü‚·
	'¦–³‚¢ê‡ABASP21‚Í•s—v‚Å‚·
On Error Resume Next
	'Set objBASP = Server.CreateObject("BASP21")
	apstrLogName	= cfRequestToCStr("strLogName")
	apstrDateTime    = cfRequestToCStr("strTime")
	'Set objBASP = Nothing
On Error GoTo 0
	
	'--------------------------------------------------------
	' ’lŽæ“¾
	'--------------------------------------------------------	
	apstrSessionID = session.SessionID	
	apintUpdate = P_CON_MEISAI_UPDATE_SUCCESS
		
	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
		
	'--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If Not cfConnectDatabase Then
		Response.End
	End If	
	
	'--------------------------------------------------
	' ƒƒCƒ“ˆ—
	'--------------------------------------------------	
	Call asMeisai_Update_ajaxMain()
	
	'--------------------------------------------------
	' DBÚ‘±‰ðœ
	'--------------------------------------------------
	Call cfCloseDatabase
	
		
	'--------------------------------------------------------
	' •Ô‹pƒf[ƒ^ì¬
	'--------------------------------------------------------
	Response.Clear()
	Select Case apintUpdate
	Case P_CON_MEISAI_UPDATE_ERROR		'ƒGƒ‰[”­¶
		Response.Write("err")
	Case P_CON_MEISAI_UPDATE_SUCCESS	'ŒŸõ¬Œ÷
		Response.Write("success")
	End Select


'************************************************************************
'*  ŠÖ”–¼@@: Sub asMeisai_Update_ajaxMain()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: –¾×î•ñŽæ“¾
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: –³‚µ
'*  ”õl@@@:
'*  XV—š—ð  : Rev 14.3.13 V‹Kì¬ by Œ´“c
'************************************************************************
Sub asMeisai_Update_ajaxMain()
    
    '¥¥ƒgƒ‰ƒ“ƒUƒNƒVƒ‡ƒ“‚ÌŠJŽn¥¥
    objConn.begintrans
    
    '--------------------------------------------------------
	' ƒ}ƒXƒ^XViDELETE)
	'--------------------------------------------------------
    If Not afDelete_Masta() Then
        objConn.RollbackTrans
		Exit Sub
	End If
    
    '--------------------------------------------------------
	' ƒ}ƒXƒ^XViINSERT)
	'--------------------------------------------------------
	If Not afInsert_Masta() Then
	    objConn.RollbackTrans
		Exit Sub
	End If
	
	objConn.committrans
	'££ƒgƒ‰ƒ“ƒUƒNƒVƒ‡ƒ“‚ÌŠJŽn££
	
End Sub

'************************************************************************
'*  ŠÖ”–¼@@: Function afDelete_Masta()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒ}ƒXƒ^íœ
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: true/false ¬Œ÷/Ž¸”s
'*  ”õl@@@: XV‹æ•ª:3 ‚©‚Â XVŒã‰c‹ÆŠCD:0‚Ìƒf[ƒ^‚Ííœ‚µ‚È‚¢
'*  XV—š—ð  : Rev 14.3.13 V‹Kì¬ by Œ´“c
'*  XV—š—ð  : Rev 14.9.18 Žd“üæ‘¤‚ÌƒoƒOC³ by “yˆä
'*            : Rev 16.5.23 ‰c‹ÆŠCD=0‚Ìƒf[ƒ^‚ª“o˜^‚³‚ê‚È‚¢‚æ‚¤C³ by Xì
'************************************************************************
Function afDelete_Masta()
    afDelete_Masta = false
    Set xParameterList = New ParameterList
    
    'yDELETEz
    xSql = "DELETE FROM [M_Žd“üæ‰c‹ÆŠÝ’è] "
    
	'yWHEREz
	xSql = xSql & " WHERE "
	xSql = xSql & " EXISTS( "
	xSql = xSql & "     SELECT *"
	xSql = xSql & "     FROM [WM_“X•Ü‰c‹ÆŠÝ’è] "
	xSql = xSql & "     WHERE [WM_“X•Ü‰c‹ÆŠÝ’è].[SESSIONID] = ? "
	    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONIDFVarchar(20)
	xSql = xSql & "      AND  [WM_“X•Ü‰c‹ÆŠÝ’è].[ì¬“úŽž] = ? "
	    Call xParameterList.AddVarchar(apstrDateTime,19)            'ì¬“úŽžcVarchar(19)
	xSql = xSql & "      AND  ([WM_“X•Ü‰c‹ÆŠÝ’è].[XV‹æ•ª] = 2 OR [WM_“X•Ü‰c‹ÆŠÝ’è].[XV‹æ•ª] = 3) "
    xSql = xSql & "      AND NOT([WM_“X•Ü‰c‹ÆŠÝ’è].[XV‹æ•ª] = 3 AND [WM_“X•Ü‰c‹ÆŠÝ’è].[XVŒã‰c‹ÆŠCD] = 0) "
	xSql = xSql & "      AND  [WM_“X•Ü‰c‹ÆŠÝ’è].[Šé‹ÆCD] = [M_Žd“üæ‰c‹ÆŠÝ’è].[Šé‹ÆCD] "
	xSql = xSql & "      AND  [WM_“X•Ü‰c‹ÆŠÝ’è].[“X•ÜCD] = [M_Žd“üæ‰c‹ÆŠÝ’è].[“X•ÜCD] "
	xSql = xSql & " ) "
	'Rev 14.9.18
	xSql = xSql & " AND  [M_Žd“üæ‰c‹ÆŠÝ’è].[Žd“üæCD] = ? "
	Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	        '‘I‘ðŽd“üæCDcNumeric(8,0)
	
	'----------------------------------------------
	' DELETEŽÀs
	'----------------------------------------------
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afDelete_Masta(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		apintUpdate = P_CON_MEISAI_UPDATE_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afDelete_Masta = True
End Function


'************************************************************************
'*  ŠÖ”–¼@@: Function afInsert_Masta()
'*  ”Å”@@@: 001
'*  ‹@”\ŠT—v@: ƒ}ƒXƒ^‚É’Ç‰Á
'*  ˆø”@@@: –³‚µ
'*  –ß‚è’l@@: true/false ¬Œ÷/Ž¸”s
'*  ”õl@@@:
'*  XV—š—ð  : Rev 14.3.13 V‹Kì¬ by Œ´“c
'*            : Rev 16.5.23 ‰c‹ÆŠCD=0‚Ìƒf[ƒ^‚ª“o˜^‚³‚ê‚È‚¢‚æ‚¤C³ by Xì
'************************************************************************
Function afInsert_Masta()
    afInsert_Masta = false
    Set xParameterList = New ParameterList
    
    'yINSERTz
    xSql = " INSERT INTO [M_Žd“üæ‰c‹ÆŠÝ’è] ( "
    xSql = xSql & " Šé‹ÆCD, "
    xSql = xSql & " Žd“üæCD, "
    xSql = xSql & " “X•ÜCD, "
    xSql = xSql & " ‰c‹ÆŠCD, "
    xSql = xSql & " Õ°»ÞID, "
    xSql = xSql & " XV“ú•t "
    xSql = xSql & " )"
    
	'ySELECTz
	xSql = xSql & " SELECT "
	xSql = xSql & " [WM_“X•Ü‰c‹ÆŠÝ’è].[Šé‹ÆCD], "
	xSql = xSql & " ?, "
	    Call xParameterList.AddNumeric(aplngLogonShiiresakiCd,8,0)	'Û¸Þ²ÝŠé‹ÆCDcNumeric(8,0)
	xSql = xSql & " [WM_“X•Ü‰c‹ÆŠÝ’è].[“X•ÜCD], "
	xSql = xSql & " [WM_“X•Ü‰c‹ÆŠÝ’è].[XVŒã‰c‹ÆŠCD], "
	xSql = xSql & " ?, "
	    Call xParameterList.AddVarchar(apstrLogonUserId,8)          'Õ°»ÞIDFVarchar(8)
	xSql = xSql & " ? "
	    Call xParameterList.AddVarchar(cfSetDatetime(),19)          'ì¬“úŽž(Œ»ÝŽž)cVarchar(19)
	  
	'yFROMz
	xSql = xSql & " FROM [WM_“X•Ü‰c‹ÆŠÝ’è] "
		
	'yWHEREz
	xSql = xSql & " WHERE [WM_“X•Ü‰c‹ÆŠÝ’è].[SESSIONID] = ? "
	    Call xParameterList.AddVarchar(apstrSessionID,20)           'SESSONIDFVarchar(20)
	xSql = xSql & "  AND  [WM_“X•Ü‰c‹ÆŠÝ’è].[ì¬“úŽž] = ? "
	    Call xParameterList.AddVarchar(apstrDateTime,19)            'ì¬“úŽžcVarchar(19)
	xSql = xSql & "  AND  ([WM_“X•Ü‰c‹ÆŠÝ’è].[XV‹æ•ª] = 1 OR [WM_“X•Ü‰c‹ÆŠÝ’è].[XV‹æ•ª] = 3) "
    xSql = xSql & "  AND  [WM_“X•Ü‰c‹ÆŠÝ’è].[XVŒã‰c‹ÆŠCD] <> 0 "
	
	'----------------------------------------------
	' INSERTŽÀs
	'----------------------------------------------
	If Not cfExecSql_Param(xSql, xParameterList, xTempCnt, "afInsert_Masta(meisai_ajax_update.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		apintUpdate = P_CON_MEISAI_UPDATE_ERROR
		Exit Function
	End If		
	Set xParameterList = Nothing  
	afInsert_Masta = True
End Function
%>
