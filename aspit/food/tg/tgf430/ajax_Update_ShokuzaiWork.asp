
<%@ Language=VBScript %>
<% Option Explicit %>
<%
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/default_html.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf430/meisai_vbs.asp"-->
<%
Call  asUpdate_ShokuzaiWork()

'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼	: ajax_Update_ShokuzaiWork.asp
'*  ‹@”\ŠT—v	: HÞ•\Ž¦ƒŒƒCƒ„[‚Å“ü—Í‚µ‚½î•ñ‚ðƒ[ƒNƒe[ƒuƒ‹‚É“o˜^
'*  ”õl		:
'*  XV—š—ð	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'************************************************************************
Function asUpdate_ShokuzaiWork()

	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xSecond
	Dim xParameterList
	Dim xintResult
    Dim xintEdaCounter
    Dim xRecCnt
    Dim xResultCode
	
	' yƒpƒ‰ƒ[ƒ^Ši”[•Ï”z
	Dim xlngLogonKigyoCd            '-- ƒƒOƒCƒ“Šé‹ÆCD
	
	Dim xstrDataList_GyouBangou      '-- s”Ô†
	Dim xstrDataList_Tanka           '-- ’P‰¿
	Dim xstrDataList_FurikaeSuryo    '-- U‘Ö”—Ê
	Dim xstrDataList_Kingaku         '-- ‹àŠz
	Dim xstrDataList_Tekiyou         '-- “E—v
	
	Dim xarrFurikaeSuryo
	Dim xarrTanka
	Dim xarrKingaku
    Dim xarrTekiyou

    Dim xGyouBangou
    Dim xFurikaeSuryo
	Dim xTanka
	Dim xKingaku
    Dim xTekiyou

	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
    	
	Set objBASP = Server.CreateObject("BASP21")
    Set xParameterList = New ParameterList

    Call csCollectOperationLog("XVŽÀs")
	'--------------------------------------------------
	' POST‚³‚ê‚½’l‚ðŽæ“¾
	'@¦JavaScript‚ÌAjaxŒÄoŽž‚ÉuafAjaxSearch_EscapeSJISv‚Å•ÏŠ·‚µ‚½€–Ú‚ÍobjBASP‚ðŽg—p‚·‚é•K—v‚ª‚ ‚è‚Ü‚·
	'--------------------------------------------------
    xlngLogonKigyoCd       = cfTryCLng(Trim(Session("wk_ComCd")), 0)                     '-- ƒƒOƒIƒ“Šé‹ÆCD
    apstrStartUpDateTime = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP)        '-- ƒAƒvƒŠƒP[ƒVƒ‡ƒ“‹N“®“úŽž
    apstrLogName = SESSION("PROCID")
    
    xstrDataList_GyouBangou	    = cfRequestToCStr("strDataList_GyouBangou")              '-- Ž}”Ô†
	xstrDataList_Tanka	        = cfRequestToCStr("strDataList_Tanka")                   '-- ’P‰¿
	xstrDataList_FurikaeSuryo	= cfRequestToCStr("strDataList_FurikaeSuryo")            '-- U‘Ö”—Ê
	xstrDataList_Kingaku	    = cfRequestToCStr("strDataList_Kingaku")                 '-- ‹àŠz
    xstrDataList_Tekiyou	    = cfRequestToCStrWithBASP("strDataList_Tekiyou", objBASP)'-- “E—v
	

    '--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' –¾×‰æ–Êã‚Ìî•ñ‚ðƒ[ƒNƒe[ƒuƒ‹‚É”½‰f
	'--------------------------------------------------
	xIdx = 0
	For Each xGyouBangou In Split(xstrDataList_GyouBangou, vbLf)
	
	    '-- U‘Ö”—Ê
	    xarrFurikaeSuryo     = Split(xstrDataList_FurikaeSuryo, vbLf)
	    xFurikaeSuryo        = Trim(xarrFurikaeSuryo(xIdx))
	    
		'-- ’P‰¿
	    xarrTanka     = Split(xstrDataList_Tanka, vbLf)
	    xTanka        = Trim(xarrTanka(xIdx))
	    '-- ‹àŠz
	    xarrKingaku     = Split(xstrDataList_Kingaku, vbLf)
	    xKingaku        = Trim(xarrKingaku(xIdx))
	    '-- “E—v
	    If xstrDataList_Tekiyou = "" Then 
			xTekiyou = ""
		Else
	        xarrTekiyou     = Split(xstrDataList_Tekiyou, vbLf)
	        xTekiyou        = Trim(xarrTekiyou(xIdx))
        End If
	
		'SQL•¶
		xSql = "UPDATE [WTS_U‘Ö“`•[MF_HÞ] SET"
		xSql = xSql & "  [WTS_U‘Ö“`•[MF_HÞ].[U‘Ö”—Ê] = " & xFurikaeSuryo
		xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HÞ].[’P‰¿] = " & xTanka
		xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HÞ].[‹àŠz] = " & xKingaku
		xSql = xSql & " ,[WTS_U‘Ö“`•[MF_HÞ].[“E—v] = '" & xTekiyou & "'"
        xSql = xSql & " WHERE "
		xSql = xSql & " [WTS_U‘Ö“`•[MF_HÞ].[SESSIONID] =  '" & Session.SessionID & "'" 
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_HÞ].[ì¬“úŽž] =  '" & apstrStartUpDateTime & "'"
	    xSql = xSql & " AND [WTS_U‘Ö“`•[MF_HÞ].[Šé‹ÆCD] =  " & xlngLogonKigyoCd
		xSql = xSql & " AND [s”Ô†] = " & xGyouBangou


		'UPDATEŽÀs
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asUpdate_ShokuzaiWork(ajax_Update_ShokuzaiWork.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            Set xParameterList = Nothing
            Call csOutputSqlLogError_Param("Update_ShokuzaiWork(ajax_Update_ShokuzaiWork.asp):SQL_ERROR", xSql, xParameterList)
            Call cfCloseDatabase
			Response.Clear  
            Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"timeout","err"))
            Response.End 
        End If


		xParameterList.Clear()
		xIdx = xIdx + 1
	Next
	
	Set xParameterList = Nothing
	
	
    '--------------------------------------------------
	' DBØ’f
	'--------------------------------------------------
	cfCloseDatabase

    '--------------------------------------------------
	' •Ô‹p
	'--------------------------------------------------
    Response.Clear  
	Response.Write("SUCCESS")
    Response.End

End function
%>