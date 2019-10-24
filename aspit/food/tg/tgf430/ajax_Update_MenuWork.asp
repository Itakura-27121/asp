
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
Call  asUpdate_MenuWork()

'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼	: ajax_Update_MenuWork.asp
'*  ‹@”\ŠT—v	: ÒÆ­°–¾×‰æ–Ê‚Å“ü—Í‚µ‚½î•ñ‚ğƒ[ƒNƒe[ƒuƒ‹‚É“o˜^
'*  ”õl		:
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
Function asUpdate_MenuWork()

	Dim objBASP
	Dim xIdx
	Dim xSql
	Dim xSecond
	Dim xParameterList
	Dim xintResult
    Dim xintEdaCounter
    Dim xRecCnt
	
	
	' yƒpƒ‰ƒ[ƒ^Ši”[•Ï”z
	Dim xlngLogonKigyoCd             '-- ƒƒOƒCƒ“Šé‹ÆCD
	
	Dim xstrDataList_GyouBangou      '-- s”Ô†
	Dim xstrDataList_FurikaeSuryo    '-- U‘Ö”—Ê
    Dim xstrDataList_Baika           '-- ”„‰¿
	Dim xstrDataList_BaikaKingaku    '-- ”„‰¿‹àŠz
	Dim xstrDataList_Genka           '-- Œ´‰¿
	Dim xstrDataList_GenkaKingaku    '-- Œ´‰¿‹àŠz
	
	Dim xarrFurikaeSuryo
	Dim xarrBaika
	Dim xarrBaikaKingaku
    Dim xarrGenka
    Dim xarrGenkaKingaku

    Dim xGyouBangou
    Dim xFurikaeSuryo
	Dim xBaika
	Dim xBaikaKingaku
    Dim xGenka
    Dim xGenkaKingaku
    Dim xResultCode	

	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If

    Call csCollectOperationLog("XVÀs")


	Set objBASP = Server.CreateObject("BASP21")
    Set xParameterList = New ParameterList

	'--------------------------------------------------
	' POST‚³‚ê‚½’l‚ğæ“¾
	'@¦JavaScript‚ÌAjaxŒÄo‚ÉuafAjaxSearch_EscapeSJISv‚Å•ÏŠ·‚µ‚½€–Ú‚ÍobjBASP‚ğg—p‚·‚é•K—v‚ª‚ ‚è‚Ü‚·
	'--------------------------------------------------
    xlngLogonKigyoCd       = cfTryCLng(Trim(Session("wk_ComCd")), 0)                '-- ƒƒOƒIƒ“Šé‹ÆCD
    apstrStartUpDateTime = cfRequestToCStrWithBASP("strStartUpDateTime", objBASP)   '-- ƒAƒvƒŠƒP[ƒVƒ‡ƒ“‹N“®“ú
    apstrLogName = SESSION("PROCID")
    
    xstrDataList_GyouBangou	    = cfRequestToCStr("strDataList_GyouBangou")         '-- }”Ô†
	xstrDataList_FurikaeSuryo	= cfRequestToCStr("strDataList_FurikaeSuryo")       '-- U‘Ö”—Ê
    xstrDataList_Baika	        = cfRequestToCStr("strDataList_Baika")              '-- ”„‰¿
	xstrDataList_BaikaKingaku	= cfRequestToCStr("strDataList_BaikaKingaku")       '-- ”„‰¿‹àŠz
    xstrDataList_Genka          = cfRequestToCStr("strDataList_Genka")              '-- Œ´‰¿
	xstrDataList_GenkaKingaku	= cfRequestToCStr("strDataList_GenkaKingaku")       '-- Œ´‰¿‹àŠz

    '--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' –¾×‰æ–Êã‚Ìî•ñ‚ğƒ[ƒNƒe[ƒuƒ‹‚É”½‰f
	'--------------------------------------------------
	xIdx = 0
	For Each xGyouBangou In Split(xstrDataList_GyouBangou, vbLf)
	
	    '-- U‘Ö”—Ê
	    xarrFurikaeSuryo     = Split(xstrDataList_FurikaeSuryo, vbLf)
	    xFurikaeSuryo        = Trim(xarrFurikaeSuryo(xIdx))
	    
		'-- ”„‰¿
	    xarrBaika     = Split(xstrDataList_Baika, vbLf)
	    xBaika        = Trim(xarrBaika(xIdx))
	    
	    '-- ”„‰¿‹àŠz
	    xarrBaikaKingaku     = Split(xstrDataList_BaikaKingaku, vbLf)
	    xBaikaKingaku        = Trim(xarrBaikaKingaku(xIdx))
	    
	    '-- Œ´‰¿
	    xarrGenka     = Split(xstrDataList_Genka, vbLf)
	    xGenka        = Trim(xarrGenka(xIdx))
	    
	    '-- Œ´‰¿‹àŠz
	    xarrGenkaKingaku     = Split(xstrDataList_GenkaKingaku, vbLf)
	    xGenkaKingaku        = Trim(xarrGenkaKingaku(xIdx))
	
		'SQL•¶
		xSql = "UPDATE [WTS_U‘Ö“`•[MF_ÒÆ­°] SET"
		xSql = xSql & "  [WTS_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö”—Ê] = "   & xFurikaeSuryo
		xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿] = "       & xBaika
		xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[”„‰¿‹àŠz] = "   & xBaikaKingaku
		xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿] = "       & xGenka
		xSql = xSql & " ,[WTS_U‘Ö“`•[MF_ÒÆ­°].[Œ´‰¿‹àŠz] = "   & xGenkaKingaku
		xSql = xSql & " WHERE "
		xSql = xSql & " [WTS_U‘Ö“`•[MF_ÒÆ­°].[SESSIONID] =  '" & Session.SessionID & "'" 
		xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°].[ì¬“ú] =  '" & apstrStartUpDateTime & "'"
		xSql = xSql & " AND [WTS_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD] =  " & xlngLogonKigyoCd
		xSql = xSql & " AND [s”Ô†] = " & xGyouBangou
		'UPDATEÀs

        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "Update_MenuWork(ajax_Update_MenuWork.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            Set xParameterList = Nothing
            Call csOutputSqlLogError_Param("Update_MenuWork(ajax_Update_MenuWork.asp):SQL_ERROR", xSql, xParameterList)
            Call cfCloseDatabase
			Response.Clear  
            Response.Write(cfIIf(cfSystemRetryPossible(xResultCode),"timeout","err"))
            Response.End 
        End If

		'WTS_U‘Ö“`•[MF_ÒÆ­°HŞ‚ğƒƒjƒ…[’PˆÊ‚ÅXV
		xParameterList.Clear()
		xSql = ""
		xSql = xSql & "UPDATE [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ]"
		'If xFurikaeSuryo = 0 Then
		'	xSql = xSql & "   SET [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[U‘Ö”—Ê] = 0 "
		'Else
			xSql = xSql & "   SET [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[U‘Ö”—Ê] = ROUND([WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[HŞ—˜—p—Ê] * " & xFurikaeSuryo & ", 3)"
			xSql = xSql & "     , [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[‹àŠz]     = ROUND([WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[’P‰¿] * [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[HŞ—˜—p—Ê] * " & xFurikaeSuryo & ", 0)"
		'End If
		xSql = xSql & "  FROM [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ]"
		xSql = xSql & " INNER JOIN [WTS_U‘Ö“`•[MF_ÒÆ­°]"
		xSql = xSql & "    ON [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[SESSIONID] = [WTS_U‘Ö“`•[MF_ÒÆ­°].[SESSIONID]"
		xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ì¬“ú] = [WTS_U‘Ö“`•[MF_ÒÆ­°].[ì¬“ú]"
		xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆCD] = [WTS_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD]"
		xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[s”Ô†] = [WTS_U‘Ö“`•[MF_ÒÆ­°].[s”Ô†]"
		xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ÒÆ­°CD] = [WTS_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]"
		xSql = xSql & " WHERE [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[SESSIONID] =  '" & Session.SessionID & "'" 
		xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[ì¬“ú] =  '" & apstrStartUpDateTime & "'"
		xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[Šé‹ÆCD] = " & xlngLogonKigyoCd
		xSql = xSql & "   AND [WTS_U‘Ö“`•[MF_ÒÆ­°HŞ].[s”Ô†] = " & xGyouBangou
		'SQLÀs
        xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "Update_MenuWork(ajax_Update_MenuWork.asp)", apstrLogName, apblnConst_DebugMode)
        If xResultCode <> SQL_SUCCESS Then
            Set xParameterList = Nothing
            Call csOutputSqlLogError_Param("Update_MenuWork(ajax_Update_MenuWork.asp):SQL_ERROR", xSql, xParameterList)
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

End Function
%>