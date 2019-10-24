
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../tgf430/default_vbs.asp"-->
<!--#INCLUDE FILE="../tgf430/const.asp"-->
<!--#INCLUDE FILE="../tgf430/jouken_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->

<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : jouken_ajax_search.asp
'*  ‹@”\ŠT—v    : ŒŸõˆ—‚Ìajaxˆ—
'*  ”õl        : 
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
	'¡•Ï”éŒ¾
	Dim xstrKitenDay
	
	'ƒŒŸõğŒ„---------------------------------------
	Dim xstrFurikaeDateFrom		'-- U‘Ö“úiFromj
	Dim xstrFurikaeDateTo		'-- U‘Ö“úiToj
	Dim xstrBikou               '-- ”õl
	
	Dim xintShokuzaiCd_kbn      '-- HŞº°ÄŞFrom‚Ìw’è‹æ•ªi1F’lw’è@2F•¡”w’è@3F‘O•ûˆê’v@4F”ÍˆÍw’èj
	Dim xstrShokuzaiCd_FromList	'-- HŞº°ÄŞFrom
	Dim xstrShokuzaiCd_To		'-- HŞº°ÄŞTo
	Dim xintShokuzairdoVal      '-- HŞº°ÄŞw’è•û–@
	Dim xstrShokuzaiNm			'-- HŞ–¼Ì
	
	Dim xintMenuCd_kbn          '-- ÒÆ­°º°ÄŞFrom‚Ìw’è‹æ•ªi1F’lw’è@2F•¡”w’è@3F‘O•ûˆê’v@4F”ÍˆÍw’èj
	Dim xstrMenuCd_FromList	    '-- ÒÆ­°º°ÄŞFrom
	Dim xstrMenuCd_To		    '-- ÒÆ­°º°ÄŞTo
	Dim xintMenurdoVal          '-- ÒÆ­°º°ÄŞw’è•û–@
	Dim xstrMenuNm			    '-- ÒÆ­°–¼Ì
	
	Dim xintFurikaeDenpyouBangou'-- “`•[”Ô†
	
	Dim xintFurikaeMotoKamokuCd	'-- U‘ÖŒ³‰È–ÚCD
	Dim xintFurikaeMotoTenpoIdx '-- U‘ÖŒ³“X•ÜINDEX
	Dim xintFurikaeMotoTenpoCd	'-- U‘ÖŒ³“X•ÜCD
	Dim xintFurikaeMotoBumonCd	'-- U‘ÖŒ³•”–åCD
	
	Dim xintFurikaeSakiKamokuCd	'-- U‘Öæ‰È–ÚCD
	Dim xintFurikaeSakiTenpoIdx '-- U‘Öæ“X•ÜINDEX
	Dim xintFurikaeSakiTenpoCd	'-- U‘Öæ“X•ÜCD
	Dim xintFurikaeSakiBumonCd	'-- U‘Öæ•”–åCD
	
	Dim xintKensaku
	Dim xZaikoShimeShoriChuGatsudo '--İŒÉ’÷ˆ—’†Œ“x

    Dim xResultCode	
	Dim xstrLogName
	
	'ƒ•\¦ğŒ„---------------------------------------
	Dim xintKensu			'-- •\¦Œ”
	Dim xintSort				'-- •\¦‡
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	Dim xRecCnt

	
	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Response.End
	End If
		
	apstrSessionID		= Session.SessionID
	
	'--------------------------------------------------
	' POST‚³‚ê‚½’l‚ğæ“¾
	'@¦JavaScript‚ÌAjaxŒÄo‚ÉuafAjaxSearch_EscapeSJISv‚Å•ÏŠ·‚µ‚½€–Ú‚ÍobjBASP‚ğg—p‚·‚é•K—v‚ª‚ ‚è‚Ü‚·
	'--------------------------------------------------

	Set objBASP = Server.CreateObject("BASP21")
	
	apstrStartUpDateTime	= cfRequestToCStrWithBASP("strStartUpDateTime", objBASP)
	xstrKitenDay                = cfRequestToCStrWithBASP("xstrKitenDay", objBASP)
	
	'ƒŒŸõğŒ„---------------------------------------
	xstrFurikaeDateFrom     = cfRequestToCStr("FurikaeDateFrom")
	xstrFurikaeDateTo       = cfRequestToCStr("FurikaeDateTo")
	xstrBikou               = cfRequestToCStrWithBASP("Bikou", objBASP)
	
	xintShokuzaiCd_kbn      = cfRequestToCLng("shokuzaiCd_kbn", 0)
	xstrShokuzaiCd_FromList	= Trim(cfRequestToCStr("ShokuzaiCd_FromList"))
	
	
	xstrShokuzaiCd_To		= Trim(cfRequestToCStr("ShokuzaiCd_To"))
	xintShokuzairdoVal      = cfRequestToCLng("ShokuzairdoVal", 0)
	xstrShokuzaiNm			= cfRequestToCStrWithBASP("ShokuzaiNm", objBASP)
	
	xintMenuCd_kbn          = cfRequestToCLng("MenuCd_kbn", 0)
	xstrMenuCd_FromList	    = Trim(cfRequestToCStr("MenuCd_FromList"))
	xstrMenuCd_To		    = Trim(cfRequestToCStr("MenuCd_To"))
	xintMenurdoVal      = cfRequestToCLng("MenurdoVal", 0)
	xstrMenuNm			    = cfRequestToCStrWithBASP("MenuNm", objBASP)
	
	xintFurikaeDenpyouBangou		= cfRequestToCLng("FurikaeDenpyouBangou", 0)
	
	xintFurikaeMotoKamokuCd	= cfRequestToCLng("FurikaeMotoKamokuCd", 0)
	xintFurikaeMotoTenpoIdx	= cfRequestToCLng("FurikaeMotoTenpoCd", 0)
	xintFurikaeMotoBumonCd	= cfRequestToCLng("FurikaeMotoBumonCd", 0)
	
	xintFurikaeSakiKamokuCd	= cfRequestToCLng("FurikaeSakiKamokuCd", 0)
	xintFurikaeSakiTenpoIdx	= cfRequestToCLng("FurikaeSakiTenpoCd", 0)
	xintFurikaeSakiBumonCd	= cfRequestToCLng("FurikaeSakiBumonCd", 0)
	
	xintKensaku      = cfRequestToCLng("intKensaku", P_CON_MEISAI_KENSAKU_SUCCESS)

	'ƒ•\¦ğŒ„---------------------------------------
	xintKensu			    = cfRequestToCLng("Kensu", 0)
	xintSort				= cfRequestToCLng("Sort", 0)
	
	xstrLogName = cfRequestToCStr("strLogName")

	Set objBASP = Nothing

	
	'--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	xintFurikaeMotoTenpoCd        =  cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, xstrKitenDay, aplngLogonKigyoCd, xintFurikaeMotoTenpoIdx, apblnConst_DebugMode)
	xintFurikaeSakiTenpoCd            = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrKitenDay, aplngLogonKigyoCd, xintFurikaeSakiTenpoIdx, apblnConst_DebugMode)
	
    Call csCollectOperationLog("ŒŸõÀs")
	'--------------------------------------------------
	' ƒƒCƒ“ˆ—
	'--------------------------------------------------
    Call asMain()
	
	'--------------------------------------------------------
	' DBÚ‘±‰ğœ
	'--------------------------------------------------------
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' •Ô‹pƒf[ƒ^ì¬
	'--------------------------------------------------------
	Response.Clear()

	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_NONE		'ŒŸõŒ‹‰Ê–³‚µ
		Response.Write("data_none")
		Response.End
    Case P_CON_MEISAI_KENSAKU_ERROR
        Response.Write("err")
    	Response.End
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Response.Write("timeout")
    	Response.End                     
	End Select

Sub asMain()
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : Sub asMain
'*  ‹@”\ŠT—v    : ŒŸõˆ—‚ÌMainˆ—
'*  ”õl        : 
'*  XV—š—ğ	: Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
	Set xParameterList = New ParameterList

	'--------------------------------------------------
	' İŒÉ’÷ˆ—’†ƒ`ƒFƒbƒN
	'--------------------------------------------------

	If Not cfGetZaikoShimeShoriChuGatsudo(aplngLogonKigyoCd, xZaikoShimeShoriChuGatsudo) Then
        xintKensaku = cfIIf(apblnRetryPossible_tg,G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
        Exit Sub
	End If
	If xZaikoShimeShoriChuGatsudo <> "" Then
		Response.Clear()
	    Response.Write(xZaikoShimeShoriChuGatsudo)
	    Response.End		
	End If
	
    '----------------------------------------------
	'@ƒ[ƒNƒe[ƒuƒ‹‚Ìƒf[ƒ^íœ
	'----------------------------------------------
	xSql = ""	
	xSql = xSql & "DELETE FROM [WTS_U‘Ö“`•[HF]"
	xSql = xSql & " WHERE [SESSIONID] = "  & apstrSessionID	'-- SESSIONID
	xSql = xSql & " AND [ì¬“ú] = '" & apstrStartUpDateTime & "'"'-- ì¬“ú
	'DELETEÀs

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asMain(jouken_ajax_search.asp)", xstrLogName, apblnConst_DebugMode)
    If xResultCode <> SQL_SUCCESS Then
        Set xParameterList = Nothing
        xintKensaku = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
        Exit Sub
    End If

	xParameterList.Clear()


	'--------------------------------------------------------
	' ƒf[ƒ^‚ğæ“¾
	'--------------------------------------------------------
	xSql = ""	
	xSql = xSql & "INSERT INTO [WTS_U‘Ö“`•[HF] "
	xSql = xSql & "     ( [WTS_U‘Ö“`•[HF].[SESSIONID]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[ì¬“ú]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[Šé‹ÆCD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Ö“ú]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘ÖŒ³‰È–Ú–¼Ì]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘ÖŒ³“X•Ü–¼Ì]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘ÖŒ³•”–å–¼Ì]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Öæ‰È–Ú–¼Ì]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Öæ“X•Ü–¼Ì]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Öæ•”–å–¼Ì]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Ö‹àŠz]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[”õl]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘ÖŒ³‰È–ÚCD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘ÖŒ³“X•ÜCD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘ÖŒ³•”–åCD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Öæ“X•ÜCD]"
	xSql = xSql & "     , [WTS_U‘Ö“`•[HF].[U‘Öæ•”–åCD]"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT "  & apstrSessionID
	xSql = xSql & "     , '" & apstrStartUpDateTime & "'"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[Šé‹ÆCD]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘Ö“ú]"
	xSql = xSql & "     , CASE WHEN [S_U‘Ö“`•[HF].[U‘ÖŒ³‰È–ÚCD] = 0 "
	xSql = xSql & "            THEN 'HŞ•R•t‚«'"
	xSql = xSql & "            ELSE [U‘ÖŒ³‰È–Ú].[‰È–Ú–¼Ì]"
	xSql = xSql & "        END "
	xSql = xSql & "     , [U‘ÖŒ³“X•Ü].[“X•Ü–¼Ì]"
	xSql = xSql & "     , [U‘ÖŒ³•”–å].[•”–å–¼Ì]"
	xSql = xSql & "     , CASE WHEN [S_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD] = 0 "
	xSql = xSql & "            THEN 'HŞ•R•t‚«'"
	xSql = xSql & "            ELSE [U‘Öæ‰È–Ú].[‰È–Ú–¼Ì]"
	xSql = xSql & "        END "
	xSql = xSql & "     , [U‘Öæ“X•Ü].[“X•Ü–¼Ì]"
	xSql = xSql & "     , [U‘Öæ•”–å].[•”–å–¼Ì]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘Ö‹àŠz]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[”õl]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘ÖŒ³‰È–ÚCD]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘ÖŒ³“X•ÜCD]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘ÖŒ³•”–åCD]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘Öæ“X•ÜCD]"
	xSql = xSql & "     , [S_U‘Ö“`•[HF].[U‘Öæ•”–åCD]"
	xSql = xSql & "  FROM [S_U‘Ö“`•[HF] "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [M_‰È–Ú] AS [U‘ÖŒ³‰È–Ú]"
	xSql = xSql & "    ON [S_U‘Ö“`•[HF].[Šé‹ÆCD]       = [U‘ÖŒ³‰È–Ú].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘ÖŒ³‰È–ÚCD] = [U‘ÖŒ³‰È–Ú].[‰È–ÚCD]"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [M_“X•Ü] AS [U‘ÖŒ³“X•Ü]"
	xSql = xSql & "    ON [S_U‘Ö“`•[HF].[Šé‹ÆCD]       = [U‘ÖŒ³“X•Ü].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘ÖŒ³“X•ÜCD] = [U‘ÖŒ³“X•Ü].[“X•ÜCD]"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [M_•”–å] AS [U‘ÖŒ³•”–å]"
	xSql = xSql & "    ON [S_U‘Ö“`•[HF].[Šé‹ÆCD]       = [U‘ÖŒ³•”–å].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘ÖŒ³“X•ÜCD] = [U‘ÖŒ³•”–å].[“X•ÜCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘ÖŒ³•”–åCD] = [U‘ÖŒ³•”–å].[•”–åCD]"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [M_‰È–Ú] AS [U‘Öæ‰È–Ú]"
	xSql = xSql & "    ON [S_U‘Ö“`•[HF].[Šé‹ÆCD]       = [U‘Öæ‰È–Ú].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD] = [U‘Öæ‰È–Ú].[‰È–ÚCD]"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [M_“X•Ü] AS [U‘Öæ“X•Ü]"
	xSql = xSql & "    ON [S_U‘Ö“`•[HF].[Šé‹ÆCD]       = [U‘Öæ“X•Ü].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘Öæ“X•ÜCD] = [U‘Öæ“X•Ü].[“X•ÜCD]"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       [M_•”–å] AS [U‘Öæ•”–å]"
	xSql = xSql & "    ON [S_U‘Ö“`•[HF].[Šé‹ÆCD]       = [U‘Öæ•”–å].[Šé‹ÆCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘Öæ“X•ÜCD] = [U‘Öæ•”–å].[“X•ÜCD]"
	xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘Öæ•”–åCD] = [U‘Öæ•”–å].[•”–åCD]"
	xSql = xSql & " WHERE [S_U‘Ö“`•[HF].[Šé‹ÆCD] = " & aplngLogonKigyoCd
	If xintFurikaeDenpyouBangou > 0 Then
		'“`•[”Ô†w’è‚ ‚è‚Ìê‡ Ë “`•[”Ô†ˆÈŠO‚ÌŒŸõğŒ‚Í—˜—p‚µ‚È‚¢
		xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Ö“`•[”Ô† = " & xintFurikaeDenpyouBangou
        If apstrComType = CON_TENPO Then
            xSql = xSql & " AND (S_U‘Ö“`•[HF.U‘ÖŒ³“X•ÜCD = " & apLogonTenpoCd
            xSql = xSql & " OR S_U‘Ö“`•[HF.U‘Öæ“X•ÜCD = " & apLogonTenpoCd
            xSql = xSql & " )"
        End If
	Else
		'“`•[”Ô†w’è–³‚µ‚Ìê‡ Ë ‚»‚Ì‘¼‚ÌŒŸõğŒ‚ğ—˜—p‚·‚é
		xSql = xSql & "   AND [S_U‘Ö“`•[HF].[U‘Ö“ú] BETWEEN '" & xstrFurikaeDateFrom & "' AND '" & xstrFurikaeDateTo & "'"
		'y”õlz
		If xstrBikou <> "" Then
		    xSql = xSql & " AND [S_U‘Ö“`•[HF].[”õl] LIKE '%" & xstrBikou & "%'"
		End If
		'yU‘ÖŒ³‰È–ÚE“X•ÜE•”–åz
		If xintFurikaeMotoKamokuCd > 0 Then
		    xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘ÖŒ³‰È–ÚCD = " & xintFurikaeMotoKamokuCd
		End If
		If xintFurikaeMotoTenpoCd > 0 Then
		    xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘ÖŒ³“X•ÜCD = " & xintFurikaeMotoTenpoCd
		End If
		If xintFurikaeMotoBumonCd > 0 Then
		    xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘ÖŒ³•”–åCD = " & xintFurikaeMotoBumonCd
		End If
		'yU‘Öæ‰È–ÚE“X•ÜE•”–åz
		If xintFurikaeSakiKamokuCd > 0 Then
		    xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Öæ‰È–ÚCD = " & xintFurikaeSakiKamokuCd
		End If
		If xintFurikaeSakiTenpoCd > 0 Then
		    xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Öæ“X•ÜCD = " & xintFurikaeSakiTenpoCd
		End If
		If xintFurikaeSakiBumonCd > 0 Then
		    xSql = xSql & "   AND S_U‘Ö“`•[HF.U‘Öæ•”–åCD = " & xintFurikaeSakiBumonCd
		End If
		'yHŞƒR[ƒhA–¼Ìz
		If (xstrShokuzaiCd_FromList <> "") Or (xstrShokuzaiCd_To <> "") Or (xstrShokuzaiNm <> "") Then
			xSql = xSql & "   AND EXISTS"
			xSql = xSql & "       (SELECT *"
			xSql = xSql & "          FROM [S_U‘Ö“`•[MF_HŞ]"
			If xstrShokuzaiNm <> "" Then
				xSql = xSql & "          LEFT JOIN"
				xSql = xSql & "               [M_Šé‹ÆHŞ] "
				xSql = xSql & "            ON [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD] = [M_Šé‹ÆHŞ].[Šé‹ÆCD]"
				xSql = xSql & "           AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] = [M_Šé‹ÆHŞ].[Šé‹ÆHŞCD]"
			End If
			xSql = xSql & "         WHERE [S_U‘Ö“`•[HF].[Šé‹ÆCD] = [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆCD]"
			xSql = xSql & "           AND [S_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†] = [S_U‘Ö“`•[MF_HŞ].[U‘Ö“`•[”Ô†]"
			If (xstrShokuzaiCd_FromList <> "") Or (xstrShokuzaiCd_To <> "") Then
				Select Case xintShokuzaiCd_kbn
					Case P_CON_MEISAI_SYOKUZAI_VALUE
						xSql = xSql & "           AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] = '" & xstrShokuzaiCd_FromList &"'"
					Case P_CON_MEISAI_SYOKUZAI_VALUES
						xSql = xSql & "           AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] IN ('" & Replace(xstrShokuzaiCd_FromList, ",", "','") &"')"
					Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
						xSql = xSql & "           AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD] LIKE '" & xstrShokuzaiCd_FromList &"%'"
					Case P_CON_MEISAI_SYOKUZAI_FANGE
						If xstrShokuzaiCd_FromList <> "" then
							xSql = xSql & "           AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]  >= '" & xstrShokuzaiCd_FromList & "'"
						End If
						If xstrShokuzaiCd_To <> "" then
							xSql = xSql & "           AND [S_U‘Ö“`•[MF_HŞ].[Šé‹ÆHŞCD]  <= '" & xstrShokuzaiCd_To & "'"
						End If
				End Select
			End If
			If xstrShokuzaiNm <> "" Then
				xSql = xSql & "           AND [M_Šé‹ÆHŞ].[Šé‹ÆHŞ–¼Ì] LIKE '%" & xstrShokuzaiNm & "%'"
			End If
			xSql = xSql & "       )"
		End If
		'yƒƒjƒ…[ƒR[ƒhA–¼Ìz
		If (xstrMenuCd_FromList <> "") Or (xstrMenuCd_To <> "") Or (xstrMenuNm <> "") Then
			xSql = xSql & "   AND EXISTS"
			xSql = xSql & "       (SELECT *"
			xSql = xSql & "          FROM [S_U‘Ö“`•[MF_ÒÆ­°]"
			If xstrMenuNm <> "" Then
				xSql = xSql & "          LEFT JOIN"
				xSql = xSql & "               [VM_“X•Üg—pÒÆ­°] "
				xSql = xSql & "            ON [S_U‘Ö“`•[HF].[Šé‹ÆCD] = [VM_“X•Üg—pÒÆ­°].[Šé‹ÆCD]"
				xSql = xSql & "           AND [S_U‘Ö“`•[HF].[U‘ÖŒ³“X•ÜCD] = [VM_“X•Üg—pÒÆ­°].[“X•ÜCD]"
				xSql = xSql & "           AND [S_U‘Ö“`•[HF].[U‘Ö“ú] >= [VM_“X•Üg—pÒÆ­°].[ÒÆ­°ŠJn“ú]"
				xSql = xSql & "           AND [S_U‘Ö“`•[HF].[U‘Ö“ú] <= [VM_“X•Üg—pÒÆ­°].[ÒÆ­°I—¹“ú]"
				xSql = xSql & "           AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD] = [VM_“X•Üg—pÒÆ­°].[ÒÆ­°CD]"
			End If
			xSql = xSql & "         WHERE [S_U‘Ö“`•[HF].[Šé‹ÆCD] = [S_U‘Ö“`•[MF_ÒÆ­°].[Šé‹ÆCD]"
			xSql = xSql & "           AND [S_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†] = [S_U‘Ö“`•[MF_ÒÆ­°].[U‘Ö“`•[”Ô†]"
			If (xstrMenuCd_FromList <> "") Or (xstrMenuCd_To <> "") Then
				Select Case xintMenuCd_kbn
					Case P_CON_MEISAI_SYOKUZAI_VALUE
						xSql = xSql & "           AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD] = '" & xstrMenuCd_FromList &"'"
					Case P_CON_MEISAI_SYOKUZAI_VALUES
						xSql = xSql & "           AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD] IN ('" & Replace(xstrMenuCd_FromList, ",", "','") &"')"
					Case P_CON_MEISAI_SYOKUZAI_FRONTMATCH
						xSql = xSql & "           AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD] LIKE '" & xstrMenuCd_FromList &"%'"
					Case P_CON_MEISAI_SYOKUZAI_FANGE
						If xstrMenuCd_FromList <> "" then
							xSql = xSql & "           AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]  >= '" & xstrMenuCd_FromList & "'"
						End If
						If xstrMenuCd_To <> "" then
							xSql = xSql & "           AND [S_U‘Ö“`•[MF_ÒÆ­°].[ÒÆ­°CD]  <= '" & xstrMenuCd_To & "'"
						End If
				End Select
			End If
			If xstrMenuNm <> "" Then
				xSql = xSql & "           AND [VM_“X•Üg—pÒÆ­°].[ÒÆ­°–¼Ì] LIKE '%" & xstrMenuNm & "%'"
			End If
			xSql = xSql & "       )"
		End If

	End If
	
	'INSERTÀs
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, "asMain(jouken_ajax_search.asp)", xstrLogName, apblnConst_DebugMode) 
    If xResultCode <> SQL_SUCCESS Then
		Set xParameterList = Nothing
        xintKensaku = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR) 
        Exit Sub
    End If
	
	''“o˜^ƒf[ƒ^0Œ‚Ì‚Æ‚«uŒŸõƒf[ƒ^–³v
	If xRecCnt = 0 then
	    xintKensaku = P_CON_MEISAI_KENSAKU_NONE
        Exit Sub
	end If
End Sub
%>