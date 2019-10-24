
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

<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : jouken_ajax_display.asp
'*  ‹@”\ŠT—v    : ŒŸõˆ—‚Ìajaxˆ—
'*  ”õl        : 
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'*              : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOæ“¾ V‹KŠÖ”“±“ü by ––‰i
'************************************************************************
	'¡•Ï”éŒ¾
	Dim apintRcdCount			    'ŒŸõŒ‹‰Ê‘SƒŒƒR[ƒh”	
	Dim apintPageHoukou			    '‰‰ñ(=0)AŸƒy[ƒWˆ—(=1)A‘Oƒy[ƒWˆ—(=2)
	Dim aplngRcdNumber			    'ƒŒƒR[ƒhˆÊ’u
	Dim apintFurikaeDenpyouAllCnt   '‘ÎÛƒŒƒR[ƒh‘SŒ”
	
	Dim xintKensaku                 'ŒŸõŒ‹‰Ê

	'ƒ•\¦ğŒ„
	Dim xintSort				    '-- •\¦‡
	Dim apintMaxCount			    '1ƒy[ƒWÅ‘å•\¦Œ”
	
	Dim objBASP
	Dim xSql
	Dim xParameterList
	Dim xTemp()
	Dim xIdx
	Dim xRecCnt
    Dim xResultCode	
	Dim xstrLogName

	Dim xZaikoShimeShoriChuGatsudo '--İŒÉ’÷ˆ—’†Œ“x

    Dim xFurikaeKingaku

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
	
	apstrStartUpDateTime	= cfRequestToCStr("strStartUpDateTime")
	
	'ƒ•\¦ğŒ„---------------------------------------
	apintMaxCount   = cfRequestToCLng("intMaxCount", 0)
	xintSort		= cfRequestToCLng("Sort", 0)
    apintPageHoukou = cfRequestToCLng("intPageHoukou", 0)
    aplngRcdNumber	= cfRequestToCLng("lngRcdNumber", 0)	
    
    xstrLogName = cfRequestToCStr("strLogName")

	Set objBASP = Nothing
	
	'--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' ƒƒCƒ“ˆ—
	'--------------------------------------------------
	Set xParameterList = New ParameterList

	'--------------------------------------------------
	' İŒÉ’÷ˆ—’†ƒ`ƒFƒbƒN
	'--------------------------------------------------

	If Not cfGetZaikoShimeShoriChuGatsudo(aplngLogonKigyoCd, xZaikoShimeShoriChuGatsudo) Then
		Response.Clear()
		Response.Write(cfIIf(apblnRetryPossible_tg,"timeout", "err"))
		Response.End
	End If
	If xZaikoShimeShoriChuGatsudo <> "" Then
		Response.Clear()
	    Response.Write(xZaikoShimeShoriChuGatsudo)
	    Response.End		
	End If
	
    '----------------------------------------------
	'@ƒ[ƒNƒe[ƒuƒ‹‚Ìƒf[ƒ^æ“¾
	'----------------------------------------------
	xSql = ""	
	xSql = xSql & "SELECT "
                                                          '[Index]
    xSql = xSql & " [WTS_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†]"          '0
    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘Ö“ú]"               '1

    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘ÖŒ³‰È–Ú–¼Ì]"       '2
    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘ÖŒ³“X•Ü–¼Ì]"       '3
    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘ÖŒ³•”–å–¼Ì]"       '4

    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘Öæ‰È–Ú–¼Ì]"       '5
    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘Öæ“X•Ü–¼Ì]"       '6
    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘Öæ•”–å–¼Ì]"       '7

    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[U‘Ö‹àŠz]"	          '8
    xSql = xSql & " ,[WTS_U‘Ö“`•[HF].[”õl]"                 '9
    
    xSql = xSql & " FROM [WTS_U‘Ö“`•[HF]"

	xSql = xSql & " WHERE [SESSIONID] = "  & apstrSessionID	'-- SESSIONID
	'xSql = xSql & " AND [ì¬“ú] = '" & apstrStartUpDateTime & "'"'-- ì¬“ú
	
	'################################################################################
	'@uRev 13.11.19 V‹Kì¬ by ¬”öv ‚ÌC³ by minenaga
	'@WTS_U‘Ö“`•[HF‚Ìì¬“ú‚ÍuŒŸõÀsƒ{ƒ^ƒ“v‰Ÿ‰º‚Ì“ú‚ªŠi”[‚³‚ê‚éB
	'@‚µ‚©‚µAu–ß‚éƒ{ƒ^ƒ“v‰Ÿ‰º‚É‰æ–Ê‚ÌƒŠƒ[ƒh‚ª‚©‚©‚èAŒ»İ“ú‚ªXV‚³‚ê‚é‚Ì‚Å
	'@WTS_U‘Ö“`•[HF‚Ìì¬“ú‚ÆŒ»İ“ú‚ªƒYƒŒ‚Äæ“¾‚Å‚«‚È‚¢ƒoƒO‚ª‚ ‚é‚½‚ß
	'@ì¬“ú‚ÉŠÖ‚µ‚Ä‚ÍMAX(ì¬“ú)‚ğğŒ‚ÉC³‚·‚éB
	'@SESSIONID‚ÆMAX(ì¬“ú)‚ğ—˜—p‚·‚ê‚Î“¯‚¶ƒf[ƒ^‚ªæ‚ê‚é‚Í‚¸B by minenaga 
	'################################################################################
	xSql = xSql & " AND [ì¬“ú] = "
	xSql = xSql & " ("
	xSql = xSql & " SELECT MAX(ì¬“ú) FROM WTS_U‘Ö“`•[HF WHERE [SESSIONID] = "  & apstrSessionID	'-- SESSIONID
	xSql = xSql & " )"
	
	'y•\¦‡z
    Select Case xintSort
        Case 1 'U‘Ö“úA“`•[”Ô†AU‘Öæ‰È–Ú
            xSql = xSql & " ORDER BY [WTS_U‘Ö“`•[HF].[U‘Ö“ú], [WTS_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†], [WTS_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD]"
        Case 2 '“`•[”Ô†AU‘Ö“úAU‘Öæ‰È–Ú
            xSql = xSql & " ORDER BY [WTS_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†], [WTS_U‘Ö“`•[HF].[U‘Ö“ú], [WTS_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD]"
        Case 3 'U‘Öæ‰È–ÚAU‘Ö“úA“`•[”Ô†
            xSql = xSql & " ORDER BY [WTS_U‘Ö“`•[HF].[U‘Öæ‰È–ÚCD], [WTS_U‘Ö“`•[HF].[U‘Ö“ú], [WTS_U‘Ö“`•[HF].[U‘Ö“`•[”Ô†]"
    End Select
	
	'SQLÀs		 

    xResultCode = cfSelectPageData_CPT(xSql,xParameterList,apintPageHoukou, apintMaxCount,aplngRcdNumber, apintJoukenKensakuListCnt, apstrJoukenKensakuList,"(jouken_ajax_display.asp)", xstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
        xintKensaku = P_CON_MEISAI_KENSAKU_SUCCESS
    Case SQL_DATA_NONE
	    xintKensaku = P_CON_MEISAI_KENSAKU_NONE
    Case SQL_DATA_DEL
    Case Else
        'SQL_NG
        xintKensaku = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, P_CON_MEISAI_KENSAKU_ERROR)
    End Select

    Set xParameterList = New ParameterList
	
	'DBÚ‘±‰ğœ
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' •Ô‹pƒf[ƒ^ì¬
	'--------------------------------------------------------
	Response.Clear()
	Select Case xintKensaku
	Case P_CON_MEISAI_KENSAKU_ERROR		        'ƒGƒ‰[”­¶
		Response.Write("err")
		Response.End
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE	'ƒ^ƒCƒ€ƒAƒEƒg
		Response.Write("timeout")
		Response.End
	Case P_CON_MEISAI_KENSAKU_NONE		        'ŒŸõŒ‹‰Ê–³‚µ
		Response.Write("data_none")
		Response.End
	Case P_CON_MEISAI_KENSAKU_SUCCESS	        'ŒŸõ¬Œ÷
	    Call asCreateHtml_Jouken_Search_Header()
		Call asCreateHtml_Jouken_Search()
	End Select
	
	
Sub asCreateHtml_Jouken_Search()
'ŒŸõˆ—Œ‹‰ÊHTML‚ğì¬
Response.ContentType = "text/html"
Response.Charset = "Shift_JIS"
%>


<table width="100%" class="tbl_radius tbl_shadow tbl_border">
		<tr>
			<td class="cell_header cell_center" width="3%" nowrap>
				“`•[”Ô†
			</td>
			<td class="cell_header cell_center" width="3%" nowrap>
				U‘Ö“ú
			</td>
			<td class="cell_header cell_center" width="10%" nowrap>
				U‘ÖŒ³‰È–Ú
			</td>
			<td class="cell_header cell_center" width="13%" nowrap>
				U‘ÖŒ³“X•Ü
			</td>
			<td class="cell_header cell_center" width="13%" nowrap>
				U‘ÖŒ³•”–å
			</td>
			<td class="cell_header cell_center" width="10%" nowrap>
				U‘Öæ‰È–Ú
			</td>
			<td class="cell_header cell_center" width="13%" nowrap>
				U‘Öæ“X•Ü
			</td>
			<td class="cell_header cell_center" width="10%" nowrap>
				U‘Öæ•”–å
			</td>
			<td class="cell_header cell_center" width="5%" nowrap>
				U‘Ö‹àŠz
			</td>
			<td class="cell_header cell_center" width="15%" nowrap>
				”õl
			</td>
		</tr>
		<%For xIdx = 0 To UBound(apstrJoukenKensakuList, 2)%>
		<tr>
		    <%'y“`•[”Ô†z %>
			<td class="cell_field cell_right">
			    <span name="linkFurikaeDenpyouMeisai" id="linkFurikaeDenpyouMeisai" class="forLinkText" value="<% = apstrJoukenKensakuList(0,xIdx) %>" ><% = apstrJoukenKensakuList(0,xIdx) %></span>
			</td>
			<%'yU‘Ö“úz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(1,xIdx) %>
			</td>
			<%'yU‘ÖŒ³‰È–Úz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(2,xIdx) %>
			</td>
			<%'yU‘ÖŒ³“X•Üz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(3,xIdx) %>
			</td>
			<%'yU‘ÖŒ³•”–åz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(4,xIdx) %><% if ISNULL(apstrJoukenKensakuList(4,xIdx)) then Response.Write("–¢İ’è") %>
			</td>
			<%'yU‘Öæ‰È–Úz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(5,xIdx) %>
			</td>
			<%'yU‘Öæ“X•Üz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(6,xIdx) %>
			</td>
			<%'yU‘Öæ•”–åz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(7,xIdx) %><% if ISNULL(apstrJoukenKensakuList(7,xIdx)) then Response.Write("–¢İ’è") %>
			</td>
			<%'yU‘Ö‹àŠzz %>
			<td class="cell_field cell_right">
			    <%
			        xFurikaeKingaku = CLng(apstrJoukenKensakuList(8,xIdx))
			        If xFurikaeKingaku = 0 Then
						xFurikaeKingaku = "0"
					Else
					    If (xFurikaeKingaku - Fix(xFurikaeKingaku)) = 0 Then
						    xFurikaeKingaku = cfFormatCommaNumber((Fix(CCur(xFurikaeKingaku))),0)
					    Else
						    xFurikaeKingaku = cfFormatCommaNumber((Fix(CCur(xFurikaeKingaku))),0) & "." & Mid((xFurikaeKingaku - Fix(xFurikaeKingaku)), 3)
						End If
					End If
			      %>
			    <% = xFurikaeKingaku %>
			</td>
			<%'y”õlz %>
			<td class="cell_field">
			    <% = apstrJoukenKensakuList(9,xIdx) %>
			</td>
		</tr>
		<% Next %>
    </table>
<%
End Sub
%>

<%
Sub asCreateHtml_Jouken_Search_Header()
'************************************************************************
'*  ŠÖ”–¼      : Sub asCreateHtml_Meisai_Search_Header()
'*  ‹@”\ŠT—v    : –¾×ƒwƒbƒ_•”
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ğ	: Rev 13.11.19 V‹Kì¬ by ¬”ö
'************************************************************************
	Dim xIdx
	Dim xPage				'Œ»İƒy[ƒW
	Dim xPageMax			'‘ƒy[ƒW”
	Dim xVisibleBtnPrev		'‘Oƒy[ƒWƒ{ƒ^ƒ“•\¦ƒXƒ^ƒCƒ‹
	Dim xVisibleBtnNext		'Ÿƒy[ƒWƒ{ƒ^ƒ“•\¦ƒXƒ^ƒCƒ‹
	Dim xMaxCount           'ƒf[ƒ^•\¦Œ”

    xMaxCount = apintMaxCount
	'--- Œ»İƒy[ƒW
	xPage = aplngRcdNumber/apintMaxCount + 1
	'--- ‘ƒy[ƒW”
	xPageMax = (clng(apintJoukenKensakuListCnt) + clng(apintMaxCount) - 1) \ clng(apintMaxCount)
	'xPageMax = 5
	If xPage > 1 Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If xPage < xPageMax Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If

%>
	<div id="divPageButtons">

		<table style="width:100%;">
		<tr>
			<td class="cell_center">
				<table>
				<tr>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV2 %>" id="imgPagePrev2" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="æ“ªƒy[ƒW‚É–ß‚é"
							onclick="asPageMove(this);" />
					</td >
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_PREV %>" id="imgPagePrev" class="img_button" style="visibility:<% = xVisibleBtnPrev %>;" alt="‘Oƒy[ƒW‚É–ß‚é"
							onclick="asPageMove(this);" />
					</td>
					<td class="cell_center" nowrap>
						<select id="selPage" class="selNum3" onchange="asPageMove(this);">
						<%
						For xIdx = 1 To xPageMax
						%>	
							<option value="<% = xIdx %>" <% = cfCompareToSelected(xIdx, xPage) %>><% = xIdx %></option>
						<%
						Next
						%>
						</select>
						/ <%=xPageMax%>ƒy[ƒW&nbsp;&nbsp;i<%=apintJoukenKensakuListCnt%>Œj
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT %>" id="imgPageNext" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="Ÿƒy[ƒW‚Éi‚Ş"
							onclick="asPageMove(this);" />
					</td>
					<td class="cell_center" width="10%">
						<img src="<% = G_CON_IMG_BTN_PAGE_NEXT2 %>" id="imgPageNext2" class="img_button" style="visibility:<% = xVisibleBtnNext %>;" alt="ÅIƒy[ƒW‚Éi‚Ş"
							onclick="asPageMove(this);" />
					</td>
					<td width="140px" class="cell_right">
			            •\¦Œ”
			            <select id="selMeisai_MaxCount" class="selNum3" onchange="onChange_MaxCount(this.value);">
			            <% For xIdx = 0 To UBound(aparrMaxCount) %>
				            <option value="<% = aparrMaxCount(xIdx) %>" <% = cfCompareToSelected(apintMaxCount, aparrMaxCount(xIdx)) %>><% = aparrMaxCount(xIdx) %></option>
			            <% Next %>
			            </select>
			            Œ
		            </td>		
				</tr>
				</table>
			</td>

		</tr>
		</table>

		<%'ƒy[ƒW‘JˆÚ—phidden€–Ú %>
		<input type="hidden" id="hidPageMax"			value="<%= xPageMax %>">
		<input type="hidden" id="hidHanseihinAllCnt"	value="<%= apintJoukenKensakuListCnt %>">
		<input type="hidden" id="hidMaxCount"      value="<% = apintMaxCount %>" />
	    <input type="hidden" id="hidRcdNumber"     value="<% = aplngRcdNumber %>" />


	</div>
<%
End Sub
%>
