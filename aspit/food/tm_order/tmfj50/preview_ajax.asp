<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../prototype_Shiiresaki/const.asp"-->
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼  : preview_ajax.asp
'*  ‹@”\ŠT—v    : ’ •[o—Íˆ—‚Ìajaxˆ—
'*  ”õl        : c‚Ì’ •[‚à‰¡‚Ì’ •[‚à‚±‚Ìƒtƒ@ƒCƒ‹‚Å“¯‚¶‚æ‚¤‚Éˆ—‚·‚é‚ªA
'*              : ÅI“I‚ÉAjaxƒR[ƒ‹ƒoƒbƒN‚©‚çŒÄ‚Î‚ê‚épop_pdf.asp“à‚Åˆ—‚ª•ªŠò‚·‚é
'*  XV—š—ð    : Rev YY.M.D V‹Kì¬ by----
'************************************************************************
	'¡•Ï”éŒ¾
	Dim bHeaderAdded		'SendHTMLHeader“à‚ÅŽg—p‚·‚éƒOƒ[ƒoƒ‹•Ï”E
	Dim apstrPdfType		'"tmf730_2":Žó’ðŒˆê——(c)A"tjr080":”[•i–¾×‘(‰¡)
	Dim apstrPdfName		'PDFƒtƒ@ƒCƒ‹–¼
	Dim apstrMessage		'Œ‹‰ÊƒƒbƒZ[ƒWi³íŽž‚Í‹ó•¶Žšj
	Dim xRequestDataMap
	
	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	'POST‚³‚ê‚½’l‚ðŽæ“¾
	'--------------------------------------------------
	Set xRequestDataMap = New RequestDataMap
	apstrLogName			= xRequestDataMap.GetStr("strLogName")
	apstrPdfType			= xRequestDataMap.GetStr("strPdfType")
	apstrPdfName			= ""
	apstrMessage			= MSG_ERR001
	
	'--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' ƒƒCƒ“ˆ—
	'--------------------------------------------------
	Call asMain_Preview()
	
	'--------------------------------------------------
	' DBÚ‘±‰ðœ
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' •Ô‹pƒf[ƒ^ì¬
	'--------------------------------------------------------
	Call asCreateJSON_Preview()
	
Sub asMain_Preview()
'************************************************************************
'*  ŠÖ”–¼      : Sub asMain_Preview()
'*  ‹@”\ŠT—v    : ƒƒCƒ“ˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ð    : Rev YY.M.D V‹Kì¬ by----
'************************************************************************
	Dim xstrWorkCreateDate			'ƒ[ƒNì¬“úŽž
	Dim xSql
	Dim xWhichRpt
	Dim objSvfAccessor
	
	xstrWorkCreateDate = cfSetDatetime()
	
	'‘€ìŠÄŽ‹—š—ð‚ÉŠJŽn‚ð‹L˜^
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, xstrWorkCreateDate)
	End If
	
	'--------------------------------------------------------
	' ƒ[ƒNì¬
	'--------------------------------------------------------
	Select Case apstrPdfType
	Case P_CON_PDF_TYPE_PREVIEW0
		'[SVM_Žd“üæ”­’_ƒ[ƒJ[•ÊŽó’ðŒˆê——]ì¬
		If Not(afCreateSVMWorkJuchuJokenIchiran(xstrWorkCreateDate)) Then
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
	Case P_CON_PDF_TYPE_PREVIEW1
		'[SVJ_”[•i–¾×‘_’Êí“`•[]ì¬
		If Not(afCreateSVMWorkNouhinMeisaisho(xstrWorkCreateDate)) Then
			apstrMessage = MSG_ERR001
			Exit Sub
		End If
	End Select
	
	'--------------------------------------------------------
	' ƒ[ƒN’Šo‚r‚p‚k\’z
	' y’ˆÓz
	'   ƒ[ƒN’ŠoSQL‚ÍSVF‚É“n‚·‚½‚ßAƒpƒ‰ƒ[ƒ^ƒNƒGƒŠ‚ðŽg‚í‚È‚¢B
	'   ‚Ü‚½ASQL‚ª’·‚·‚¬‚é‚ÆƒGƒ‰[‚Æ‚È‚é‚½‚ß"*"‚ðŠˆ—p‚·‚é‚±‚ÆB
	'--------------------------------------------------------
	Select Case apstrPdfType
	Case P_CON_PDF_TYPE_PREVIEW0
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " *"
		xSql = xSql & " FROM [SVM_Žd“üæ”­’_ƒ[ƒJ[•ÊŽó’ðŒˆê——] WITH(NOLOCK)"
		xSql = xSql & " WHERE [SESSIONID] = '" & Session.SessionID & "'"
		xSql = xSql & " AND [ì¬“úŽž] = '" & xstrWorkCreateDate & "'"
		xSql = xSql & " ORDER BY [•\Ž¦‡]"
	Case P_CON_PDF_TYPE_PREVIEW1
		xSql = ""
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
		xSql = xSql & " AND [ì¬“úŽž] = '" & xstrWorkCreateDate & "'"
		xSql = xSql & " AND [‘I‘ðÌ×¸Þ] = 1"
		xSql = xSql & " ORDER BY"
		xSql = xSql & " [Šé‹ÆCD]"
		xSql = xSql & ",[“`•[”Ô†]"
		xSql = xSql & ",[”[•i“ú]"
		xSql = xSql & ",[s”Ô†]"
	End Select
	
	'--------------------------------------------------------
	' ƒf[ƒ^‘¶Ýƒ`ƒFƒbƒN
	'--------------------------------------------------------
	Select Case cfIsExistData_Param(xSql, Nothing, "asMain_Preview(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Exit Sub
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Sub
	End Select
	
	'--------------------------------------------------------
	' ’ •[o—Íˆ—ŽÀs
	'--------------------------------------------------------
	Set objSvfAccessor = New SvfAccessor
	objSvfAccessor.pLayoutFileName = apstrPdfType & ".xml"
	objSvfAccessor.pSql = xSql
	objSvfAccessor.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	Select Case apstrPdfType
	Case P_CON_PDF_TYPE_PREVIEW0
		'’¼Ú•ÒW‚È‚µ
	Case P_CON_PDF_TYPE_PREVIEW1
		'’¼Ú•ÒW
		objSvfAccessor.AddItemAssign "”z‘—ÊßÀ°Ýo—ÍÌ×¸Þ" , 0
	End Select
	apstrPdfName = objSvfAccessor.Execute()
	xWhichRpt = CInt(Request.QueryString("cboReport"))
	Call csOutputLogDebug("asMain_Preview(preview_ajax.asp)", err.Description & ":apstrPdfName=" & apstrPdfName & ",xWhichRpt=" & xWhichRpt, apblnConst_DebugMode)
	Set objSvfAccessor = Nothing
	
	'‘€ìŠÄŽ‹—š—ð(ŒŸõI—¹)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xstrWorkCreateDate)
	End If
	
	If apstrPdfName = "" Then
		'o—ÍƒGƒ‰[
		apstrMessage = MSG_ERR055
		Call csInsErrRepLog(err.Description,err.number)
		Call csInsErrLog(1,err.Description)
	Else
		'³íI—¹
		apstrMessage = ""
	End If
	
End Sub


Function afCreateSVMWorkJuchuJokenIchiran(ByVal vstrWorkCreateDate)
'************************************************************************
'*  ŠÖ”–¼      : Function afCreateSVMWorkJuchuJokenIchiran
'*  ‹@”\ŠT—v    : [SVM_Žd“üæ”­’_ƒ[ƒJ[•ÊŽó’ðŒˆê——]ì¬
'*  ˆø”        : ByVal vstrWorkCreateDate : ƒ[ƒNì¬“úŽž
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : ƒTƒ“ƒvƒ‹‚È‚Ì‚Å‚×‚½‚×‚½‚ÉŒÅ’è’l
'*  XV—š—ð    : Rev YY.M.D V‹Kì¬ by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkJuchuJokenIchiran = False
	
	Set xParameterList = New ParameterList
	'SQL•¶
	xSql = ""
	xSql = xSql & "INSERT INTO [SVM_Žd“üæ”­’_ƒ[ƒJ[•ÊŽó’ðŒˆê——]"
	xSql = xSql & "([SESSIONID]"
	xSql = xSql & ",[ì¬“úŽž]"
	xSql = xSql & ",[”[•iæŠé‹ÆCD]"
	xSql = xSql & ",[”[•iæ“X•ÜCD]"
	xSql = xSql & ",[”­’æŽd“üæCD]"
	xSql = xSql & ",[ÅIXV“ú]"
	xSql = xSql & ",[Šî€“ú]"
	xSql = xSql & ",[Šé‹Æ–¼Ì]"
	xSql = xSql & ",[“X•Ü–¼Ì]"
	xSql = xSql & ",[•\Ž¦‡]"
	xSql = xSql & ",[”­’æŽd“üæ]"
	xSql = xSql & ",[“ú—j”[•i]"
	xSql = xSql & ",[ŒŽ—j”[•i]"
	xSql = xSql & ",[‰Î—j”[•i]"
	xSql = xSql & ",[…—j”[•i]"
	xSql = xSql & ",[–Ø—j”[•i]"
	xSql = xSql & ",[‹à—j”[•i]"
	xSql = xSql & ",[“y—j”[•i]"
	xSql = xSql & ",[j“úŽó’E”[•i]"
	xSql = xSql & ",[”­’ðŒ]"
	xSql = xSql & ") "
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"
	xSql = xSql & ",? AS [ì¬“úŽž]"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'ì¬“úŽž, varchar(19)
	xSql = xSql & ",12345678 AS [”[•iæŠé‹ÆCD]"
	xSql = xSql & ",1234 AS [”[•iæ“X•ÜCD]"
	xSql = xSql & ",98765432 AS [”­’æŽd“üæCD]"
	xSql = xSql & ",'ÅIXV“úF2014”N04ŒŽ01“ú 12:00' AS [ÅIXV“ú]"
	xSql = xSql & ",'Šî€“úF2013”N12ŒŽ31“ú' AS [Šî€“ú]"
	xSql = xSql & ",'ƒeƒXƒgŠé‹Æ–¼Ì' AS [Šé‹Æ–¼Ì]"
	xSql = xSql & ",'iƒeƒXƒg“X•Ü–¼Ì@ê—pj' AS [“X•Ü–¼Ì]"
	xSql = xSql & ",1 AS [•\Ž¦‡]"
	xSql = xSql & ",'ƒeƒXƒg”­’æŽd“üæ–¼Ì ‰c‹ÆŠ–¼Ì' AS [”­’æŽd“üæ]"
	xSql = xSql & ",'' AS [“ú—j”[•i]"
	xSql = xSql & ",'“–“ú' AS [ŒŽ—j”[•i]"
	xSql = xSql & ",'' AS [‰Î—j”[•i]"
	xSql = xSql & ",'‰Î—j' AS […—j”[•i]"
	xSql = xSql & ",'' AS [–Ø—j”[•i]"
	xSql = xSql & ",'–Ø—j' AS [‹à—j”[•i]"
	xSql = xSql & ",'' AS [“y—j”[•i]"
	xSql = xSql & ",'•s‰Â' AS [j“úŽó’E”[•i]"
	xSql = xSql & ",'ƒeƒXƒg”­’ðŒ' AS [”­’ðŒ]"
	
	'INSERTŽÀs
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkJuchuJokenIchiran(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afCreateSVMWorkJuchuJokenIchiran = True
	
End Function


Function afCreateSVMWorkNouhinMeisaisho(ByVal vstrWorkCreateDate)
'************************************************************************
'*  ŠÖ”–¼      : Function afCreateSVMWorkNouhinMeisaisho
'*  ‹@”\ŠT—v    : [SVJ_”[•i–¾×‘_’Êí“`•[]ì¬
'*  ˆø”        : ByVal vstrWorkCreateDate : ƒ[ƒNì¬“úŽž
'*  –ß‚è’l      : True:³íŽžAFalse:ˆÙíŽž
'*  ”õl        : ƒTƒ“ƒvƒ‹‚È‚Ì‚Å‚×‚½‚×‚½‚ÉŒÅ’è’l
'*  XV—š—ð    : Rev YY.M.D V‹Kì¬ by----
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afCreateSVMWorkNouhinMeisaisho = False
	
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
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	xSql = xSql & ",?"
	Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)			'ì¬“úŽž, varchar(19)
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
	xSql = xSql & ",0"		'‡Œv‹àŠz
	xSql = xSql & ",0"		'“`•[‹àŠz
	xSql = xSql & ",0"		'“X•ÜŽd“ü’P‰¿Ý’è‹æ•ª
	xSql = xSql & ",1"		'‘I‘ðÌ×¸Þ
	xSql = xSql & ",''"		'”[•iæCD
	xSql = xSql & ",''"		'”[•iæ–¼Ì
	xSql = xSql & ",''"		'”[•iæZŠ
	xSql = xSql & ",0"		'“`•[”­s‹æ•ª
	xSql = xSql & ",0"		'XVÌ×¸Þ
	xSql = xSql & ",''"		'“E—v•¶Œ¾
	xSql = xSql & ",0"		'”z‘—ÊßÀ°ÝCD
	xSql = xSql & ",''"		'”z‘—ÊßÀ°Ý–¼Ì
	xSql = xSql & ")"
	
	'INSERTŽÀs
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afCreateSVMWorkNouhinMeisaisho(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afCreateSVMWorkNouhinMeisaisho = True
	
End Function


Sub asCreateJSON_Preview()
'************************************************************************
'*  ŠÖ”–¼      : Sub asCreateJSON_Preview()
'*  ‹@”\ŠT—v    : Œ‹‰ÊJSON•Ô‹pˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        : 
'*  XV—š—ð    : Rev 14.3.5   No.12_012 ‘•ª(Žó”­’) V‹Kì¬ by ‹g‘º
'************************************************************************
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
{
"strMessage" : "<% = apstrMessage %>",
"strPdfName" : "<% = apstrPdfName %>",
"strPdfType" : "<% = apstrPdfType %>"
}
<%
End Sub
%>
