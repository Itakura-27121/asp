<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->         
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->

<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../tgf480/const.asp"-->
<%
'************************************************************************
'*  ƒ‚ƒWƒ…[ƒ‹–¼    :TenpoBumonInit_ajax.asp
'*  ‹@”\ŠT—v        : •\Ž¦‘ÎÛ“X•Ü•”–å‚Ì‰Šú‘I‘ðˆ—‚ðs‚¤yÝŒÉÆ‰ï‹@”\ê—pz
'*  ”õl            : 
'*  XV—š—ð        : Rev 15.2.19 V‹Kì¬ by––‰i
'*                  : Rev 15.9.3  No.15_050 ƒGƒ‰[ŒŸ’mA‘€ìƒƒOŽæ“¾ V‹KŠÖ”“±“ü by ––‰i
'*                  : Rev 16.3.7  G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF‚Ì“o˜^‚Å“X•ÜIndex‚ð“o˜^‚µ‚Ä‚¢‚½•s‹ï‡‚ðC³ by ––‰i
'************************************************************************
	'¡•Ï”éŒ¾
	'EˆøŒpƒpƒ‰ƒ[ƒ^
	Dim xstrSelectId		'ƒZƒŒƒNƒgƒ{ƒbƒNƒX‚ÌID
	Dim xlngSelKigyoCd		'‘I‘ðŠé‹ÆCD(‘I‘ð–³‚µŽž0)
	Dim xintSelTenpoCd		'‘I‘ð“X•ÜCD
	Dim xintSelBumonCd		'‘I‘ð•”–åCD


	Dim xblnDebugMode		'ƒfƒoƒbƒOƒ‚[ƒhƒtƒ‰ƒO
	'E‚»‚Ì‘¼
	Dim objBASP
	Dim xDataListCnt
	Dim xDataListTbl()
	Dim xResult
	Dim xSql
	Dim xParameterList
	Dim xIdx
    Dim xResultCode
    	
	Call asMain()
	
Sub asMain()
	
	'--------------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
		Call csOutputLogTxt(err.number, "cfValidateSessionConnection(TenpoSearch_ajax.asp):" & err.Description, "Error", "selectbox_param")
		Response.End()
		Exit Sub
	End If

	'DBÚ‘±
	If Not(cfConnectDatabase) Then
		Response.End()
	End If	
	
	'--------------------------------------------------------
	' ˆøŒp’lŽæ“¾
	'--------------------------------------------------------
	xlngSelKigyoCd		= cfRequestToCLng("lngSelKigyoCd", aplngLogonKigyoCd)
	xintSelTenpoCd		= cfGetTenpoCd_Param(CLng(Right(SESSION("PROCID"),1)), aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", xlngSelKigyoCd, cfRequestToCInt("intSelTenpoCd", 0), apblnConst_DebugMode)
	xintSelBumonCd		= cfRequestToCInt("intSelBumonCd", 0)

	
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[Šé‹ÆCD] "
	xSql = xSql & ",RIGHT('0000' + LTRIM([•\Ž¦‘ÎÛ“X•ÜCD]), 4) "
	xSql = xSql & ",RIGHT('0000' + LTRIM([•\Ž¦‘ÎÛ•”–åCD]), 4) "
	xSql = xSql & ",[“X•Ü–¼Ì] "
	xSql = xSql & ",CASE WHEN [•\Ž¦‘ÎÛ•”–åCD] = 0 THEN '–¢Ý’è' "
	xSql = xSql & " ELSE [•”–å–¼Ì] END AS •”–å–¼Ì "
	xSql = xSql & " FROM [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF] "
	xSql = xSql & " LEFT JOIN [M_“X•Ü]"
	xSql = xSql & "  ON [M_“X•Ü].[Šé‹ÆCD] = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[Šî€Šé‹ÆCD] "
	xSql = xSql & " AND [M_“X•Ü].[“X•ÜCD] = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[•\Ž¦‘ÎÛ“X•ÜCD] "
	xSql = xSql & " LEFT JOIN [M_•”–å]"
	xSql = xSql & "  ON [M_•”–å].[Šé‹ÆCD] = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[Šî€Šé‹ÆCD] "
	xSql = xSql & " AND [M_•”–å].[“X•ÜCD] = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[•\Ž¦‘ÎÛ“X•ÜCD] "
	xSql = xSql & " AND [M_•”–å].[•”–åCD] = [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[•\Ž¦‘ÎÛ•”–åCD] "
	xSql = xSql & " WHERE [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[Šé‹ÆCD] = ? "
	xSql = xSql & "   AND [G_ÝŒÉÆ‰ï‘ÎÛ“X•Ü•”–åF].[Õ°»ÞID] = ? "
	xSql = xSql & "	  AND Šî€Šé‹ÆCD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)			'Šé‹ÆCD, numeric(8,0)
	Call xParameterList.AddVarchar(apstrLogonUserId, 8)				'Õ°»ÞID, varchar(8)	
	Call xParameterList.AddNumeric(xlngSelKigyoCd, 8, 0)			'‘I‘ðŠé‹ÆCD, numeric(8,0)
	If xintSelTenpoCd = 0 Then
		xSql = xSql & "	  AND Šî€“X•ÜCD = 0 "
		xSql = xSql & "	  AND Šî€•”–åCD = 0 "
	Else
		xSql = xSql & "	  AND Šî€“X•ÜCD = ? "
		xSql = xSql & "	  AND Šî€•”–åCD = ? "
		Call xParameterList.AddNumeric(xintSelTenpoCd, 4, 0)			'‘I‘ð“X•ÜCD, numeric(4,0)
		Call xParameterList.AddNumeric(xintSelBumonCd, 4, 0)			'‘I‘ð•”–åCD, numeric(4,0)
	End If

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xDataListCnt, xDataListTbl, "asMain(TenpoBumonInit_ajax.asp)", apstrLogName, xblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        xResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
		Set xParameterList = Nothing
        Response.Clear()
        Response.Write(xResultCode)
		Response.End()
    End Select
	
	Set xParameterList = Nothing	
	
	'DBÚ‘±‰ðœ
	Call cfCloseDatabase
	
	'--------------------------------------------------------
	' HTMLì¬
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	For xIdx = 0 To xDataListCnt - 1
%>
	<option value="<% cwStr(xDataListTbl(1,xIdx) & xDataListTbl(2,xIdx)) %>"><% cwStr(xDataListTbl(3,xIdx) & "i" & xDataListTbl(4,xIdx) & "j") %></option>
<%
	Next

End Sub
%>