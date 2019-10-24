<%@ Language=VBScript %>
<% Option Explicit %>
<!-- report_ExcludeSetting_Ajax.asp -->
<%
Response.Charset = "Shift_JIS"
SESSION("PROCID") = Request("strSessionProcID")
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
<!--#INCLUDE FILE="../tsf260/default_Common.asp"-->
<!--#INCLUDE FILE="../tsf260/default_Control.asp"-->
<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼		: download_Check_Ajax.asp
'*  ‹@”\ŠT—v		: ƒ_ƒEƒ“ƒ[ƒh‚Ìˆ—ó‹µ‚ð“Ç‚Ýž‚Þ
'*  ”õl			: 
'*  XV—š—ð		: Rev 13.4.24  No.12_040 L“‡‰w•Ù“– V‹Kì¬ by ‹g‘º
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xStatus
Dim xPath
Dim xFileName
	
	'ƒpƒ‰ƒ[ƒ^Žæ“¾
	apstrSessionId		 = Trim(CStr(Request("strSessionID")))
	apstrCreateDate		 = Trim(CStr(Request("strCreateDate")))
	
	'ˆ——¦î•ñŽæ“¾
	xStr = ""
	xStr = xStr & "SELECT"
	xStr = xStr & " ˆ——¦"
	xStr = xStr & ",Ì§²Ù–¼"
	xStr = xStr & ",•Û‘¶æÊß½"
	xStr = xStr & " FROM WT_ˆ—ó‹µ2"
	xStr = xStr & " WHERE SESSIONID = '" & apstrSessionId & "'"
	xStr = xStr & " AND ì¬“úŽž = '" & apstrCreateDate & "'"
	Call asOutputDebugModeSqlLogTxt("asMain(download_Check_Ajax.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, True)
	Case SQL_NG
		apstrDetail = "asMain(download_Check_Ajax.asp):" & err.Description & "ySQLz" & xStr
		Call asErrorLogTxt(apstrDetail)
		xStatus = 999
	Case SQL_DATA_NONE
		apstrDetail = "asMain(download_Check_Ajax.asp):ˆ—ó‹µƒ[ƒN‚ªíœ‚³‚ê‚½ySQLz" & xStr
		Call asErrorLogTxt(apstrDetail)
		xStatus = 999
	Case Else
		'SQL_SUCCESS
		xStatus = CInt(xTempTbl(0, 0))
		If xStatus = 100 Then
			xFileName = Trim(CStr(xTempTbl(1, 0)))
			xPath = Trim(CStr(xTempTbl(2, 0)))
			xPath = Mid(xPath, InstrRev(xPath, "\") + 1)
		End If
	End Select
	
	'HTMLì¬
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="download_Check_Status" value="<% = xTempTbl(0, 0) %>">
<% If xStatus = 100 Then %>
<a href="/tempcab/<% = xPath %>/<% = xFileName %>">
<%= Trim(CStr(xTempTbl(1, 0)))%>
</a>
<% End If %>
