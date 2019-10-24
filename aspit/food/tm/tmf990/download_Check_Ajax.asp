<%@ Language=VBScript %>
<% Option Explicit %>
<!-- download_Check_Ajax.asp -->
<%
Response.Charset = "Shift_JIS"
SESSION("PROCID") = Request("strSessionProcID")
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"--
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf990/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmf990/const.asp"-->
<%
'************************************************************************
'*  ファイル名		: download_Check_Ajax.asp
'*  機能概要		: ダウンロードの処理状況を読み込む
'*  備考			: 
'*  更新履歴        : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xStatus
Dim xParameterList
Dim xResultCode

	'パラメータ取得
	apstrSessionId		= Trim(CStr(Request("strSessionID")))
	apstrCreateDate		= Trim(CStr(Request("strCreateDate")))
    apstrFileName       = Trim(CStr(Request("strFileNm"))) & ".cab"
    apstrPathName       = Trim(CStr(Request("strPathNm")))

	'DB接続
	If Not (cfConnectDatabase) Then
		xStatus = 999
		'HTML作成
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"			
	End If	
	
    Set xParameterList = New ParameterList	
    	
	'処理率情報取得
	xStr = ""
	xStr = xStr & "SELECT"
	xStr = xStr & " 処理ﾌﾗｸﾞ"
	xStr = xStr & " FROM WM_CSVﾀﾞｳﾝﾛｰﾄﾞ"
	xStr = xStr & " WHERE SESSIONID = ?"
	xStr = xStr & " AND 作成日時 = ?"
	
	Call xParameterList.AddVarchar(apstrSessionId,20)       'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)       '作成日時

	xResultCode = cfSelectArrayData_CPT(xStr, xParameterList, xTempCnt, xTempTbl, "download_Check_Ajax.asp", SESSION("PROCID"), apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		xStatus = CLng(xTempTbl(0, 0))
    Case SQL_NG
		xStatus = 999
	Case SQL_DATA_NONE
		xStatus = 999
	End Select

	Set xParameterList = Nothing	

	'DB接続解除
	Call cfCloseDatabase	
			
	'HTML作成
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="download_Check_Status" value="<% = xStatus %>">

<% If xStatus = 1 Then %>
<a href="/tempcab/<% = apstrPathName %>/<% = apstrFileName %>">
<%= apstrFileName %>
</a>
<% End If %>

<%



 %>
