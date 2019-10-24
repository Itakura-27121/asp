<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_GetTokuisakiName_Ajax.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../sff220/default_Common.asp"-->
<!--#INCLUDE FILE="../sff220/default_Control.asp"-->

<%
'************************************************************************
'*	ファイル名		: estimate_GetTokuisakiName_Ajax.asp
'*	機能概要		: 見積入力：得意先名取得Ajax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim apName
Dim apDispName

	If afMain_estimate_GetTokuisakiName_Ajax() Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Response.Write apName
		Response.Write "<input type=""hidden"" id=""estimate_GetTokuisakiName_Ajax_Result"" value=""true"" />"
		Response.Write "<input type=""hidden"" id=""estimate_GetTokuisakiName_Ajax_Valid"" value=""" & cfIIf(apstrMessage = MSG_INF007, "false", "true") & """ />"
		Response.Write "<input type=""hidden"" id=""estimate_GetTokuisakiName_Ajax_DispName"" value=""" & apDispName & """ />"
	Else
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Response.Write "<input type=""hidden"" id=""estimate_GetTokuisakiName_Ajax_Result"" value=""false"" />"
	End If

Function afMain_estimate_GetTokuisakiName_Ajax()
'************************************************************************
'*	関数名			: Function afMain_estimate_GetTokuisakiName_Ajax
'*	機能概要		: データ取得メイン処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xstrShiiresakiCd
Dim xstrTokuisakiCd
Dim xstrKaikeiTani
Dim xstrKijunDate
	
	afMain_estimate_GetTokuisakiName_Ajax = False
	
	apName = ""
	
	If cfNullToDefault(Trim(CStr(Request("strTokuisakiCd"))), "") <> "" Then
		If Not(cfConnectDatabaseSecond) Then
			apstrMessage = MSG_ERR001
			'エラーログ
			apstrDetail = "afMain_estimate_GetTokuisakiName_Ajax(estimate_GetTokuisakiName_Ajax.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		End If
		xstrShiiresakiCd = Trim(CStr(Request("strShiiresakiCd")))
		xstrTokuisakiCd	 = Trim(CStr(Request("strTokuisakiCd")))
		xstrKaikeiTani	 = Trim(CStr(Request("strKaikeiTani")))
		xstrKijunDate	 = Trim(CStr(Request("strKijunDate")))
		'データ取得処理
		If Not(afGetTokuisakiName(xstrShiiresakiCd, xstrTokuisakiCd, xstrKaikeiTani, xstrKijunDate, apName)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		If apstrMessage <> MSG_INF007 Then
			If Not(afGetMitsumorisakiDispName(xstrShiiresakiCd, 1, xstrTokuisakiCd, apDispName)) Then
				Call cfCloseDatabase
				Exit Function
			End If
		End If
		
		Call cfCloseDatabase
		
	End If
	
	afMain_estimate_GetTokuisakiName_Ajax = True
	
End Function
%>
