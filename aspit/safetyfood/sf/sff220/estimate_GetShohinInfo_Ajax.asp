<%@ Language=VBScript %>
<% Option Explicit %>
<!-- estimate_GetShohinInfo_Ajax.asp -->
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
'*	ファイル名		: estimate_GetShohinInfo_Ajax.asp
'*	機能概要		: 見積入力：商品情報取得Ajax処理のasp
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim apShohinInfoDataTbl()
Dim apShohinInfoDataCnt

	If afMain_estimate_GetShohinInfo_Ajax() Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Response.Write "<input type=""hidden"" id=""estimate_GetShohinInfo_Ajax_Result"" value=""true"" />"
		Response.Write "<input type=""hidden"" id=""estimate_GetShohinInfo_Ajax_Valid"" value=""" & cfIIf(apShohinInfoDataCnt = 0, "false", "true") & """ />"
	Else
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
		
		Response.Write "<input type=""hidden"" id=""estimate_GetShohinInfo_Ajax_Result"" value=""false"" />"
	End If

Function afMain_estimate_GetShohinInfo_Ajax()
'************************************************************************
'*	関数名			: Function afMain_estimate_GetShohinInfo_Ajax
'*	機能概要		: データ取得メイン処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.10.26 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Dim xstrShiiresakiCd		'仕入先CD
Dim xstrKaikeiTani			'会計単位
Dim xstrKKShohinCd			'KK商品コード
Dim xstrKijunDate
	
	afMain_estimate_GetShohinInfo_Ajax = False
	
	'POSTされた値を取得
	xstrShiiresakiCd		 = Trim(CStr(Request("strShiiresakiCd")))
	xstrKaikeiTani			 = Trim(CStr(Request("strKaikeiTani")))
	xstrKKShohinCd			 = Trim(CStr(Request("strKKShohinCd")))
	xstrKijunDate			 = Trim(CStr(Request("strKijunDate")))
	
	If xstrKKShohinCd = "" Then
		apShohinInfoDataCnt = 0
	Else
		If Not(cfConnectDatabaseSecond) Then
			apstrMessage = MSG_ERR001
			'エラーログ
			apstrDetail = "afMain_estimate_GetShohinInfo_Ajax(estimate_GetShohinInfo_Ajax.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		End If
		
		'データ取得処理
		If Not(afGetShohinInfoData(xstrShiiresakiCd, xstrKaikeiTani, xstrKKShohinCd, xstrKijunDate, apShohinInfoDataTbl, apShohinInfoDataCnt)) Then
			Call cfCloseDatabase
			Exit Function
		End If
		
		Call cfCloseDatabase
		
	End If
	
	afMain_estimate_GetShohinInfo_Ajax = True
	
End Function
%>
