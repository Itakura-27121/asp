<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouen_detail_tenpocd_Ajax -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tbf010/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: ouen_detail_tenpocd_Ajax.asp
'*	機能概要		: 応援入力：店舗CDの動的取得用
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  　　　　　　    : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apintKigyoCd		'企業CD
Dim apintTenpoIdx		'店舗Index
Dim apintTenpoCd		'店舗CD

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If
	
	apintFcMode			= CLng(Right(Session("PROCID") ,1))
	'POSTされた値を取得
	apintKigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	apintTenpoIdx		= CLng(Trim(CStr(Request("TenpoIdx"))))
	
	'表示順からの店舗CDの取得
	If cfConnectDatabase Then
		If Not(afGetTenpoCd(apintKigyoCd, apintTenpoIdx, apintTenpoCd)) Then
			apstrMessage = MSG_ERR001
			apstrDetail = "asMainLogic(ouen_detail_tenpocd_Ajax.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
		End If

		Call cfCloseDatabase
		Response.Clear
		Response.Write "<input type=""hidden"" id=""hidOuenSakiTenpoCd"" value=""" & apintTenpoCd & """>"
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic(ouen_detail_tenpocd_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Response.Clear
		Response.Write "<input type=""hidden"" id=""hidOuenSakiTenpoCd"" value=""0"">"
	End If
%>
