<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouen_detail_kintaikihon_Ajax -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../tbf010/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: ouen_detail_kintaikihon_Ajax.asp
'*	機能概要		: 応援入力：勤怠基本情報の動的取得用
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*                  : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*  　　　　　　    : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apintKigyoCd		'企業CD
Dim apintTenpoCd		'店舗CD
Dim apKintaiKihonCnt	'勤怠基本データ数
Dim apKintaiKihonTbl()	'勤怠基本データ

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If
	
	apintFcMode			= CLng(Right(Session("PROCID") ,1))
	'POSTされた値を取得
	apintKigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	apintTenpoCd		= CLng(Trim(CStr(Request("TenpoCd"))))
	
	'勤怠基本データ取得
	If cfConnectDatabase Then
		If Not(afGetKintaiKihon(apintKigyoCd, apintTenpoCd, apKintaiKihonCnt, apKintaiKihonTbl)) Then
			apstrMessage = MSG_ERR001
			apstrDetail = "asMainLogic(ouen_detail_Ajax.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
		End If
		Call cfCloseDatabase
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic(ouen_detail_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
	End If
	
	'<select>内の<option>を作成
	If apKintaiKihonCnt > 0 Then
		Response.Write "<input type=""hidden"" id=""hidRoundTimeF"" value=""" & apKintaiKihonTbl(4, 0) & """>"
		Response.Write "<input type=""hidden"" id=""hidRoundTimeT"" value=""" & apKintaiKihonTbl(7, 0) & """>"
	Else
		Response.Write "<input type=""hidden"" id=""hidRoundTimeF"" value=""1"">"
		Response.Write "<input type=""hidden"" id=""hidRoundTimeT"" value=""1"">"
	End If
%>
