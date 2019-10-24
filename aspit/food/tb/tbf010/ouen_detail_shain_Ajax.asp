<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouen_detail_shain_Ajax -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->     	                    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../tbf010/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: ouen_detail_shain_Ajax.asp
'*	機能概要		: 応援入力：応援設定画面の従業員プルダウンの<option>
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  　　　　　　    : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim aplngKigyoCd		'企業CD
Dim apstrNengappi		'年月日
Dim apintTenpoCd		'店舗CD
Dim apintShowShainKbn	'表示従業員(0:社員,1:PA,9:全て)
Dim aplngShainCd		'社員CD
Dim apShainListCnt		'社員リストデータ数
Dim apShainListTbl()	'社員リストデータ

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If
	
	apintFcMode			= CLng(Right(Session("PROCID") ,1))
	'POSTされた値を取得
	aplngKigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	apstrNengappi		= Trim(CStr(Request("Nengappi")))
	apintTenpoCd		= CLng(Trim(CStr(Request("TenpoCd"))))
	apintShowShainKbn	= CLng(Trim(CStr(Request("ShowShainKbn"))))
	aplngShainCd		= CLng(Trim(CStr(Request("ShainCd"))))
	
	'社員リストデータ取得
	If cfConnectDatabase Then
		If Not(afGetShainList(aplngKigyoCd, apstrNengappi, apintTenpoCd, apintShowShainKbn, apShainListCnt, apShainListTbl)) Then
			apstrMessage = MSG_ERR001
			apstrDetail = "asMainLogic(ouen_detail_shain_Ajax.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
		End If
		Call cfCloseDatabase
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic(ouen_detail_shain_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
	End If
	
	'<select>内の<option>を作成
	If apShainListCnt > 0 Then
		Call csMakeTblList(apShainListTbl, apShainListCnt, 0, 1, aplngShainCd)
	Else
		Response.Write "<option value=0></option>"
	End If
%>
