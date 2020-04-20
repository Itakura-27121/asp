<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ouen_detail_saki_tenpo_Ajax -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->     	                    <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../tbf010/common_vbs.asp"-->
<!--#INCLUDE FILE="../tbf010/ouen_Control.asp"-->
<%
'************************************************************************
'*	ファイル名		: ouen_detail_saki_tenpo_Ajax.asp
'*	機能概要		: 応援入力：応援設定画面の応援先店舗プルダウンの<option>
'*	備考			:
'*  更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*  　　　　　　    : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*	            	: Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.08 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*  		        : Rev 15.11.10 №15_053 勤怠強制更新対応 by 佐藤
'*                  : Rev 20.3.19  No.113  店舗ログオン時応援先店舗に紐付く部署が表示されるようにする改修 by 力久
'************************************************************************
Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim aplngKigyoCd		'企業CD
Dim apstrNengappi		'年月日
Dim aplngShainCd		'社員CD
Dim aplngSakiTenpoCd	'応援先店舗CD
Dim apTenpoListCnt		'応援先店舗リストデータ数
Dim apTenpoListTbl()	'応援先店舗リストデータ

	'セッションチェック
	If Not cfValidateSessionConnection() Then
	  Response.End
	End If
	
	apintFcMode			= CLng(Right(Session("PROCID") ,1))
	'POSTされた値を取得
	aplngKigyoCd		= CLng(Trim(CStr(Request("KigyoCd"))))
	apstrNengappi		= Trim(CStr(Request("Nengappi")))
	aplngShainCd		= CLng(Trim(CStr(Request("ShainCd"))))
	aplngSakiTenpoCd	= CLng(Trim(CStr(Request("SakiTenpoCd"))))
	
	'応援先店舗リストデータ取得
	If cfConnectDatabase Then
		If Not(afGetOuenSakiTenpoList(aplngKigyoCd, apstrNengappi, aplngShainCd, apTenpoListCnt, apTenpoListTbl)) Then
			apstrMessage = MSG_ERR001
			apstrDetail = "asMainLogic(ouen_detail_saki_tenpo_Ajax.asp):" & err.Description
			Call asErrorLogTxt(apstrDetail)
		End If
		Call cfCloseDatabase
	Else
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic(ouen_detail_saki_tenpo_Ajax.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
	End If
	
	'<select>内の<option>を作成
	If apTenpoListCnt > 0 Then
		Call csMakeTblList(apTenpoListTbl, apTenpoListCnt, 4, 1, aplngSakiTenpoCd)
	Else
		Response.Write "<option value=" & aplngSakiTenpoCd & "></option>"
	End If
%>

