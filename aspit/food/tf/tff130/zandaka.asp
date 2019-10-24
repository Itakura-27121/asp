<%@ Language=VBScript %>
<% Option Explicit %>
<!-- zandaka.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tff130/const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: zandaka.asp
'*  機能概要　　　: 現在残高を再計算
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
%>

<%
Response.Charset = "Shift_JIS"

Dim apstrZanKigyo
Dim apstrZanTenpo
Dim apstrZanDenpyo
Dim apstrZanDate
Dim aplngZandaka


	'メイン
	Call asMain
	
	'データベース切断
	Call cfCloseDatabase

	If apintErrCd <> 0 Then
		'エラー画面表示
'		Call asMakeErrorHtml()
	End If


Sub asMain()

Dim objBASP

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		Exit Sub
	End If


	apintErrCd = 0
	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngTenpoCd	  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintTenpoKbn	  = 9
	apintFcMode       = CInt(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")

	'引継項目
	apstrZanKigyo  = CStr(Trim(Request("hidZanKigyo")))
	apstrZanTenpo  = CStr(Trim(Request("hidZanTenpo")))
	apstrZanDenpyo = CStr(Trim(Request("hidZanDenpyo")))
	apstrZanDate   = CStr(Trim(Request("hidZanDate")))

	'店舗INDEXから店舗CDを取得
	If Not afGetTenpoCd(apstrZanKigyo, apstrZanTenpo, apstrZanTenpo) Then
		Exit Sub
	End If

	'データ取得
	If Not afGetZandaka(apstrZanKigyo, apstrZanTenpo, apstrZanDenpyo, apstrZanDate, aplngZandaka) Then
		Exit Sub
	End If

	'JavaScript関数
	Call asJavaScript_Zandaka()


End Sub
%>

<%
Sub asJavaScript_Zandaka()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Zandaka()
'*  機能概要　　: 残高取得のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//現在残高(計算用)の値をセット
	$('#idhidZandakaValue').val('<%=aplngZandaka%>');

	//現在残高計算処理
	asCalculateZandaka();
})

//-->
</script>
<%
End Sub
%>