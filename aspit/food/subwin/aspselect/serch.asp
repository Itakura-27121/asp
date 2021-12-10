<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : serch.asp
'*  機能概要    : 管理者画面の企業・仕入先・メーカー検索、初期画面を表示 
'*  備考        :
'*  更新履歴    : Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'*              :             (fraBodyを廃止、検索実行処理をsubmit(body.asp)からajax(kensakuAjax_meisai.asp)に変更）
'*              : Rev 17.4.4 オートコンプリート対応 by tamura
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
<%
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	'HTML文作成
	
	'2009/09/09 add-start by oba
	Dim xPrmComCd
	Dim xNowPhase

	'既に選択されている状態（企業、仕入先、メーカー）を取得
	select case session("hidType")
	case CON_TENPO,CON_SV
		xNowPhase = "3"
	case else
		xNowPhase = session("hidType")
	end select

	'今回も同じ区分の処理であれば、企業CDを引数わたす(メーカー時以外)
	if Request.QueryString("hidPhase") =  xNowPhase and Request.QueryString("hidPhase") <> CON_MAKERKBN and Request.QueryString("hidTenSel")<>"0" then
		xPrmComCd = "&txtFrom=" & session("Wk_ComCd") & "&txtTo=" & session("Wk_ComCd")
	else
		xPrmComCd = ""
	end if		
		
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%Select Case Session("LogonDevice")%>
<%Case G_CON_IPAD, G_CON_IPHONE%>
<meta name="viewport" content="width=280px">
<%End Select%>
</head>
<%
if Request.QueryString("hidPhase")=CON_SIIRE then%>
	<title>仕入先検索</title>
	
<%
'ADD Rev 9.4.6 メーカー対応 by doi
elseif Request.QueryString("hidPhase")=CON_MAKERKBN then%>
	<title>メーカー検索</title>
<%
else%>
	<title>企業検索</title>
<%
end if%>

<frameset frameborder="NO" border="0" rows="*,50"> 
	<frame name="fraHed" scrolling="no" src="hed.asp?hidPhase=<%=Request.QueryString("hidPhase")%><%=xPrmComCd%>">	
	<!--<frame name="fraBody" scrolling="no" src="body.asp">-->
	<frame name="fraBottom" scrolling="no" src="bottom.asp?hidPhase=<%=Request.QueryString("hidPhase")%>">
</frameset>
</html><%
End Sub
%>