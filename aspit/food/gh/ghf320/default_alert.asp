<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default_alert.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2010/10/05 Ver 10.10.5 新規作成  by 土井
'*  更新履歴      : 2011/06/15 Rev 11.6.15 CK在庫対応  by 神田
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>

<!-- Revision 22.5.11 -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>在庫照会（アラート検索）</title>
</head>

<%
	Dim xPrm	'引継ぎﾊﾟﾗﾒｰﾀｰ
	Dim xRow	'縦幅の設定

	SESSION("PROCID") = "GHF320"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

'在庫照会画面初期表示時
if Request("hidDefaultHyojiFlg") = "" then

	'縦幅の設定
	If Cstr(SESSION("wk_ComType")) <> CON_SIIRE Then
		'本部・店舗ﾛｸﾞｲﾝ
		xRow = "385px"
	Else
		'仕入先ﾛｸﾞｲﾝ
		xRow = "360px"
	End If
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="<%= xRow %>,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,680px,120px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidAlertKubun=1" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku_alert.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidAlertKubun=1" marginheight=5px marginwidth=5px>
		</frameset>
		<!--入力部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
	</frameset>

<%
'在庫照会入出庫明細画面初期表示時（在庫照会画面からの遷移）
elseif Request("hidDefaultHyojiFlg") = "0" then
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku_nyusyukko.asp" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"       value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="hidYear_From"       value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From"      value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From"        value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="hidSiiresakiCd"     value="<%=Request("hidSiiresakiCd")%>">
		<input type="hidden" name="hidEigyosyoCd"      value="<%=Request("hidEigyosyoCd")%>">
		<input type="hidden" name="hidEigyosyoNm"      value="<%=Request("hidEigyosyoNm")%>">
		<input type="hidden" name="hidKigyoCd"         value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKigyoNm"         value="<%=Request("hidKigyoNm")%>">
		<input type="hidden" name="hidSyokuzaiCd"      value="<%=Request("hidSyokuzaiCd")%>">
		<input type="hidden" name="hidSyokuzaiNm"      value="<%=Request("hidSyokuzaiNm")%>">
		<input type="hidden" name="hidKikaku"          value="<%=Request("hidKikaku")%>">
		<input type="hidden" name="hidTani"            value="<%=Request("hidTani")%>">
		<input type="hidden" name="hidIrisu"           value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="rdoHyojiZaiko"      value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="rdoHyojiTani"       value="<%=Request("rdoHyojiTani")%>">
		<input type="hidden" name="selKensu"           value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">
		<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">
		<input type="hidden" name="hidCommandHyojiFlg" value="0">
		<input type="hidden" name="hidAlertKubun"      value="1">
		<input type="hidden" name="hidKensakuFlg"      value="1">
		<input type="hidden" name="hidKensakuHoukou"   value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"       value="<%=Request("hidRcdNumber")%>">
	</form>

	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="155px,*" id="fraNyushukkoParent"
	 onload="frmDefault.submit();">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,595px,120px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidAlertKubun=1" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<!--<frame name="fraCommand" scrolling="no" src="command.asp?<%=xPrm%>&hidCommandHyojiFlg=0&hidAlertKubun=1&hidKensakuFlg=1" marginheight=5px marginwidth=5px>-->
			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--入力部分のファイル指定(下)-->
		<!--<frame name="fraMeisai" scrolling="aute" src="meisai_nyusyukko.asp?hidAlertKubun=1&<%=xPrm%>" marginheight=15px marginwidth=5px>-->
		<frame name="fraMeisai" scrolling="auto" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
	</frameset>
	
<%
'在庫照会出荷情報明細画面初期表示時（在庫照会入出庫明細画面からの遷移）
elseif Request("hidDefaultHyojiFlg") = "1" then
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku_syukka.asp?hidCookieFlg=1" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"        value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime"  value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="selKensu"            value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidYear_From"        value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From"       value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From"         value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="hidSiiresakiCd"      value="<%=Request("hidSiiresakiCd")%>">
		<input type="hidden" name="hidEigyosyoCd"       value="<%=Request("hidEigyosyoCd")%>">
		<input type="hidden" name="hidEigyosyoNm"       value="<%=Request("hidEigyosyoNm")%>">
		<input type="hidden" name="hidKigyoCd"          value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKigyoNm"          value="<%=Request("hidKigyoNm")%>">
		<input type="hidden" name="hidSyokuzaiCd"       value="<%=Request("hidSyokuzaiCd")%>">
		<input type="hidden" name="hidSyokuzaiNm"       value="<%=Request("hidSyokuzaiNm")%>">
		<input type="hidden" name="hidKikaku"           value="<%=Request("hidKikaku")%>">
		<input type="hidden" name="hidTani"             value="<%=Request("hidTani")%>">
		<input type="hidden" name="hidIrisu"            value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="hidRironZaikoSu"     value="<%=Request("hidRironZaikoSu")%>">
		<input type="hidden" name="hidLotoNo"           value="<%=Request("hidLotoNo")%>">
		<input type="hidden" name="hidNyusyukkobi"      value="<%=Request("hidNyusyukkobi")%>">
		<input type="hidden" name="hidSyomikigen"       value="<%=Request("hidSyomikigen")%>">
		<input type="hidden" name="hidNyukoSu"          value="<%=Request("hidNyukoSu")%>">
		<input type="hidden" name="hidNyukoYoteiSu"     value="<%=Request("hidNyukoYoteiSu")%>">
		<input type="hidden" name="hidSyukkoSu"         value="<%=Request("hidSyukkoSu")%>">
		<input type="hidden" name="hidSyukkoYoteiSu"    value="<%=Request("hidSyukkoYoteiSu")%>">
		<input type="hidden" name="hidMikakuteiSu"      value="<%=Request("hidMikakuteiSu")%>">
		<input type="hidden" name="hidNSKubun"          value="<%=Request("hidNSKubun")%>">
		<input type="hidden" name="hidKeiFlg"           value="<%=Request("hidKeiFlg")%>">
		<input type="hidden" name="rdoHyojiZaiko"       value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="rdoHyojiTani"        value="<%=Request("rdoHyojiTani")%>">
		<input type="hidden" name="hidKigyoSyokuzaiCd"  value="<%=Request("hidKigyoSyokuzaiCd")%>">
		<input type="hidden" name="hidKigyoSyokuzaiNm"  value="<%=Request("hidKigyoSyokuzaiNm")%>">
		<input type="hidden" name="hidCommandHyojiFlg"  value="1">
		<input type="hidden" name="hidAlertKubun"       value="1">
		<input type="hidden" name="hidKensakuFlg"       value="1">
		<input type="hidden" name="hidSelNyushukkoFrom" value="<%=Request("hidSelNyushukkoFrom")%>">
		<input type="hidden" name="hidSelNyushukkoTo"   value="<%=Request("hidSelNyushukkoTo")%>">
		<input type="hidden" name="hidKensakuHoukou"    value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"        value="<%=Request("hidRcdNumber")%>">
	</form>

	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="130px,*" id="fraSyukkaParent"
	 onload="frmDefault.submit();">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,540px,120px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidAlertKubun=1" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<!--<frame name="fraCommand" scrolling="no" src="command.asp?<%=xPrm%>&hidCommandHyojiFlg=1&hidAlertKubun=1&hidKensakuFlg=1" marginheight=5px marginwidth=5px>-->
			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--入力部分のファイル指定(下)-->
		<!--<frame name="fraMeisai" scrolling="aute" src="meisai_syukka.asp?hidUpFlg=0&hidAlertKubun=1&<%=xPrm%>" marginheight=15px marginwidth=5px>-->
		<frame name="fraMeisai" scrolling="auto" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
	</frameset>

<%
'在庫照会画面表示時（在庫照会入出庫明細画面からの戻り）
elseif Request("hidDefaultHyojiFlg") = "10" then

		'縦幅の設定
		If Cstr(SESSION("wk_ComType")) <> CON_SIIRE Then
			'本部・店舗ﾛｸﾞｲﾝ
			xRow = "385px"
		Else
			'仕入先ﾛｸﾞｲﾝ
			xRow = "360px"
		End If
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku_alert.asp?hidCookieFlg=1" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"       value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="selKensu"           value="<%=Request("selKensu")%>">
		<input type="hidden" name="selBase_Year"       value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="selBase_Month"      value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="selBase_Day"        value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="rdoHyojiZaiko"      value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="rdoHyojiTani"       value="<%=Request("rdoHyojiTani")%>">
		<input type="hidden" name="hidUpFlg"           value="0">
		<input type="hidden" name="hidAlertKubun"      value="1">
		<input type="hidden" name="hidKensakuFlg"      value="1">
		<input type="hidden" name="hidKensakuHoukou"   value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"       value="<%=Request("hidRcdNumber")%>">
	</form>

	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="<%= xRow %>,*"
	 onload="frmDefault.submit();">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,680px,120px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidAlertKubun=1" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<!--<frame name="fraCommand" scrolling="no" src="command.asp?hidAlertKubun=1&hidKensakuFlg=1&<%=xPrm%>" marginheight=5px marginwidth=5px>-->
			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--入力部分のファイル指定(下)-->
		<!--<frame name="fraMeisai" scrolling="aute" src="meisai_alert.asp?hidUpFlg=0&hidAlertKubun=1&<%=xPrm%>" marginheight=15px marginwidth=5px>-->
		<frame name="fraMeisai" scrolling="auto" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
	</frameset>

<%
'在庫照会入出庫明細画面表示時（在庫照会出荷引当明細画面からの戻り）
elseif Request("hidDefaultHyojiFlg") = "11" then
	%>
	<!--※URLに引数だと、項目に"&"が入っている場合があるため、hidden項目に変更※ Rev 11.6.15 -->
	<form name="frmDefault" action="kensaku_nyusyukko.asp?hidCookieFlg=1" target="fraKensaku" method="post" onsubmit="return false">
		<input type="hidden" name="hidSessionID"       value="<%=Request("hidSessionID")%>">
		<input type="hidden" name="hidSessionDateTime" value="<%=Request("hidSessionDateTime")%>">
		<input type="hidden" name="selKensu"           value="<%=Request("selKensu")%>">
		<input type="hidden" name="hidYear_From"       value="<%=Request("hidYear_From")%>">
		<input type="hidden" name="hidMonth_From"      value="<%=Request("hidMonth_From")%>">
		<input type="hidden" name="hidDay_From"        value="<%=Request("hidDay_From")%>">
		<input type="hidden" name="hidSiiresakiCd"     value="<%=Request("hidSiiresakiCd")%>">
		<input type="hidden" name="hidEigyosyoCd"      value="<%=Request("hidEigyosyoCd")%>">
		<input type="hidden" name="hidEigyosyoNm"      value="<%=Request("hidEigyosyoNm")%>">
		<input type="hidden" name="hidKigyoCd"         value="<%=Request("hidKigyoCd")%>">
		<input type="hidden" name="hidKigyoNm"         value="<%=Request("hidKigyoNm")%>">
		<input type="hidden" name="hidSyokuzaiCd"      value="<%=Request("hidSyokuzaiCd")%>">
		<input type="hidden" name="hidSyokuzaiNm"      value="<%=Request("hidSyokuzaiNm")%>">
		<input type="hidden" name="hidKikaku"          value="<%=Request("hidKikaku")%>">
		<input type="hidden" name="hidTani"            value="<%=Request("hidTani")%>">
		<input type="hidden" name="hidIrisu"           value="<%=Request("hidIrisu")%>">
		<input type="hidden" name="rdoHyojiZaiko"      value="<%=Request("rdoHyojiZaiko")%>">
		<input type="hidden" name="rdoHyojiTani"       value="<%=Request("rdoHyojiTani")%>">
		<input type="hidden" name="hidKigyoSyokuzaiCd" value="<%=Request("hidKigyoSyokuzaiCd")%>">
		<input type="hidden" name="hidKigyoSyokuzaiNm" value="<%=Request("hidKigyoSyokuzaiNm")%>">
		<input type="hidden" name="hidUpFlg"           value="0">
		<input type="hidden" name="hidCommandHyojiFlg" value="0">
		<input type="hidden" name="hidAlertKubun"      value="1">
		<input type="hidden" name="hidKensakuFlg"      value="1">
		<input type="hidden" name="hidKensakuHoukou"   value="<%=Request("hidKensakuHoukou")%>">
		<input type="hidden" name="hidRcdNumber"       value="<%=Request("hidRcdNumber")%>">
	</form>

	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="155px,*" id="fraNyushukkoParent"
	 onload="frmDefault.submit();">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,595px,120px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp?hidAlertKubun=1" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<!--<frame name="fraCommand" scrolling="no" src="command.asp?<%=xPrm%>&hidCommandHyojiFlg=0&hidAlertKubun=1&hidKensakuFlg=1" marginheight=5px marginwidth=5px>-->
			<frame name="fraCommand" scrolling="no" src="../null_zaiko.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<!--入力部分のファイル指定(下)-->
		<!--<frame name="fraMeisai" scrolling="aute" src="meisai_nyusyukko.asp?hiddoi=1&hidUpFlg=0&hidAlertKubun=1&<%=xPrm%>" marginheight=15px marginwidth=5px>-->
		<frame name="fraMeisai" scrolling="auto" src="../null_zaiko.asp" marginheight=15px marginwidth=5px>
	</frameset>

<%
end if
%>

	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
end sub
%>
