<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 005
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/17 Rev 8.11.17  新規登録 by M.Iiduka
'*          　　　: 2009/05/25 Rev 9.5.25   FDBメーカー対応 by M.Iiduka
'*          　　　: 2009/11/05 Rev 9.11.5   企業登録商品情報、非公開項目設定に対応 by 鈴木
'*          　　　: 2010/08/24 Rev 10.8.24  食の安心改善対応 by 土井
'*          　　　: 2010/10/04 Rev 10.10.4  OpenOfficeの規格書出力に対応 by 鈴木
'*          　　　: 2011/08/29 Rev 11.8.29  セレクトボックスサイズを変更 by M.Iiduka
'************************************************************************
%>
<html>
<!-- Revision 11.8.29 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>商品規格書出力</title>
</head>

<%
	SESSION("PROCID") = "FMF070"	
	
	Dim agstrKigyoCd
	Dim agstrTraderCd
	Dim agstrMakerCd
	Dim agstrMakerPrivateCd
	Dim agstrCommonItemCd
	Dim agstrITFCd
	'↓add-sta↓ Rev 9.11.5 By 鈴木
	Dim apstrKigyoRegistFlg		'企業登録ﾌﾗｸﾞ(0:業者・メーカー登録 1:企業登録)
	Dim apstrSecretFlg			'非公開ﾌﾗｸﾞ(0:公開 1:非公開)
	Dim apstrFlgSecretHin		'品質非公開ﾌﾗｸﾞ(0:公開 1:非公開)
	Dim apstrFlgSecretKak		'価格非公開ﾌﾗｸﾞ(0:公開 1:非公開)
	'↑add-end↑ Rev 9.11.5 By 鈴木
	
	'メイン
	Call Main
	
Sub Main()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	agstrKigyoCd        = Request("hidKigyoCd")
	agstrTraderCd       = Request("hidTraderCd")
	agstrMakerCd        = Request("hidMakerCd")
	agstrMakerPrivateCd = Request("hidMakerPrivateCd")
	agstrCommonItemCd   = Request("hidCommonItemCd")
	agstrITFCd          = Request("hidITFCode")
	'↓add-sta↓ Rev 9.11.5 By 鈴木
	If Trim(agstrITFCd) = "" Then
		agstrITFCd = "0"
	End If
	apstrKigyoRegistFlg	= Trim(CStr(Request("hidKigyoRegistFlg")))
	If Trim(apstrKigyoRegistFlg) = "" Then
		apstrKigyoRegistFlg = """"""
	End If
	'店舗ログインの場合、非公開ﾌﾗｸﾞを立てる
	apstrSecretFlg = "0"
	If CInt(Session("wk_ComType")) = 4 Then
		apstrSecretFlg = "1"
	End If
	apstrFlgSecretHin	= Trim(CStr(Request("hidflgSecretHin")))
	If apstrFlgSecretHin = "" Then
		apstrFlgSecretHin = "0"
	End If
	apstrFlgSecretKak	= Trim(CStr(Request("hidflgSecretKak")))
	If apstrFlgSecretKak = "" Then
		apstrFlgSecretKak = "0"
	End If
	'↑add-end↑ Rev 9.11.5 By 鈴木
%>

<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="*">
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" 
		       src="meisai.asp?hidKigyoCd=<%=agstrKigyoCd%>
		                      &hidTraderCd=<%=agstrTraderCd%>
		                      &hidMakerCd=<%=agstrMakerCd%>
		                      &hidMakerPrivateCd=<%=agstrMakerPrivateCd%>
		                      &hidCommonItemCd=<%=agstrCommonItemCd%>
		                      &hidITFCode=<%=agstrITFCd%>
		                      &hidKigyoRegistFlg=<%=apstrKigyoRegistFlg%>
		                      &hidSecretFlg=<%=apstrSecretFlg%>
		                      &hidSecretQualityFlg=<%=apstrFlgSecretHin%> 
		                      &hidSecretValueFlg=<%=apstrFlgSecretKak%>" 
		       marginheight="5px" marginwidth="5px">
	</frameset>
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
<%
End Sub
%>
