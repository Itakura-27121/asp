<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 25.7.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        : 2023/06/27 PHP化予定であったが、一時的にGOR010を流用し適格請求書対応としてGOR015を作成 廃止予定 by 阿部
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : Rev 23.11.10 【保守対応】V2A9-974 【FC請求】課金対象仕入先で紐づいていない仕入先が請求書に表示される(help-10498) by tamura
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'*              : 2025/07/07 Ver 25.7.7 V2A9-1188 FC請求書への印影登録（s-1403）by 戸田
'************************************************************************
%>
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
<title>請求書発行</title>
</head>

<%
	SESSION("PROCID") = "GOR015"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>
<frameset rows="230px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,440px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>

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
