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
'*  ファイル名　  : default.asp
'*  版数　　　　　: 1.0.0
'*  機能概要　　　: 初期画面を表示 
'*  備考　　　　　:
'*  更新履歴　　　: 2009/06/26 Rev.9.6.26  新規登録 by M.Iiduka
'*          　　　: 2009/07/29 Rev.9.7.29  Master.cabをZMaster.cabに変更 by 鈴木
'*                : 2009/11/26 Rev.9.11.26 ネットワークドライブ⇒COMオブジェクトへ変更 by M.Iiduka
'*          　　　: 2010/02/10 Rev.10.2.10 送信開始後にデータ取込バッチの起動処理を追加 by 鈴木
'*          　　　: 2010/06/22 Rev 10.6.22 メール送信先変更対応 by 田坂
'************************************************************************
%>

<html>
<!-- Revision 10.6.22 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>PDA在庫データ連携送受信</title>
</head>

<%
	SESSION("PROCID") = "GGF340"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
'	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frameset rows="50%,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frame name="fraUpload" scrolling="auto" src="upload.asp" marginheight="5px" marginwidth="5px">
			<frame name="fraDownload" scrolling="auto" src="download.asp" marginheight="5px" marginwidth="5px">
			<!--<frame name="fraDownload" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">  -->
			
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
end sub
%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
