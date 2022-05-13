<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="UserActionLog.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 画面を表示
'*  備考        :
'*  更新履歴    : 2004/03/17 Ver 4.3.16 初版登録  by 山村
'*              : 2004/08/25 Ver 4.8.26 頁切替ボタンをレイヤ化  by 山村
'*              : 2005/03/08 Ver 5.3.8 配送部門対応  by 山村
'*              : 2005/04/26 Ver 5.4.26 科目対応  by 山村
'*              : 2005/07/15 Ver 5.7.15 配送パターン対応 by 山村
'*              : 2005/07/15 Ver 5.8.18 発注分類選択なし制御対応 by 山村
'*              : 2005/10/17 Ver 5.10.17 発注金額バグ修正(発注済がある場合) by 山村
'*              : 2005/11/29 Rev 5.11.29 発注入力項目設定による表示項目制御に対応 by 安倍
'*              : 2006/04/11 Ver 6.4.11 改ページ時の発注金額バグ修正(発注済がある場合) by 山村
'*              : 2006/05/30 Ver 6.5.30 食材CD指定時のバグ修正 by 山村
'*              : 2007/06/26 Rev 7.6.26 1024*768pxのディスプレイ環境以外に対応 by 安倍
'*              : 2007/08/08 Rev 7.8.8 発注済検索機能変更対応 by 安倍
'*              : Rev 12.6.14 発注ログ出力 by 鈴木
'*              : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<!-- Revision 22.5.11 -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注入力</title>
</head>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
	SESSION("PROCID") = "GHF170"	
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' ユーザ使用制限チェック
	Call csCheckUseFunction("GHF170")
	
	'操作ログ出力(画面起動)
	Call asPutUserActionLog_Start()
	
%>
<frameset rows="103px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,140px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="2px" marginwidth="2px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="2px" marginwidth="2px">
	</frameset>
	<frameset cols="300px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" marginheight="2px" marginwidth="2px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
