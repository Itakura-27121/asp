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
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更  by 林田
'*              : 2002/07/10 Ver 003 業者食材CDを条件に追加 by 宮城
'*              : 2005/07/26 Rev 5.7.26 配送ﾊﾟﾀｰﾝ,科目指定対応 by 山村
'*              : 2005/10/17 Rev 5.10.17 配送部門対応バグ修正 by 山村
'*              : 2007/11/30 Rev7.11.30 取扱終了日を過ぎた食材が検索される不具合に対応 by 安倍
'*              : Rev 12.6.15 発注ログ出力 by 鈴木
'*              : Rev 12.11.1 バグ修正(操作ログ出力関数でエラークリアされるため位置変更) by tamura
'*              : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<html>
<!-- Revision 22.5.11 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>本部発注入力</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<%
	SESSION("PROCID") = "GHF040"	'Insert 2001/03/16(Fri) By Yamaguchi.
	
	'メイン
	Call asMain
	
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	Call csCheckUseFunction("GHF040")
	
	'操作ログ出力(画面起動)
	Call asPutUserActionLog_Start()
	
%>
<frameset rows="160px,110px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,405px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(中)-->
	<frame name="fraShokuzai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
