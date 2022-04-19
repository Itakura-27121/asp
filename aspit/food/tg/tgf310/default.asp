<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.4.18 -->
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
'*  備考        : tg/common_tgf310のincludeは次回改修時にtg/commonに変更して下さい。
'*              : その際に変数errをそのままにしておくとバグが発生するため、エラー検知対応の手順書に従って修正して下さい。
'*  更新履歴    : 2006/02/15 Rev 6.2.15 版数を001とする  by toho大森 → 山村 引継ぎ・・・。
'*              : 2010/06/04 Rev 10.6.4 単価設定機能追加対応 by宮本
'*              : 2011/08/09 Rev 11.8.9 同一発注日対応 by山村
'*              : Rev 14.11.12 共通処理修正に対応 by 鈴木
'*              : Rev 14.12.2  include漏れ対応 by 末永
'*              : Rev 15.3.16  科目変換設定の不具合修正 by 鈴木
'*              : Rev 15.11.6 仕入先切替された食材検索時の不具合修正 by 末永
'*              : Rev 21.1.25  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 22.4.18   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材振替一括入力</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
    history.forward();

//-->
</script>

</head>

<%
	SESSION("PROCID") = "TGF310"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

	%>
	<frameset rows="260px,75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,600px,105px" frameborder="YES" border="1" framespacing="1" cols="*">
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
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
