<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示(フレーム分割)
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/12 Ver 001 版数を001とする  by 
'*  　　　　		 : 2002/04/24 Rev 1.1.1 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  　　　　		 : 2005/02/28 Rev 5.2.28 配送センター対応・AR2化  by toho大森
'*  　　　　		 : 2005/04/27 Rev 5.4.27 科目対応  by toho大森
'*  　　　　		 : 2005/05/24 Rev 5.5.24 レスポンスアップ対応  by toho大森
'*                   : 2008/07/30 Rev 8.7.30 数量⇒発注した数量を表示するよう修正 by M.Iiduka
'*                   : 2010/03/25 Rev 10.3.25 閉店店舗非表示対応、帳票SVF化対応 by 田中
'*                   : 2012/10/16 Rev 12.10.16 出力区分「食材別(店舗明細無)追加、CSVDL機能追加 by 酒匂
'*                   : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 22.5.11 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>本部受注照会</title>
</head>
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
<%
	SESSION("PROCID") = "GHR060"	'Insert 2001/03/16(Fri) By Yamaguchi.
	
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
	<frameset rows="180px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,560px,120px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight=5px marginwidth=5px>
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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

