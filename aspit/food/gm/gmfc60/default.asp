<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.27 -->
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
'*  備考        :
'*  更新履歴    : 2006/02/20 Rev 6.2.23 新規作成 by Abe
'*              : 2011/05/09 Rev 11.5.9 登録項目追加 by 木下
'*              : Rev 17.8.30 No.17_031 日次損益表・店舗別日次損益表への振替原価反映(s-565) by 吉村み
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>経費実績入力支援マスタ</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFC60"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub
	'本画面のﾕｰｻﾞ制限の有無チェック
	Call csCheckUseFunction(SESSION("PROCID"))
%>

	<frameset cols="270px,*" frameborder="YES" border="1" framespacing="1">
		<frameset rows="*,65px" frameborder="YES" border="1" framespacing="1">
			<!-- 検索結果(店舗情報)画面 -->
			<frame name="fraTenpoList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
			<!-- コマンド画面 -->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset rows="85px,*" frameborder="YES" border="1" framespacing="1">
			<!-- タイトル画面 -->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<frameset cols="270px,*" frameborder="YES" border="1" framespacing="1">
				<!-- 検索結果(科目情報)画面 -->
				<frame name="fraKamokuList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
				<!-- 科目詳細画面 -->
				<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
			</frameset>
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
