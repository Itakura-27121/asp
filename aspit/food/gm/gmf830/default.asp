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
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/30 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　　: 2007/07/30 Rev 7.7.30 「町域名」「世帯数」登録機能追加  by 大庭
'*  更新履歴　　　: 2007/09/19 Rev 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'*  更新履歴　　　: 2008/08/18 Rev 8.1.18  ﾊﾞｸﾞ対応（koushin.aspからsubmitされるように変更） by 大庭
'*  更新履歴　　　: 2009/07/23 Rev 9.7.23  CSVダウンロード処理を追加 by 鈴木
'*                : Rev 22.1.27 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'*                : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
%>
<html>
<head>
<!-- Revision 23.5.19 -->
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗住所マスタ</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GMF830"	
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
		<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
			<frameset rows="*,65px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--検索部分のファイル指定(左上)-->
				<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px frameborder=yes>
				<!--コマンドボタン部分のファイル指定(左下)-->
				<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
			</frameset>
			<frameset rows="55px,360px,*" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(右上)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
				<!--明細部分のファイル指定(右中)-->
				<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px >
				<!--更新部分のファイル指定(右下)-->
				<frame name="fraKoushin" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px >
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
