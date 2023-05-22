<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 23.5.19 -->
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
'*  更新履歴    : 2007/10/01 Ver 7.10.1 新規作成  by Iiduka
'*              : 2008/04/30 Ver 8.4.30 売価、原価の0円を許可  by Yamamura
'*              : 2008/07/25 Ver 8.7.25 予約日に設定がない場合、'0000/00/00'で登録  by M.Iiduka
'*              : 2008/08/08 Ver 8.8.8  M_ﾒﾆｭｰ.予約日,新予約日には「開始日/予約日」を登録  by M.Iiduka
'*              : 2008/10/09 Ver 8.10.9 複写時：サブメニュー取得のorder byに"順位"を追加  by M.Iiduka
'*              : 2009/06/01 Ver 9.6.1  予約日＜開始日、予約日>終了日チェック追加  by 土井
'*              : 2009/08/06 Ver 9.8.6  一列目の売価、原価が入っていない場合、税区分の表示が正常にされないバグ修正 by M.Iiduka
'*              : 2010/02/14 Ver 10.2.14 店舗設定で他業態分の設定が外れてしまうバグ修正 by Yamamura
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'*              : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニューマスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	SESSION("PROCID") = "GMFE80"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset  cols="265px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,60px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="80px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
