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
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴      : 2010/05/10 Rev 10.5.10 新規作成 by 田坂
'*  更新履歴      : 2011/03/29 Rev 11.3.29 発注テーブル対応 by 宮本
'*  更新履歴      : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*                : Rev 19.8.28 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 鈴木
'************************************************************************
%>
<html>
<!-- Revision 19.8.28 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ダウンロード</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>
<%
	SESSION("PROCID") = "GMF513"	
	'メイン
	call asMain
	
Sub asMain()
Dim xPhase

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

	'店舗ユーザはマスタDL不可とする－Ver 4.6.22
	if cint(Session("Wk_ComType"))=cint(CON_TENPO) then 
		xPhase=2
	else
		xPhase=1
	end if
%>
	<frameset  cols="310px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
	<!--検索部分のファイル指定(左上)-->
		<frame name="fraList" scrolling="auto" src="../gmf510/list.asp?hidPhase=<%=xPhase%>" marginheight=5px marginwidth=5px>
			<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
				<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" rows="*">
					<!--タイトル部分のファイル指定(右上)-->
					<frame name="fraTitle" scrolling="no" src="../gmf510/title.asp" marginheight=5px marginwidth=5px>
					<!--コマンドボタン部分のファイル指定(左下)-->
					<frame name="fraCommand" scrolling="no" src="../gmf510/command.asp" marginheight=5px marginwidth=5px>
				</frameset>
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
