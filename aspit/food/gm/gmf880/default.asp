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
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/12 Ver 001 版数を001とする  by 中本
'*  更新履歴　　　: 2003/12/17 Rev 3.12.17 ｶﾚﾝﾀﾞで休日は変更配送日は入力不可に
'*										  締時間05:00～06:30は設定不可に  by 山村
'*  更新履歴　　　: 2005/05/27 Rev  5.5.27 5:00の設定を許可するように変更
'*  更新履歴　　　: 2005/07/14 Rev5.7.15 仕入先配送パターン追加対応 by 安倍
'*                : 2008/01/08 Rev8.1.8 新環境バグ対応 by M.Iiduka
'*                : 2012/12/27 Rev12.12.27 登録時のメッセージ追加 by 渡邉
'************************************************************************
%>

<html>
<!-- Revision 12.12.27 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>仕入先カレンダー（締時間）</title>
</head>

<%
	SESSION("PROCID") = "GMF880"	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="185px,*,110px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,475px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="auto" src="list.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidProcID=<%=Request("hidProcID")%>" marginheight=5px marginwidth=5px>
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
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
