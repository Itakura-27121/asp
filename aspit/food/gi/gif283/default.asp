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
'*  更新履歴　　　: 2007/12/11 Rev 7.12.11 新規作成  by 田村
'*  更新履歴	  : 2009/06/15 Rev 9.6.15 PF2次フェーズ by 片平
'************************************************************************
%>
<html>
<!-- Revision 9.6.15 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>GIS分析用データDL</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</SCRIPT>
<%
	SESSION("PROCID") = "GIF283"	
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


%>
	
	<!--検索部分のファイル指定(左上)-->
		
			<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
				<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" rows="*">
					<!--タイトル部分のファイル指定(右上)-->
					<frame name="fraTitle" scrolling="no" src="../gif280/title.asp" marginheight=5px marginwidth=5px>
					<!--コマンドボタン部分のファイル指定(左下)-->
					<frame name="fraCommand" scrolling="no" src="../gif280/command.asp" marginheight=5px marginwidth=5px>
				</frameset>

				<frameset  cols="250px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
					<frame name="fraKensaku" scrolling="auto" src="../gif280/kensaku.asp" marginheight=5px marginwidth=5px>
					<!--明細部分のファイル指定(右)-->			
					<frameset rows="275px,*" frameborder="YES" border="1" framespacing="1" cols="*">
						<frame name="fraSearch" scrolling="no" src="../gif280/search.asp" marginheight=5px marginwidth=5px>
						<frameset cols="330px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
							<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
							<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
						</frameset>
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
