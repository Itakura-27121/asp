<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 22.2.15 -->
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
'*  更新履歴    : 2007/12/11 Rev 7.12.11 新規作成  by 田村
'*              : 2009/06/15 Rev 9.6.15 PF2次フェーズ by 片平
'*              : 2011/08/21 Rev 11.8.21 未来日チェックを無効化  by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'*              : Rev 22.1.25 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）・No1 by 川上
'*              : Rev 22.2.15 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>GIS分析用データDL</title>
</head>

<%
	SESSION("PROCID") = "GIF280"
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))


%>
	
	<!--検索部分のファイル指定(左上)-->
		
			<frameset rows="75px,*" frameborder="YES" border="1" framespacing="1" cols="*">
				<frameset cols="*,110px" frameborder="YES" border="1" framespacing="1" rows="*">
					<!--タイトル部分のファイル指定(右上)-->
					<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
					<!--コマンドボタン部分のファイル指定(左下)-->
					<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=5px>
				</frameset>

				<frameset  cols="270px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
					<frame name="fraKensaku" scrolling="auto" src="kensaku.asp" marginheight=5px marginwidth=5px>
					<!--明細部分のファイル指定(右)-->
			<% if cint(Session("wk_ComType"))<>4 then	%>					
					<frameset rows="275px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<% else	%>
					<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<% end if	%>			
						<frame name="fraSearch" scrolling="no" src="search.asp" marginheight=5px marginwidth=5px>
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

