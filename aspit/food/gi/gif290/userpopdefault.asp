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
'*  更新履歴      : 2007/12/10 Rev 7.12.10 新規作成 by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ユーザ設定</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
%>

	<!--検索部分のファイル指定(左上)-->
		
			<frameset rows="160px,*" frameborder="YES" border="0" framespacing="1" cols="*" >
				<!--タイトル部分のファイル指定(右上)-->
				<frame name="fraPopSearch" scrolling="no" src="usersearch.asp?hidPatternID=<%=Request("hidPatternID")%>" marginheight="5px" marginwidth="5px">
				<!--コマンドボタン部分のファイル指定(左下)-->
				<frame name="fraPopList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
