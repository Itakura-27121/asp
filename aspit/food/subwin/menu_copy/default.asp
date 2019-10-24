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
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/08/06 Ver 001 版数を001とする  by 中本
'*  更新履歴　　　: 2004/10/21 Ver 002 全面改訂  by 山村
'************************************************************************
%>
<html>
<!-- Revision 4.10.21 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ﾒﾆｭｰ情報複写処理</title>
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
	<frameset rows="100px,*" frameborder="YES" border="0" rows="*"> 
		<frame name="fraList" scrolling="no" src="list.asp">
		<frame name="fraCopy" scrolling="no" src="menu_copy.asp">
	</frameset>

</html>
<%
end sub
%>
