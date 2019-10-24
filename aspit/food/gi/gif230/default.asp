<%@ Language=VBScript %>
<% Option Explicit %>

<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'*  　　　　	  : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*          　　　: 2002/05/10 Rev 1.1.0 検索見出し名称変更  by 宮城
'*          　　　: 2008/06/09 Rev 8.6.9 オートメーションエラーになるバグ修正  by 山村
'*  　　　　	  : 2008/07/16 Rev 8.7.16 店舗ログイン時自店舗のみ表示対応(URLのhidTenpoFlgにて判定) by 大庭
'*  　　　　	  : 2010/06/16 Rev 10.6.16 SVF化,操作監視履歴処理追加 by 田坂
'*                : Rev 16.6.13  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>デシル分析照会</title>
</head>
<!-- Revision : 10.6.16 -->

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GIF230"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

	%>
	<frameset rows="120px,*" frameborder="YES" border="1" framespacing="1" cols="*"> 
		<frameset cols="*,440px,113px" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<%if request("hidTenpo") <> "" and request("hidSort") <> "" then%>
				<frame name="fraKensaku" scrolling="no" 
				src="kensaku.asp?hidTenpo=<%=request("hidTenpo")%>&hidSort=<%=request("hidSort")%>&hidTenpoFlg=<%=request("hidTenpoFlg")%>" 
				marginheight="5px" marginwidth="2px">
			<%else%>
				<frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidTenpoFlg=<%=request("hidTenpoFlg")%>" marginheight="5px" marginwidth="2px">
			<%end if%>
			<!--コマンドボタン部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="25px" marginwidth="5px">
		</frameset>
		<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="*">
			<!--明細部分のファイル指定(下左)-->
			<frame name="fraMeisai" noresize scrolling="no" src="../null.asp" marginheight="0px" marginwidth="0px">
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
