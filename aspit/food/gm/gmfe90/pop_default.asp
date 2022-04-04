<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : pop_default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴	　: 2009/06/25 Rev 9.6.25 新規作成(PF2次フェーズ対応) by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 9.6.25 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>販促チラシ(複写登録)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMFE90"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
%>
<FRAMESET rows="150px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<FRAMESET cols="650px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--検索部分のファイル指定-->
		<FRAME name="fraKensakuPop" scrolling="no" src="pop_kensaku.asp?hidSikibetuCd=<%=Request("hidSikibetuCd")%>&hidSetteiTaisyo=<%=Request("hidSetteiTaisyo")%>&hidGyotaiCD=<%=Request("hidGyotaiCD")%>&hidTenpoCD=<%=Request("hidTenpoCD")%>" 
				marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定-->
		<FRAME name="fraCommandPop" scrolling="no" src="pop_command.asp" marginheight="5px" marginwidth="5px">
	</FRAMESET>
	<!--明細部分のファイル指定(下)-->
	<FRAME name="fraMeisaiPop" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
</FRAMESET>

<!--フレームが使用できないブラウザでの処理-->
<NOFRAMES>
<BODY>
<P>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</BODY>
</NOFRAMES>
</HTML>
<%
end sub
%>
