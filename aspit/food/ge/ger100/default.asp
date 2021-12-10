<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/12/26 Ver 001    版数を001とする  by にしむら
'*              : 2002/04/24 Rev 1.1.0  ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2009/07/21 Rev 9.7.21 ジーザー対応、期間指定対応、閉店店舗対応、店舗検索ウィンドウ追加 By 鈴木
'*              : 2010/04/22 Rev 10.4.22 SVR、SVF対応 by tamura 
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" content="text/html; charset=x-sjis">
<META name="GENERATOR" content="Microsoft Visual Studio 6.0">

<SCRIPT Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</SCRIPT>

<TITLE>シフト予定実績表</TITLE>

</HEAD>
<%
	SESSION("PROCID") = "GER100"
	
	'セッションの値設定
	Call cfSessionSet
	'メイン
	Call asMain
	
Sub asMain()

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))

%>	
<FRAMESET cols="*" rows="150px,*" frameborder="YES" border="1" framespacing="1" >
	<FRAMESET cols="*,605px,110px" rows="*" frameborder="YES" border="1" framespacing="1" >
		<FRAME name="title" src="title.asp" target="main" scrolling="no"  marginheight="5px" marginwidth="5px">
		<FRAME name="list" src="list.asp" target="main" scrolling="no" marginheight="5px" marginwidth="5px">
		<FRAME name="fraCommand" src="command.asp" target="main" scrolling="no" marginheight="15px" marginwidth="5px">
	</FRAMESET>
	<FRAME name="main" src="../null.asp" scrolling="no">
</FRAMESET>

<!--フレームが使用できないブラウザでの処理-->
<NOFRAMES>
<BODY bgColor=Silver>
<P>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</P>
</BODY>
</NOFRAMES>
	
</HTML>
<%
End Sub
%>