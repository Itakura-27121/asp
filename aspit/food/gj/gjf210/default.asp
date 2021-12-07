<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.12.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレームを表示
'*  備考        :
'*  更新履歴    : 2009/02/24 Ver 001 版数を001とする  by 片平
'*              : 2010/10/18 Rev 10.10.18 買掛締の確認テーブルを『S_買掛締F』から『VJ_買掛締』に変更 by 鈴木
'*              : 2011/04/12 Rev 11.4.12 CK在庫管理対応 by 神田
'*              : 2018/09/27 Rev 18.9.27 食材情報ラベル名修正  by 石川
'*              : Rev 18.12.18  【保守対応】業者条件追加(help-3511) by tamura
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4のみ by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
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
<title>食材別出荷入力</title>
</head>

<%

	SESSION("PROCID") = "GJF210"
	
	'メイン
	Call asMain	
%>

<%
Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	Dim xTitleAsp
	xTitleAsp="title.asp?hidPhase=" & Request("hidPhase")
%>

<%
'営業所選択なしとそれ以外の場合で検索フレームの幅を変更する
If CStr(Session("wk_BrcCD")) = "0" Then%>
<frameset rows="200px,85px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<%Else%>
<frameset rows="180px,85px,*" frameborder="yes" border="1" framespacing="1" cols="*">
<%End If%>
	<frameset cols="*,600px,120px" frameborder="yes" border="1" framespacing="1" rows="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="<% =xTitleAsp %>" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンドボタン部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(中)-->
	<frame name="fraList" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	<!--明細部分のファイル指定(下中)-->
	<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">	
</frameset>
	
<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
<%
End Sub
%>
