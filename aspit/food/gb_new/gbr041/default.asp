<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.12.10 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        : GBR040をコピー(FC対応)
'*  更新履歴    : 2005/04/14 Ver 1.0.0 by nishimura
'*              : 2006/05/26 Rev 6.5.30 検索条件の追加(部署、管理区分、表示所属)
'*              :                       FCジー機能に特化
'*              : 2007/08/06 Rev 7.8.6 ｢日付範囲指定｣の機能追加 by 大庭
'*              : 2008/06/17 Rev 8.6.18 日付範囲指定時の範囲判定不具合を修正 by 安倍
'*              : 2009/01/22 Rev 9.1.13 応援入力支援機能追加 by 北原
'*              : 2009/06/11 Ver 9.6.11 複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'*              : 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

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
<title>勤怠集計表</title>
</head>

<%
	SESSION("PROCID") = "GBR041"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="304px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,595px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="../gbr040/title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
