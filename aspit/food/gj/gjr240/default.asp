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
'*  ファイル名		: default.asp
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴		: 2009/06/12 Rev 9.6.12  版数を001とする by 北原
'*					: 2010/03/02 Rev 10.3.2  新仕入先が加味されていなかったバグ修正 by 山村
'*					: 2010/03/04 Rev 10.3.4  発注時とは仕入先が変わった場合、明細表示でエラーとなるバグ修正 by M.Iiduka
'*					: 2010/03/08 Ver 004 SVF化、閉店店舗対応 by 鈴木
'*					: 2010/06/07 Rev 10.6.7  検索条件の追加  by 西野
'*					: Rev 12.5.29 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'*					: Rev 13.1.29 明細部のスクロール許可 by 土井
'*					: Rev 13.2.22 納品先追加対応(広島駅弁当) by 福岡
'*                  : Rev 15.1.29 サーバー移行対応 by 山村
'*                  : Rev 18.9.3  【保守対応】タイムアウトエラー対応(help-3049) loop join 追加 by tamura
'*                  : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<HTML>
<!-- Revision 21.10.20 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE>受注予定照会</TITLE>
</HEAD>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>
<%
	
	Session("PROCID") = "GJR240"	
	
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
	
%>
<frameset rows="175px,110px,*" frameborder="YES" border="1" framespacing="1" cols="*">
	<frameset cols="*,565px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
		<!--検索部分のファイル指定(上中)-->
		<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	<!--明細部分のファイル指定(中)-->
	<frame name="fraKensakuJouken" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	<!--明細部分のファイル指定(下)-->
	<frame name="fraMeisai" scrolling="yes" src="../null.asp" marginheight="5px" marginwidth="5px">
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>
</html>
<%
End Sub
%>





