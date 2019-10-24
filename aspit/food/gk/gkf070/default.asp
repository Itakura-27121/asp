<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' Revision : 1.0.1 2001/08/10 by yamamura	ﾕｰｻﾞIDが出ていないのを修正(title.asp)
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/21 Ver 001 版数を001とする  by山本
'*		          : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*                : 2008/03/19 rev 8.3.19 自社仕入先CDでのソート機能追加 by 大庭
'*              　: 2012/01/16 rev 12.01.16 支払伝票自動起票機能追加 by 酒匂
'*　　  　　　　　: 2012/05/08 rev 12.5.8   仕入伝票のselectに支払ｻｲﾄが考慮されていなかったので対応 by 土井
'*                : 2019/04/08 rev 19.4.8 No.18_015 軽減税率対応(s-57) by 川浪
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<html>
<!-- Revision 19.4.8 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>支払伝票一覧</title>

</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>


<%
	SESSION("PROCID") = "GKF070"	'Insert 2001/03/16(Fri) By Yamaguchi.
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))	
	
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="170px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,500px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--検索部分のファイル指定(上右)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight=5px marginwidth=5px>
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight=5px marginwidth=0px>
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
