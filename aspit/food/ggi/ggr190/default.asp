<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*  　　　　	  : 2002/04/24 Rev 1.1.0 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  　　　　	  : 2004/10/15 Rev 4.10.15 FC判との統合  by toho大森
'*  　　　　	  : 2008/07/23 Rev 8.7.23 棚卸単位機能対応/閉店店舗対応 by M.Iiduka
'*  　　　　	  : 2009/03/16 Rev 9.3.16 棚卸複数単位対応 by 鈴木
'*  　　　　	  : 2010/02/04 Rev 10.2.4 ラベル発行機能追加 by M.Iiduka
'*  　　　　	  : 2010/03/11 Rev 10.3.11 SVF化 by M.Iiduka
'*  　　　　	  : 2011/04/20 Rev 11.4.20 ﾊﾞｰｺｰﾄﾞ出力機能追加 by 高木
'*                : Rev 13.7.25 検索条件(経費科目食材)追加対応 by 森川  
'*                : Rev 13.11.29 部門「未設定」削除、発注分類「未設定」削除＆表示方法変更 by 酒匂  
'*                : Rev 14.8.26  検索条件(半製品)追加対応 by 末永
'*                : Rev 14.10.20 記入表（３列）追加対応 by 末永
'*                : Rev 15.12.4  発注分類単一選択への変更対応 by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 15.12.4 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>棚卸記入表</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	SESSION("PROCID") = "GGR190"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="230px,*">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,730px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(上左)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(中)-->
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
