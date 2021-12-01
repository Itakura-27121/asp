<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/include_ForOld.asp"-->
<%	'新系互換のための共通JavaScript読み込み
	Call csIncludeCommonJavascriptHtmlHeader_ForOld()
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレーム分割
'*  備考        :
'*  更新履歴    : 2002/09/12 Ver 001 版数を001とする  by 宮城
'*              : 2006/03/22 Ver 6.3.22 店舗メニューアップロードが行えないバグ修正 by 山村
'*              : 2006/07/10 Rev 6.7.13 アップロードファイル名称の判定を厳密化 by 安倍
'*              : 2007/04/13 Rev 7.4.13 ダウンロード機能追加 by 山村
'*              : 2010/01/26 Rev 10.1.26 閉店店舗対応 by M.Iiduka
'*              : 2010/12/09 Rev 10.12.9 固定長ﾀﾞｳﾝﾛｰﾄﾞ機能追加　by 神田
'*              : 2011/08/05 Rev 11.8.5 CSVのみ出力可能の場合にJavascriptエラーが発生するバグを修正 by 鈴木
'*              : 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
'*              : Rev 12.6.27 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>店舗メニューアップロード</title>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
	SESSION("PROCID") = "TMF990"	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
		<frameset rows="140px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<frameset cols="*,460px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
				<!--タイトル部分のファイル指定(上左)-->
				<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上中)-->
				<frame name="fraSerch" scrolling="no" src="serch.asp" marginheight="5px" marginwidth="5px">
				<!--コマンド部分のファイル指定(上右)-->
				<frame name="fraCommand" scrolling="auto" src="command.asp" marginheight="5px" marginwidth="5px">
			</frameset>
			<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="295px,*">
			<!--更新対象店舗部分のファイル指定(中)-->
				<frame name="fraTenpo" scrolling="no" src="../null.asp" marginheight="0px" marginwidth="0px">
			<!--一覧部分のファイル指定(中)-->
				<!--一覧部分のファイル指定(下)-->
				<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="0px" marginwidth="0px">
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
