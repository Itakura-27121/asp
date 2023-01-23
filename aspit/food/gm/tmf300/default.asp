<%@ Language=VBScript %>
<% Option Explicit %>
<!--Rev 23.1.20 -->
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
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/17 Ver 001 版数を001とする  by 山村
'*              : 2002/10/23 Ver 002 新・旧追加  by 宮城
'*              : 2005/05/27 Ver 003 名称の桁数変更30桁→50桁 by 山村
'*              : 2006/08/30 Ver 004 メニュー分類対応 by 山村
'*              : 2010/02/12 Rev 10.2.12 原価/原価率税抜き計算機能追加 by M.Iiduka
'*              : 2010/12/09 Rev 10.12.09 更新時、ﾒﾆｭｰ部門が絞り込まれない不具合対応 by M.Iiduka
'*              : 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
'*              : 2012/05/10 Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 17.7.6 No.17_035  店舗メニューマスタ削除機能の本部利用可(s-693) by 豊永
'*              : Rev 18.5.15  タイムアウトエラー改善(help-2489) by 末永
'*              : Rev 19.10.10 No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 廣瀬
'*              : Rev 19.10.17 No.18_015 再計算の消費税率区分対応 by 八太
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.9.21  V2A9-402 メニューマスタ画面における削除エラーの改修 by 大隈 
'*              : Rev 23.1.20  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニューマスタ</title>
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</SCRIPT>

<%
	SESSION("PROCID") = "TMF300"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset cols="270px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,65px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--検索部分のファイル指定(左上)-->
			<frame name="fraList" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand" scrolling="no" src="../null.asp" marginheight=5px marginwidth=5px>
		</frameset>
		<frameset rows="60px,*" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(右上)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight=5px marginwidth=5px>
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight=5px marginwidth=5px>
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
