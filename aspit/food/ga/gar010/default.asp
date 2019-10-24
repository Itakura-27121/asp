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
'*  ファイル名	: default.asp
'*  版数			: 001
'*  機能概要		: 初期画面を表示
'*  備考			:
'*  更新履歴		: 2001/08/02 Ver 001 版数を001とする  by 田中
'*  　　　　		: 2002/01/10 Rev.1.4.1   B_日別実働時間F→VA_日別実働時間に変更 By J.Y
'*  更新履歴		: 2002/04/10 Rev 1.4.2   ｸｰﾎﾟﾝ差額の計算修正  by 宮城
'*  　　　　		: 2002/04/24 Rev.1.5.2   ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*  更新履歴		: 2002/05/01 Rev 1.5.2   年度の取得関数変更  by 宮城
'*                  : 2002/05/30 Rev 1.5.2   年度の取得部分変更  by 中本
'*  更新履歴		: 2002/06/13 Rev 1.5.2   店舗開店日・閉店日追加対応  by 宮城
'*  更新履歴		: 2002/06/13 Rev 1.6.2   店舗開店日・閉店日とりあえずｺﾒﾝﾄ　支払明細を表示  by 山村
'*  更新履歴		: 2003/02/26 Rev 1.6.3   年度チェックをコメント化  by 不老
'*  更新履歴		: 2003/05/26 Rev 3.6.16  初期表示日付を変更  by 山村
'*  更新履歴		: 2005/02/14 Rev 5.2.14  任意支払項目計算対応・AR2化  by toho大森
'*  更新履歴　　	: 2005/02/23 Rev 5.2.23  FC対応版統合  by toho大森
'*  更新履歴　　	: 2005/04/19 Rev 5.4.19  端数値引部修正  by 山村
'*  更新履歴　　	: 2006/11/20 Rev 6.11.21 クレジット明細を下部（チケット売上）に表示できる機能追加 by 安倍
'*  更新履歴　　	: 2007/04/02 Rev 7.4.2   ﾁｹｯﾄが10個を超えた場合のバグ修正 by 山村
'*  更新履歴　　	: 2007/05/08 Rev 7.5.8   月度指定時の累計のFROM月の取得部バグ修正 by 山村
'*  更新履歴        : 2008/01/10 Rev 8.1.10  SQLServer2005での動作時の不具合に対応 by 安倍
'*  更新履歴        : 2008/08/25 Rev 8.8.25  FROM-TOの範囲を1日間にした場合の不具合修正 by M.Iiduka
'*  更新履歴      　: 2008/11/05 Rev 8.11.05 支払区分取得部修正 by Yamamura
'*  更新履歴      　: 2009/09/25 Rev 9.9.25  10件以上のﾁｹｯﾄ表示に対応、閉店店舗対応 by 鈴木
'*  更新履歴　      : 2010/02/08 Rev 10.2.08 ｻﾞｰ、SVR対応、帳票SVF化対応 by 大庭
'*  更新履歴　　　　: 2011/02/08 Rev 11.2,8  総売上表示対応 by 神田
'************************************************************************
%>
<html>
<!-- Revision 11.2,8 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>売上日報</title>
</head>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<%
	SESSION("PROCID") = "GAR010"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	' ユーザ使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	%>
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,390px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--プレビュー部分のファイル指定(上中)-->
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
