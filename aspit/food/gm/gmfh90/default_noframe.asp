<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="0common_vbscript.asp"-->
<!--#INCLUDE FILE="title_main.asp"-->
<!--#INCLUDE FILE="kensaku_main.asp"-->
<!--#INCLUDE FILE="command_main.asp"-->
<!--#INCLUDE FILE="meisai_main.asp"-->
<%
'************************************************************************
'*	ファイル名		: default_noframe.asp
'*	版数			: 001
'*	機能概要		: 食材在庫情報管理マスタ：フレーム無し
'*	備考			: 実験的に作成
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************

	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	版数			: 001
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************

	'コントロール処理
	Call asControl_Title()
	Call asControl_Kensaku()
	Call asControl_Command()

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_HEADER_TITLE %></title>
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script src="../../common/javascript/calender.js"></script>
<script src="../../common/javascript/jquery.js"></script>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

var _fraKensaku = self;
var _fraMeisai = self;

<%'検索ブロック関連%>
//onload処理
<%	Call as_asjOnloadKensaku %>

//クッキーから値を取得して画面に設定
<%	Call as_asjLoadCookieData %>

//画面の値をクッキーに保存
<%	Call as_asjSaveCookieData %>

//曜日設定処理（最終更新日）
<%	Call as_asjSetWeekdayName %>

//カレンダーボタン押下処理（最終更新日）
<%	Call as_asjSetCalender %>

//日付のクリア
<%	Call as_asjClearDate %>

<%'コマンドブロック関連%>
//プログラム終了確認
<%	Call as_asjAskEnd %>

//検索ボタン押下時の処理
<%	Call as_asjOnclick_Kensaku %>

//更新ボタン押下時の処理
<%	Call as_asjOnclick_Koushin %>

//コマンドボタン無効化フラグ
var imageDisabled = new Array();
imageDisabled["imgKensaku"] = false;
imageDisabled["imgKoushin"] = true;
imageDisabled["imgTop"] = false;
imageDisabled["imgTop"] = false;

//コマンドボタン画像配列
var normalImage = new Array();
var onMouseImage = new Array();
var disableImage = new Array();
normalImage["imgKensaku"] = "../images/kensakukaishi.gif";
onMouseImage["imgKensaku"] = "../images/kensakukaishi_on.gif";
disableImage["imgKensaku"] = "../images/kensakukaishi_disable.gif";
normalImage["imgKoushin"] = "../images/koushin.gif";
onMouseImage["imgKoushin"] = "../images/koushin_on.gif";
disableImage["imgKoushin"] = "../images/koushin_disable.gif";
normalImage["imgMenu"] = "../images/menu.gif";
onMouseImage["imgMenu"] = "../images/menu_on.gif";
disableImage["imgMenu"] = "../images/menu_disable.gif";
normalImage["imgTop"] = "../images/top.gif";
onMouseImage["imgTop"] = "../images/top_on.gif";
disableImage["imgTop"] = "../images/top_disable.gif";

//コマンドalt配列
var normalAlt = new Array();
var disableAlt = new Array();
normalAlt["imgKensaku"] = "検索";
disableAlt["imgKensaku"] = "検索不可";
normalAlt["imgKoushin"] = "更新";
disableAlt["imgKoushin"] = "更新不可";
normalAlt["imgMenu"] = "ﾒﾆｭｰに戻る";
disableAlt["imgMenu"] = "";
normalAlt["imgTop"] = "検索";
disableAlt["imgTop"] = "";

//コマンド画像の変更処理
<%	Call as_asjChangeImage %>

//コマンドボタンの有効化処理
<%	Call as_asjEnableImage %>

//コマンドボタンの無効化処理
<%	Call as_asjDisableImage %>

//日付妥当性チェック
<%	Call csFuncChkDate %>

//食材コードチェック
<%	Call csFuncChkSyokuzaiCd %>

//数値大小比較チェック
<%	Call csFuncNumcompare %>

//文字数をカウント(全角は2文字)
<%	Call csFuncChkLength %>

//SQL文チェック
<%	Call csFuncChkSQL %>
//-->
</script>
<%	'クッキー操作関数 %>
<%	Call csGetCookie %>
<%	Call csSetCookie %>
<%
	If Not(afIsKigyoLogin()) Then
		'仕入先時
		Call csChgSecondListValue
		
		'第２リストVALUE値格納配列名
		cgstrSecondValueNm	= "valDaibunrui"
		'第２リスト名称格納配列名
		cgstrSecondTextNm = "txtDaibunrui"
		'第２リスト(第１毎)の件数格納配列名
		cgstrSecondCountNm	= "cntDaibunrui"
		'配列セット(第１リスト:企業)
		call csMoveArray(apstrKigyoListTbl, cgintFirst)
		'配列セット(第２リスト:大分類)
		call csMoveArray(apstrDaibunruiListTbl, cgintSecond)
		'JavaScript配列セット
		call csMakeSecondArray(SQL_SUCCESS, apintKigyoListCnt, 0, 0, 1, 2)
	End If
%>
</head>
<body>
<div style="margin:0px; padding:0px; width:100%; height:100%">
	<div id="divHead" style="border: 2px solid black; height:235px;">
		<div id="divTitle" style="border: 2px solid red; width:230px; float:left;">
		<%	Call asMake_Html_Title() %>
		</div>
		<div id="divKensaku" style="border: 2px solid blue; width:220px; float:left;">
		<%	Call asMake_Html_Kensaku() %>
		</div>
		<div id="divCommand" style="border: 2px solid green; width:120px; float:right; vertical-align:middle;">
		<%	Call asMake_Html_Command() %>
		</div>
	</div>
	<div id="divMeisai" style="border: 2px solid black; width:100%;">
		<iframe name="fraMeisai" src="../null.asp" width="100%" height="400px"></iframe>
	</div>
</div>
</body>
</html>
<%
End Sub
%>
