<%
'************************************************************************
'*	ファイル名		: command_html.asp
'*	版数			: 001
'*	機能概要		: コマンド画面関連の表示処理
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>

<%
Sub asMake_Header_Command()
'************************************************************************
'*	関数名			: Sub asMake_Header_Command
'*	版数			: 001
'*	機能概要		: HTMLヘッダの中身作成（コマンド画面用・フレーム用）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_HEADER_TITLE %></title>
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//ウィンドウ定義
var _fraKensaku = parent.fraKensaku;
var _fraMeisai = parent.fraMeisai;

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

//プログラム終了確認
<%	Call as_asjAskEnd %>

//検索ボタン押下時の処理
<%	Call as_asjOnclick_Kensaku %>

//更新ボタン押下時の処理
<%	Call as_asjOnclick_Koushin %>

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
<%
End Sub
%>

<%
Sub asMake_Html_Command()
'************************************************************************
'*	関数名			: Sub asMake_Html_Command
'*	版数			: 001
'*	機能概要		: コマンド画面のHTML作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/12 Rev 11.4.12 食材在庫情報管理マスタ by 吉村
'************************************************************************
%>
	<table height="100%" width="100%">
	<tr>
		<td align="center" valign="middle">
			<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
			<tr height="18px">
				<td align="center" nowrap>
					<a href="#" target="_self"
					 onMouseOver="asjChangeImage(imgKensaku, true)" onMouseOut="asjChangeImage(imgKensaku, false)">
					 	<img name="imgKensaku" id="imgKensaku" src="../images/kensakukaishi.gif"
					 	 width="90" height="18" border="0"
					 	 alt="検索" onclick="asjOnclick_Kensaku();" /></a></td>
			</tr>
			<tr height="18px">
				<td align="center" nowrap>
					<a href="#" target="_self"
					 onMouseOver="asjChangeImage(imgKoushin, true)" onMouseOut="asjChangeImage(imgKoushin, false)">
						<img name="imgKoushin" id="imgKoushin" src="../images/koushin_disable.gif"
						 width="90" height="18" border="0"
					 	 alt="更新不可" onclick="asjOnclick_Koushin();" /></a></td>
			</tr>
			<tr height="18px">
				<td align="center" nowrap>
					<a href="#" target="_self"
					 onMouseOver="asjChangeImage(imgMenu, true)" onMouseOut="asjChangeImage(imgMenu, false)">
						<img name="imgMenu" id="imgMenu" src="../images/menu.gif"
						 width="90" height="18" border="0"
						 alt="ﾒﾆｭｰに戻る" onclick="if(asjAskEnd()) {frmMenu.submit();}" /></a></td>
			</tr>
			<tr height="18px">
				<td align="center" nowrap>
					<a href="#" target="_self"
					 onMouseOver="asjChangeImage(imgTop, true)" onMouseOut="asjChangeImage(imgTop, false)">
						<img name="imgTop" id="imgTop" src="../images/top.gif"
						 width="90" height="18" border="0"
						 alt="topに戻る" onclick="if(asjAskEnd()) {frmTop.submit();}"></a></td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	<!--ﾒﾆｭｰ画面に戻る-->
	<form name="frmMenu" action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" target="_parent">
	</form>
	<!--ﾛｸﾞｲﾝID入力画面に戻る-->
	<form name="frmTop" action="<% = Application("Food_To_Portal") %>" method="POST" target="_parent" onsubmit="return false">
	</form>
<%
End Sub
%>
