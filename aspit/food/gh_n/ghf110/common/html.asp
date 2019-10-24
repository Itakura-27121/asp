<%
'************************************************************************
'*  ファイル名　  : html.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通レイアウト
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/31 Ver 001 新規作成 by 鈴木
'*  　　　　　　　: Rev 11.11.9 ﾏﾙﾁ端末対応 by 神田
'************************************************************************
%>

<%
Sub asHTMLHeaderKensaku_Webkit()
'************************************************************************
'*  関数名		: Sub asHTMLHeader_Webkit() 
'*  版数		: 001
'*  機能概要	: 検索画面ヘッダHTML文作成(Webkitブラウザ用)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<title>週間発注入力検索</title>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavascriptHtmlHeader()%>
<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
<%
End Sub
%>




<%
Sub asHTMLHeaderMeisai_Webkit()
'************************************************************************
'*  関数名		: Sub asHTMLHeaderMeisai_Webkit() 
'*  版数		: 001
'*  機能概要	: 明細画面ヘッダHTML文作成(Webkitブラウザ用)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/24 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no" />
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<title>週間発注入力</title>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<script src="../../common/javascript/check.js"></script>
<link rel="StyleSheet" type="text/css" href="<%= ORDER_STYLESHEET%>">
<%
	'iScroll用スクリプト
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Call csHTMLiScrollScript(56, 56)
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏﾎ
		Call csHTMLiScrollScript(53, 35)
	End If

End Sub
%>



<%
Sub asHTMLReturnForm_Webkit()
'************************************************************************
'*  関数名　　: Sub asHTMLReturnForm_Webkit() 
'*  版数　　　: 001
'*  機能概要　: 戻るフォームの作成(Webkit向け)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 新規作成 by 鈴木
'************************************************************************
%>
<%'ﾄｯﾌﾟ画面に戻る%>
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmBackTop" target="_self" onsubmit="return false">
</form>
<%'ﾒﾆｭｰ画面に戻る%>
<form action="../../menu/default.asp?hidMenuType=<%=Session("WK_ComType")%>" method="POST" name="frmBackMenu" target="_self">
</form>
<%'発注条件設定に戻る%>
<form action="../ghf010/default.asp" method="POST" name="frmBackHacchuShitei" target="_self">
</form>

<%'検索画面に戻る%>
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
  'ﾀﾌﾞﾚｯﾄ%>
	<form action="kensaku_ipad.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
  'ｽﾏｰﾄﾌｫﾝ%>
	<form action="kensaku_iphone.asp" method="POST" name="frmBackKensaku" target="_self">
<%End If%>
	<input type="hidden" name="hidTenpoCd"    value="<%= aglngTenpoCd%>" />
	<input type="hidden" name="hidBaseDay"    value="<%= agstrBaseDay%>" />
	<input type="hidden" name="hidHattyuDay"  value="<%= agstrHattyuDay%>" />
	<input type="hidden" name="hidBumonCd"    value="<%= aglngBumonCd%>" />
	<input type="hidden" name="hidHBunruiCd"  value="<%= Request("hidHBunruiCd")%>">
	<input type="hidden" name="hidSyokiHyoji" value="<%= Request("hidSyokiHyoji")%>">
	<input type="hidden" name="hidTenpoKbn"   value="<%= agintTenpoKbn%>">
	<input type="hidden" name="hidKamokuCd"   value="<%= aglngKamokuCd %>">
	<input type="hidden" name="hidFlgGhf010"  value="<%= Request("hidFlgGhf010") %>">
	<input type="hidden" name="hidTenpoNm"    value="<%= Request("hidTenpoNm")%>">
	<input type="hidden" name="selHBunrui"    value="<%= Request("selHBunrui") %>">
	<input type="hidden" name="selShiiresaki" value="<%= Request("selShiiresaki") %>">
	<input type="hidden" name="selDaibunrui"  value="<%= Request("selDaibunrui") %>">
	<input type="hidden" name="txtSyokuzai"   value="<%= Request("txtSyokuzai") %>">
	<input type="hidden" name="txtCalender"   value="<%= Request("txtCalender") %>">
	<input type="hidden" name="hidPhase"      value="<%= Request("hidPhase") %>">
	<input type="hidden" name="hidDispJyoken" value="<%= Request("hidDispJyoken")%>">
</form>

<%
End Sub
%>
