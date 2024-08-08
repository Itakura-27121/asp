<!-- Rev 24.7.25 MenuHead_html.asp -->

<%
Sub asHeaderHtml()
'************************************************************************
'*  関数名		: Sub asHeaderHtml() 
'*  機能概要	: ヘッダ部のHTMLを出力する(フレーム使用ページ向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'*				: Rev 24.6.17 V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'*				: Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
	Dim xIdx
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<link rel="StyleSheet" type="text/css" href="<%= G_CONL_CSS_FRAME%>">
<link rel="StyleSheet" type="text/css" href="<%= Request("hidCssFilePass")%>">
<link rel="StyleSheet" type="text/css" href="../common_t/ss_common.css?Rev=<%= COMMON_T_CSS_REVISION %>">
<script type="text/javascript" src="../common/javascript/jquery.js"></script>
<script type="text/javascript" src="../common_t/js_common.js?Rev=<%= COMMON_T_JS_REVISION %>"></script>
<%
Call asHeaderJavascript()
%>
</head>

<body onload="asAjastParentFrameRows();asOnloadFnc();" style="background-image:url('<%= G_CON_IMG_BG_FOLDER & Request("hidBackImageHeader")%>');background-repeat:repeat-y;">

<div id="idHeadWrapper">
	
	<%'システムメニューリンクアイコン & 会社ロゴ画像%>
	<table width="100%">
	<tr>
		<td align="left">
			<%'システムメニューリンクを順次作成%>
			<%For xIdx = 0 To UBound(agarrHeader_SystemMenuList, 2)%>
			<div class="SystemMenuIconArea">
				<img class="ImgSystemMenuIcon img_button" alt="<%= agarrHeader_SystemMenuList(2, xIdx)%>" onClick="afChangeSystem('<%= agarrHeader_SystemMenuList(3, xIdx)%>', '<%= agarrHeader_SystemMenuList(2, xIdx)%>');" src="<%= G_CON_IMG_PORTAL_FOLDER & agarrHeader_SystemMenuList(1, xIdx)%>">
				<%If CStr(agarrHeader_SystemMenuList(4, xIdx)) = "1" Then%>
				<span onClick="afChangeSystem('<%= agarrHeader_SystemMenuList(3, xIdx)%>', '<%= agarrHeader_SystemMenuList(2, xIdx)%>');" class="HandCursole CurrentSystem">
				<%Else%>
				<span onClick="afChangeSystem('<%= agarrHeader_SystemMenuList(3, xIdx)%>', '<%= agarrHeader_SystemMenuList(2, xIdx)%>');" class="HandCursole">
				<%End If%>
					<%= agarrHeader_SystemMenuList(2, xIdx)%>
				</span>
			</div>	
			<%Next%>
			<%'float解除%>
			<div style="clear:both;">
			</div>
		</td>
		<td align="right" valign="top">
			<img class="ImgCompanyLogo" src="<%= G_CON_IMG_LOGO_FOLDER & agstrHeader_LogoFileNm%>">
		</td>
	</tr>
	</table>
	
	<%'メニュータイトル画像%>
	<img class="ImgSystemMenuTitle" src="<%= G_CON_IMG_PORTAL_FOLDER & agstrHeader_MenuTitleFileNm%>">
	
	<%'セパレートライン%>
	<table class="HeaderInfoSeparateLine">
	<tr style="height:100%; width:100%;">
	    <td style="height:100%; width:100%;"></td>
	</tr>
	</table>
	<%'ユーザ情報 & Toggleボタン%>
	<table width="100%">
	<tr>
	    <td class="UserInfoText">
	        <%If agintHeader_SystemLoginKbn <> 3 Then%>
	        　企業名　：　<b><%= Session("wk_ComName")%></b>　　　店舗名　：　<b><%= Session("wk_BrcName")%></b>　　　ユーザ　：　<b><%= agstrHeader_SessionLogonId%></b>
			<%Else%>
			　企業名　：　<b><%= Session("wk_ComName")%></b>　　　ユーザ　：　<b><%= agstrHeader_SessionLogonId%></b>
			<%End If%>
	    </td>
	    <td align="right">
	        <img class="ImgToggleButton img_button" alt="画面上部を隠す" style="display:block;" onclick="asToggleHeader();" src="<%= Replace(G_CON_IMG_BTN_PORTAL_TOGGLE_UP, "../../", "../")%>">
	        <img class="ImgToggleButton img_button" alt="画面上部を表示" style="display:none;" onclick="asToggleHeader();" src="<%= Replace(G_CON_IMG_BTN_PORTAL_TOGGLE_DW, "../../", "../")%>">
	    </td>
	</tr>
	</table>
	
</div>

</body>
</html>
<%	
End Sub
%>


<%
Sub asHeaderInfoHtml_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asHeaderInfoHtml_ForSmartPhone() 
'*  機能概要	: ヘッダ情報部のHTMLを出力する(フレーム不使用ページ向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
%>

<table width="100%">
<tr>
    <td align="left"><img class="ImgSystemMenuTitle" src="<%=  G_CON_IMG_PORTAL_FOLDER & agstrHeader_MenuTitleFileNm%>"></td>
    <td align="right"><img class="ImgCompanyLogo" src="<%= G_CON_IMG_LOGO_FOLDER & agstrHeader_LogoFileNm%>"></td>
</tr>
</table>

<table width="100%">
<tr class="HeaderInfoSeparateLine">
    <td colspan="2" style="height:100%; width:100%;"></td>
</tr>
<tr>
    <td class="UserInfoText">
        　企業名：<%= Session("wk_ComName")%><br>
<%If agintHeader_SystemLoginKbn <> 3 Then%>
        　店舗名：<%= Session("wk_BrcName")%><br>
<%End If%>
        　ユーザ：<%= agstrHeader_SessionLogonId%>
    </td>
    <td align="right" valign="top">
        <img class="ImgToggleButton" style="display:block;" onclick="asToggleHeader();" src="<%= Replace(G_CON_IMG_BTN_PORTAL_TOGGLE_DW, "../../", "../")%>">
        <img class="ImgToggleButton" style="display:none;" onclick="asToggleHeader();" src="<%= Replace(G_CON_IMG_BTN_PORTAL_TOGGLE_UP, "../../", "../")%>">
    </td>
</tr>
</table>

<%
End Sub
%>


<%
Sub asHeaderHtml_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asHeaderHtml_ForSmartPhone()
'*  機能概要	: システムメニューリストのHTMLを出力する(フレーム不使用ページ向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>

<%For xIdx = 0 To UBound(agarrHeader_SystemMenuList, 2)%>
<div class="SystemMenuIconArea" onClick="afChangeSystem('<%= agarrHeader_SystemMenuList(3, xIdx)%>', '<%= agarrHeader_SystemMenuList(2, xIdx)%>');">
	<img class="ImgSystemMenuIcon" src="<%= G_CON_IMG_PORTAL_FOLDER & agarrHeader_SystemMenuList(1, xIdx)%>">
	<%If CStr(agarrHeader_SystemMenuList(4, xIdx)) = "1" Then%>
	<span class="CurrentSystem">	<%'←現在表示中のシステムメニュー%>
	<%Else%>
	<span>
	<%End If%>
		<%= agarrHeader_SystemMenuList(2, xIdx)%>
	</span>
</div>
<%Next%>

<%'float解除%>
<div style="clear:both;">
</div>

<%
End Sub
%>

