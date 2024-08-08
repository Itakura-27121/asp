<!-- Rev 24.7.25 MenuCategory_html.asp -->
<!--#INCLUDE FILE="../../drillDown.asp"-->

<%
Sub asCategoryHtml()
'************************************************************************
'*  関数名		: Sub asCategoryHtml() 
'*  機能概要	: システムサブメニューのボタンリストのHTMLを作成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'*				: Rev 12.1.24 スクロールが出ないように修正 by 吉村
'*				: Rev 24.6.17 V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'*				: Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Dim xBodyAttr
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
Call csIncludeCommonJavascriptHtmlHeaderMain(False)
Call asCategoryJavascript
Call csDelCookieDdown
%>
</head>
<%
	xBodyAttr = ""
	xBodyAttr = xBodyAttr & "onload=""afInitParentFrameCols();"""
	If cfEqDeviceType(G_CON_DEVICE_PC) Then
		xBodyAttr = xBodyAttr & " onresize=""afAjastParentFrameCols();"""
	End If
	xBodyAttr = xBodyAttr & " style=""background-image:url('" & G_CON_IMG_BG_FOLDER & Request("hidBackImageCategory") & "'); border-left: 0; border-right: 0;"""
%>
<body <% = xBodyAttr %>>

<%'******** 常時表示部 ********%>
<div id="idCategoryWrapper" style="height:100%;width:100%">
	
	<%'システムメニューアイコン表示部%>
	<div id="idSysMenuIconArea" class="SysMenuIconArea">
		<%For xIdx = 0 To UBound(agarrCategory_SystemMenuList, 2)%>
		<img class="ImgSysSubMenuIcon_On  img_button" id="idImgSubMenuOn_<%= agarrCategory_SystemMenuList(0, xIdx)%>"  src="<%= G_CON_IMG_PORTAL_FOLDER & agarrCategory_SystemMenuList(1, xIdx)%>" alt="<%= agarrCategory_SystemMenuList(3, xIdx)%>" onclick="afChgCurrentSysMenu(<%= agarrCategory_SystemMenuList(0, xIdx)%>);">
		<img class="ImgSysSubMenuIcon_Off img_button" id="idImgSubMenuOff_<%= agarrCategory_SystemMenuList(0, xIdx)%>" src="<%= G_CON_IMG_PORTAL_FOLDER & agarrCategory_SystemMenuList(2, xIdx)%>" alt="<%= agarrCategory_SystemMenuList(3, xIdx)%>" onclick="afChgCurrentSysMenu(<%= agarrCategory_SystemMenuList(0, xIdx)%>);">
		<%Next%>
	</div>
	
	<%'メニューリスト表示部%>
	<%
	For xIdx = 0 To UBound(agarrCategory_SystemMenuList, 2)
		Call asCategoryHtml_MenuList(agarrCategory_SystemMenuList(0, xIdx))
	Next
	%>
	
	<%'float解除%>
	<div style="clear:both;">
	</div>
	
	<%'メニュー起動用フォーム%>
	<form action method="POST" name="frmLocation" onsubmit="return false" target="fraMenu" style="display:none">
		<input type="hidden" name="hidStartMode" value="1">
	</form>
	<%'ポップアップ起動用フォーム%>
	<form action method="POST" name="frmPopUp" onsubmit="return false" target="subWindow" style="display:none">
		<input type="hidden" name="hidStartMode" value="2">
	</form>

</div>

<%'【POPUP】パスワード入力部%>
<div id="idPasswordRequestArea" class="PopupWrapper PasswordRequestArea">
	<div valign="center" class="MenuListArea_CloseButtonLine">
		<img class="MenuListArea_CloseButton PopupCloser img_button" alt="閉じる" src="<%= Replace(G_CON_IMG_BTN_CLOSE_LAYER, "../../", "../")%>">
	</div>
	
	<table width="96%">
	<tr height="20px">
		<td colspan="2">
			<span id="idSpanPasswordMessage" style="color:red;"></span>
		<td>
	</tr>
	<tr>
		<td width="85%">
			<table style="border:solid 1px black; text-align:center; width:100%; background-color:pink;">
			<tr>
				<td width="25%">パスワード</td>
				<td width="*"><input type="password" id="idPasswordInput" maxlength="20" style="width:100%"></td>
			</tr>
			</table>
		</td>
		<td width="*" style="text-align:center; color:blue; font-weight:bold;">
			<img class="img_button" alt="認証" src="<%= Replace(G_CON_IMG_ICON_PASSWORD, "../../", "../")%>" style="width:40px; height:40px; display:block; margin-bottom:5px;" onclick="afOnClickPasswordKey();">
			認証
		</td>
	</tr>
	</table>
</div>

<%
'共通使用div読込み用
Call csCommonDivHtml()
%>

</body>
</html>
<%	
End Sub

Sub asCategoryHtml_MenuList(xSysMenuId)
'************************************************************************
'*  関数名      : Sub asCategoryHtml_MenuList() 
'*  機能概要    : 指定システムサブメニューのメニューリストHTMLを作成する
'*  引数        : xSysMenuId : システムメニューID
'*  備考        : 
'*  更新履歴    : Rev 11.4.25 新規作成 by 鈴木
'*              : Rev 12.9.25 メニューボタンのマウスオーバー時にヒント表示 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSysSubMenuId
	xSysSubMenuId = ""
%>
<div id="idMenuListArea_<%= xSysMenuId%>" class="MenuListArea">
	<div valign="center" class="MenuListArea_CloseButtonLine">
		<img class="MenuListArea_CloseButton img_button" alt="閉じる" src="<%= Replace(G_CON_IMG_BTN_CLOSE_LAYER, "../../", "../")%>" onclick="afInitialDisplay();">
	</div>
	<%
	'機能メニュー配列ごとに処理を実行
	For xIdx = 0 To UBound(agarrCategory_MenuList, 2)
		'指定システムメニューと一致する場合のみ処理を実行
		If agarrCategory_MenuList(0, xIdx) = xSysMenuId Then
			'システムサブメニューのブレイク時はヘッダを出力
			If xSysSubMenuId <> agarrCategory_MenuList(1, xIdx) Then
				'初回ではない場合、float解除等メニューボタン表示に必要な後処理を出力
				If xSysSubMenuId <> "" Then
				%>
		<div style="clear:both;">
		</div>
	</div>	<%'← class=MenuListArea_MenuButtonLineのdivを閉じる%>
				<%
				End If
				xSysSubMenuId = agarrCategory_MenuList(1, xIdx)
				%>
	<div class="MenuListArea_SysSubMenuLine">
		<%= agarrCategory_MenuList(2, xIdx)%>
	</div>
	<div class="MenuListArea_MenuButtonLine">
				<%
			End If
			'機能メニュー遷移ボタンを表示
			%>
		<div class="MenuListArea_MenuButton HandCursole" onclick="agMenuButtonOffsetTop=this.offsetTop; afOnClickMenuButton(<%= xSysMenuId%>, '<%= agarrCategory_MenuList(4, xIdx)%>', <%= agarrCategory_MenuList(5, xIdx)%>, <%= agarrCategory_MenuList(6, xIdx)%>);csDelCookieDdown();">
			 <hidden value="<%= agarrCategory_MenuList(7, xIdx)%>">
			 <table style="width:100%"><tr><td><%= agarrCategory_MenuList(3, xIdx)%></td></tr></table>
		</div>
			<%
		End If
	Next
	%>
		<div style="clear:both;">
		</div>
	</div>	<%'← class=MenuListArea_MenuButtonLineのdivを閉じる%>
</div>	<%'← class=MenuListAreaのdivを閉じる%>
<%
End Sub
%>







<%
Sub asCategoryHtml_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asCategoryHtml_ForSmartPhone() 
'*  機能概要	: システムサブメニューのボタンリストのHTMLを作成する(フーム不使用ページ向け)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
%>

<%'******** 常時表示部 ********%>
<div id="idCategoryWrapper" style="width:100%; padding-top:10px;padding-bottom:10px; background-image:url('<%= G_CON_IMG_BG_FOLDER & Request("hidBackImageCategory")%>');">
	
	<%'システムメニューアイコン表示部%>
	<div id="idSysMenuIconArea" class="SysMenuIconArea">
		<%For xIdx = 0 To UBound(agarrCategory_SystemMenuList, 2)%>
		<img class="ImgSysSubMenuIcon_On " id="idImgSubMenuOn_<%= agarrCategory_SystemMenuList(0, xIdx)%>"  src="<%= G_CON_IMG_PORTAL_FOLDER & agarrCategory_SystemMenuList(1, xIdx)%>" onclick="afChgCurrentSysMenu(<%= agarrCategory_SystemMenuList(0, xIdx)%>);">
		<img class="ImgSysSubMenuIcon_Off" id="idImgSubMenuOff_<%= agarrCategory_SystemMenuList(0, xIdx)%>" src="<%= G_CON_IMG_PORTAL_FOLDER & agarrCategory_SystemMenuList(2, xIdx)%>" onclick="afChgCurrentSysMenu(<%= agarrCategory_SystemMenuList(0, xIdx)%>);">
		<%Next%>
		<%'float解除%>
		<div style="clear:both;">
		</div>
	</div>
	
	<%'メニューリスト表示部%>
	<%
	For xIdx = 0 To UBound(agarrCategory_SystemMenuList, 2)
		Call asCategoryHtml_MenuList_ForSmartPhone(agarrCategory_SystemMenuList(0, xIdx))
	Next
	%>
		
</div>

<%'【POPUP】パスワード入力部%>
<div id="idPasswordRequestArea" class="PopupWrapper PasswordRequestArea">
	<div valign="center" class="MenuListArea_CloseButtonLine">
		<img class="MenuListArea_CloseButton PopupCloser" src="<%= Replace(G_CON_IMG_BTN_CLOSE_LAYER, "../../", "../")%>">
	</div>
	
	<table width="100%">
	<tr style="height:40px; vertical-align:middle;">
		<td colspan="2">
			<span id="idSpanPasswordMessage" style="color:red;"></span>
		<td>
	</tr>
	<tr>
		<td width="75%">
			<table style="border:solid 1px black; text-align:center; width:100%; background-color:pink;">
			<tr><td width="100%">パスワード</td></tr>
			<tr><td width="100%"><input type="password" id="idPasswordInput" maxlength="20" style="width:100%; font-size:12pt;"></td></tr>
			</table>
		</td>
		<td width="*" style="text-align:center; color:blue; font-weight:bold;">
			<img src="<%= Replace(G_CON_IMG_ICON_PASSWORD, "../../", "../")%>" style="width:40px; height:40px; display:block; margin-left:auto;margin-right:auto;" onclick="afOnClickPasswordKey();">
			認証
		</td>
	</tr>
	</table>
</div>

<%
End Sub
%>


<%
Sub asCategoryHtml_MenuList_ForSmartPhone(xSysMenuId)
'************************************************************************
'*  関数名		: Sub asCategoryHtml_MenuList_ForSmartPhone() 
'*  機能概要	: 指定システムメニューのメニューリストHTMLを作成する(スマートフォン向け)
'*  引数		: xSysMenuId : システムメニューID
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSubGroup
	xSubGroup = ""
%>
<div id="idMenuListArea_<%= xSysMenuId%>" class="MenuListArea">
	<div valign="center" class="MenuListArea_CloseButtonLine">
		<img class="MenuListArea_CloseButton" src="<%= Replace(G_CON_IMG_BTN_CLOSE_LAYER, "../../", "../")%>" onclick="afInitialDisplay();">
	</div>
	<%
	'機能メニュー配列ごとに処理を実行
	For xIdx = 0 To UBound(agarrCategory_MenuList, 2)
		'指定システムサブメニューと一致する場合のみ処理を実行
		If agarrCategory_MenuList(0, xIdx) = xSysMenuId Then
			'サブグループブレイク時はヘッダを出力
			If xSubGroup <> agarrCategory_MenuList(1, xIdx) Then
				'初回ではない場合、float解除等メニューボタン表示に必要な後処理を出力
				If xSubGroup <> "" Then
				%>
	</div>	<%'← class=MenuListArea_MenuButtonLineのdivを閉じる%>
				<%
				End If
				xSubGroup = agarrCategory_MenuList(1, xIdx)
				%>
	<div class="MenuListArea_SysSubMenuLine">
		<%= agarrCategory_MenuList(2, xIdx)%>
	</div>
	<div class="MenuListArea_MenuButtonLine">
				<%
			End If
			'機能メニュー遷移ボタンを表示
			%>
		<table class="MenuListArea_MenuButton" onclick="agMenuButtonOffsetTop=this.offsetTop; afOnClickMenuButton(<%= xSysMenuId%>, '<%= agarrCategory_MenuList(4, xIdx)%>', <%= agarrCategory_MenuList(5, xIdx)%>, <%= agarrCategory_MenuList(6, xIdx)%>);">
		<tr>
			<td width="20px"></td>
			<td width="*"><%= agarrCategory_MenuList(3, xIdx)%></td>
			<td width="20px"><img src="<%= Replace(G_CON_IMG_ICON_NEXT_MARK, "../../", "../")%>" width="20px"></td>
		</tr>
		</table>
			<%
		End If
	Next
	%>
	</div>	<%'← class=MenuListArea_MenuButtonLineのdivを閉じる%>
</div>	<%'← class=MenuListAreaのdivを閉じる%>
<%
End Sub
%>
