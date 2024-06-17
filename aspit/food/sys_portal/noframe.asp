<!-- Rev 24.6.17 noframe.asp-->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include.asp"-->
<!--#INCLUDE FILE="../common_t/fcTenpoSelect/fcTenpoSelect.asp"-->
<!--#INCLUDE FILE="../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="MenuHead_vbs.asp"-->
<!--#INCLUDE FILE="MenuHead_html.asp"-->
<!--#INCLUDE FILE="MenuHead_js.asp"-->
<!--#INCLUDE FILE="MenuCategory_vbs.asp"-->
<!--#INCLUDE FILE="MenuCategory_html.asp"-->
<!--#INCLUDE FILE="MenuCategory_js.asp"-->
<%
	
	'---------------------------------------------
	' ヘッダ部の表示用データ取得
	'---------------------------------------------
	If afHeaderMain() = False Then
		Call asErrorHtml_NoFrame(agintHeader_SystemId, agintHeader_ErrorCd)
		Response.End()
	End If
	
	'---------------------------------------------
	' カテゴリ部の表示用データ取得処理
	'---------------------------------------------
	If asCategoryMain() = False Then
		Call asErrorHtml_NoFrame(agintCategory_SystemId, agintCategory_ErrorCd)
		Response.End()
	End If
	
	
	'---------------------------------------------
	' HTML出力
	'---------------------------------------------
	Call asCreateHTML()
	
%>

<%
Sub asCreateHTML()
'************************************************************************
'*  関数名		: Sub asCreateHTML()
'*  機能概要	: フレーム無し画面用のHTMLを作成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: 2011/04/26 Ver 001 版数を001とする by 鈴木
'*  更新履歴	: Rev 12.10.22 Android4対応 by 田坂
'*				: Rev 12.11.06 新iOS対応 by 高木
'*              : Rev 20.3.13  No.118 縦に長いスマホ画面で各ポータル画面で余白が出来てしまう(help-5385) by 川村
'************************************************************************
Dim xHeight
	
	'-- メニュー別ポータル画面表示部のheight制御
	If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
		'-- iPhone
		xHeight = "calc(100% - 340px)" //残りのdivの高さ分上に
	Else
		'-- Android携帯
		xHeight = "100%"
	End If

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<title><%= agstrDefault_HeaderTitle%></title>
<link rel="StyleSheet" type="text/css" href="ss_noframe.css">
<link rel="StyleSheet" type="text/css" href="<%= Request("hidCssFilePass")%>">
<link rel="StyleSheet" type="text/css" href="../common_t/ss_common.css">
<script type="text/javascript" src="../common/javascript/jquery.js"></script>
<script type="text/javascript" src="../common_t/js_common.js"></script>
<%
Call csIncludeCommonJavascriptHtmlHeaderMain(False)
Call csCreateTenpoMultiSearchForPortalIncludeHtml()
Call asCategoryJavascript_ForSmartPhone()
Call asHeaderJavascript_ForSmartPhone()
%>

</head>
<%'メニューボタンを前回表示状態と同じにする%>
<%If CStr(Request.Cookies("toggleHideFlag")) = "1" Then%>
<body onload="asToggleHeader();">
<%Else%>
<body>
<%End If%>

<div id="idDivWrapper" style="height:100%;width:100%">

	<%'上部メニューボタン表示部(初期非表示)%>
	<div id="idMenuButton1Wrapper" class="MenuButtonArea" style="display:none">
		<%Call asHeaderHtml_ForSmartPhone()%>
	</div>
	<%'ヘッダ情報表示部%>
	<div id="idHeadWrapper" class="HeadeInfoArea">
		<%Call asHeaderInfoHtml_ForSmartPhone()%>
	</div>

	<%'カテゴリボタン表示部%>
	<div id="idCategoryButtonWrapper">
		<%Call asCategoryHtml_ForSmartPhone()%>
	</div>

	<%'メニュー別ポータル画面表示部%>
	<iframe id="idPortalWrapper" name="PortalWrapper" style="width:100%; height:<%= xHeight %>; border:none; padding:0 0 0 0;" src="<%= Request("hidPortalPagePass")%>">
	</iframe>
	
    <%'フッター表示のためのダミー表示部%>
    <div style="height:400px;"></div>

	<%'下部メニューボタン表示部%>
	<div id="idMenuButton2Wrapper" class="MenuButtonArea" style="position: fixed; bottom: 0; width: 100%;">
		<%Call asHeaderHtml_ForSmartPhone()%>
	</div>
	
</div>

<%
'共通使用div読込み用
Call csCommonDivHtml_NoFrame()
%>

</body>
</html>
<%
End Sub
%>