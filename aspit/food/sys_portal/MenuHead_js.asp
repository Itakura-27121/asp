<!-- Rev 11.4.25 MenuHeader_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>


<%
Sub asHeaderJavascript()
'************************************************************************
'*  関数名		: Sub asHeaderJavascript() 
'*  機能概要	: ヘッダ画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Call csSetCookie()
	Call csGetCookie()
%>
<script type="text/javascript">
<!--
//$functionで行っていた処理をonload(asOnloadFnc)に移行
//safariでのヘッダー部分表示対応   by tamura
function asOnloadFnc(){
	// 前回toggle非表示時は今回初期表示も非表示
	<%If CStr(Request.Cookies("toggleHideFlag")) = "1" Then%>
	asToggleHeader()
	<%End If%>
}

// 表示切替実行
function asToggleHeader() {
	// 画像表示を切替
	$(".ImgSystemMenuIcon").toggle();
	$(".ImgCompanyLogo").toggle();
	$(".ImgSystemMenuTitle").toggle();
	$(".ImgToggleButton").toggle();
	// フレームの高さ調整
    asAjastParentFrameRows();
    // 現在の状態をクッキー保存
    if ($(".ImgSystemMenuIcon").css("display") == "none") {
		csSetCookie("toggleHideFlag", "1");
    } else {
		csSetCookie("toggleHideFlag", "0");
    }
}

// parentのフレーム高さを調整
function asAjastParentFrameRows() {
	var xHeight = $("#idHeadWrapper").height();
    parent.document.getElementById("idFramesetHeader").rows = xHeight + "px,*";
}

// システム遷移
function afChangeSystem(xLinkURL, xLinkTitle) {
	if (xLinkURL == '') {
		if (confirm("ウィンドウを閉じます。よろしいですか？") == true) {
			top.window.opener = "_dummy";
			top.window.close();
		}
	} else {
		if (xLinkTitle != 'ＴＯＰ') {
			xLinkTitle = xLinkTitle + "ポータル";
		}
		if (confirm(xLinkTitle + "ページへ移動します。よろしいですか？") == true) {
			top.location.href = xLinkURL;
		}
	}
}

// -->
</script>
<%
End Sub
%>


<%
Sub asHeaderJavascript_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asHeaderJavascript_ForSmartPhone() 
'*  機能概要	: ヘッダ部のJavascriptを生成する(フレーム無し)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Call csSetCookie()
%>
<script type="text/javascript">
<!--

var apintHeader_ToggleHideFlag = 0;

// ヘッダ情報の表示切替実行
function asToggleHeader() {
	$("#idPortalWrapper").toggle(50);
	$("#idPortalWrapper").toggle(50);
	$(".ImgToggleButton").toggle(50);
	$(".MenuButtonArea").toggle(50);
	// フラグをセット
	if (apintHeader_ToggleHideFlag == 0) {apintHeader_ToggleHideFlag = 1;} else {apintHeader_ToggleHideFlag = 0;}
	// 現在の状態をクッキー保存
	csSetCookie("toggleHideFlag", "" + apintHeader_ToggleHideFlag);
}

// システム遷移
function afChangeSystem(xLinkURL, xLinkTitle) {
	if (xLinkURL == '') {
		if (confirm("ウィンドウを閉じます。よろしいですか？") == true) {
			top.window.opener = "_dummy";
			top.window.close();
			window.open("about:blank","_top").close();
		}
	} else {
		if (xLinkTitle != 'ＴＯＰ') {
			xLinkTitle = xLinkTitle + "ポータル";
		}
		if (confirm(xLinkTitle + "ページへ移動します。よろしいですか？") == true) {
			top.location.href = xLinkURL;
		}
	}
}

// -->
</script>
<%
End Sub
%>