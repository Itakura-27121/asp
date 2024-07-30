<!-- Rev 24.6.17 MenuCategory_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>


<%
Sub asCategoryJavascript()
'************************************************************************
'*  関数名      : Sub asCategoryJavascript() 
'*  機能概要    : カテゴリ画面のJavascriptを生成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.4.25 新規作成 by 鈴木
'*              : Rev 12.9.25 機能説明をステータスバーに表示する処理追加 by 鈴木
'*              : Rev 18.10.3  No.18_033  日別メニュー別、時間帯別売上一覧の帳票(s-760)・PHP画面をポップアップする場合はPOSTでなくGET＆「popup=1」を追加 by 吉村
'*              : Rev 24.6.17  V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
%>
<script type="text/javascript">
<!--

var agWindow;
var agSelectedSysMenuId;
var agSelectedLinkUrl;
var agSelectedRelocateType;
var agMenuButtonOffsetTop;
var agCurrentSysMenuId;
var agTimer;
var agStatusMessage;
agCurrentSysMenuId = "";

$(function(){
	
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// メニューボタンのマウスオーバー時処理
	$(".MenuListArea_MenuButton").mouseover(function(){
		// 背景画像を変更
		$(this).css("background-image", "url('<%= G_CON_IMG_BTN_PORTAL_MENU_LIST_ON%>')");
		// ステータスバーへのコメント表示処理開始
		agStatusMessage = $("hidden", this)[0].value;
		agTimer = setInterval(afRefreshStatusMessage, 100);
    });
    // メニューボタンのマウスアウト時処理
    $(".MenuListArea_MenuButton").mouseout(function(){
		// 背景画像を変更
		$(this).css("background-image", "url('<%= G_CON_IMG_BTN_PORTAL_MENU_LIST%>')");
		// ステータスバーへのコメント表示処理解除
		clearInterval(agTimer);
		window.status = '';
    });
    <%End If%>
    
})

// ステータスバーの表示文字更新
function afRefreshStatusMessage() {
	window.status = agStatusMessage;
}

// 選択中のシステムメニューを変更する
function afChgCurrentSysMenu(xSysMenuId) {
	// ひとまず初期表示状態に戻す
	afInitialDisplay();
	// 選択中システムメニューIDをセット
	agCurrentSysMenuId = xSysMenuId;
	// 機能メニュー一覧を表示(showだとIE6でフリーズするのでtoggleを使用)
	$("#idMenuListArea_" + xSysMenuId).toggle();
	// フレームサイズ調整
	afAjastParentFrameCols();
	
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// メインフレームの画面を非表示
	var xobjMain;
	xobjMain = top.fraMenu.document.getElementById("idDivMain");
	if (xobjMain != null) {
		xobjMain.style.display = "none";
	}
	<%End If%>
}

// 初期表示状態に戻す
function afInitialDisplay() {
	agCurrentSysMenuId = ""
	// 機能サブメニュー一覧を全て非表示
	$(".MenuListArea").hide();
	// パスワード入力部を非表示
	$(".PopupCloser").click();
	// フレーム幅設定
	afInitParentFrameCols();
	
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// メインフレームの画面を表示
	var xobjMain;
	xobjMain = top.fraMenu.document.getElementById("idDivMain");
	if (xobjMain != null) {
		xobjMain.style.display = "block";
	}
	<%End If%>
}

// システムメニューアイコンの表示切替
function afChangeDisplaySysMenuIcon(xSysMenuId) {
	// 全サブメニューアイコンの選択状態を一度クリア
	$(".ImgSysSubMenuIcon_On").hide();
	$(".ImgSysSubMenuIcon_Off").show();
	// 指定サブメニューアイコンを選択状態に変更
	$("#idImgSubMenuOn_" + xSysMenuId).show();
	$("#idImgSubMenuOff_" + xSysMenuId).hide();
}

// parentのフレーム幅を初期状態に戻す
function afInitParentFrameCols() {
	<%If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
	// Androidタブレットのフレームy制御バグに対応
	$("#idFramesetCategory", parent.document).children().each(function (i) {
		if ($(this).attr("id") == "idFrameCategory") {
			$(this).attr("scrolling", "no");
		}
	});
	<%End If%>
	var xWidth = $("#idSysMenuIconArea").width();
    parent.document.getElementById("idFramesetCategory").cols = xWidth + "px,*";
}

// parentのフレーム幅を調整
function afAjastParentFrameCols() {
	if (agCurrentSysMenuId != "") {
		parent.document.getElementById("idFramesetCategory").cols = "*,0px";
		$("#idMenuListArea_" + agCurrentSysMenuId).width(300); // 一度小さくする
		var xWidth = $("#idCategoryWrapper").width() - $("#idSysMenuIconArea").width()-30;
		$("#idMenuListArea_" + agCurrentSysMenuId).width(xWidth);
    }
    <%If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
    // Androidタブレットのフレームy制御バグに対応
    $("#idFramesetCategory", parent.document).children().each(function (i) {
		if ($(this).attr("id") == "idFrameCategory") {
			$(this).attr("scrolling", "auto");
		}
	});
	<%End If%>
}

// パスワードウィンドウを表示
function afDispPasswordWindow() {
	// パスワード入力部の表示準備
	afSetPasswordMessage("この機能を使用するにはパスワードを入力して認証を押下してください");
	$("#idPasswordRequestArea").css("top", agMenuButtonOffsetTop+"px");
	$("#idPasswordInput").val("");
	// パスワード入力部を擬似ポップアップ表示
	cfOpenPopup("idPasswordRequestArea");
	// テキストエリアにフォーカス
	$("#idPasswordInput").focus();
}

// 認証押下時処理
function afOnClickPasswordKey() {
	afSetPasswordMessage("認証中...");
	afAuthorization(<%= agintCategory_SystemId%>, <%= agintCategory_SessionComType%>, <%= aglngCategory_SessionKigyoCd%>, <%= agintCategory_SessionTenpoCd%>, $("#idPasswordInput").val())
}

// メニュー遷移ボタン押下時処理
function afOnClickMenuButton(xSysMenuId, xLinkUrl, xRelocateType, xNeedPassword) {
	// 押下メニュー情報を保持
	agSelectedSysMenuId = xSysMenuId;
	agSelectedLinkUrl = xLinkUrl;
	agSelectedRelocateType = xRelocateType;
		
	if (xNeedPassword == 1) {
		// パスワードが必要な場合、パスワード入力ウィンドウを表示
		afDispPasswordWindow()
	} else {
		// パスワード不要の場合、即メニュー表示
		afDisplayMenu(xLinkUrl, xRelocateType);
	}
}

// パスワードチェック処理
function afAuthorization(xSystemId, xUserKbn, xKigyoCd, xTenpoCd, xPassword) {
	$.ajax({
		  type    : "POST"
		, url     : "authorization.asp"
		, dataType: "text"
		, data    : "hidSystemId=" + xSystemId + "&hidUserKbn=" + xUserKbn + "&hidKigyoCd=" + xKigyoCd + "&hidTenpoCd=" + xTenpoCd + "&hidPass=" + xPassword
		, success : function(data) {afAjaxResult(data);}
		, error   : function(XMLHttpRequest, textStatus, errorThrown) {afAjaxConnectionError();}
	});
}
function afAjaxConnectionError() {
	afSetPasswordMessage("通信エラーが発生しました");
}
function afAjaxResult(xCode) {
	switch (xCode) {
		case "0":
			afSetPasswordMessage("入力されたパスワードが誤っています");
			break;
		case "1":
			afSetPasswordMessage("認証成功");
			afDisplayMenu(agSelectedLinkUrl, agSelectedRelocateType);
			break;
		case "10":
			afSetPasswordMessage("パスワード情報が存在しません<br>管理者に問い合わせてください");
			break;
		case "99":
			afSetPasswordMessage("処理がタイムアウトしました<br>しばらく時間を置いてから実行して下さい");
			break;
	}
}

// メニュー表示処理を実行
function afDisplayMenu(xLinkUrl, xRelocateType) {
	switch (xRelocateType) {
		case 0: // 画面全体を再読込み
			if (xLinkUrl.slice(-4) == ".asp") {
				top.location.href = xLinkUrl + "?hidStartMode=0";
			} else {
				top.location.href = xLinkUrl + "&hidStartMode=0";
			}
			break;
		case 1: // 機能フレームのみ再読込み
			document.frmLocation.action = xLinkUrl;
			document.frmLocation.submit();
			//afInitialDisplay();	//←表示対象メニューの読込み時処理で実行するように修正
			afChangeDisplaySysMenuIcon(agSelectedSysMenuId);
			break;
		case 2: // POPUP表示
			//○ポップアップ表示の実行
			//・ASP呼び出しの場合：空のwindow表示後、frmPopUp.submit()のPOSTにより表示
			//・PHP呼び出しの場合：パラメータ「popup=1」を追加したwindow.open()のGETにより表示
			//○Windowオブジェクト
			//・Androidまたはタイムレコーダーの場合：Windowオブジェクトを保持しない
			//・上記以外の場合：Windowオブジェクトを保持する（空のwindow表示前に一度閉じる）
			//○ウィンドウname
			//・タイムレコーダーの場合："TimeRecorder"
			//・上記以外の場合："subWindow"
			var url
			var option
			var jWinName = 'subWindow';
			var xLinkIsPhp = (xLinkUrl.indexOf("<%= LOAD_MAPPATH_2 %>") >= 0);
			if (window.top.name == "subWindow"){
				//自分自身のウィンドウnameがsubWindowの場合、ウィンドウnameを変更
				window.top.name = ""
			}
			<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>
			// Androidの場合 ⇒ Windowオブジェクトを保持しない
			if (xLinkUrl.indexOf('tbf230') >= 0){
				//タイムレコーダーの場合
				jWinName = 'TimeRecorder';
			}else{
				//通常
				window.open("", "subWindow").close();
			}
			option = 'toolbar=no,menubar=no,status=no,scrollbars=yes,resizable=yes'
			option = option + ',width=1000,height=2000'
			if (xLinkIsPhp) {
				var xOpenUrl = xLinkUrl + (xLinkUrl.indexOf("?") === -1 ? "?" : "&") + "popup=1";
				window.open(xOpenUrl,jWinName,option);
			} else {
				window.open('',jWinName,option);
				document.frmPopUp.target = jWinName;
				document.frmPopUp.action = xLinkUrl;
				document.frmPopUp.submit();
			}
			<%Else%>
			// Android以外の場合
			if (xLinkUrl.indexOf('tbf230') >= 0){
				//タイムレコーダーの場合
				option = 'toolbar=no,menubar=yes,location=no,status=no,scrollbars=yes,resizable=yes'
				option = option + ',width=1200,height=580'
				jWinName = 'TimeRecorder';
				if (xLinkIsPhp) {
					var xOpenUrl = xLinkUrl + (xLinkUrl.indexOf("?") === -1 ? "?" : "&") + "popup=1";
					window.open(xOpenUrl,jWinName,option);
				} else {
					window.open('',jWinName,option);
				}
			}else{
				//通常
				if (agWindow!=null){
					agWindow.close();
				}
				option = 'toolbar=no,menubar=no,status=no,scrollbars=yes,resizable=yes'
				if (xLinkIsPhp) {
					var xOpenUrl = xLinkUrl + (xLinkUrl.indexOf("?") === -1 ? "?" : "&") + "popup=1";
					agWindow = window.open(xOpenUrl,jWinName,option);
				} else {
					agWindow = window.open('',jWinName,option);
				}
			}
			if (xLinkIsPhp) {
				//submit()しない
			} else {
				document.frmPopUp.target = jWinName;
				document.frmPopUp.action = xLinkUrl;
				document.frmPopUp.submit();
			}
			<%End If%>
			
			afInitialDisplay();
			break;
	}
}

// パスワードメッセージを設定する
function afSetPasswordMessage(xMessage)
{
	$("#idSpanPasswordMessage").html(xMessage);
}

// 縦スクロール位置を取得
function getScrollPosition() {
    return (document.documentElement.scrollTop || document.body.scrollTop);
}

// -->
</script>
<%
End Sub
%>


<%
Sub asCategoryJavascript_ForSmartPhone()
'************************************************************************
'*  関数名		: Sub asCategoryJavascript_ForSmartPhone() 
'*  機能概要	: カテゴリ部のJavascriptを生成する(フレーム無し)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.4.25 新規作成 by 鈴木
'*              : Rev 18.10.3  No.18_033  日別メニュー別、時間帯別売上一覧の帳票(s-760)・PHP画面をポップアップする場合は「popup=1」を追加 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--

var agWindow;
var agSelectedSysMenuId;
var agSelectedLinkUrl;
var agSelectedRelocateType;
var agMenuButtonOffsetTop;
var agCurrentSysMenuId;
var agCurrentSysSubMenuId;
agCurrentSysMenuId = "";
agCurrentSysSubMenuId = "";

// 選択中のシステムメニューを変更する
function afChgCurrentSysMenu(xSysMenuId) {
	// ひとまず初期表示状態に戻す
	afInitialDisplay();
	// 選択中システムメニューIDをセット
	agCurrentSysMenuId = xSysMenuId;
	// 機能メニュー一覧を表示(showだとIE6でフリーズするのでtoggleを使用)
	$("#idMenuListArea_" + xSysMenuId).toggle();
}

// 初期表示状態に戻す
function afInitialDisplay() {
	agCurrentSysSubMenuId = ""
	// サブメニューアイコンは"on"を全て非表示、"off"を全て表示
	$(".ImgSysSubMenuIcon_On").hide();
	$(".ImgSysSubMenuIcon_Off").show();
	// 機能サブメニュー一覧を全て非表示
	$(".MenuListArea").hide();
	// パスワード入力部を非表示
	$(".PopupCloser").click();
}

// システムメニューアイコンの表示切替
function afChangeDisplaySysMenuIcon(xSysMenuId) {
	// 全サブメニューアイコンの選択状態を一度クリア
	$(".ImgSysSubMenuIcon_On").hide();
	$(".ImgSysSubMenuIcon_Off").show();
	// 指定サブメニューアイコンを選択状態に変更
	$("#idImgSubMenuOn_" + xSysMenuId).show();
	$("#idImgSubMenuOff_" + xSysMenuId).hide();
}

// パスワードウィンドウを表示
function afDispPasswordWindow() {
	// パスワード入力部の表示準備
	afSetPasswordMessage("この機能を使用するにはパスワードを入力して認証を押下してください");
	$("#idPasswordRequestArea").css("top", agMenuButtonOffsetTop+"px");
	$("#idPasswordInput").val("");
	// パスワード入力部を擬似ポップアップ表示
	cfOpenPopup("idPasswordRequestArea");
	// テキストエリアにフォーカス
	$("#idPasswordInput").focus();
}


// 認証押下時処理
function afOnClickPasswordKey() {
	afSetPasswordMessage("認証中...");
	afAuthorization(<%= agintCategory_SystemId%>, <%= agintCategory_SessionComType%>, <%= aglngCategory_SessionKigyoCd%>, <%= agintCategory_SessionTenpoCd%>, $("#idPasswordInput").val())
}

// メニュー遷移ボタン押下時処理
function afOnClickMenuButton(xSysMenuId, xLinkUrl, xRelocateType, xNeedPassword) {
	// 押下メニュー情報を保持
	agSelectedSysMenuId = xSysMenuId;
	agSelectedLinkUrl = xLinkUrl;
	agSelectedRelocateType = xRelocateType;
	if (xNeedPassword == 1) {
		// パスワードが必要な場合、パスワード入力ウィンドウを表示
		afDispPasswordWindow()
	} else {
		// パスワード不要の場合、即メニュー表示
		afDisplayMenu(xLinkUrl, xRelocateType);
	}
}

// パスワードチェック処理
function afAuthorization(xSystemId, xUserKbn, xKigyoCd, xTenpoCd, xPassword) {
	$.ajax({
		  type    : "POST"
		, url     : "authorization.asp"
		, dataType: "text"
		, data    : "hidSystemId=" + xSystemId + "&hidUserKbn=" + xUserKbn + "&hidKigyoCd=" + xKigyoCd + "&hidTenpoCd=" + xTenpoCd + "&hidPass=" + xPassword
		, success : function(data) {afAjaxResult(data);}
		, error   : function(XMLHttpRequest, textStatus, errorThrown) {afAjaxConnectionError();}
	});
}
function afAjaxConnectionError() {
	afSetPasswordMessage("通信エラーが発生しました");
}
function afAjaxResult(xCode) {
	switch (xCode) {
		case "0":
			afSetPasswordMessage("入力されたパスワードが誤っています");
			break;
		case "1":
			afSetPasswordMessage("認証成功");
			afDisplayMenu(agSelectedLinkUrl, agSelectedRelocateType);
			break;
		case "10":
			afSetPasswordMessage("パスワード情報が存在しません<br>管理者に問い合わせてください");
			break;
		case "99":
			afSetPasswordMessage("処理がタイムアウトしました<br>しばらく時間を置いてから実行して下さい");
			break;
	}
}

// メニュー表示処理を実行
function afDisplayMenu(xLinkUrl, xRelocateType) {
	switch (xRelocateType) {
		case 0: // 画面全体を再読込み
			if (xLinkUrl.slice(-4) == ".asp") {
				top.location.href = xLinkUrl + "?hidStartMode=0";
			} else {
				top.location.href = xLinkUrl + "&hidStartMode=0";
			}
			break;
		case 1: // 機能フレームのみ再読込み
			xLinkUrl = xLinkUrl + "?hidStartMode=1";
			$("#idPortalWrapper").attr("src", xLinkUrl);
			//$("#idPortalWrapper")[0].reload();
			afInitialDisplay();	//←表示対象メニューの読込み時処理で実行するように修正
			afChangeDisplaySysMenuIcon(agSelectedSysMenuId);
			break;
		case 2: // POPUP表示
			//○ポップアップ表示の実行
			//・ASP呼び出しの場合：パラメータ「hidStartMode=2」を追加したwindow.open()のGETにより表示
			//・PHP呼び出しの場合：パラメータ「popup=1」を追加したwindow.open()のGETにより表示
			//○Windowオブジェクト
			//・Androidの場合：Windowオブジェクトを保持しない（無意味に空windowを表示して即閉じる）
			//・上記以外の場合：Windowオブジェクトを保持する（空のwindow表示前に一度閉じる）
			//○ウィンドウname
			//・"subWindow"固定
			var url
			var option
			var xLinkIsPhp = (xLinkUrl.indexOf("<%= LOAD_MAPPATH_2 %>") >= 0);
			<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then%>
			// Androidの場合 ⇒ Windowオブジェクトを保持しない
			window.open("", "subWindow").close();
			if (xLinkIsPhp) {
				url = xLinkUrl + (xLinkUrl.indexOf("?") === -1 ? "?" : "&") + "popup=1";
			} else {
				if (xLinkUrl.slice(-4) == ".asp") {
					url = xLinkUrl + "?hidStartMode=2";
				} else {
					url = xLinkUrl + "&hidStartMode=2";
				}
			}
			option = 'toolbar=no,menubar=no,status=no,scrollbars=yes,resizable=yes'
			window.open(url,'subWindow',option);
			<%Else%>
			// Android以外の場合
			if (agWindow!=null){
				agWindow.close();
			}
			// ポップアップ表示
			if (xLinkIsPhp) {
				url = xLinkUrl + (xLinkUrl.indexOf("?") === -1 ? "?" : "&") + "popup=1";
			} else {
				if (xLinkUrl.slice(-4) == ".asp") {
					url = xLinkUrl + "?hidStartMode=2";
				} else {
					url = xLinkUrl + "&hidStartMode=2";
				}
			}
			option = 'toolbar=no,menubar=no,status=no,scrollbars=yes,resizable=yes';
			agWindow = window.open(url,'subWindow',option);
			<%End If%>
			
			afInitialDisplay();
			break;
	}
}

// パスワードメッセージを設定する
function afSetPasswordMessage(xMessage)
{
	$("#idSpanPasswordMessage").html(xMessage);
}

// 縦スクロール位置を取得
function getScrollPosition() {
    return (document.documentElement.scrollTop || document.body.scrollTop);
}

// 選択中のシステムサブメニューを変更する
function afChgCurrentSysSubMenu(xSysSubMenuId) {
	// ひとまず初期表示状態に戻す
	afInitialDisplay();
	// 選択中システムサブメニューIDをセット
	agCurrentSysSubMenuId = xSysSubMenuId
	// 指定サブメニューのアイコン表示切替
	$("#idImgSubMenuOn_" + xSysSubMenuId).show();
	$("#idImgSubMenuOff_" + xSysSubMenuId).hide();
	// 機能メニュー一覧を表示
	$("#idMenuListArea_" + xSysSubMenuId).slideDown("10");
}


// -->
</script>
<%
End Sub
%>