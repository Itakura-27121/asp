<!-- meisaiInsert_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiInsert_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiInsert_Layer()
'*  機能概要    : 新規登録レイヤのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
	
	'--------------------------------------------------
	' 新規登録レイヤJS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("strKigyoCd_Insert", apblnConst_DebugMode)
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apInsertParameter;

$(function(){
	<%'ParameterObj取得 '%>
	apInsertParameter = cfCreateParameterObj("frmInsert");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idInsertLayer img.img_button").click(function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		<%' レイヤメッセージDivを非表示 '%>
		$("#idMessageBlock_Insert").hide();
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgInsert_Insert":	<%'『登録』（コマンド） '%>
				<%'入力値を検証する '%>
				if (!afValidateInput_Insert()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'登録実行 '%>
				asInsert_Insert();
				break;
			case "imgReset_Insert":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize_Insert(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
	});
	
	<%'閉じる前の確認要求(共通関数を上書き) '%>
	cfConfirmClosePopup = function() {
		var xFlgModify = false;
		if ($("#lngPrototypeCode_Insert").val() !== cfConfirmClosePopup.lngPrototypeCode_Insert) {
			xFlgModify = true;
		}
		if ($("#strPrototypeName_Insert").val() !== cfConfirmClosePopup.strPrototypeName_Insert) {
			xFlgModify = true;
		}
		if ($("input[name=intPrototypeKubun_Insert]:checked").val() !== cfConfirmClosePopup.intPrototypeKubun_Insert) {
			xFlgModify = true;
		}
		if ($("#lngPrototypeAmount_Insert").val() !== cfConfirmClosePopup.lngPrototypeAmount_Insert) {
			xFlgModify = true;
		}
		if ($("#curPrototypeRate_Insert").val() !== cfConfirmClosePopup.curPrototypeRate_Insert) {
			xFlgModify = true;
		}
		if ($("#strPrototypeFileName_Insert").val() !== cfConfirmClosePopup.strPrototypeFileName_Insert) {
			xFlgModify = true;
		}
		if ($("#strKigyoCd_Insert").val().join(",") !== cfConfirmClosePopup.strKigyoCd_Insert) {
			xFlgModify = true;
		}
		if (xFlgModify) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};
	cfConfirmClosePopup.lngPrototypeCode_Insert = $("#lngPrototypeCode_Insert").val();
	cfConfirmClosePopup.strPrototypeName_Insert = $("#strPrototypeName_Insert").val();
	cfConfirmClosePopup.intPrototypeKubun_Insert = $("input[name=intPrototypeKubun_Insert]:checked").val();
	cfConfirmClosePopup.lngPrototypeAmount_Insert = $("#lngPrototypeAmount_Insert").val();
	cfConfirmClosePopup.curPrototypeRate_Insert = $("#curPrototypeRate_Insert").val();
	cfConfirmClosePopup.strPrototypeFileName_Insert = $("#strPrototypeFileName_Insert").val();
	cfConfirmClosePopup.strKigyoCd_Insert = $("#strKigyoCd_Insert_InitValue").val();
	
	<%'レイヤ表示初期化処理 '%>
	asInitialize_Insert(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : レイヤ表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化 '%>
		frmInsert.reset();
		<%'レイヤのセレクト共通部品は手動初期化 '%>
		ag_strKigyoCd_Insert_SetValue = ag_strKigyoCd_Insert_InitValue;
		ag_strKigyoCd_Insert_InitFlag = true;
		cfLoadSelect_strKigyoCd_Insert();
	}
	<%'クッキー値の適用...今回対象無し '%>
	<%'表示制御...今回特になし '%>
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(新規登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function afValidateInput_Insert() {
	var $xObj;
	<%'コード：必須チェック・コードチェック・半角文字数チェック(8) '%>
	$xObj = $("#lngPrototypeCode_Insert");
	if (!cfValidateIsBlank_jQueryObj($xObj, "コード")) {
		return false;
	}
	if (!cfValidateIsCode_jQueryObj($xObj)) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
		return false;
	}
	<%'名称：禁則チェック・全角文字数チェック(30) '%>
	$xObj = $("#strPrototypeName_Insert");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
		return false;
	}
	<%'数量：数値チェック(8,0) '%>
	$xObj = $("#lngPrototypeAmount_Insert");
	if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
		return false;
	}
	<%'倍率：数値チェック(4,3) '%>
	$xObj = $("#curPrototypeRate_Insert");
	if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
		return false;
	}
	<%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
	$xObj = $("#strPrototypeFileName_Insert");
	if (!cfValidateFileName_jQueryObj($xObj)) {
		return false;
	}
	if (!cfValidateHankakuLength_jQueryObj($xObj, 100)) {
		return false;
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_Insert
'*  機能概要    : 登録処理（新規登録レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asInsert_Insert() {
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apInsertParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asInsert_Insert");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#spanMessage_Insert").load
		(  "../prototype_Shiiresaki/meisaiInsert_layer_ajax_insert.asp"
		  , xDataMap
		  , function(text, status) {asInsert_Insert_CallBack(text, status);}
		);
}
function asInsert_Insert_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.blnInsertFinished) {
				<%' レイヤ内Divをクリア '%>
				asConsoleLog("レイヤ内Divをクリア");
				$("#divInsert").html("");
				cfConfirmClosePopup = function() {return true};
			}
			afShowMessage_Insert(xResult.strResultMessage);
		} catch (e) {
			afShowMessage_Insert("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage_Insert("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divInsert").html(text);
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : afShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function afShowMessage_Insert(vMessage) {
	$("#spanMessage_Insert").html(vMessage);
	$("#idMessageBlock_Insert").show();
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
