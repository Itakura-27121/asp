<!-- meisaiInputBikou_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_InputBikou_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_InputBikou_Layer()
'*  機能概要    : 発注書備考入力レイヤーのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	Dim xIdx

	'--------------------------------------------------
	' 発注書備考入力レイヤーJS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apInputBikouParameter;

$(function(){
	<%'ParameterObj取得 '%>
	apInputBikouParameter = cfCreateParameterObj("frmInputBikou");
	apInputBikouParameter.addFormDefById("strWorkCreateDate");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idInputBikouLayer img.img_button").click(function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		<%' レイヤメッセージDivを非表示 '%>
		$("#idMessageBlock_InputBikou").hide();
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgTempSave_InputBikou":	<%'『一時保存』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力値を検証する '%>
				if (!afValidateInput_InputBikou()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'登録実行 '%>
				asTempSave_InputBikou();
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	})
	<%'閉じる前の確認要求(共通関数を上書き) '%>
	cfConfirmClosePopup = function() {
		var xFlgModify = false;
		<% For xIdx = 0 To (aplngRecordCnt - 1) %>
		if ($("#strBikou3_InputBikou_<% = xIdx %>").val() !== cfConfirmClosePopup.strBikou3_InputBikou_<% = xIdx %>) {
			xFlgModify = true;
		}
		if ($("#strNouhinBikou_InputBikou_<% = xIdx %>").val() !== cfConfirmClosePopup.strNouhinBikou_InputBikou_<% = xIdx %>) {
			xFlgModify = true;
		}
		<% Next %>
		if (xFlgModify) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};
	<% For xIdx = 0 To (aplngRecordCnt - 1) %>
	cfConfirmClosePopup.strBikou3_InputBikou_<% = xIdx %> = $("#strBikou3_InputBikou_<% = xIdx %>").val();
	cfConfirmClosePopup.strNouhinBikou_InputBikou_<% = xIdx %> = $("#strNouhinBikou_InputBikou_<% = xIdx %>").val();
	<% Next %>
	
	<%'レイヤ表示初期化処理 '%>
	asInitialize_InputBikou(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*  JS関数名    : asInitialize_InputBikou
'*  機能概要    : レイヤ表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asInitialize_InputBikou(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化 '%>
		frmInputBikou.reset();
	}
	<%'クッキー値の適用...今回対象無し '%>
	<%'表示制御...今回特になし '%>
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_InputBikou
'*  機能概要    : 入力検索条件を検証する(発注書備考入力レイヤー)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_InputBikou() {
	var $xObj;
	for (var xIdx = 0; xIdx < <% = aplngRecordCnt %>; xIdx++) {
		<%'備考3：禁則チェック・全角文字数チェック(100) '%>
			$xObj = $("#strBikou3_InputBikou_" + xIdx);
			cfValidateSQL_jQueryObj($xObj);
			if (!cfValidateZenkakuLength_jQueryObj($xObj, 100)) {
				return false;
			}
		<%'納品備考：禁則チェック・全角文字数チェック(50) '%>
		$xObj = $("#strNouhinBikou_InputBikou_" + xIdx);
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
			return false;
		}
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asTempSave_InputBikou
'*  機能概要    : 登録処理（発注書備考入力レイヤー）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function asTempSave_InputBikou() {
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apInputBikouParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asTempSave_InputBikou");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#spanMessage_InputBikou").load
		(  "../tnf000/inputBikou_layer_ajax_insert.asp"
		  , xDataMap
		  , function(text, status) {asTempSave_InputBikou_CallBack(text, status);}
		);
}
function asTempSave_InputBikou_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.intResultCode != 1) {
				<%' レイヤ内Divをクリア・非表示 '%>
				asConsoleLog("レイヤ内Divをクリア・非表示");
				$("#divInputBikou").html("");
				$("#divInputBikou").hide();
				cfConfirmClosePopup = function() {return true};
			}
			afShowMessage_InputBikou(xResult.strResultMessage);
		} catch (e) {
			afShowMessage_InputBikou("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage_InputBikou("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divInputBikou").html(text);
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
'*  JS関数名    : afShowMessage_InputBikou
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afShowMessage_InputBikou(vMessage) {
	$("#spanMessage_InputBikou").html(vMessage);
	$("#idMessageBlock_InputBikou").show();
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
