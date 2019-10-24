<!-- insertRecord_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_InsertRecord_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_InsertRecord_Layer()
'*  機能概要    : 食材コード無し行追加レイヤーのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 食材コード無し行追加レイヤーJS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'発注先仕入先テキスト検索を利用
	Call csIncludeHacchuSakiShiiresakiTextHeader_TN("strHacchuSakiShiiresakiText_InsertRecord", apblnConst_DebugMode)
	'発注先仕入先検索レイヤーを利用
	Call csIncludeHacchuSakiShiiresakiSearchHeader_TN(True, apblnConst_DebugMode)
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var afValidateHacchuSakiShiiresaki;
var apInsertParameter;
apInsertParameter = cfCreateParameterObj();

$(function(){
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idInsertRecordLayer").on("click", "img.img_button", function() {
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		<%' レイヤメッセージDivを非表示 '%>
		$("#idMessageBlock_InsertRecord").hide();
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgTempSave_InsertRecord":	<%'『一時保存』（コマンド）'%>
				<%'入力値を検証する'%>
				if (!afValidateInput_InsertRecord()) {
					break;
				}
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'登録実行'%>
				asInsert_InsertRecord();
				break;
			case "imgAddRow_InsertRecord":	<%' 『行追加』（ボタン）'%>
				asAddRow_InsertRecord();
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	})
	<%'閉じる前の確認要求(共通関数を上書き) '%>
	cfConfirmClosePopup = function() {
		var xFlgModify = ($("#intRecordCount_InsertRecord").val() - 0 > 1)
						|| ($("#strHacchuSakiShiiresakiText_InsertRecord").val() !== "")
						|| ($("#strKigyoCode_InsertRecord_0").val() !== "")
						|| ($("#strShokuzaiName_InsertRecord_0").val() !== "")
						|| ($("#strKikaku_InsertRecord_0").val() !== "")
						|| ($("#curIrisu_InsertRecord_0").val() !== "");
		
		if (xFlgModify) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};
	afValidateHacchuSakiShiiresaki = function() {return true};
	
	<%'レイヤ表示初期化処理 '%>
	asInitialize_InsertRecord(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%
'************************************************************************
'*  JS関数名    : asInitialize_InsertRecord
'*  機能概要    : レイヤ表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'%>
function asInitialize_InsertRecord(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化 '%>
		frmInsert.reset();
		<%'レイヤのセレクト共通部品は手動初期化 '%>
		ag_strKigyoCd_InsertRecord_SetValue = ag_strKigyoCd_InsertRecord_InitValue;
		ag_strKigyoCd_InsertRecord_InitFlag = true;
		cfLoadSelect_strKigyoCd_InsertRecord();
	}
	<%'クッキー値の適用...今回対象無し '%>
	<%'表示制御...今回特になし '%>
}

<%
'************************************************************************
'*  JS関数名    : asChangeHacchuSakiShiiresaki_InsertRecord
'*  機能概要    : 発注先仕入先変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'%>
function asChangeHacchuSakiShiiresaki_InsertRecord() {

	if( $("#blnIsHoliday").val() == "0" ){
		return false;
	}

	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = {
		  strLogName				: $("#strLogName").val()
		, lngHacchusakiShiiresakiCd	: $("#strHacchuSakiShiiresakiText_InsertRecord_Select").val()
		, lngKigyo					: $("#hidKigyo").val()
		, intTenpo					: $("#hidTenpo").val()
	}
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asChangeHacchuSakiShiiresaki_InsertRecord");
	asConsoleLog("Ajax実行");
	$("#idMessageBlock_InsertRecord").hide();
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#spanMessage_InsertRecord").load
		(  "../tnf000/insertRecord_layer_ajax_validate_shiiresaki.asp"
		  , xDataMap
		  , function(text, status) {asChangeHacchuSakiShiiresaki_InsertRecord_CallBack(text, status);}
		);
}

function asChangeHacchuSakiShiiresaki_InsertRecord_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.intResultCode == <% = P_CON_RESULT_CODE_UNABLED %>) {
				afShowMessage_InsertRecord(xResult.strResultMessage);
				afValidateHacchuSakiShiiresaki = function() {return false};
			} else {
				afValidateHacchuSakiShiiresaki = function() {return true};
			}
		} catch (e) {
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : asAddRow_InsertRecord
'*  機能概要    : 行追加処理(食材コード無し行追加レイヤー)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'%>
function asAddRow_InsertRecord() {
	var xCount = $("#intRecordCount_InsertRecord").val() - 0;
	var $xClone = $("#tbodyBase_InsertRecord tr").clone();
	$xClone.find("input.strKigyoCode_InsertRecord").attr("id","strKigyoCode_InsertRecord_" + xCount);
	$xClone.attr("class","InsertRecord_CloneRow");
	$xClone.find("input.strShokuzaiName_InsertRecord").attr("id","strShokuzaiName_InsertRecord_" + xCount);
	$xClone.find("input.strKikaku_InsertRecord").attr("id","strKikaku_InsertRecord_" + xCount);
	$xClone.find("input.curIrisu_InsertRecord").attr("id","curIrisu_InsertRecord_" + xCount);
	$xClone.appendTo("#tbodyMeisai_InsertRecord");
	apInsertParameter.addFormDefById("strKigyoCode_InsertRecord_" + xCount);
	apInsertParameter.addFormDefById("strShokuzaiName_InsertRecord_" + xCount);
	apInsertParameter.addFormDefById("strKikaku_InsertRecord_" + xCount);
	apInsertParameter.addFormDefById("curIrisu_InsertRecord_" + xCount);
	$("#intRecordCount_InsertRecord").val(xCount + 1);
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_InsertRecord
'*  機能概要    : 入力検索条件を検証する(食材コード無し行追加レイヤー)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_InsertRecord() {
	var $xObj;
	var xCount = $("#intRecordCount_InsertRecord").val() - 0;
	<%'発注先仕入先：必須チェック '%>
	$xObj = $("#strHacchuSakiShiiresakiText_InsertRecord_Select");
	if ($xObj.val() == null || $xObj.val() == "" || $xObj.val() == "0") {
		alert("発注先仕入先を選択してください");
		csFocus($xObj);
		return false;
	}
	if (!afValidateHacchuSakiShiiresaki()) {
		alert($("#spanMessage_InsertRecord").text());
		csFocus($xObj);
		return false;
	}
	var xRequire;
	var xNone = true;
	for (var xIdx = 0; xIdx < xCount; xIdx++) {
		<%'企業食材コード：食材コードチェック・半角文字数チェック(13) '%>
		$xObj = $("#strKigyoCode_InsertRecord_" + xIdx);
		cfValidateSQL_jQueryObj($xObj);
		if ($xObj.val() == "") {
			xRequire = false;
		} else {
			xRequire = true;
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj, "企業食材コード", true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
				return false;
			}
		}
		<%'食材名：禁則文字チェック・条件付き必須チェック・全角文字数チェック(50) '%>
		if ($("#strKikaku_InsertRecord_" + xIdx).val() !== "" || $("#curIrisu_InsertRecord_" + xIdx).val() !== "") {
			xRequire = true;
		}
		$xObj = $("#strShokuzaiName_InsertRecord_" + xIdx);
		cfValidateSQL_jQueryObj($xObj);
		if (xRequire && !cfValidateIsBlank_jQueryObj($xObj,"食材名")) {
			return false;
		}
		if ($xObj.val() !== "") {
			xNone = false;
		}
		if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
			return false;
		}
		<%'規格：禁則文字チェック・全角文字数チェック(20) '%>
		$xObj = $("#strKikaku_InsertRecord_" + xIdx);
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateZenkakuLength_jQueryObj($xObj, 20)) {
			return false;
		}
		<%'入数：数値チェック(4,0)・正数チェック '%>
		$xObj = $("#curIrisu_InsertRecord_" + xIdx);
		if ($xObj.val() != "") {
			if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
				return false;
			}
			if (!cfValidateMinus_jQueryObj($xObj)) {
				return false;
			}
			if ($xObj.val() - 0 <= 0) {
				alert("入数に0以下の数値は入力できません。");
				csFocus($xObj);
				return false;
			}
		}
	}
	if (xNone) {
		alert("入力が存在しません");
		return false;
	}
	return true;
}

<%
'************************************************************************
'*  JS関数名    : asInsert_InsertRecord
'*  機能概要    : 登録処理（食材コード無し行追加レイヤー）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
'%>
function asInsert_InsertRecord() {
	<%'ParameterObj取得 '%>
	apInsertParameter.addFormDefById("strWorkCreateDate");
	apInsertParameter.addFormDefById("hidKigyo");
	apInsertParameter.addFormDefById("hidTenpo");
	apInsertParameter.addFormDefById("hidHacchuMotoDenpyoNo");
	apInsertParameter.addFormDefById("hidNouhinbiKubun");
	apInsertParameter.addFormDefById("hidNouhinbi");
	apInsertParameter.addFormDefById("hidShokuzaiCodeShiteiCsv");
	apInsertParameter.addFormDefById("strHacchuSakiShiiresakiText_InsertRecord_Select");
	apInsertParameter.addFormDefById("intRecordCount_InsertRecord");
	apInsertParameter.addFormDefById("strKigyoCode_InsertRecord_0");
	apInsertParameter.addFormDefById("strShokuzaiName_InsertRecord_0");
	apInsertParameter.addFormDefById("strKikaku_InsertRecord_0");
	apInsertParameter.addFormDefById("curIrisu_InsertRecord_0");
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apInsertParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asInsert_InsertRecord");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#spanMessage_InsertRecord").load
		(  "../tnf000/insertRecord_layer_ajax_insert.asp"
		  , xDataMap
		  , function(text, status) {asInsert_InsertRecord_CallBack(text, status);}
		);
}
function asInsert_InsertRecord_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.blnCloseMeisai) {
				<%' レイヤ内Divを非表示 '%>
				$("#divInsertRecord").hide();
				cfConfirmClosePopup = function() {return true};
				<%' 再表示処理起動 '%>
				asReDisplay_MeisaiSearch($("#idInsertRecordLayer").get(0));
			}
			afShowMessage_InsertRecord(xResult.strResultMessage);
		} catch (e) {
			afShowMessage_InsertRecord("<%= MSG_ERR001%>");
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage_InsertRecord("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divInsertRecord").html(text);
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
'*  JS関数名    : afShowMessage_InsertRecord
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function afShowMessage_InsertRecord(vMessage) {
	$("#spanMessage_InsertRecord").html(vMessage);
	$("#idMessageBlock_InsertRecord").show();
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
