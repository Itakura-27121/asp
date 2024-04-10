<!-- common_js.asp -->
<%
'************************************************************************
'*  ファイル名: common_js.asp
'*  機能概要　: 明細画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.11.17 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*            : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*            : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'************************************************************************
%>
<script type="application/javascript" src="https://view.fullstar10.com/js/review.js"></script>
<script type="text/javascript">
	$(function () {
		//明細部クリア
		$("#divMeisai").html("");
		$("#divMeisaiForPDF").html("");
		$("#divMeisaiForJuchuNaiyo").html("");
		if ($("#divMeisaiForMessage").length){
			$("#divMeisaiForMessage").html("");
		}
		//Ajax用Divの表示・非表示処理
		asjDisplayAjaxDiv();
		
		//fullstar
    	fs.clear();fs.show("48452144-e98c-4903-af9c-43ec1ca8c41a", "ユーザーのUUID", { company_name: "ユーザーの会社名", user_name: "ユーザーの氏名", user_email: "ユーザーのEmail", plan_name: "ユーザーのプラン名", tags: "" });fs.tracking();fs.survey();fs.guide();fs.checklist();fs.tooltip();

        //チャットBOT
		(function (c, n, s) {
		    if (c[n] === void 0) {c['ULObject'] = n;
		        c[n] = c[n] || function () {(c[n].q = c[n].q || []).push(arguments)};
		        c[n].l = 1 * new Date();var e = document.createElement('script');
		        e.async = 1;e.src = s + "/chatbot.js";
		        var t = document.getElementsByTagName('script')[0];t.parentNode.insertBefore(e, t);}
		})(window, 'ul_widget', 'https://support-widget.userlocal.jp');
		ul_widget('init', { 'id': '8b8f9609164a451eb206', 'lg_id': '' });
	})

	// ==========================================
	// 検索条件非表示
	// ==========================================
	function asjCloseSearchCondition() {
		$("#divKensaku").hide();
		$("#idSearchLayer").attr("src", "<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TJ %>");
		$("#idSearchLayer").attr("alt", "出力条件を表示します");
	}

	// ==========================================
	// 検索条件表示
	// ==========================================
	function asjOpenSearchCondition() {
		$("#divKensaku").show();
		$("#idSearchLayer").attr("src", "<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ %>");
		$("#idSearchLayer").attr("alt", "出力条件を非表示にします");
	}

	// ==========================================
	// ボタン表示制御
	// ==========================================
	function asjDisplayButtons(jIsShow) {
		if (jIsShow) {
			$("#imgSearch").show();
			$("#imgPreview").show();
			$("#imgDownload").show();
			$("#imgJuchuYotei").show();
		} else {
			$("#imgSearch").hide();
			$("#imgPreview").hide();
			$("#imgDownload").hide();
			$("#imgTenpobetu").hide();
			$("#imgJuchuNaiyou").hide();
			$("#imgJuchuYotei").hide();
		}
	}

	// ==========================================
	// Ajax用div表示・非表示
	// ==========================================
	function asjDisplayAjaxDiv() {
		if ( $('#divMeisai').html()=='' ){
			$('#divMeisai').hide();
		}else{
			$('#divMeisai').show();
		}
		if ( $('#divMeisaiForPDF').html()=='' ){
			$('#divMeisaiForPDF').hide();
			if ($("#divMeisaiForMessage").length){
				$('#divMeisaiForMessage').hide();
			}
		}else{
			$('#divMeisaiForPDF').show();
			if ($("#divMeisaiForMessage").length){
				$('#divMeisaiForMessage').show();
			}
		}
		if ( $('#divMeisaiForJuchuNaiyo').html()=='' ){
			$('#divMeisaiForJuchuNaiyo').hide();
		}else{
			$('#divMeisaiForJuchuNaiyo').show();
		}
	}

// ==========================================
// 処理中表示
// ==========================================
	//コマンド部ボタン押下時用
	function asjProcessingCntrol() {

		//Ajax処理
		$("#iddivCommand").html('');

		$("#iddivCommand").load("ajax_multidevice.asp"
		, {
			Phase               : <%= P_CON_PHASE_COMMAND2 %>
		}
		, function (text, status, request) {
		});

		asjProcessingCntrol_CommandNotReload()
	}

	//タブレット・スマートフォン用プレビューボタン押下時用
	function asjProcessingCntrol_CommandNotReload() {
		//検索条件非表示
		asjCloseSearchCondition();

		//明細部クリア
		$("#divMeisai").html("");
		//明細部クリア
		$("#divMeisaiForJuchuNaiyo").html("");

		asjProcessingCntrol_MeisaiNotClear()
	}

	//明細部ボタン押下時用
	function asjProcessingCntrol_MeisaiNotClear() {
		//PDF部クリア
		$("#divMeisaiForPDF").html("");
		if ($("#divMeisaiForMessage").length){
			$("#divMeisaiForMessage").html("");
		}

		//ボタン非表示
		asjDisplayButtons(false);

		// Wait画像表示
		$("#Ajax_divWait").show();

		// Ajax処理実行  timeoutの設定は3分
		$.ajaxSetup({ timeout: 180000, type: "GET" });
	}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
		return;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	//ボタン表示
	asjDisplayButtons(true);

	//Ajax用Divの表示・非表示処理
	asjDisplayAjaxDiv();

	//スマートフォン用コマンド高さ設定
	asSetHeightCommandButton_SmartPhone();

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		return false;
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong><%=MSG_ERR001%></strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

function asChgStrToNum(jStrNumber){

	if (isNaN(cfChgStrToNum(jStrNumber))){
		return "";
	}

	return cfChgStrToNum(jStrNumber);
}

//明細部入力チェック
function csjInputCheck_Meisai(jCheckCount) {
	//全て未チェックの場合エラー
	if (jCheckCount == 0) {
		alert(MSG_ERR008_2);
		return false;
	}

	//受注がある行にチェックが無かった場合、確認ダイアログを表示
	if ($("#hidJutyuKeyCSV").val() == "") {
		return true;
	}

	var jArrKey
	var jMatchFlg
	var jConfirmFlg
	var jJoken = '';

	jArrKey = $("#hidJutyuKeyCSV").val().split(",");
	jConfirmFlg = false;
	if ( $("[name='chkSelect[]']").attr("type")=='checkbox' ){
		jJoken = ':checked';
	}
	for (var i in jArrKey) {
		jMatchFlg = false;
		$("[name='chkSelect[]']" + jJoken).each(function () {
			if (this.value == jArrKey[i]) {
				jMatchFlg = true;
			}
		});

		if (!jMatchFlg) {
			jConfirmFlg = true;
			break;
		}
	}

	if (jConfirmFlg) {
		if (!confirm(MSG_COMF013)) {
			return false;
		}
	}

	return true;
}

//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd P_CON_TITLE %>
	return true;
}

var openedIndex = ""
//詳細disable制御
function disabledSwitch(vIdx)
{
var height
	// 既に開いている食材詳細を閉じる

	if ((openedIndex != "") && (openedIndex != vIdx)) {
		disabledSwitch(openedIndex);
	}
	if ($("#divDenpyou_" + vIdx).css("display") == "none")
	{
		$("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(0deg)");
		$("#divDenpyou_" + vIdx).css("display", "block");
		openedIndex = vIdx;
	}else{
		$("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(-90deg)");
		$("#divDenpyou_" + vIdx).css("display", "none");
		openedIndex = "";
	}
}

//スマホ コマンドボタンの高さ設定
function asSetHeightCommandButton_SmartPhone(){

	if ($('#header').length){
		if ($('#idTblSmartPhoneCommand').length){
			$('#header').height($('#idTblSmartPhoneCommand').height());
		}
	}

}

//店舗別受注状況・受注内容表示ボタンの表示処理
function asSetTenpoAndJuchuCommandButton(){

	switch ($('#hidDisplayMode').val()){
		case '0':
			$("#imgTenpobetu").show();
			$("#imgJuchuNaiyou").show();
			break;
		case '1':
		    $("#imgJuchuNaiyou").show();
			break;
		case '2':
			break;
	}
	//スマートフォン用コマンド高さ設定
	asSetHeightCommandButton_SmartPhone();

}

</script>
