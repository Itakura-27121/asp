<%
'************************************************************************
'*  ファイル名: copy_js.asp
'*  機能概要　: 複写登録のjavaScript
'*  備考　　　:
'*  更新履歴　: Rev 11.10.15 新規作成 by 吉村
'*          　: Rev 13.10.11 複写元店舗ｺｰﾄﾞを引数に追加 by 土井
'*            : Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*            : Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
'************************************************************************
' 定数定義
'************************************************************************

CONST P_CON_PHASE_DISPLAY_LIST = 0  'リスト画面表示
CONST P_CON_PHASE_INSERT = 1        '登録処理
CONST P_CON_PHASE_UPDATE = 2        '更新処理
CONST P_CON_PHASE_DELETE = 3        '削除処理
CONST P_CON_PHASE_SELECT = 4        '検索処理
CONST P_CON_PHASE_INSERT_CHECK = 5  '登録チェック処理
CONST P_CON_PHASE_UPDATE_CHECK = 6  '更新チェック処理

Sub asCreateJavascriptForCopy()
'************************************************************************
'*	関数名	  : asCreateJavascriptForCopy
'*	機能概要  : JavaScript関数生成
'*  引数　　　: 無し
'*	備考	  :
'*	更新履歴  : Rev11.10.15 新規作成 by 吉村
'*            : Rev 24.7.25 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************

%>
<script Language="JavaScript">

//=================================================
// 画面ロード時
//=================================================
$(function() {

    //検索結果画面非表示
    $("#divKensakuKekka").hide()
        	
//------------------------------------------------
// 登録ボタン押下時処理
//------------------------------------------------
	$("#imgRegistration_Copy").click(function(){
	    asjInsert();
	});
	
//------------------------------------------------
// 検索ボタン押下時処理
//------------------------------------------------
	$("#imgSearch_Copy").click(function(){
	    //検索処理
	    asjSearch(0, $("#selDisplayCount_Copy").val() * (-1));
	});

//------------------------------------------------
// 再検索ボタン押下時処理
//------------------------------------------------
	$("#imgSearchAgain_Copy").live("click", function(){
		$("#divKensakuJoukenRetry").hide();
		$("#imgRegistration_Copy").hide();
		$("#divKensakuKekka").html("");
		$("#divCopyMessage").html("");
		$("#hidCopyTarget").val("");
		$("#divKensakuJouken").show();
		$("#divKensakuReset").show();
		asIntialize();
		//$(".PopupBackgroundWrapper").css("height", document.body.clientHeight);
		//csSetPopupSize();
	});

//------------------------------------------------
// 閉じる(サブウィンドウ)ボタン押下時処理
//------------------------------------------------
	$(".btnSubClose").click(function(){
	    cfClosePopup();
	});

//------------------------------------------------
// 初期表示設定
//------------------------------------------------
	$("#idFCOwnerSelector_Copy").html($("#idFCOwnerSelector").html());
	$("#idTenpoSelector_Copy").html($("#idTenpoSelector").html());
	
	if ($("#hidMotoSetteiTani").val() == 1) {
		if ($("#hidMotoFCOwner").val() != 0) {
			$("#idFCOwnerSelector_Copy>option").remove("[value=" + $("#hidMotoFCOwner").val() + "]");
		}
	} else {
		if ($("#hidMotoTenpo").val() != 0) {
			$("#idTenpoSelector_Copy>option").remove("[value=" + $("#hidMotoTenpo").val() + "]");
		}
	}
	asIntialize();

})
/**
 * 初期処理。リセット時にも使用
 */
function asIntialize() {
	$("#idFCOwnerSelector_Copy").val(0);
	$("#idTenpoSelector_Copy").val(0);
	asTaniChange_Copy_Current();
	asjLoadCookieData();
}

// ==========================================
// 機能概要: 設定単位による検索条件切替
// ==========================================
/**
 * 現在の設定単位で切り替え
 */
function asTaniChange_Copy_Current() {
	if ($("input[name=rdoSetteiTani_Copy]:checked").val() == "2") {
		return asTaniChange_Copy(2);
	} else {
		return asTaniChange_Copy(1);
	}
}
/**
 * 設定単位による検索条件切替
 *
 * @param jFlg 1:FC、2:店舗
 */
function asTaniChange_Copy(jFlg){
	//価格設定単位：FC
	if (jFlg == 1) {	
		// 表示ブロック切替
		$("#areaFC_copy").show();
		$("#areaTenpo_copy").hide();
	}		
	//価格設定単位：店舗
	if (jFlg == 2){
		// 表示ブロック切替
		$("#areaFC_copy").hide();
		$("#areaTenpo_copy").show();
	}
	return true;
}

//=================================================
// ページ遷移関連
//=================================================
/**
 * 前のページ
 */
function asjMovePrevPage_Copy(){
	var xRcdNumber = $("#hidSearchCopyDest_RcdNumber").val();
	asjSearch(2, xRcdNumber);
}
/**
 * 次のページ
 */
function asjMoveNextPage_Copy(){
	var xRcdNumber = $("#hidSearchCopyDest_RcdNumber").val();
	asjSearch(1, xRcdNumber);
}
/**
 * 指定のページ
 *
 * @param xPage ページ番号
 */
function asjMovePage_Copy(xPage) {
	var xDispMaxCnt = $("#hidSearchCopyDest_DispMaxCnt").val();
	asjSearch(1,  xDispMaxCnt * (xPage - 2));
}
//=================================================
// 検索処理
//=================================================
/**
 * 検索押下処理
 *
 * @param xHoukou 検索方向
 * @param xRcdNumber レコードナンバー
 */
function asjSearch(xHoukou, xRcdNumber) {

	var jDisplayCount = $("#selDisplayCount_Copy").val();
	var jSetteiTani = $("input[name='rdoSetteiTani_Copy']:checked").val();
	var jFCOwnerSelector = $("#idFCOwnerSelector_Copy").val()
	var jTenpoSelector = $("#idTenpoSelector_Copy").val()
	var jKakakuSettei = $("input[name='rdoKakakuSettei_Copy']:checked").val();
	
	///////////////////////////////
	//入力チェック
	///////////////////////////////
	//FCｵｰﾅｰ名/店舗名の未選択チェック
	if (jSetteiTani == 1) {
		if (jFCOwnerSelector == null || jFCOwnerSelector == "") {
			alert(cfReplaceMessage(MSG_ERR001, "FCｵｰﾅｰ名"));
			return;
		}
		if ($("#idFCOwnerSelector_Copy>option:selected[value=0]")[0]) {
			//全選択あり
			var jArray = new Array();
			$("#idFCOwnerSelector_Copy>option").each(function() {
				if ($(this).val() != 0) {
					jArray.push($(this).val());
				}
			});
			if (jArray.length == 0) {
				alert(cfReplaceMessage(MSG_ERR001, "FCｵｰﾅｰ名"));
				return;
			}
			jFCOwnerSelector = jArray.join();
		}
		jFCOwnerSelector = "" + jFCOwnerSelector;
	} else {
		if (jTenpoSelector == null || jTenpoSelector == "") {
			alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
			return;
		}
		if ($("#idTenpoSelector_Copy>option:selected[value=0]")[0]) {
			//全選択あり
			var jArray = new Array();
			$("#idTenpoSelector_Copy>option").each(function() {
				if ($(this).val() != 0) {
					jArray.push($(this).val());
				}
			});
			if (jArray.length == 0) {
				alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
				return;
			}
			jTenpoSelector = jArray.join();
		}
		jTenpoSelector = "" + jTenpoSelector;
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	$("#Ajax_divWait").css("z-index", "999");
	
	///////////////////////////////
	//検索処理
	///////////////////////////////
	//選択の保持
	asjSaveCopyTarget();
	
	//明細クリア
	$("#divKensakuKekka").html("");
	
	// timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	//検索実行
	$("#divKensakuKekka").load("copy_meisai.asp",
								{processing      :<%= P_CON_PHASE_SELECT %>    //処理
								,DisplayCount    :jDisplayCount                //表示件数
								,SetteiTani      :jSetteiTani                  //複写設定単位
								,FCOwnerSelector :jFCOwnerSelector             //FCｵｰﾅｰ名
								,TenpoSelector   :jTenpoSelector               //店舗名
								,KakakuSettei    :jKakakuSettei                //価格設定
								,ChkToriatukai   :<%= apintChkToriatukai %>    //取扱終了
								,CopyTarget      :$("#hidCopyTarget").val()    //選択対象
								,Houkou          :xHoukou                      //検索方向
								,RcdNumber       :xRcdNumber                   //レコードナンバー
								}
								,function(responseText, status, XMLHttpRequest) {
									// Wait画像非表示
									$("#Ajax_divWait").hide();
									if (!asjCallBack_Copy(responseText,status)){
										return;
									}
									//検索条件を表示切替
									$("#divKensakuJouken").hide();
									$("#divKensakuReset").hide();
									$("#divKensakuJoukenRetry").show();
									//結果表示
									$("#divKensakuKekka").show();
									if (responseText.indexOf("<% = MSG_ERR001 %>") == -1
									 && responseText.indexOf("<% = MSG_ERR002 %>") == -1
									 && responseText.indexOf("<% = MSG_INF007 %>") == -1) {
										$("#imgRegistration_Copy").show();
									}
									csSetPopupSize();
								}
							);
	//クッキー保存
	asjSaveCookieData();
}

//=================================================
// 選択関連
//=================================================
/**
 * 全選択
 */
function asjSelectAll_Copy() {
	$(".chkCopyTarget").attr("checked", "checked");
}

/**
 * 全選択解除
 */
function asjSelectAllCancel_Copy() {
	$(".chkCopyTarget").attr("checked", "");
}

/**
 * 選択状態退避
 */
function asjSaveCopyTarget() {
	var jArray = new Array();
	if ($("#hidCopyTarget").val() != "") {
		jArray = $("#hidCopyTarget").val().split(",");
	}
	$(".chkCopyTarget").each(function() {
		var xValue = "" + $(this).val();
		var xIdx = jQuery.inArray(xValue, jArray);
		if ($(this).attr("checked")) {
			if (xIdx == -1) {
				jArray.push(xValue);
			}
		} else {
			if (xIdx > -1) {
				jArray.splice(xIdx,1);
			}
		}
	});
	jArray.sort(function(a, b) {return(a - b);});
	$("#hidCopyTarget").val(jArray.join(","));
}
//=================================================
// 登録処理
//=================================================
/**
 * 登録押下処理
 */
function asjInsert() {
	
	//選択の保持
	asjSaveCopyTarget();
	
	//未選択チェック
	if ($("#hidCopyTarget").val() == "") {
		alert(MSG_ERR008_1);
		return;
	}
	if (!confirm(MSG_COMF002)) {
		return;
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	//複写登録実行
	$("#divCopyMessage").load("copy_execute.asp",
								{processing        :<%= P_CON_PHASE_INSERT %>                             //処理
								,MotoSetteiTani    :$("#hidMotoSetteiTani").val()                         //複写元設定単位
								,MotoFCOwner       :$("#hidMotoFCOwner").val()                            //複写元FCｵｰﾅｰ
								,MotoTenpo         :$("#hidMotoTenpo").val()                              //複写元店舗
								,SetteiTani        :$("input[name='rdoSetteiTani_Copy']:checked").val()   //複写設定単位
								,CopyTarget        :$("#hidCopyTarget").val()                             //選択対象
								,ChkToriatukai     :<%= apintChkToriatukai %>                             //取扱終了
								,MotoTenpoCode     :$("#hidMotoTenpoCode").val()                          //Rev 13.10.11 add 複写元店舗ｺｰﾄﾞ
								}
								,function(responseText, status, XMLHttpRequest) {
									// Wait画像非表示
									$("#Ajax_divWait").hide();
									if (!asjCallBack_Copy(responseText,status)){
										return;
									}
									if (responseText.indexOf("<% = MSG_INF001 %>") == -1) {
										$("#divKensakuJouken").hide();
										$("#divKensakuReset").hide();
										$("#divKensakuKekka").hide()
										$("#imgRegistration_Copy").hide();
										$("#divKensakuJoukenRetry").show();
										$("#divCopyMessage").show();
									} else {
										alert('複写登録が正常に終了しました');
										//明細画面をｸﾘｱ
										$("#divMeisai").html('');
										cfClosePopup();
									}
								}
							);
}

//=================================================
// クッキー取得処理
//=================================================
function asjLoadCookieData() {
var xValue;
	// 表示件数
	xValue = csGetCookie("selDisplayCount_Copy");
	if (xValue == "") {
		xValue = "10";
	}
	$("#selDisplayCount_Copy").val(xValue);
	
	// 複写設定単位
	asjLoadCookieData_rdo("rdoSetteiTani_Copy", 2)
}

//=================================================
// クッキー取得処理(ラジオボタン)
//=================================================
function asjLoadCookieData_rdo(jId,jMax){
var xValue
var xRdo
var re
	xValue = csGetCookie(jId);
	xRdo = "input[name=" + jId + "]";
    re = new RegExp("[1-" + jMax + "]");
	if (!re.test(xValue)){
		xValue = 1;
	}
	$("#" + jId + "_" + xValue).click();
}

//=================================================
// クッキー保存処理
//=================================================
function asjSaveCookieData() {
var xValue;
	// 表示件数
	xValue = $("#selDisplayCount_Copy").val();
	csSetCookie("selDisplayCount_Copy", xValue);
	
	// 複写設定単位
	asjSetCookieData_rdo("rdoSetteiTani_Copy");
}

//=================================================
// クッキー保存処理(ラジオボタン)
//=================================================
function asjSetCookieData_rdo(jId){
	csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
}

//=================================================
// コールバック
//=================================================
function asjCallBack_Copy(text,status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
	    return;
	}
	if (status == "success") {
		// 通信成功
		return true;
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		return false;
	}
}
-->
</script>
<%
End Sub
%>