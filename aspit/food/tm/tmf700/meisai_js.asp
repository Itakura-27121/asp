<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", ".img_button", function() {
		
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asjSetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				asMeisaiSearch();
				break;
			case "imgUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				if (!afAskUpd()) {
					// 全画像ボタンのDisabled解除
					$(".img_button").prop("disabled", false);
			        return false;
			    }
				// 更新処理
				asMeisaiUpdate();
				break;
			case "imgSearchReset":	// 『入力リセット』（検索部）
				asResetKensaku();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
    
	<%' 設定対象のラジオボタン変更時処理 %>
	$("input[name=rdoSetteiTaisyo]").click(asChangeSetteiTaisyoMethod);
	asChangeSetteiTaisyoMethod();
	
	<%' 仕入先コードのラジオボタン変更時処理 %>
	$("input[name=rdoShiiresaki]").click(asChangeShiiresakiCodeShiteiMethod);
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").show();
	
	// 表示件数クッキー取得
	asGetCookieWithDefault("selMeisai_MaxCount", <%=P_CON_MAX_COUNT_DEFAULT%>);
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//仕入先コード検索条件
	asChangeShiiresakiCodeShiteiMethod();
	
	// 一番上にScrollTopさせる
	scrollTo(0,1);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asCheckInput(){
	var xSelRdoShiiresakiSearchCode = $("input[name='rdoShiiresaki']:checked").val() - 0;	
	var $xCodeFrom;
	var $xCodeTo;
	var $xText;
	var $xTemp;
	var xArray;
	
	//◆仕入先CD
	<%'仕入先コード：禁則チェック・食材コードチェック・半角文字数チェック(20)・大小比較チェック %>
	switch(xSelRdoShiiresakiSearchCode){			
		case <%=P_CON_SEARCH_KUBUN_CODE_SINGLE%>:
		case <%=P_CON_SEARCH_KUBUN_CODE_RANGE%>:
		case <%=P_CON_SEARCH_KUBUN_CODE_FORWARD%>:
			$xCodeFrom = $("#txtShiiresakiCode_From")
			$xCodeTo = $("#txtShiiresakiCode_To")
			cfValidateSQL_jQueryObj($xCodeFrom);
			if (!cfValidateIsSyokuzaiCd_jQueryObj($xCodeFrom, "仕入先コード", true)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xCodeFrom, 20)) {
				return false;
			}
			if (xSelRdoShiiresakiSearchCode == "<% = P_CON_SEARCH_KUBUN_CODE_RANGE %>") {
				cfValidateSQL_jQueryObj($xCodeTo);
				if (!cfValidateIsSyokuzaiCd_jQueryObj($xCodeTo, "仕入先コード", true)) {
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xCodeTo, 20)) {
					return false;
				}
				if ($xCodeFrom.val() != "" && $xCodeTo.val() != "") {
					if ($xCodeFrom.val() > $xCodeTo.val()) {
						alert("仕入先コードの範囲指定が誤っています");
						$xCodeFrom.focus();
						return false;
					}
				}
			} else {
				$xCodeTo.val("");
			}
			break;
		case <%=P_CON_SEARCH_KUBUN_CODE_MULTI%>:
			$xText = $("#txtShiiresakiCode")
			$xTemp = $("#hidShiiresakiCodeMulti")
			cfValidateSQL_jQueryObj($xText);
			cfConvertToHankaku_jQueryObj($xText);
			xArray = $xText.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
			for (var xIdx in xArray) {
				if (xArray[xIdx] != "") {
					$xTemp.val(jQuery.trim(xArray[xIdx]));
					if (!cfValidateIsSyokuzaiCd_jQueryObj($xTemp, "仕入先コード", true)) {
						$xText.focus();
						return false;
					}
					if (!cfValidateHankakuLength_jQueryObj($xTemp, 20)) {
						$xText.focus();
						return false;
					}
				} else {
					xArray.splice(xIdx, 1);
				}
			}
			if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
				alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
				$xText.focus();
				return false;
			}
			break;
	}
	
	//◆仕入先名   
	//不正文字チェック
	cfValidateSQL_ById("idShiiresakiMeisho");
	//桁数チェック	
	if (cfValidateZenkakuLength_ById("idShiiresakiMeisho",50)==false){return false;}
	
	//◆営業所名
	//不正文字チェック
	cfValidateSQL_ById("idEigyosyoMeisho");
	//桁数チェック	
	if (cfValidateZenkakuLength_ById("idEigyosyoMeisho",50)==false){return false;}
	
	//◆営業所住所
	//不正文字チェック
	cfValidateSQL_ById("idEigyosyoJyusyo");
	//桁数チェック	
	if (cfValidateZenkakuLength_ById("idEigyosyoJyusyo",50)==false){return false;}
	
	//明細画面変更確認
	var xMeisaiDataCount = Number($('#hidMeisaiDataCount').val());  //明細行数
	if(xMeisaiDataCount > 0){
		for (var jIdx = 0; jIdx < (xMeisaiDataCount) ; jIdx++) {
			if($('#idhidMeisaiChangeFlag_' + jIdx).val() == 1){
				if (!confirm("入力中のデータは破棄されますがよろしいですか？")) {
			        return false;
			    }else{
			    	break;
			    }
			}
		}
	}
	
	return true;
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
		document.imgSearchLayer.title = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
		document.imgSearchLayer.title = '出力条件を非表示にします'
	}
}
<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asMeisaiSearch() {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	//設定対象
	var xSetteiTaisyo = "";
	if($("#idHachusakiExsistFlg").val() == "1" && $("#idHachumotoExsistFlg").val() == "1"){
		xSetteiTaisyo = $("input[name=rdoSetteiTaisyo]:checked").val() -0;
	}else{
		if($("#idHachusakiExsistFlg").val() == "1"){
			xSetteiTaisyo = "0";
		}else{
			xSetteiTaisyo = "1";
		}
	}
		
	//取引設定
	var xTorihikiSettei = $("input:radio[name='rdoTorihikisaki']:checked").val() -0;
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			: "<% = apstrLogName %>"
		, intShoriMode				: <%=P_CON_SHORI_MODE_SEARCH%>
		, hidSetteiTaisyoKbn		: xSetteiTaisyo
	    , rdoShiiresaki				: $("input:radio[name='rdoShiiresaki']:checked").val()
	    , txtShiiresakiCodeFrom		: $("#txtShiiresakiCode_From").val()
	    , txtShiiresakiCodeTo		: $("#txtShiiresakiCode_To").val()
	    , hidShiiresakiCodeMulti	: $("#txtShiiresakiCode").val()
	    , hidShiiresakiMeisho		: afAjaxSearch_EscapeSJIS($("#idShiiresakiMeisho").val())
	    , hidEigyosyoMeisho			: afAjaxSearch_EscapeSJIS($("#idEigyosyoMeisho").val())
	    , hidEigyosyoJyusyo			: afAjaxSearch_EscapeSJIS($("#idEigyosyoJyusyo").val())
		, hidTorihikiSetteiKbn		: xTorihikiSettei
		, selMeisai_MaxCount		: $("#selMeisai_MaxCount").val()
	}
	//asDebugShowMap(xDataMap, "asMeisaiSearch")
	$("#divMeisai").load
		(  "../tmf700/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	//alert(text.substring(text.length - 2000));
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		case 'other_update':	// 他ユーザ更新
			afShowMessage("他ユーザにより更新が行われています。検索からやり直してください。");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			//更新画像表示
			$("#imgUpdate").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asChangeSetteiTaisyoMethod
'*	機能概要    : 設定対象の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeSetteiTaisyoMethod() {

	var xHachumotoExsistFlg = $("#idHachumotoExsistFlg").val() -0
	var xHachusakiExsistFlg = $("#idHachusakiExsistFlg").val() -0

	if(xHachumotoExsistFlg == 1 && xHachusakiExsistFlg == 1){
		var xSetteiTaisyo = $("input[name=rdoSetteiTaisyo]:checked").val();
		var xSetteiTaisyoTitle = "";
		switch (xSetteiTaisyo -0) {
			case 0:
				xSetteiTaisyoTitle = "発注先仕入先営業所検索条件";
				break;
			case 1:
				xSetteiTaisyoTitle = "発注元仕入先営業所検索条件";
				break;
		}
	}else{
		if(xHachusakiExsistFlg == 1){
			xSetteiTaisyoTitle = "発注先仕入先営業所検索条件";
		}else{
			xSetteiTaisyoTitle = "発注元仕入先営業所検索条件";
		}
	}
	$("#spanSetteiTaisyoTitle").html(xSetteiTaisyoTitle);
}
<%
'************************************************************************
'*	JS関数名    : asChangeShiiresakiCodeShiteiMethod
'*	機能概要    : 仕入先コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asChangeShiiresakiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShiiresaki]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "0":
	case "2":

		$("#txtShiiresakiCode_To").prop("disabled",true);
		$("#txtShiiresakiCode_To").addClass("txtDisabled");
		$("#txtShiiresakiCode_To").val('');

	
		$("#txtShiiresakiCode_From").show();
		$("#txtShiiresakiCode").hide();
		
		
		break;
		
	//【範囲指定】
	case "3": 

		$("#txtShiiresakiCode_To").prop("disabled", false);
		$("#txtShiiresakiCode_To").removeClass("txtDisabled");
		$("#txtShiiresakiCode_To").val('');


		$("#txtShiiresakiCode_From").show();
		$("#txtShiiresakiCode").hide();
		break;
		
	//【複数指定】
	case "1": 

		$("#txtShiiresakiCode_To").prop("disabled",true);
		$("#txtShiiresakiCode_To").addClass("txtDisabled");
		$("#txtShiiresakiCode_To").val('');

		$("#txtShiiresakiCode_From").hide();
		$("#txtShiiresakiCode").show();
		
		break;
	}
}
<%
'************************************************************************
'*	JS関数名    : asResetKensaku
'*	機能概要    : 入力リセット
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asResetKensaku() {
	document.frmKensaku.reset();
	asChangeSetteiTaisyoMethod();
	asChangeShiiresakiCodeShiteiMethod();
	//クッキー保存 表示件数
    csSetCookie("selMeisai_MaxCount", $("#selMeisai_MaxCount").val());
}

<%
'************************************************************************
'*	Javascript関数名: asjSetCookie
'*	機能概要		: クッキー保存
'*	引数			: なし
'*	備考			:
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asjSetCookie() {
    //クッキー保存 表示件数
    csSetCookie("selMeisai_MaxCount", $("#selMeisai_MaxCount").val());
}

<%
'************************************************************************
'*	Javascript関数名: asGetCookieWithDefault
'*	機能概要		: クッキー取得
'*	引数			: なし
'*	備考			:
'*  更新履歴    	: Rev 14.1.28 新規作成 by tamura
'************************************************************************
%>
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

//プログラム更新確認
function afAskUpd()
{
	if (!confirm("更新してよろしいですか？")) {
        return false;
    }
	return true;
}
// -->
</script>
<%
End Sub
%>
