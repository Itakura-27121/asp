<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'仕入先発注企業セレクトボックスを利用
	Call csIncludeShiiresakiHacchuKigyoSelectHeader_TN("idShiiresakiHacchuKigyoSelector", apblnConst_DebugMode)
	'仕入先発注店舗セレクトボックスを利用
	Call csIncludeShiiresakiHacchuTenpoSelectHeader_TN("idShiiresakiHacchuTenpoSelector", apblnConst_DebugMode)
	'仕入先発注企業検索レイヤーを利用
	Call csIncludeShiiresakiHacchuKigyoSearchHeader_TN(False, apblnConst_DebugMode)
	'仕入先発注店舗検索レイヤーを利用
	Call csIncludeShiiresakiHacchuTenpoSearchHeader_TN(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", ".img_button", function() {
		
		<%'全画像ボタンをdisabled化 %>
		$(".img_button").prop("disabled",true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 %>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） %>
				<%'一番上にスクロールさせる %>
				$(window).scrollTop(0);
				
				<%'クッキー値保存 %>
				csSetCookie("selMeisai_MaxCount", $("#selMeisai_MaxCount").val());
				
				<%'入力検索条件を検証する %>
				if (!afValidateInput()) {
					break;
				}
				
				<%'検索実行 %>
				asMeisaiSearch();
				break;
			case "imgUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				<%'更新条件を検証する %>
				if (!afValidateInputMeisai()) {
					// 全画像ボタンのDisabled解除
					$(".img_button").prop("disabled", false)
					break;
				}
				if (!afAskUpd()) {
					// 全画像ボタンのDisabled解除
					$(".img_button").prop("disabled", false)
			        return false;
			    }
				// 更新処理
				asMeisaiUpdate();
				break;
			case "imgReset":    <%' 『入力リセット』（ボタン） %>
			    if (confirm(MSG_COMF016)) {
			        <%'リセット処理 %>
			        asInitialize(true);
			    }
			    break;
		}
		
		<%'全画像ボタンのDisabled解除 %>
		$(".img_button").prop("disabled", false)
		
	})
	
	<%' 仕入先コードのラジオボタン変更時処理 %>
	$("input[name=rdoShiiresaki]").click(asChangeShiiresakiCodeShiteiMethod);
	
	<%'表示初期化処理 %>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asInitialize(vResetFlg) {
	frmKensaku.reset();	
	//共通入力リセットだと明細結果部のセレクトまで初期化されるので、共通関数の中身抜粋して対応
	ag_idShiiresakiHacchuKigyoSelector_InitFlag = true;
	ag_idShiiresakiHacchuKigyoSelector_SetValue = $("#idShiiresakiHacchuTenpoSelector_InitValue").val();
	cfLoadSelect_idShiiresakiHacchuKigyoSelector();
	// 表示件数クッキー取得
	asjGetCookie();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 %>
		$("img[name=imgCmdSearch]").show();
		
		<%'コマンド部の横幅調整 %>
		csSetCommandWidth();
	}
	$("input[name=rdoShiiresaki]:checked").val(0);
	<%'仕入先コード検索条件変更時処理 %>
	asChangeShiiresakiCodeShiteiMethod();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function afValidateInput(){
	//企業
	if($("#idShiiresakiHacchuKigyoSelector").val() == 0){
		alert("企業が未選択です");
		$("#idShiiresakiHacchuKigyoSelector").focus();
		return false;
	}
	//店舗
	if($("#idShiiresakiHacchuTenpoSelector").val() == 0){
		alert("店舗が未選択です");
		$("#idShiiresakiHacchuTenpoSelector").focus();
		return false;
	}
	
	//中帳合営業所
	//if($("input[name=rdoHachuMotoKbn]:checked").val() -0 == 1){
	//	if($("#idHacchuMotoShiiresakiSelector").val() == 0){
	//		alert("中帳合営業所が未選択です");
	//		return false;
	//	}
	//}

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
	
	//明細変更確認
	if($("#hidMeisaiChangeFlag").val() == 1){
		if(!confirm("入力中のデータは破棄されますがよろしいですか？")) {
	        return false;
	    }else{
	    	$("#hidMeisaiChangeFlag").val(0);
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
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 %>
	if (vFlg) {
		$("#idSearchLayer").attr("alt","出力条件を非表示にします")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("alt","出力条件を表示します")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}
<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Divをクリア・非表示 %>
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	<%' ajaxWait画像を表示 %>
	afAjaxWaitShow()
	<%' Ajax実行 %>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	//発注元区分
	var xRdoHachuMotoKbn
	var xNakaChoaiCd
	xRdoHachuMotoKbn = $("input[name=rdoHachuMotoKbn]:checked").val() -0;
	if(xRdoHachuMotoKbn == 0){
		xNakaChoaiCd = <%=Session("Wk_ComCd")%>
	}else{
		xNakaChoaiCd = $("#idHacchuMotoShiiresakiSelector").val();
	}
	
	<%
	' ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	' ⇒英数字のみの項目をエスケープするべきではありません
	%>
	var xDataMap = {
		  strLogName      					: "<% = apstrLogName %>"
		, intShoriMode						: <%=P_CON_SHORI_MODE_SEARCH%>
	    , hidstrWkCreateDateTime	 	 	: $("#hidstrSyokiWkCreateDateTime").val()
		, selKigyoCode						: $("#idShiiresakiHacchuKigyoSelector").val()
		, selKigyoMei						: afAjaxSearch_EscapeSJIS($("#idShiiresakiHacchuKigyoSelector option:selected").text())
		, selTenpoCode						: $("#idShiiresakiHacchuTenpoSelector").val()
		, selTenpoMei						: afAjaxSearch_EscapeSJIS($("#idShiiresakiHacchuTenpoSelector option:selected").text())
		, hidHachuMotoKbn					: xRdoHachuMotoKbn
		, selNakaCyoaiCode					: $("#idHacchuMotoShiiresakiSelector").val()
		, selNakaCyoaiMei					: afAjaxSearch_EscapeSJIS($("#idHacchuMotoShiiresakiSelector option:selected").text())
	    , rdoShiiresaki						: $("input:radio[name='rdoShiiresaki']:checked").val()
	    , txtShiiresakiCodeFrom				: $("#txtShiiresakiCode_From").val()
	    , txtShiiresakiCodeTo				: $("#txtShiiresakiCode_To").val()
	    , hidShiiresakiCodeMulti			: $("#txtShiiresakiCode").val()
	    , hidShiiresakiMeisho				: afAjaxSearch_EscapeSJIS($("#idShiiresakiMeisho").val())
		, rdoHachusakiEigyosyoSentakuKbn	: $("input[name=rdoHachusakiEigyosyoSentakuKbn]:checked").val()
		, selMeisai_MaxCount				: $("#selMeisai_MaxCount").val()
	}
	//asDebugShowMap(xDataMap, "asMeisaiSearch")
	$("#divMeisai").load
		(  "../tmf710/meisai_ajax_search_vbs.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	<%' セッション切れチェック %>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 %>
	if (status === "success") {
		switch (text) {
		case "err":
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case "data_none":
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:
			<%' 明細Divを表示 %>
			$("#divMeisai").show();
			asScrollHeightControl();
			break;
		}
	} else {
		<%' ajaxエラー %>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 %>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%Else%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 %>
		if (window.console) {
			window.console.log(text);
		}
		<%End If%>
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 %>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}
/*
<%
'************************************************************************
'*	JS関数名    : asChangeHachuMotoKbnMethod
'*	機能概要    : 発注元区分の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asChangeHachuMotoKbnMethod() {
	if($("input[name=rdoHachuMotoKbn]:checked").val() -0 == 0){
		$("#idHacchuMotoShiiresakiSelector").val(0);
		$("#idHacchuMotoShiiresakiSelector").prop("disabled", true);
		$("#idHacchuMotoShiiresakiSelector_Text").val('');
		$("#idHacchuMotoShiiresakiSelector_Text").prop("disabled", true);
		$("#tdHacchuMotoShiiresakiSearchArea").removeClass("HacchuMotoShiiresakiSearchAreaOpener_TN");
	}else{
		$("#idHacchuMotoShiiresakiSelector_Text").prop("disabled", false);
		$("#idHacchuMotoShiiresakiSelector").prop("disabled", false);
		$("#tdHacchuMotoShiiresakiSearchArea").addClass("HacchuMotoShiiresakiSearchAreaOpener_TN");
		//afSetNakaChyoai();
	}
}
*/
<%
'************************************************************************
'*	JS関数名    : asChangeShiiresakiCodeShiteiMethod
'*	機能概要    : 仕入先コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asChangeShiiresakiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShiiresaki]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "0":
	case "2":

		$("#txtShiiresakiCode_To").prop("disabled", true);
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

		$("#txtShiiresakiCode_To").prop("disabled", true);
		$("#txtShiiresakiCode_To").addClass("txtDisabled");
		$("#txtShiiresakiCode_To").val('');

		$("#txtShiiresakiCode_From").hide();
		$("#txtShiiresakiCode").show();
		
		break;
	}
}

<%
'************************************************************************
'*	Javascript関数名: asjSetCookie
'*	機能概要		: クッキー設定
'*	引数			: なし
'*	備考			:
'*  更新履歴   		: Rev 14.3.10 新規作成 by tamura
'************************************************************************
%>
function asjGetCookie() {
    //表示件数
	$("#selMeisai_MaxCount").val(asGetCookieWithDefault("selMeisai_MaxCount", <%=P_CON_MAX_COUNT_DEFAULT%>));
}
<%
'************************************************************************
'*	Javascript関数名: asGetCookieWithDefault
'*	機能概要		: クッキー取得
'*	引数			: なし
'*	備考			:
'*  更新履歴    	: Rev 14.3.10 新規作成 by tamura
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
