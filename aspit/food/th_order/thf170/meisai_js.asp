<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 9. 9 商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------

	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("intBumonCD", apblnConst_DebugMode)	
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("intShiteiKamokuCD", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiHacchuSelectHeader_Param("idOrderBunruiSelector", apblnConst_DebugMode)
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresaki_thf020_SelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresaki_thf020_SearchHeader_Param(False, apblnConst_DebugMode)
	'仕入先配送パターンセレクトボックスを利用
	Call csIncludeHaisouPatternSelectHeader_Param("intHaisoPatternCD", apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("intDaiBunruiCD", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("intChuBunruiCD", apblnConst_DebugMode)
    '商品情報表示レイヤーを利用
    Call csIncludeSafetyFoodInfoLayer(apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apSyokuzaiInfoParameter;
var apMeisaiParameter;
var apUpdateDateFrom;
var apUpdateDateTo;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");

	apSyokuzaiInfoParameter = cfCreateParameterObj();
	
	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	apUpdateDateFrom = cfCreateDateObj("idNouhinDate", "<% = apNouhinDateLbl%>", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	<%'『検索実行』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				//未更新データチェック
    			if (!afIsIgnoreInputData('<%=MSG_COMF006%>')) {
        			return false;
    			}
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				asSetCookie();
				asChangeHidukeShitei();        //納品(発注)日制御処理
				
				$("#intShoriMode").val("<% =  P_CON_SHORI_MODE_SEARCH%>");
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			
			case "imgCmdOrderEnteredSearch":	<%'『発注入力済検索』（コマンド） '%>
					<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				//未更新データチェック
    			if (!afIsIgnoreInputData('<%=MSG_COMF006%>')) {
        			return false;
    			}
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				asSetCookie();
				asChangeHidukeShitei();        //納品(発注)日制御処理
				
				$("#intShoriMode").val("<% =  P_CON_SHORI_MODE_SEARCH_ENTERD%>");
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			
			case "imgCmdUpdate":	<%'『更新』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);

				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				<%'明細更新実行 '%>
				asUpdate_Meisai();
				break;

			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	
	
	// タイトル部
    // 現在時刻
    setInterval("asAddCurrentTime()", 1000)
	
	<%'コード・指定方法 '%>
	$("input[name=intShokuzaiCDShiteiMethod]").click(asChangePrototypeCodeShiteiMethod);
	<%'カレンダーの設定 '%>
	$("#idNouhinDate_Y, #idNouhinDate_M, #idNouhinDate_D").change(apUpdateDateFrom.setWeekName);
	
	<%'表示初期化処理 '%>
	asInitialize(false);
	
	<%'[発注条件：日付指定]変更処理%>
	$("input[name=intHidukeShitei]").click(asChangeHidukeShitei);
	
	<%' 『日付指定』（カレンダー）押下時処理 '%>
	$(document).on("click", "#imgNouhinDate_Calender", function() {
		apUpdateDateFrom.showCalendar();
	});
	
	//食材名押下時
    $(document).on("click",".SHOKUZAIMEI_Meisai_link", function(){
        asDisplayLayer_Shokuzai(this);
	});
	
	//条件検索部の高さ調整
	asSetKensakuJokenHeight(450)
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%
'************************************************************************
'*	JS関数名    : asSetKensakuJokenHeight
'*	機能概要    : 検索条件部高さ調整
'*	引数        : vHeight:検索条件部の高さ
'*	備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asSetKensakuJokenHeight(vHeight) {
	if($(window).height()-225 > vHeight){
		$(".divHedderFrame").css("height",vHeight+"px")
	}else{
		var xJokenHight = $(window).height() - 225
		$(".divHedderFrame").css("height",xJokenHight);
	}
}



<%
'************************************************************************
'*	JS関数名    : asAddCurrentTime
'*	機能概要    : 現在時刻を加算する
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
var apCurrentTime   //現在時刻
apCurrentTime = new Date('<%=apstrCurrentTime %>');
function asAddCurrentTime() {
    var xHours
    var xMinutes
    apCurrentTime.setSeconds(apCurrentTime.getSeconds()+1);

    //0埋め
    xHours = ('0' + apCurrentTime.getHours()).slice(-2);
    xMinutes = ('0' + apCurrentTime.getMinutes()).slice(-2);

    $(".GenzainoJikoku_Value").text(xHours + ':' + xMinutes);
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	
	<%'クッキー値の適用 '%>
	$("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
	asGetCookie()
	<%'表示制御 '%>
	asChangePrototypeCodeShiteiMethod();
	apUpdateDateFrom.setWeekName();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
			//Fixedの明細ヘッダ部をスクロールする
    $(window).scroll(function () {
    	//レイアウト調整
    	if($("#divKensaku").css("display") == "block"){
            $("#idFixedAreaMeisai").css("left", -$(window).scrollLeft()+470);
        }else{
            $("#idFixedAreaMeisai").css("left", -$(window).scrollLeft()+10);
        }
	    });
		
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdOrderEnteredSearch]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 8.25 直近納品日不具合対応 by安田
'************************************************************************
%>
function afValidateInput(){
	
	<%'部門セレクト：必須チェック%>
	if($("#intBumonCD").children().length != 1 && $("#intBumonCD option:selected" ).val() == "0"){
		alert("部門を指定して入力してください。");
		$("#intBumonCD").focus();
		return false;
	}
	
	<%'発注分類セレクト：空白チェック%>
	//発注分類：セレクトボックスの中身なし→エラー
	if($("#idOrderBunruiSelector").children().length == 0){
		alert("発注分類にデータが存在しないため、操作できません。");
		$("#idTenpoSelector").focus();
		return false;
	}
	
	<%'仕入先セレクト：中身チェック%>
	if($("#idShiiresakiSelector").children().length == 1 && $("#idShiiresakiSelector option:selected" ).val() == "0"){
		alert("発注可能な仕入先・配送部門データが存在しません。。");
		$("#idShiiresakiSelector").focus();
		return false;
	}
	
	<%'コード：コードチェック・半角文字数チェック(13)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#frmKensaku input[name=intShokuzaiCDShiteiMethod]:checked").val();
	switch(xMethod) {
	case "<% = G_CON_SHITEI_METHOD_RANGE_THF170 %>":
	case "<% = G_CON_SHITEI_METHOD_VALUE_THF170 %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170 %>":
		$xObj = $("#strKigyoShokuzaiCD_From");
		$xObj2 = $("#strKigyoShokuzaiCD_To");
		cfValidateSQL_jQueryObj($xObj);
		if(!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"食材コード", true)){
			return false;
		}
		
		if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
			return false;
		}
		if (xMethod == "<% = G_CON_SHITEI_METHOD_RANGE_THF170 %>") {
			cfValidateSQL_jQueryObj($xObj2);
			if(!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"食材コード", true)){
				return false;
			}
			
			if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if ($xObj.val() > $xObj2.val()) {
					alert("コードの範囲指定が誤っています");
					$xObj.focus();
					return false;
				}
			}
		} else {
			$xObj2.val("");
		}
		break;
	case "<% = G_CON_SHITEI_METHOD_MULTIPLE_THF170 %>":
		$xObj = $("#strKigyoShokuzaiCD_Multi");
		$xObj2 = $("#strKigyoShokuzaiCD_MultiTemp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		<%'空白削除・配列に分解'%>
		var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
		xArray = _.filter(xArray, function(str) {return (str != "")});
		$xObj.val(xArray.join("\n"));
		for (var xIdx in xArray) {
			var xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if(!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"食材コード", true)){
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
					$xObj.focus();
					return false;
				}
			} else {
				xArray.splice(xIdx, 1);
			}
		}
		if (xArray.length > <% = P_CON_MAX_CODE_MULTIPLE %>) {
			alert("<% = P_CON_MAX_CODE_MULTIPLE %>件まで指定可能です");
			$xObj.focus();
			return false;
		}
		$xObj.val(xArray.join("\n"));
		break;
	}
	<%'名称：禁則チェック・全角文字数チェック(50) '%>
	$xObj = $("#strKigyoSyokuzaiName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
		return false;
	}

	<%'納品日(発注日)：日付妥当性チェック'%>
	var $xFromY = $("#idNouhinDate_Y");
	var $xFromM = $("#idNouhinDate_M");
	var $xFromD = $("#idNouhinDate_D");

	if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
	
	if($xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val() < "<%=apstrReqHatchuSoteibi%>"){
		alert("過去の日付は入力できません。");
		return false;
	}
	return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	$("#divKuuhaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>");

	}
	
	//レイアウト調整
    asAdjustLayout(vFlg);
}
<%'
'************************************************************************
'*  JS関数名    : asChangePrototypeCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asChangePrototypeCodeShiteiMethod() {
	var xPrototypeCodeShiteiMethod = $("input[name=intShokuzaiCDShiteiMethod]:checked").val();
	switch (xPrototypeCodeShiteiMethod) {
	case "<%=G_CON_SHITEI_METHOD_VALUE_THF170%>":
	case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170%>":
		//値指定 or 前方一致
		$("#strKigyoShokuzaiCD_From").prop("disabled", false).removeClass("txtDisabled");
		$("#strKigyoShokuzaiCD_To").prop("disabled", true).addClass("txtDisabled");
		$("#strKigyoShokuzaiCD_Multi").prop("disabled", true).addClass("txtDisabled");
		$("#idSyokuzaiCodeTextArea").hide();
		$("#idSyokuzaiCodeText").show();
		asSetKensakuJokenHeight(450);
		break;
	case "<%=G_CON_SHITEI_METHOD_MULTIPLE_THF170%>":
		//複数指定
		$("#strKigyoShokuzaiCD_From").prop("disabled", true).addClass("txtDisabled");
		$("#strKigyoShokuzaiCD_To").prop("disabled", true).addClass("txtDisabled");
		$("#strKigyoShokuzaiCD_Multi").prop("disabled", false).removeClass("txtDisabled");
		$("#idSyokuzaiCodeText").hide();
		$("#idSyokuzaiCodeTextArea").show();
		asSetKensakuJokenHeight(500);
		break;
	case "<%=G_CON_SHITEI_METHOD_RANGE_THF170%>":
		//範囲指定
		$("#strKigyoShokuzaiCD_From").prop("disabled", false).removeClass("txtDisabled");
		$("#strKigyoShokuzaiCD_To").prop("disabled", false).removeClass("txtDisabled");
		$("#strKigyoShokuzaiCD_Multi").prop("disabled", true).addClass("txtDisabled");
		$("#idSyokuzaiCodeTextArea").hide();
		$("#idSyokuzaiCodeText").show();
		asSetKensakuJokenHeight(450);
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asChangeHidukeShitei
'*  機能概要    : 発注条件:日付指定の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 8.25 直近納品日不具合対応 by安田
'************************************************************************
%>
function asChangeHidukeShitei() {
	var xHidukeShitei = $("input[name=intHidukeShitei]:checked").val();
	switch (xHidukeShitei) {
	case "<% = P_CON_NOUHINBI_SHITEI%>":			<%'納品日'%>
		$("#idHidukeShiteiSelectLbl").text("<% = apNouhinDateLbl%>");
		<%'DateObj取得 '%>
		apUpdateDateFrom = cfCreateDateObj("idNouhinDate", "<% = apNouhinDateLbl%>", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
		break;

	case "<% = P_CON_HACCHUBI_SHITEI%>":			<%'発注日'%>
		$("#idHidukeShiteiSelectLbl").text("発注日");
		<%'DateObj取得 '%>
		apUpdateDateFrom = cfCreateDateObj("idNouhinDate", "発注日", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
		break;
		
	case "<% = P_CON_TYOKKINNOUHINBI_SHITEI%>":		<%'直近納品日'%>
		$("#idHidukeShiteiSelectLbl").text("<% = apNouhinDateLbl%>");
		<%'DateObj取得 '%>
		apUpdateDateFrom = cfCreateDateObj("idNouhinDate", "<% = apNouhinDateLbl%>", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 8.25 直近納品日不具合対応 by安田
'************************************************************************
%>
function asMeisaiSearch() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	
	<%'科目=「選択なし」以外なら表示%>
	if($("#intShiteiKamokuCD option:selected").val() != "0"){
		$("#KamokuShiteiBox").show()
		$("#idJokenKamoku").text($("#intShiteiKamokuCD option:selected").text());
	}else{
		$("#KamokuShiteiBox").hide()
	}

	<%'【店舗名】【納品日(発注日)】【部門名】【発注入力日】表示%>
	$("#idHacchuJokenBox").show()
	$("#idJokenTepoName").text($("#idTenpoSelector option:selected").text());
	$("#idJokenNouhinDate").text($("#idNouhinDate_Y option:selected").val() + "年" + $("#idNouhinDate_M option:selected").val() + "月" + $("#idNouhinDate_D option:selected").val() + "日" + $("#idNouhinDate_W").text());
	$("#idJokenBumonName").text($("#intBumonCD option:selected").text());
	$("#idJokenHacchuDate").text("<% = apHatchuSoteibiForDisplay%>");
	<%'【納品日】ﾗﾍﾞﾙ判断%>
	var xHidukeShitei = $("input[name=intHidukeShitei]:checked").val();
	switch (xHidukeShitei) {
	case "<% = P_CON_NOUHINBI_SHITEI%>":			<%'納品日'%>
		$("#idJokenHidukeShiteiLbl").text("<% = apNouhinDateLbl%>");
		break;
	case "<% = P_CON_HACCHUBI_SHITEI%>":			<%'発注日'%>
		$("#idJokenHidukeShiteiLbl").text("発注日");
		break;
	case "<% = P_CON_TYOKKINNOUHINBI_SHITEI%>":		<%'直近納品日'%>
		$("#idJokenHidukeShiteiLbl").text("直近<% = apNouhinDateLbl%>");
		$("#idJokenNouhinDate").text($("#idJokenNouhinDate").text() + "以降");
		break;
	}
	
	//発注分類セレクトのValueを分割
    if ($("#idOrderBunruiSelector").val() != 0) {
        $("#intHatchuBunruiTempoGyotaiKubun").val($("#idOrderBunruiSelector").val().substring(0,1));  //1文字目    ：発注分類店舗業態区分
        //xHatchuBunruiOrderBookSeigyoKubun = $("#idOrderBunruiSelector").val().substring(1,2);       //2文字目    ：発注分類オーダーブック制御区分
        $("#intHatchuBunruiCD").val($("#idOrderBunruiSelector").val().substring(2));                  //3文字目以降：発注分類CD
    }else{
    	$("#intHatchuBunruiTempoGyotaiKubun").val(0);    //1文字目    ：発注分類店舗業態区分
        $("#intHatchuBunruiCD").val(0);                  //3文字目以降：発注分類CD
    }
	
    //仕入先セレクトのValueを分割
    if ($("#idShiiresakiSelector").val() != 0) {
        //1文字目が1の場合：2文字目以降は仕入先CD、2の場合：2文字目以降は配送部門CD
        if ($("#idShiiresakiSelector").val().substring(0,1) == 1) {
            $("#lngShiiresakiCD").val(Number($("#idShiiresakiSelector").val().substring(1)));  //1~8文字目  ：仕入先CD
            $("#intHaisoBumonCD").val(0);                                                      //0          ：配送部門CD
        } else {
        	$("#lngShiiresakiCD").val(0);                                                      //0          ：仕入先CD
            $("#intHaisoBumonCD").val(Number($("#idShiiresakiSelector").val().substring(1)));  //1~8文字目  ：配送部門CD
        }
    }else{
    	$("#lngShiiresakiCD").val(0);  //0(選択なし) ：仕入先CD
    	$("#intHaisoBumonCD").val(0);  //0(選択なし) ：配送部門CD
    }
	
	//表示順
	var vhojijunCd = $("#idHyojiJunSelector").val()
	$("#strHyojijunSql").val($("#strHyojijunSql_" + vhojijunCd).val())
	
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../thf170/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);

}
function asMeisaiSearch_CallBack(text, status) {

	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}

	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <%=P_CON_AJAX_RESULT_ERROR %>:	                            // エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case <%= P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA%>:	// 発注表示項目データ無し
			afShowMessage("<%= MSG_ERR046%>");
			break;
		case <%= P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST%>:	        // 発注想定日が過ぎた
			afShowMessage("<%= MSG_ERR047%>");
			break;
		case <%=P_CON_AJAX_RESULT_SEARCH_NODATA %>:	                    // 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		case <%=P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER %>:	            // 最大表示件数オーバー
			afShowMessage('<%= Replace(MSG_INF024,"{0}",apMaxDisplayCount) %>');
			break;
        case <%=G_CON_RESULT_CODE_NG %>:                                // エラー
            afShowMessage("<%= MSG_ERR057%>");
            break;
        case <%=P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE %>:           // 部門-発注分類選択妥当性エラー
            afShowMessage("<%= MSG_ERR062%>");
            break;
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			$("img[name=imgCmdUpdate]").show();
			
			<%'明細ParameterObjの初期化 '%>
//			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("strLogName");
			
			//検索条件部
			apMeisaiParameter.addFormDefById("idTenpoSelector");
			apMeisaiParameter.addFormDefById("intBumonCD");
			apMeisaiParameter.addFormDefById("intShiteiKamokuCD");
			apMeisaiParameter.addFormDefById("intHidukeShitei_<% = P_CON_NOUHINBI_SHITEI%>");
			apMeisaiParameter.addFormDefById("intHidukeShitei_<% = P_CON_HACCHUBI_SHITEI%>");
			apMeisaiParameter.addFormDefById("intHidukeShitei_<% = P_CON_TYOKKINNOUHINBI_SHITEI%>");
			apMeisaiParameter.addFormDefById("idNouhinDate_Y");
			apMeisaiParameter.addFormDefById("idNouhinDate_M");
			apMeisaiParameter.addFormDefById("idNouhinDate_D");
			apMeisaiParameter.addFormDefById("intDisplayCount");
			apMeisaiParameter.addFormDefById("idHyojiJunSelector");
			apMeisaiParameter.addFormDefById("strHyojijunSql");
			apMeisaiParameter.addFormDefById("idOrderBunruiSelector");
			apMeisaiParameter.addFormDefById("intHatchuBunruiTempoGyotaiKubun");
			apMeisaiParameter.addFormDefById("intHatchuBunruiCD");
			apMeisaiParameter.addFormDefById("idShiiresakiSelector");
			apMeisaiParameter.addFormDefById("lngShiiresakiCD");
			apMeisaiParameter.addFormDefById("intHaisoBumonCD");
			apMeisaiParameter.addFormDefById("intHaisoPatternCD");
			apMeisaiParameter.addFormDefById("intDaiBunruiCD");
			apMeisaiParameter.addFormDefById("intChuBunruiCD");
			apMeisaiParameter.addFormDefById("strKigyoShokuzaiCD_From");
			apMeisaiParameter.addFormDefById("strKigyoShokuzaiCD_Multi");
			apMeisaiParameter.addFormDefById("strKigyoShokuzaiCD_To");
			apMeisaiParameter.addFormDefById("intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_VALUE_THF170%>");
			apMeisaiParameter.addFormDefById("intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_MULTIPLE_THF170%>");
			apMeisaiParameter.addFormDefById("intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170%>");
			apMeisaiParameter.addFormDefById("intShokuzaiCDShiteiMethod_<%=G_CON_SHITEI_METHOD_RANGE_THF170%>");
			apMeisaiParameter.addFormDefById("strKigyoSyokuzaiName");
			apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
			apMeisaiParameter.addFormDefById("idSelect_Common_LogonKigyoCd");
			apMeisaiParameter.addFormDefById("idSelect_Common_LogonUserId");
			apMeisaiParameter.addFormDefById("idSelect_Common_TenpoKubun");
			apMeisaiParameter.addFormDefById("idSelect_Common_KitenDay");
			
			//ページ遷移関連
			apMeisaiParameter.addFormDefById("intCurrentPage");
			apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
			apMeisaiParameter.addFormDefById("hidMaxPage");
			apMeisaiParameter.addFormDefById("intPageHoukou");
			apMeisaiParameter.addFormDefById("lngRcdNumber");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			
			//抽出最大件数
			apMeisaiParameter.addFormDefById("lngSaidaiKensu");
			apMeisaiParameter.addFormDefById("strSourceId");
			asConsoleLog("明細ParameterObjの初期化完了");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	
	var ua = navigator.userAgent;
	var isIE8 = ua.match(/msie [8.]/i);

	if ((isIE8)) {
	    //IE8の場合に動く処理
	   $("#idMeisaiTable").width($("#idMeisaiHeader").width());
	   $("#idtdMeisaiTop1").width($("#divMeisai").width());
	   $("#divMeisai").css("top","260px");
	}else{
		//明細横幅調整
		$("#idMeisaiTable").width($("#idMeisaiHeader").width());
		$("#idMeisaiHeader").width($("#idMeisaiHeader").width());
	}

	//明細表示位置調整
	if($("#divKensaku").css("display") == "block"){
        asAdjustLayout(true);
    }else{
        asAdjustLayout(false);
    }
	
	<%'ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

	var xintPageHoukou;
	var xlngRcdNumber = $("#lngRcdNumber").val();
	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgPagePrev2_MeisaiSearch":	<%'先頭ページに戻る'%>
			xintPageHoukou = 1;
			xlngRcdNumber = ($("#intMeisaiDisplayCount").val() - 0) * (-1);
			break;
		case "imgPagePrev_MeisaiSearch":	<%'前ページに戻る'%>
			xintPageHoukou = 2;
			break;
		case "intCurrentPage":				<%'指定ページへ移動'%>
			xintPageHoukou = 1;
		xlngRcdNumber = ($("#intMeisaiDisplayCount").val() - 0) * (vObj.value - 2);
			break;
		case "imgPageNext_MeisaiSearch":	<%'次ページに進む'%>
			xintPageHoukou = 1;
			break;
		case "imgPageNext2_MeisaiSearch":	<%'最終ページに進む'%>
			xintPageHoukou = 1;
			xlngRcdNumber = ($("#intMeisaiDisplayCount").val() - 0) * ($("#hidMaxPage").val() - 2);
			break;
		case "intMeisaiDisplayCount":		<%'表示件数変更'%>
			xintPageHoukou = 0;
			xlngRcdNumber = 0;
			break;
		}
	}
	
    var xShoriMode
    if ($("#intShoriMode").val() == '<%=P_CON_SHORI_MODE_SEARCH_ENTERD%>' || $("#intShoriMode").val() == '<%=P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD%>') {
        xShoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD%>;
    } else {
        xShoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
    }
	
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()

	
	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
//	xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
//	xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
	
	//ページ遷移情報
	xDataMap["intDisplayCount"]   = xDataMap["intMeisaiDisplayCount"];
	xDataMap["intShoriMode"]      = xShoriMode;
    xDataMap["intPageHoukou"]     = xintPageHoukou;
    xDataMap["lngRcdNumber"]      = xlngRcdNumber;
    xDataMap["hidCreateDateTime"] = $("#hidCreateDateTime").val();

	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
	$("#divMeisai").html("");
	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../thf170/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asUpdate_Meisai() {
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	$("img[name=imgCmdUpdate]").hide();
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["hidCreateDateTime"] = $("#hidCreateDateTime").val();
	
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asUpdate_Meisai");
	<%' 明細Divをクリア '%>
	asConsoleLog("明細Divをクリア");
//	$("#divMeisai").html("");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../thf170/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asUpdate_Meisai_CallBack(text, status);}
		);
}
function asUpdate_Meisai_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <%=P_CON_AJAX_RESULT_ERROR %>:	            // エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case <%=P_CON_AJAX_RESULT_UPDATE_NODATA %>:	    // 更新対象データ無し
			afShowMessage("<%= MSG_INF023%>");
			break;
		case <%=P_CON_AJAX_RESULT_UPDATE_DATE_PAST %>:  // 更新時日付跨ぎ
			afShowMessage("<%= MSG_ERR048%>");
			break;
		default:	                                    // 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
            //afShowMessage('999 / 999 件 の食材の更新処理が完了しました。');

			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	//明細表示位置調整
	if($("#divKensaku").css("display") == "block"){
        asAdjustLayout(true);
    }else{
        asAdjustLayout(false);
    }
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asDisplayLayer_Shokuzai
'*	機能概要    : レイヤ表示(食材)(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 9. 9 商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'************************************************************************
%>
function asDisplayLayer_Shokuzai(vthis) {
    var xIdx;
	
    xIdx = $(".clsShokuzaiLink").index(vthis);  //インデックスをセット


	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
    //商品情報レイヤ個別機能処理URL
    var xUrl = "../thf170/meisai_layer_Shokuzai.asp"
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                    : "<% = apstrLogName %>"
		, intShoriMode                  : '<% = P_CON_SHORI_MODE_SHOKUZAI_HYOJI %>'
		, strCreateDateTime             : $('#hidCreateDateTime').val()
		, intTenpoCD                    : $("#idTenpoSelector").val()
		, intBumonCD                    : $("#intBumonCD").val()
		, intTekiyoKubun                : $(".clshidTekiyoKubun").eq(xIdx).val()
		, strNohimbi                    : $(".clshidNohimbi").eq(xIdx).val()
		, strShokuzaiCD                 : $(".clshidShokuzaiCD").eq(xIdx).val()
		, lngShiiresakiCD               : $(".clshidShiiresakiCD").eq(xIdx).val()
		, lngHaisoBumonCD               : $(".clshidHaisoBumonCD").eq(xIdx).val()
		, intHaisoPatternCD             : $(".clshidHaisoPatternCD").eq(xIdx).val()
		, intIndex                      : xIdx
		, blnShokuNoAnshin_DisplayFlag  : $('#hidShokuNoAnshin_DisplayFlag').val()
		, strGyoshaShokuzaiCD           : $(".clshidGyoshaShokuzaiCD").eq(xIdx).val()
		, intFCMode			            : $("#idSelect_Common_Mode").val()
		, strKitenDay	                : $("#idSelect_Common_KitenDay").val()
	}

	asDebugShowMap(xDataMap)
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

    //引数:企業CD,店舗CD,店舗区分,店舗FC区分,食材CD,食材名称,業者CD,業者食材CD,個別機能処理URL,個別機能処理用引継変数
    csOpenSafetyFoodInfoLayer(<% =aplngLogonKigyoCd%>, <% =apintReqTenpoCD%>
                                , <% =Trim(Session("wk_ComType"))%>, <% =apintTenpoFcKubun%>
                                , $(".clshidShokuzaiCD").eq(xIdx).val(), $(".clsShokuzaiMeisho").eq(xIdx).text()
                                , $(".clshidShiiresakiCD").eq(xIdx).val(), $(".clshidGyoshaShokuzaiCD").eq(xIdx).val()
                                , xUrl, xDataMap);

}

<%
'************************************************************************
'*	JS関数名    : asSetCookie
'*	機能概要    : クッキー保存処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asSetCookie() {
    csSetCookie("thf170HidukeShite", $("input[name=intHidukeShitei]:checked").val());  //日付指定チェックボックス
    csSetCookie("thf170HyojiJun", $("#idHyojiJunSelector option:selected").val());     //表示順セレクトボックス
}

<%
'************************************************************************
'*	JS関数名    : asGetCookie
'*	機能概要    : クッキー取得処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asGetCookie() {
	var xValue
    //日付指定チェックボックス
	xValue = csGetCookie("thf170HidukeShite");
	if (xValue == "" || xValue == "undefined") {
		xValue = <% = P_CON_TYOKKINNOUHINBI_SHITEI%>;
	}
	$("#intHidukeShitei_" + xValue).prop("checked", true);
	asChangeHidukeShitei();	 //納品(発注)日制御処理
	
	//表示順セレクトボックス
	xValue = csGetCookie("thf170HyojiJun");
	if (xValue == "" || xValue == "undefined") {
		xValue = <% = apintHyojiJun%>;
	}
	$("#idHyojiJunSelector").val(xValue);
}


<%
'************************************************************************
'*	JS関数名    : asProcessOfChengeAtTheTimeOfHatchuryo
'*	機能概要    : 発注量変更時の処理
'*	引数        : vIdx_Y：インデックス(食材)
'*	            : vIdx_X：インデックス(納品日)
'*	備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asProcessOfChengeAtTheTimeOfHatchuryo(vIdx_Y,vIdx_X) {
    var xYX //座標
    xYX = '_X' + vIdx_X + '_Y' + vIdx_Y;

    //変更無い場合は抜ける
    if ($('#idHatchuryo'+xYX).val() == $('#idBeforeHatchuryo'+xYX).val()) {
        return;
    }
    
    //各項目の値をJSで計算して再セットする
    //合計発注量 [項目No19,36] ： 入力発注量＋発注締済量
    var xGokeiHatchuryo
    xGokeiHatchuryo = Number($("#idHatchuryo_X0_Y"+vIdx_Y).val())
                    + Number($("#idHatchuShimeZumiRyo_Y"+vIdx_Y).text());    //入力発注量＋発注締済量

    if (!isNaN(xGokeiHatchuryo)) {
        $("#idcalcGokeiHatchuryo_Y"+vIdx_Y).text(cfNumericToCommaString(xGokeiHatchuryo));
    }

    //金額 [項目No24, 41] ： 合計発注量 * 発注単価    ※端数四捨五入
    var xKingaku
    xKingaku = xGokeiHatchuryo * Number($("#idhidHatchuTanka_Y"+vIdx_Y).val());  //合計発注量 * 発注単価
    if (!isNaN(xKingaku)) {
        xKingaku = Math.ceil(xKingaku);    //切り上げ
        
        //新しい金額をセットする
        $("#idcalcKingaku_Y"+vIdx_Y).text(cfNumericToCommaString(xKingaku));
        $("#idhidKingaku_Y"+vIdx_Y).val(xKingaku);
    }
    
    if ($("#idHatchuryo"+xYX).val() != $("#idKensakujiHatchuryo"+xYX).val()) {
        //発注量に変更があったら"＊" マークを表示する
        //"＊" マークを表示する
        $("#idUpdateMark" + xYX).text('＊');

        //入力中データ存在フラグを有りにセットする
        $("#hidIsExistInputData").val('True');
    } else {
        //"＊" マークを消す
        $("#idUpdateMark" + xYX).text('');
    }

    //変更無い時の抜ける用に1つ前の値を取っておく
    $('#idBeforeHatchuryo'+xYX).val($('#idHatchuryo'+xYX).val());

    //ワーク更新フラグを立てる
    $("#idWorkUpdateFlag" + xYX).val('True');
    
   //================================================== 
   //【金額】整数桁指定,小数桁指定を含んだ数値チェック
   //==================================================
   if (!cfValidateIsNumeric2($("#idhidKingaku_Y"+vIdx_Y),7,0)) {
       $("#idHatchuryo_X0_Y"+vIdx_Y).focus();
       return;
    }
    
             
    //更新処理
    asHacchuryo_Update(vIdx_Y);

}	


<%'
'************************************************************************
'*  JS関数名    : asHacchuryo_Update
'*  機能概要    : ワーク更新(発注量・金額)
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asHacchuryo_Update(jIdx) {

	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()

	<%' パラメータ取得 '%>
	<%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apMeisaiParameter.getDataMap();
    
    //ワーク更新情報をセット
    xDataMap["intShoriMode"]         = <%=P_CON_SHORI_MODE_UPDATE_WORK_HATCHURYO%>;
    xDataMap["strNohimbiCsv"]        = $('#idhidNohimbi_Y' + jIdx).val();
    xDataMap["strShokuzaiCDCsv"]     = $('#idhidShokuzaiCD_Y' + jIdx).val();
    xDataMap["lngShiiresakiCDCsv"]   = $('#idhidShiiresakiCD_Y' + jIdx).val();
    xDataMap["lngHaisoBumonCDCsv"]   = $('#idhidHaisoBumonCD_Y' + jIdx).val();
    xDataMap["intHaisoPatternCDCsv"] = $('#idhidHaisoPatternCD_Y' + jIdx).val();
    if($('#idHatchuryo_X0_Y'+ jIdx).val() == ""){
    	xDataMap["lngHatchuryoCsv"]      = 0;
    }else{
    	xDataMap["lngHatchuryoCsv"]      = $('#idHatchuryo_X0_Y'+ jIdx).val();
    }
    xDataMap["intBumonCDCsv"]        = $('#idhidBumonCD_X0_Y' + jIdx).val();
    xDataMap["hidCreateDateTime"]    = $("#hidCreateDateTime").val();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");

	<%' Ajax実行 '%>
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisaiDummy").load
		(  "../thf170/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asWakeTableUpdate_CallBack(text, status);}
		);
}
function asWakeTableUpdate_CallBack(text, status) {

	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}

	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <%=P_CON_AJAX_RESULT_ERROR %>:	                            // エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
			
		case <%=P_CON_AJAX_RESULT_SEARCH_NODATA %>:	                    // 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;

		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : asAdjustLayout
'*	機能概要    : レイアウト調整
'*	引数        : true:条件部表示、falsee:条件部非表示
'*	備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function asAdjustLayout(vJokenHyoji) {
    if (vJokenHyoji){
    	$(window).scrollLeft(0);
        $(".FixedAreaMeisai").css("left", -$(window).scrollLeft()+470);
		$("#divMeisai").css("left", -$(window).scrollLeft()+460);
	    $("#idCommonMessageBlock").css("width", $(window).width() - 460);
		$("#idCommonResultMessageBlock").css("width",$(window).width() - 460);
		$("#idCommonResultErrorMessageBlock").css("width",$(window).width() - 460);
    }else{
    	$(window).scrollLeft(0);
    	$(".FixedAreaMeisai").css("left", -$(window).scrollLeft()+10);
    	$("#divMeisai").css("left", -$(window).scrollLeft()+0);
		$("#idCommonMessageBlock").css("width", "100%");
		$("#idCommonResultMessageBlock").css("width", "100%");
		$("#idCommonResultErrorMessageBlock").css("width", "100%");
    }
}

<%
'************************************************************************
'*	JS関数名    : afIsIgnoreInputData
'*	機能概要    : 入力中データを無視するかどうか確認する
'*	引数        : 無し
'*	備考        : true：無視する、false：無視しない
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function afIsIgnoreInputData(vConfirmMessage) {
    if ($("#hidIsExistInputData").val()==='True') {
        
        //入力中データが存在する場合のみ確認する
        if (confirm(vConfirmMessage)) {
            return true;
        }else {
            return false;
        }
    } else {
        return true;
    }
}



// -->
</script>
<%
End Sub
%>


<%
Sub asCreateJavascriptHtml_Meisai2()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'************************************************************************
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時'*  更新履歴    : Rev 14. 5.14 新規作成 by安田に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>


$(function(){
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
		
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
    
     //発注量変更時
    var jIdy //インデックス(変更された行)
    $(".clsBumonHatchuryo_0").blur(function () {
         //インデックスをセット
         jIdy = $(".clsBumonHatchuryo_0").index(this);
         
         if (!afCheckInputHatchuryo(this, 0, jIdy)) {
            $(this).val($(this).data("amount"));
        	return;
         }
         //発注量変更時の処理
         asProcessOfChengeAtTheTimeOfHatchuryo(jIdy,0)

	});
    
    //発注量セットフォーカス時処理
    $(".HATCHURYO_text").focus(function (e) {
        //選択状態にする
        $(this).select();
    });

    //項目説明レイヤ表示
    $(".spanDescriptionLink").click(function () {
        cfShowDescriptionSub_thf170(this, $(this).attr("id"), false);
    });
    
     //発注量の一番上にセットフォーカス
    setTimeout(function () {
        $(".HATCHURYO_text").eq(0).focus();
    }, 0);
    
    //発注量キーダウン時処理
    $(".HATCHURYO_text").keydown(function (e) {
        if (cfIsKeyPressEnter(e)) {
            //Enter押下時
            var xIdx = $(".HATCHURYO_text").index(this);
            if (xIdx + 1 == $(".HATCHURYO_text").length) {
                //一番下の発注量の場合
                if ('<%=xVisibleBtnNext%>' == 'visible') {
                    //次のページボタンが表示されている場合
                    $(this).change();   //キーダウンをキャンセルするので強制的にchangeイベント発生
                    //次のページボタンへセットフォーカス
                    $("#imgPageNext_MeisaiSearch").focus();
                    return false;   //次のページボタンが実行されてしまうのでキーダウンをキャンセルする
                }
            } else {
                //次の発注量へセットフォーカス
                $(".HATCHURYO_text").eq(xIdx + 1).focus();
            }
        }
    })
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>
<%
'************************************************************************
'*	JS関数名    : afCheckInputHatchuryo
'*	機能概要    : 入力チェック(発注量、金額)
'*	引数        : vTarget       ：チェック対象セル(thisを渡す)
'*	            : vClassName    ：クラス名(横軸)
'*	            : vIdx_Y        ：インデックス(縦軸)
'*	備考        : 無し
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'************************************************************************
%>
function afCheckInputHatchuryo(vTarget,vIdx_X,vIdx_Y) {
    var xHatchuryoSeigensu  //発注量制限数
    var xShosuKeta          //小数桁

    //小数桁の設定
    //小数点発注 = 0 の場合、小数点不可であること
    //小数点発注 = 1 の場合、小数点1桁以内であること
    xShosuKeta = $('#idhidShosuHatchu_Y'+vIdx_Y).val();

    //(発注量)整数桁指定,小数桁指定を含んだ数値チェック
    if (!cfValidateIsNumeric2(vTarget,7,xShosuKeta)) {
        return false;
    }

    //発注量制限数チェック
    if ($('#idhidHatchuryoSeigensu_Y'+vIdx_Y).val() != 0) {
        //発注量制限数 <> 0 の場合、「入力数 <= WH_発注入力更新2014．発注量制限数」であること
        xHatchuryoSeigensu = $('#idhidHatchuryoSeigensu_Y'+vIdx_Y).val();
        if (parseFloat($(vTarget).val()) > parseFloat(xHatchuryoSeigensu)) {
            $(vTarget).focus();
            alert(xHatchuryoSeigensu + ' 以内で入力してください');
            return false;
        }
    }

    //(発注量)マイナスチェック
    if (!cfValidateMinus(vTarget)) {
        return false;
    }

    return true;
}

function cfShowDescriptionSub_thf170(vObj, vKeyId, vIsSecond) {
	var xId;
	var xBounds = vObj.getBoundingClientRect();
	var xTop = (xBounds.top + $("body").scrollTop() - 10);
	var xLeft = ($(window).scrollLeft() + 20);
	if ($("#divDescription_" + vKeyId).length == 1) {
		if (cfEqDeviceType(G_CON_DEVICE_TABLET)) {
			xTop = xTop - $("#hidLayerHeight_" + vKeyId).val() - 40;
		} else {
			xTop = xTop - $("#hidLayerHeight_" + vKeyId).val();
		}
		xId = "divDescription_" + vKeyId;
	} else {
		$("#divDescriptionFrame_Default").html(vKeyId);
		xTop = xTop - 80;
		xId = "divDescription_Default";
	}
	if (vIsSecond) {
		cfOpenPopupSecond(xId, xTop, xLeft);
	} else {
		cfOpenPopup(xId, xTop, xLeft);
	}
	$divDescription = $("#"+xId);
	var xLeftMinLimit = ($(window).scrollLeft() + 20);
	//共通側の$divDescription.attr("offsetWidth")が効かないため、xLeftMaxLimitが"NaN"となってしまう。
	//var xLeftMaxLimit = ($(window).scrollLeft() + $(window).width() - 20 - $divDescription.attr("offsetWidth"));
	var xLeftMaxLimit = ($(window).scrollLeft()  + $(window).width() - 600);
	var xNewLeft = xBounds.left + 5;
	if (xNewLeft < xLeftMinLimit) { xNewLeft = xLeftMinLimit }
	if (xNewLeft > xLeftMaxLimit) { xNewLeft = xLeftMaxLimit }
	$divDescription.css("left", xNewLeft + "px");
}

// -->
</script>
<%
End Sub
%>
