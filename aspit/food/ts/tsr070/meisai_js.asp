<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apstrWkComType <> CON_TENPO Then
        '店舗セレクトボックスを利用
        Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
        '店舗検索レイヤーを利用
        Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトボックスを利用
        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
    End If
    
    
%>

<script type="text/javascript">
//<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apShiteiDateFrom;
var apShiteiDateTo;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");

	apMeisaiParameter = cfCreateParameterObj();
	<%'DateObj取得 '%>
	apShiteiDateFrom = cfCreateDateObj("dateShiteiDateFrom","仕入日(From)","<%=apstrKitenDay %>","<%=P_CON_MIN_YEAR_FROM %>","<%=P_CON_MAX_YEAR %>");
	apShiteiDateTo   = cfCreateDateObj("dateShiteiDateTo","仕入日(To)","<%=apstrEndDay %>","<%=P_CON_MIN_YEAR_TO %>","<%=P_CON_MAX_YEAR %>");
	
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
			
				<%'検索実行 '%>
				asMeisaiSearch();
				break;
			case "imgCmdPreview":	<%'『プレビュー』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				<%'プレビュー実行 '%>
				asPreview("");
				break;

			case "imgShiteiDateFrom_Calender":	<%' 『仕入日付(From)』（カレンダー） '%>
				apShiteiDateFrom.showCalendar();
				break;
			case "imgShiteiDateTo_Calender":	<%' 『仕入日付(To)』（カレンダー） '%>
				apShiteiDateTo.showCalendar();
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
	
	//仕入日のラジオボタン変更時処理
	$("input[name=rdoKikan]").click(asChangeShiirebiMethod);
	//出力単位のラジオボタン変更時処理
	$("input[name=rdoShutsuryoku]").click(asChangeShutsuryokuMethod);


	<%'カレンダーの設定 '%>
	$("#dateShiteiDateFrom_Y, #dateShiteiDateFrom_M, #dateShiteiDateFrom_D").change(apShiteiDateFrom.setWeekName);
	$("#dateShiteiDateTo_Y, #dateShiteiDateTo_M, #dateShiteiDateTo_D").change(apShiteiDateTo.setWeekName);
		
	<%'表示初期化処理 '%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%
'************************************************************************
'*	JS関数名    : asChangeShiirebiMethod
'*	機能概要    : 仕入日のラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by 末永
'************************************************************************
%>
function asChangeShiirebiMethod() {
	var xShiirebiMethod = $("input[name=rdoKikan]:checked").val();
	
	switch (xShiirebiMethod) {
	
	//【単日指定】
	case "<%= P_CON_KIKAN_SINGLE %>":

		$("#idKikanArea_T select, #idKikanArea_T input").attr("disabled", true);
        $("#imgCalendarOn").hide();
        $("#imgCalendarOff").show();
		break;
		
	//【範囲指定】
	case "<%= P_CON_KIKAN_RANGE %>": 

		$("#idKikanArea_T select, #idKikanArea_T input").removeAttr("disabled");
        $("#imgCalendarOn").show();
        $("#imgCalendarOff").hide();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeShutsuryokuMethod
'*	機能概要    : 出力単位のラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by 末永
'************************************************************************
%>
function asChangeShutsuryokuMethod() {
	var xShutsuryokuMethod = $("input[name=rdoShutsuryoku]:checked").val();
	
	switch (xShutsuryokuMethod) {
	
	//【地区別】
	case "<%= P_CON_SORT_CHIKU %>":

        $("#idChiku").text("地区計");
		break;
	//【業態別】
	case "<%= P_CON_SORT_GYOTAI %>": 

        $("#idChiku").text("業態計");
		break;
	}
}


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}

	<%'表示制御 '%>
	apShiteiDateFrom.setWeekName();
	apShiteiDateTo.setWeekName();
	asToggleDivKensaku(true);
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdPreview]").show();
		$("img[name=imgPdfBase]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
	//仕入日のラジオボタン変更時処理
	asChangeShiirebiMethod();
	//出力単位のラジオボタン変更時処理
	asChangeShutsuryokuMethod();

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function afValidateInput(){
	
	<%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
	var $xObj;
	var $xObj2;

	<%'更新日付：日付妥当性チェック・大小比較チェック '%>
	var $xFromY = $("#dateShiteiDateFrom_Y");
	var $xFromM = $("#dateShiteiDateFrom_M");
	var $xFromD = $("#dateShiteiDateFrom_D");
	var $xToY = $("#dateShiteiDateTo_Y");
	var $xToM = $("#dateShiteiDateTo_M");
	var $xToD = $("#dateShiteiDateTo_D");
	if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
	}
	if ($("input[name=rdoKikan]:checked").val() == <%=P_CON_KIKAN_RANGE %>){
	    if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
		    if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
			    return false;
		    }
		    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
			    if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
				    return false;
			    }
		    }
	    }
	}
    if ($xFromY.val() == "" || $xToY.val() == "") {
        alert(MSG_ERR012);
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
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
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
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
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
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function asMeisaiSearch() {

	var jChikuCd = ''     //検索対象地区CD
	var jTenpoCd   = ''     //検索対象店舗CD
	var jBumonCd = ''     //検索対象部門CD
	var jWkCreateDate = ''  //ワーク作成日付
	
	
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();

	asDebugShowMap(xDataMap, "asMeisaiSearch")
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");

	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tsr070/meisai_ajax_search.asp"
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
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			if ($("#strSourceId").val() == "") {
    			$("#divMeisai").show();
            } else {
                $("#hidMeisaiSearchResult").show();
            }    

			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("hidselMeisaiChiku");
			apMeisaiParameter.addFormDefById("hidselMeisaiTenpo");
			apMeisaiParameter.addFormDefById("hidselMeisaiBumon");
			apMeisaiParameter.addFormDefById("hidintKikan");
			apMeisaiParameter.addFormDefById("hidstrDateFrom");
			apMeisaiParameter.addFormDefById("hidstrDateTo");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("strSourceId");

			apMeisaiParameter.addFormDefById("strSysDate");
			apMeisaiParameter.addFormDefById("hidintShukeiTani");
			apMeisaiParameter.addFormDefById("hidintMeisai");
			apMeisaiParameter.addFormDefById("hidintChiku");
			apMeisaiParameter.addFormDefById("hidintGoukei");
			apMeisaiParameter.addFormDefById("hidintKamoku");
			apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
			apMeisaiParameter.addFormDefById("selChiku_Meisai");
			apMeisaiParameter.addFormDefById("selTenpo_Meisai");
			apMeisaiParameter.addFormDefById("selBumon_Meisai");
			apMeisaiParameter.addFormDefById("hidintPrevOrNext");
			apMeisaiParameter.addFormDefById("hidKigyoCd");
			apMeisaiParameter.addFormDefById("hidintChikuIndex");
			apMeisaiParameter.addFormDefById("hidintBumonIndex");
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
	<%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

	if (vObj != undefined) {
		$("#strSourceId").val(vObj.id);
		switch (vObj.id) {
		case "imgMeisai_PrevSearch":	<%'前のデータに戻る'%>
		    $("#hidintPrevOrNext").val(<%=P_CON_PREV_DATA %>);
		    if (0 < $("#selBumon_Meisai").prop("selectedIndex")) {
		        //前の部門		        
		        $("#divMeisai").hide();
		        $("#selBumon_Meisai").prop("selectedIndex",$("#selBumon_Meisai").prop("selectedIndex") - 1);
		        
		        asSelectChange("selBumon_Meisai", $("#selBumon_Meisai").val());
		        $("#divMeisai").show();
		    
		    } else if (0 < $("#selTenpo_Meisai").prop("selectedIndex")){
		        //前の店舗
		        
		        $("#divMeisai").hide();
		        $("#selTenpo_Meisai").prop("selectedIndex",$("#selTenpo_Meisai").prop("selectedIndex") - 1);  
		        asSelectChange("selTenpo_Meisai", $("#selTenpo_Meisai").val());

		        $("#divMeisai").show();
		        
		    } else if (0 < $("#selChiku_Meisai").prop("selectedIndex")){
		        //前の地区
		        
		        $("#divMeisai").hide();
		        $("#selChiku_Meisai").prop("selectedIndex",$("#selChiku_Meisai").prop("selectedIndex") - 1);
		        asSelectChange("selChiku_Meisai", $("#selChiku_Meisai").val());      
		        $("#divMeisai").show();
		    
		    }

			break;
		case "imgMeisai_NextSearch":	<%'次のデータに進む'%>
		    $("#hidintPrevOrNext").val(<%=P_CON_NEXT_DATA %>);
		    if ($("#selBumon_Meisai").prop("selectedIndex") < $("#selBumon_Meisai").prop("length") - 1) {
		        //次の部門
		        $("#divMeisai").hide();
		        $("#selBumon_Meisai").prop("selectedIndex",$("#selBumon_Meisai").prop("selectedIndex") + 1);
		        asSelectChange("selBumon_Meisai", $("#selBumon_Meisai").val());
		        $("#divMeisai").show();
		    
		    } else if ($("#selTenpo_Meisai").prop("selectedIndex") < $("#selTenpo_Meisai").prop("length") - 1){
		        //次の店舗
		        
		        $("#divMeisai").hide();
		        $("#selTenpo_Meisai").prop("selectedIndex",$("#selTenpo_Meisai").prop("selectedIndex") + 1);    
		        asSelectChange("selTenpo_Meisai", $("#selTenpo_Meisai").val());
		        $("#divMeisai").show();
		        
		    } else if ($("#selChiku_Meisai").prop("selectedIndex") < $("#selChiku_Meisai").prop("length") - 1){
		        //次の地区
		        
		        $("#divMeisai").hide();
		        $("#selChiku_Meisai").prop("selectedIndex",$("#selChiku_Meisai").prop("selectedIndex") + 1);
		        asSelectChange("selChiku_Meisai", $("#selChiku_Meisai").val());
		        $("#divMeisai").show();
		    
		    }

			break;
		case "imgAllDataPreview":       <%'全データ出力'%>
			<%'一番上にスクロールさせる '%>
			$(window).scrollTop(0);
			
			<%'プレビュー実行 '%>
			asPreview(vObj.id);
			break;
		case "imgSelectDataPreview":    <%'選択データ出力'%>
			<%'一番上にスクロールさせる '%>
			$(window).scrollTop(0);
			var xDataMap = apMeisaiParameter.getDataMap();
            xDataMap["selChiku_Meisai"] = $("#selChiku_Meisai").val();
            xDataMap["selTenpo_Meisai"] = $("#selTenpo_Meisai").val();
            xDataMap["selBumon_Meisai"] = $("#selBumon_Meisai").val();

			<%'プレビュー実行 '%>
			asPreview(vObj.id);
		}
	}
	<%' 明細Div・コマンドボタンを非表示 '%>
	$("#divMeisai").hide();

	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	if (vObj.id == "") {
		<%' パラメータ取得 '%>
		var xDataMap = apMeisaiParameter.getDataMap();
		
		asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
		<%' 明細Divをクリア '%>
		$("#divMeisai").html("");
		<%' Ajax実行 '%>
		$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
		$("#divMeisai").load
		(  "../tsr070/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
	}
}


<%
'************************************************************************
'*	JS関数名    : asSelectChange
'*	機能概要    : ｾﾚｸﾄﾎﾞｯｸｽ変更時の処理（ページ内遷移）
'*	引数        : jValue　ｾﾚｸﾄﾎﾞｯｸｽ・選択値
'*	備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function asSelectChange(vObjId,vObjVal){

	if (vObjId != undefined) {
		$("#strSourceId").val(vObjId);
	}
	//各セレクトボックス毎のデータ取得処理
	switch (vObjId) {
    case "selChiku_Meisai":
	    // 選択内容をhidden項目に格納し、検索条件とする
	    frmMeisai.hidselMeisaiChiku.value = vObjVal;
	    frmMeisai.hidintChikuIndex.value  = $("#selChiku_Meisai").prop("selectedIndex");
        break;
    case "selTenpo_Meisai":
	    frmMeisai.hidselMeisaiChiku.value = frmMeisai.selChiku_Meisai.value;
    	frmMeisai.hidselMeisaiTenpo.value = vObjVal;
        break;
    case "selBumon_Meisai":
	    frmMeisai.hidselMeisaiChiku.value = frmMeisai.selChiku_Meisai.value;
	    frmMeisai.hidselMeisaiTenpo.value = frmMeisai.selTenpo_Meisai.value;
	    frmMeisai.hidintBumonIndex.value  = $("#selBumon_Meisai").prop("selectedIndex");
        frmMeisai.hidselMeisaiBumon.value = vObjVal;
        break;
    }
	

	var xDataMap = apMeisaiParameter.getDataMap();
	asDebugShowMap(xDataMap, "asSelectChange")

    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});	
	switch (vObjId) {
	case "selChiku_Meisai":
	    if ($("#hidintMeisai").val() == <%=P_CON_MEISAI_TENPO %> || $("#hidintMeisai").val() == <%=P_CON_MEISAI_TENPOANDBUMON %>) {
	        $("#divTenpo_Select").html("");
	        $("#divTenpo_Select").load
		        (  "../tsr070/meisai_ajax_search.asp"
		          , xDataMap
		          , function(text, status) {asSelectChange_CallBack(text, status);}
		        );
		} else if ($("#hidintMeisai").val() == <%=P_CON_MEISAI_BUMON %>) {
		    $("#divBumon_Select").html("");
            $("#divBumon_Select").load
                (  "../tsr070/meisai_ajax_search.asp"
                  , xDataMap
                  , function(text, status) {asSelectChange_CallBack(text, status);}
                );
		} else {
	        $("#divResult_MeisaiSearch").html("");
	        $("#divResult_MeisaiSearch").load
		        (  "../tsr070/meisai_ajax_search.asp"
		          , xDataMap
		          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		        );

			xDataMap["strSourceId"] = "divPageButtons";
            $("#divPageButtons").html("");
            $("#divPageButtons").load
	            (  "../tsr070/meisai_ajax_search.asp"
	              , xDataMap
	              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
	            );	
            
		}
	    break;
	case "selTenpo_Meisai":
	    if ($("#hidintMeisai").val() == <%=P_CON_MEISAI_BUMON %> || $("#hidintMeisai").val() == <%=P_CON_MEISAI_TENPOANDBUMON %>) {
	        $("#divBumon_Select").html("");
	        $("#divBumon_Select").load
		        (  "../tsr070/meisai_ajax_search.asp"
		          , xDataMap
		          , function(text, status) {asSelectChange_CallBack(text, status);}
		        );
		} else {
	        $("#divResult_MeisaiSearch").html("");
	        $("#divResult_MeisaiSearch").load
		        (  "../tsr070/meisai_ajax_search.asp"
		          , xDataMap
		          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		        );		

            xDataMap["strSourceId"] = "divPageButtons";
            $("#divPageButtons").html("");
            $("#divPageButtons").load
	            (  "../tsr070/meisai_ajax_search.asp"
	              , xDataMap
	              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
	            );	
            $("#strSourceId").val("selTenpo_Meisai");
		}
	    break;
	case "selBumon_Meisai":
	    $("#divResult_MeisaiSearch").html("");
	    $("#divResult_MeisaiSearch").load
		    (  "../tsr070/meisai_ajax_search.asp"
		      , xDataMap
		      , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		    );	

        xDataMap["strSourceId"] = "divPageButtons";
        $("#divPageButtons").html("");
        $("#divPageButtons").load
	        (  "../tsr070/meisai_ajax_search.asp"
	          , xDataMap
	          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
	        );	
        $("#strSourceId").val("selBumon_Meisai");
		break;
	}

}
function asSelectChange_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			<%'明細Div・コマンドボタンを表示 '%>
			if ($("#strSourceId").val() == "selChiku_Meisai") {
			    $("#divTenpo_Select").show();
			} else if ($("#strSourceId").val() == "selTenpo_Meisai") {
			    $("#divBumon_Select").show();
			}

			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();

			apMeisaiParameter.addFormDefById("hidselMeisaiChiku");
			apMeisaiParameter.addFormDefById("hidselMeisaiTenpo");
			apMeisaiParameter.addFormDefById("hidselMeisaiBumon");
			apMeisaiParameter.addFormDefById("hidintKikan");
			apMeisaiParameter.addFormDefById("hidstrDateFrom");
			apMeisaiParameter.addFormDefById("hidstrDateTo");
			apMeisaiParameter.addFormDefById("lngRecordCnt");
			apMeisaiParameter.addFormDefById("strSourceId");

            apMeisaiParameter.addFormDefById("strSysDate");
            apMeisaiParameter.addFormDefById("hidintShukeiTani");
            apMeisaiParameter.addFormDefById("hidintMeisai");
			apMeisaiParameter.addFormDefById("hidintShutsuryoku");
			apMeisaiParameter.addFormDefById("hidintChiku");
			apMeisaiParameter.addFormDefById("hidintGoukei");
			apMeisaiParameter.addFormDefById("hidintKamoku");
			apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
			apMeisaiParameter.addFormDefById("hidintPrevOrNext");
			apMeisaiParameter.addFormDefById("hidKigyoCd");
			apMeisaiParameter.addFormDefById("hidintChikuIndex");
			apMeisaiParameter.addFormDefById("hidintBumonIndex");
			asConsoleLog("明細ParameterObjの初期化完了");

            if ($("#strSourceId").val() == "selChiku_Meisai" && ($("#hidintMeisai").val() == <%=P_CON_MEISAI_TENPO %> || $("#hidintMeisai").val() == <%=P_CON_MEISAI_TENPOANDBUMON %>)) {
                asSelectChange("selTenpo_Meisai",$("#selTenpo_Meisai").val());
			} else if ($("#strSourceId").val() == "selChiku_Meisai" && $("#hidintMeisai").val() == <%=P_CON_MEISAI_BUMON %>) {
			    asSelectChange("selBumon_Meisai",$("#selBumon_Meisai").val());
			} else if ($("#strSourceId").val() == "selTenpo_Meisai" &&  ($("#hidintMeisai").val() == <%=P_CON_MEISAI_BUMON %> || $("#hidintMeisai").val() == <%=P_CON_MEISAI_TENPOANDBUMON %>)) {
                asSelectChange("selBumon_Meisai",$("#selBumon_Meisai").val());
			}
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

}


<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function asPreview(vstrSourceId) {

	if (vstrSourceId == "") {
		<%' 帳票Divをクリア・非表示 '%>
		$("#divReport").html("");
		$("#divReport").hide();
		$("#divMeisai").hide();
		$("#divMeisai").html("");
	}
	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 '%>
	if (vstrSourceId == "imgAllDataPreview" || vstrSourceId == "imgSelectDataPreview") {
	    var xDataMap = apMeisaiParameter.getDataMap(); 
	} else if (vstrSourceId == ""){
	    var xDataMap = apKensakuParameter.getDataMap();
    }
	asDebugShowMap(xDataMap, "asPreview")
	$("#divReport").load
		(  "../tsr070/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
}


<%
'************************************************************************
'*  JS関数名    : asPreview_CallBack
'*  機能概要    : 帳票出力後処理(コールバック)
'*  引数        : text:応答テキスト
'*              : status:結果ステータス
'*  備考        : 無し
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
%>
function asPreview_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.strMessage === "") {
				<%' 帳票表示 '%>
				var xUrl = "";
				xUrl = xUrl + "../tsr070/pop_pdf.asp";
				xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
				var xOption = ""
				xOption = xOption + "width=900,height=600,left=50,top=50";
				xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=no,scrollbars=no";
				window.open(xUrl, "", xOption)
			} else {
				<%' エラーメッセージ表示 '%>
				afShowMessage(xResult.strMessage);
				asToggleDivKensaku(false);
			}
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			asToggleDivKensaku(false);
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		asToggleDivKensaku(false);
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容をメッセージ部に表示 '%>
		$("#divReport").html(text);
		$("#divReport").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

// -->
</script>

<%
End Sub
%>
