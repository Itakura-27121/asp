<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apstrWkComType <> CON_TENPO Then
	    '配送部門名セレクトボックスを利用
	    Call csIncludeTenpoSelectHeader_Param("idHaisoBumonSelector", apblnConst_DebugMode)
    End If

    '地区名セレクトボックスを利用
    Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
    '店舗名セレクトボックスを利用
    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)

	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apMeisaiParameter;
var apInsertLayerParameter;
var apTaishoKikan;

$(function(){
	//ParameterObj取得
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intDisplayCount");
	apMeisaiParameter = cfCreateParameterObj();
	apInsertLayerParameter = cfCreateParameterObj();
	//DateObj取得
	apTaishoKikan = cfCreateDateObj("dateTaishoKikan", "対象期間", "", <%=P_CON_MIN_YEAR %>, <%=P_CON_MAX_YEAR %>, 100, 100 );
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		//全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		//name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	//『検索実行』（コマンド）
				//一番上にスクロールさせる
				$(window).scrollTop(0);

				//入力検索条件を検証する
				if (!afValidateInput()) {
					break;
				}

				//クッキー値保存
				//apKensakuParameter.saveCookie();
				
				//検索実行
                $("#idhidInterval").val("0");
				asMeisaiSearch();
				break;

			case "imgCmdInsert":	//『新規登録』（コマンド）

				asOpenPopupInsertLayer(0, -1);
				break;

			case "imgTaishoKikan_Calender":	// 『対象期間』（カレンダー）
				apTaishoKikan.showCalendar();
				break;

			case "imgReset":	// 『入力リセット』（ボタン）
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;

		    case "imgBackUrl":  //『戻る』（コマンド)
				frmBackUrl.submit();
				break;

		    case "imgBefore6":    // 6週間前
		        $("#idhidInterval").val("-6");
		        asMeisaiSearch();
		        break;

		    case "imgBefore1":    // 1週間前
		        $("#idhidInterval").val("-1");
		        asMeisaiSearch();
		        break;

		    case "imgAfter1":    // 1週間後
		        $("#idhidInterval").val("1");
		        asMeisaiSearch();
		        break;

		    case "imgAfter6":    // 6週間後
		        $("#idhidInterval").val("6");
		        asMeisaiSearch();
		        break;
		}
		
		//全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	});
	
	//カレンダーの設定
	$("#dateTaishoKikan_Y, #dateTaishoKikan_M, #dateTaishoKikan_D").change(apTaishoKikan.setWeekName);

	//****************************************
 	//閉じる前にアラート(レイヤー１段目)
 	<%' cfClosePopupに割り込み %>
 	var funcOriginal = cfClosePopup;
	cfClosePopup = function() {
        //検索条件のIDが表示か非表示かどうかで確認メッセージの出力を判定
        if(0 < $("#divInsertKensaku").size() && document.getElementById('divInsertKensaku').style.display == 'none'){        
            if ($("#hidInputMeisaiModify").val() == 'true') {
                if (!confirm("<%=P_CON_CONFIRM_MSG %>")) {
		            return false;
	            }            
            }
        }
	    funcOriginal();
	}

 	//閉じる前にアラート(レイヤー２段目)
 	<%' cfClosePopupSecondに割り込み %>
 	var funcOriginalSecond = cfClosePopupSecond;
	cfClosePopupSecond = function() {
	    if (document.getElementById('idHacchubiSettei').style.display == 'block' || document.getElementById('idShimejikanSettei').style.display == 'block' || document.getElementById('idKyujituSettei').style.display == 'block'){
            //設定のレイヤーが表示されているときのみ
            if ($("#hidInputMeisaiModify2").val() == 'false') {
                if (!confirm("<%=P_CON_CONFIRM_MSG2 %>")) {
	                return false;
                }
            }
	    }
        funcOriginalSecond();
        $("#hidInputMeisaiModify2").val("false");
	}
	
	//表示初期化処理
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		//フォームコンポーネントの初期化(セレクト共通部品も初期化)
		frmKensaku.reset();
	}

	//表示制御
	apTaishoKikan.setWeekName();

	asToggleDivKensaku(true);
	if (!vResetFlg) {
		//コマンドボタンの表示制御
		$("img[name=imgCmdSearch]").show();
		$("img[name=imgCmdInsert]").show();
		$("img[name=imgCmdRedirectHaisoCalendar]").show();
		
	    <%If apstrBackUrl <> "" Then %>
            $("img[name=imgBackUrl]").show();
        <%End If %>

		//コマンド部の横幅調整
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
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afValidateInput(){

	//更新日付：日付妥当性チェック
	var $xKikanY = $("#dateTaishoKikan_Y");
	var $xKikanM = $("#dateTaishoKikan_M");
	var $xKikanD = $("#dateTaishoKikan_D");

	if (!cfValidateIsDate_jQueryObj($xKikanY, $xKikanM, $xKikanD)) {
		return false;
	}

	var xValues;
	//地区名：必須チェック
	xValues = $("#idChikuSelector").val() || [];
	if (xValues.length == 0) {
		alert(cfReplaceMessage(MSG_ERR001, "地区名"));  //地区名を選択してください
		$("#idChikuSelector").focus();
		return false;
	}

	//店舗名：必須チェック
	xValues = $("#idTenpoSelector").val() || [];
	if (xValues.length == 0) {
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));  //店舗名を選択してください
		$("#idTenpoSelector").focus();
		return false;
	}

    //配送部門名と店舗名の同一チェック
	if (xValues.length == 1) {
	    //店舗名が単一選択の場合、配送部門名と同一の先は選択不可
	    <%If apstrWkComType = CON_TENPO Then %>
	        //店舗ログイン時はログイン店舗Indexと選択店舗Indexを比較
		    if (<%=xLoginHaisoBumonIdx %> == $("#idTenpoSelector").val()) {
		        alert("配送部門と同一の店舗は選択できません。");
    		    return false;
		    }
	    <%Else %>
	        //本部ログイン時は選択配送部門Indexと選択店舗Indexを比較
		    if ($("#idHaisoBumonSelector").val() == $("#idTenpoSelector").val()) {
		        alert("配送部門と同一の店舗は選択できません。");
    		    return false;
		    }
        <%End If %>
	}

	return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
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
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	//画像を変更
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>");
	}
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asMeisaiSearch() {

    if ($("#idhidInterval").val() == "0") {
    //検索実行
        $("#idhidKensakuCalYMD").val($("#dateTaishoKikan_Y").val() + "/" + $("#dateTaishoKikan_M").val() + "/" + $("#dateTaishoKikan_D").val());

        //地区名称取得
        var SelectedChikuName = $("#idChikuSelector option:selected" ).map(function() {
            return $(this).text();
        }).get().join(",");
        $("#idChikuName").val(SelectedChikuName);

        //店舗名称取得
        var SelectedTenpoName = $("#idTenpoSelector option:selected" ).map(function() {
            return $(this).text();
        }).get().join(",");
        $("#idTenpoName").val(SelectedTenpoName);

        //配送ﾊﾟﾀｰﾝ名称取得
        $("#idHaisoPatternName").val($("#idHaisoSelector option:selected" ).text());

	    //パラメータ取得
	    var xDataMap = apKensakuParameter.getDataMap();
	    asDebugShowMap(xDataMap, "asMeisaiSearch")
    }else{
    //更新時、何週間後 or 何週間前
        $("#idhidKensakuCalYMD").val($("#idhidCalYMD").val());

	    //パラメータ取得
	    var xDataMap = apMeisaiParameter.getDataMap();
	    asDebugShowMap(xDataMap, "asMeisaiSearch")
    }
    
	// 明細Div・コマンドボタンを非表示
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// 明細Divをクリア
	$("#divMeisai").html("");

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisai").load
		(  "../tmfb80/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

function asMeisaiSearch_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}

	// 処理結果確認
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case 0:
			//明細Div・コマンドボタンを表示
			$("#divMeisai").show();

			//明細ParameterObjの初期化
			asConsoleLog("明細ParameterObjの初期化");
			apMeisaiParameter.initialize();
			apMeisaiParameter.addFormDefById("hidHaisoBumonCD");
			apMeisaiParameter.addFormDefById("hidHaisoBumonName");
			apMeisaiParameter.addFormDefById("hidHaisoBumonIdx");
			apMeisaiParameter.addFormDefById("hidChikuCD");
			apMeisaiParameter.addFormDefById("hidChikuName");
			apMeisaiParameter.addFormDefById("hidTenpoCD");
			apMeisaiParameter.addFormDefById("hidTenpoName");
			apMeisaiParameter.addFormDefById("hidTenpoIdx");
			apMeisaiParameter.addFormDefById("hidHaisoPatternCD");
			apMeisaiParameter.addFormDefById("hidHaisoPatternName");
			apMeisaiParameter.addFormDefById("idhidInterval");
			apMeisaiParameter.addFormDefById("idhidKensakuCalYMD");
			asConsoleLog("明細ParameterObjの初期化完了");
			
			//カレンダ内に休日区分を出力する
			var xCalNohinbi;        //納品日
			var xCalHacchubi;       //発注日
			var xCalKbn;            //休日区分
			var xShime;             //締時間
			var xChangeID;          //配送設定を表示するID
			var xChangeShimeID;     //締時間を表示するID
			var xHikakuValue = "";  //配送のみを表示するための比較用変数(地区CD+店舗CD+納品日+配送ﾊﾟﾀｰﾝCD)
			//明細件数取得
			var xListCnt = $("#idListCnt").val() - 0;
			
			for(var i = 0; i < xListCnt; i++){
			    //納品日のMM/DD部分を取得($("#idCalDispKbn_" + i).val()の内容はYYYY/MM/DDYYYY/MM/DDX[納品日+発注日+休日設定区分])
			    xCalNohinbi = $("#idCalDispKbn_" + i).val().slice(0, 10);
			    //発注日を取得(YYYY/MM/DD)
			    xCalHacchubi = $("#idCalDispKbn_" + i).val().slice(10, 20);
			    //締時間を取得
			    xShime = $("#idCalDispShimejikan_" + i).val();
			    //休日区分設定を取得
			    xCalKbn = $("#idCalDispKbn_" + i).val().slice(-1);
			    //表示するするIDを設定(calSetID20140405-1)
			    xChangeID = "calSetID" + xCalNohinbi.replace(/[\/]/g, "") + "-" + xCalKbn;
			    if(xCalHacchubi != "9999/99/99"){
    			    //表示するするIDを設定(calSetID0405-1)
			        xChangeShimeID = "calSetID" + xCalHacchubi.replace(/[\/]/g, "") + "-9";
			    }
			    
			    if((xHikakuValue == $("#idHikakuValue_" + i).val()) && (xCalKbn != "9")){
			        //休日・配送両方のデータがあった場合は、配送のみ表示するため処理無し(休日区分をDESCで取得している)
			    }else{
			        if(xCalKbn == "0"){
			            //休日設定の場合
                        $("#" + xChangeID).text("休日設定あり");
                        $("#" + xChangeID).addClass("calSetClassQ");
			        }else if(xCalKbn == "1"){
			            //配送設定の場合
                        $("#" + xChangeID).text("配送設定あり");
                        $("#" + xChangeID).addClass("calSetClassH");
                        if(xCalHacchubi != "9999/99/99" && xShime != "99:99"){
                            $("#" + xChangeShimeID).text("締時間設定あり");
                            $("#" + xChangeShimeID).addClass("calSetClassS");
                        }
			        }else if(xCalKbn == "9"){
			            //締時間設定の場合
                        $("#" + xChangeShimeID).text("締時間設定あり");
                        $("#" + xChangeShimeID).addClass("calSetClassS");
			        }
			    }
			    
			    xHikakuValue = $("#idHikakuValue_" + i).val();
			}

			break;
		case 1:
			// データ無し
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			// エラー
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		//エラー内容を明細部に表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		//F12開発者ツールのコンソールにエラー内容を出力
		if (window.console) {
			window.console.log(text);
		}
	}
	// 検索条件入力部非表示化・ajaxWait画面非表示化
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)
'*  引数        : vVal
'*  備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asOpenPopupInsertLayer(vVal, vIdx) {

	// 明細Div・新規登録レイヤ・コマンドボタンを非表示
//	$("#divMeisai").hide();
	$("#idInsertLayerMeisai").html("");
	$("#idInsertLayer").hide();

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	
	// ajaxWait画像を表示
	afAjaxWaitShow()

    //vValの値によって新規登録かｶﾚﾝﾀﾞ遷移かを判定
    if(vVal == 0){
        //新規登録遷移の場合、選択日付を空白
    	$("#hidSelectCalYear").val("");
    	$("#hidSelectCalMonth").val("");
    	$("#hidSelectCalDay").val("");
    }else{
        //ｶﾚﾝﾀﾞ遷移の場合、選択日付を引き継ぐ
    	$("#hidSelectCalYear").val($("#calSetID" + vVal + "-year").val());
    	$("#hidSelectCalMonth").val($("#calSetID" + vVal + "-month").val());
    	$("#hidSelectCalDay").val($("#calSetID" + vVal + "-day").val());
    }

	//パラメータ取得
	apInsertLayerParameter.initialize();

	apInsertLayerParameter.addFormDefById("idHaisoBumonSelector");
	apInsertLayerParameter.addFormDefById("hidSelectCalYear");
	apInsertLayerParameter.addFormDefById("hidSelectCalMonth");
	apInsertLayerParameter.addFormDefById("hidSelectCalDay");
	apInsertLayerParameter.addFormDefById("idHaisoCdJoin");
	apInsertLayerParameter.addFormDefById("idHaisoNmJoin");
	apInsertLayerParameter.addFormDefById("idSelect_Common_KitenDay");
    if(vVal != 0){
        //カレンダからの遷移の場合、検索条件を引き継ぐ
	    apInsertLayerParameter.addFormDefById("hidHaisoBumonIdx");
	    apInsertLayerParameter.addFormDefById("hidChikuCD");
	    apInsertLayerParameter.addFormDefById("hidTenpoIdx");
	    apInsertLayerParameter.addFormDefById("hidHaisoPatternCD");
    }
	var xDataMap = apInsertLayerParameter.getDataMap();
	asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idInsertLayerMeisai").load
		(  "../tmfb80/meisaiInsert_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupInsertLayer_CallBack(text, status, vIdx);}
		);
}

function asOpenPopupInsertLayer_CallBack(text, status, vIdx) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status === "success") {
		// レイヤーを表示
		afShowLayer("idInsertLayer");

	    // 検索条件入力部非表示化・ajaxWait画面非表示化
	    asToggleDivKensaku(false);
	    afAjaxWaitHide();

		if(vIdx != -1){
		    asOpenPopupInsertMeisai(vIdx);
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		//エラー内容を明細部に表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		//F12開発者ツールのコンソールにエラー内容を出力
		if (window.console) {
			window.console.log(text);
		}
	    // 検索条件入力部非表示化・ajaxWait画面非表示化
	    asToggleDivKensaku(false);
	    afAjaxWaitHide();

	}
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertMeisai
'*  機能概要    : 新規登録レイヤ明細表示(ajax)
'*  引数        : vVal
'*  備考        : 新規登録レイヤーで検索実行後の画面表示
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asOpenPopupInsertMeisai(vIdx) {

	// 明細Div・新規登録レイヤ・コマンドボタンを非表示
	$("#divInsertKensaku").css("display", "none");

	// ajaxWait画像を表示
	afAjaxWaitShow()

	$("#hidIdx").val(vIdx);

	//パラメータ取得
	apInsertLayerParameter.initialize();

	apInsertLayerParameter.addFormDefById("hidIdx");
	apInsertLayerParameter.addFormDefById("hidHaisoBumonCD");
	apInsertLayerParameter.addFormDefById("hidHaisoBumonName");
	apInsertLayerParameter.addFormDefById("hidChikuCD_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidChikuNM_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidTenpoCD_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidTenpoNM_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidNohinbi_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidPatternCD_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidPatternNM_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidSetteiKbn_" + vIdx);
	apInsertLayerParameter.addFormDefById("hidHyojiKbn_" + vIdx);
	apInsertLayerParameter.addFormDefById("idSelect_Common_KitenDay");

	var xDataMap = apInsertLayerParameter.getDataMap();
	asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divInsertMeisai").load
		(  "../tmfb80/meisaiInsert_layer_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupInsertMeisai_CallBack(text, status);}
		);
}

function asOpenPopupInsertMeisai_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}

	// 処理結果確認
	if (status === "success") {
		// レイヤーを表示
		switch ($("#hidLayerSearchResult").val() - 0) {
		case 0:
    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			break;

		case 1:
			// データ無し
    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			afShowMessageLayer("<%= MSG_INF007 %>");
			break;
		default:
			// エラー
    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			afShowMessageLayer("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		//エラー内容を明細部に表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		//F12開発者ツールのコンソールにエラー内容を出力
		if (window.console) {
			window.console.log(text);
		}
	}

	// 検索条件入力部非表示化・ajaxWait画面非表示化
	asToggleDivKensaku(false);
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
