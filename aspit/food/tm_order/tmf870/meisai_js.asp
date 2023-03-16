<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'*              : Rev 15.6.19 No.15_010 配送設定チェック改修 by 安田
'*              : Rev 22.9.29 No.339_配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'営業所セレクトを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)
	'配送パターンセレクトボックスを利用
	Call csIncludeHaisoPatternSelectHeader_Shiiresaki("idHaisoSelector", apblnConst_DebugMode)

	'営業所検索レイヤーを利用
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

var xRetFlg

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				csSetCookie("selKensu", $("#idSelKensu").val());
				csSetCookie("rdoKobetu", $("input[name=rdoKobetu]:checked").val());
				csSetCookie("rdoJyoui", $("input[name=rdoJyoui]:checked").val());
				csSetCookie("rdoTorihiki", $("input[name=rdoTorihiki]:checked").val());
				
				// 入力検索条件をチェック
				if (!asCheckInput()) {break;};

				// 検索実行
				asMeisaiSearch();
				break;
			case "imgReset":	// 『入力リセット』

				if (confirm(MSG_COMF016)) {
    				asReset(true);
				}
				break;
				
			case "imgCopyHaiso":	// 『複写設定』(配送設定)
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_COPY%>" );
				$("#hidFukushaKbn").val(1);
				$("#hidRTenpoKbn").val($("#hidKubun").val());
				$("#hidRKigyoCD").val($("#hidKigyoCD").val());
				$("#hidRSEigyoshoCD").val($("#hidSEigyoshoCD").val());
				$("#hidRTenpoCD").val($("#hidTenpoCD").val());
				$("#hidRHaisoCD").val($("#hidHaisoCD").val());
				$("#hidRSelfName").val($("#hidSelfName").val());
				$("#hidRTuikaHaisoKbn").val($("#hidTuikaHaisoKbn").val());
				
				frmReload.submit();
				break;

			case "imgCopyShimejikan":	// 『複写設定』(締時間設定)
				// 処理モードをセット
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_COPY%>" );
				$("#hidFukushaKbn").val(2);
				$("#hidRTenpoKbn").val($("#hidSKubun").val());
				$("#hidRKigyoCD").val($("#hidSKigyoCD").val());
				$("#hidRSEigyoshoCD").val($("#hidSSEigyoshoCD").val());
				$("#hidRTenpoCD").val($("#hidSTenpoCD").val());
				$("#hidRHaisoCD").val($("#hidSHaisoCD").val());
				$("#hidRSelfName").val($("#hidSSelfName").val());
				$("#hidRTuikaHaisoKbn").val($("#hidSTuikaHaisoKbn").val());

				frmReload.submit();
				break;
				
			case "imgCmdHaisoShimejikan_Sp": //『配送・締時間設定(臨時)』(コマンド)
			
			    frmShimejikan_Sp.submit();
			    break;

			case "imgCmdHaisoCheckCalendar": //『配送確認ｶﾚﾝﾀﾞ』(コマンド)
			
			    frmCheckCalendar.submit();
			    break;

		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	<%' 表示条件1のラジオボタン変更時処理 %>
	$("input[name=rdoKobetu]").click(asChangerdoKobetuMethod);
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdHaisoShimejikan_Sp]").css("display", "block");
	$("img[name=imgCmdHaisoCheckCalendar]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// divJyoken内要素の表示制御
	asReset(false);
	
	<%If Trim(CStr(Request("hidCopyUpdResult"))) = "SUCCESS" Then%>
	    //複写更新処理からの遷移時
	    //検索条件入力部非表示化
    	asSetKensakuDisplay(0);
    	afShowMessage("更新が終了しました。<BR><BR>登録内容を確認するには<BR>上の「配送確認カレンダ」を押してください。");
    <%Else %>
	    //初期画面
	    //検索条件入力部表示化
    	asSetKensakuDisplay(1);
    <%End If %>

 	//閉じる前にアラート
 	<%' cfClosePopupに割り込み %>
 	<%' hidCloseConfirmFlag は、二度アラートが聞かれるのでその対応のため使用%>
 	var funcOriginal = cfClosePopup;
    
 	cfClosePopup = function() {
 	    if ($("#hidKensaku").val() == <%=P_CON_KENSAKU_HAISO %>) {
 		    //配送設定
 		    if ($("#hidInputMeisaiModify").val() != undefined){
 			    if ($("#hidInputMeisaiModify").val() == 'true') {
 				    if (!confirm("今設定されようとした内容は登録されませんがよろしいですか？")) {
 					    return false;
 				    }
 				    $("#hidInputMeisaiModify").val('false');
 			    }
 		    }
 		    funcOriginal();
        }else{
 		    //締時間設定
 		    if ($("#hidSInputMeisaiModify").val() != undefined){
 			    if ($("#hidSInputMeisaiModify").val() == 'true') {
 				    if (!confirm("今設定されようとした内容は登録されませんがよろしいですか？")) {
 					    return false;
 				    }
 				    $("#hidSInputMeisaiModify").val('false');
 			    }
 		    }
 		    funcOriginal();
 	    }
 	}


})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
	    //入力リセット押下時
		frmKensaku.reset();
	    <%' 企業セレクト連動 %>
	    $("#idKigyoSelector").change();
	}
	
	<%' Cookie値で初期化 %>
	var xValue;
	<%' 表示件数 %>
	xValue = asGetCookieWithDefault("selKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	$("#idSelKensu").val(xValue);

	<%' 表示条件1 %>
	xValue = asGetCookieWithDefault("rdoKobetu", "<% = P_CON_KOBETU_ALL %>");
	$("input[name=rdoKobetu]").val([xValue]);
	<%' 表示条件2 %>
	xValue = asGetCookieWithDefault("rdoJyoui", "<% = P_CON_JYOUI_OFF %>");
	$("input[name=rdoJyoui]").val([xValue]);
	<%' 表示条件3 %>
	xValue = asGetCookieWithDefault("rdoTorihiki", "<% = P_CON_TORIHIKI_ALL %>");
	$("input[name=rdoTorihiki]").val([xValue]);
	
	<%' 廃棄対象 %>
	asChangerdoKobetuMethod();
	<%' 店舗セレクト %>
	$("#idTenpoSelector").val(0);
	<%' 配送パターン %>
	$("#idHaisoSelector").val(0);
	
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asCheckInput(){

	<%'店舗名：必須チェック%>
	xValues = $("#idTenpoSelector").val() || [];
	if (xValues.length == 0) {
		<%'店舗名を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
		$("#idTenpoSelector").focus();
		return false;
	}
	
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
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
'*	JS関数名    : asChangerdoKobetuMethod
'*	機能概要    : 表示条件２の非表示切り替え
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asChangerdoKobetuMethod(){
    if ($("input[name=rdoKobetu]:checked").val() == "<%= P_CON_KOBETU_ONLY %>"){
		//表示条件2を非活性
		$("input[name=rdoJyoui]").attr("disabled","disabled");
	} else {
		//表示条件2を活性
		$("input[name=rdoJyoui]").removeAttr("disabled");
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を開く'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を閉じる'
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
%>
function asMeisaiSearch() {

    //店舗名称取得
    var SelectedTenpoName = $("#idTenpoSelector option:selected" ).map(function() {
        return $(this).text();
    }).get().join(",");

	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strSysDate            : "<% = apstrSysDate %>"
		, lngEigyosho           : $("#idEigyoshoSelector" ).val()
		, strEigyoshoNm         : afAjaxSearch_EscapeSJIS($("#idEigyoshoSelector option:selected" ).text())
		, lngKigyo              : $("#idKigyoSelector" ).val()
		, strKigyoNm            : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected" ).text())
		, intTenpo              : $("#idTenpoSelector" ).val().join(",")
		, strTenpoNm            : afAjaxSearch_EscapeSJIS(SelectedTenpoName)
		, intHaiso              : $("#idHaisoSelector" ).val()
		, strHaisoNm            : afAjaxSearch_EscapeSJIS($("#idHaisoSelector option:selected" ).text())
		, intKobetu             : $("input[name=rdoKobetu]:checked").val()
		, intJyoui              : $("input[name=rdoJyoui]:checked").val()
		, intTorihiki           : $("input[name=rdoTorihiki]:checked").val()
		, intKensaku            : $("input[name=rdoKensaku]:checked").val()
		, intDisplayInfo        : $("input[name=rdoDisplayInfo]:checked").val()
        , lngDispPage			: 1
        , lngMeisaiDispCnt		: $("#idSelKensu" ).val()
        , intShoriMode          : "<% = apintDefault_ShoriMode %>"
        , intUseTuikaHaisoKbn   : "<% = apintUseTuikaHaisoKbn %>"
	}
	
	asMeisaiDisplay(xDataMap);

}

<%
'************************************************************************
'*  JS関数名    : afPageMove
'*  機能概要    : 明細部のページ遷移、追加ボタン押下時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
%>
function afPageMove(vObj) {
    
	//-- 現在のページセット
	var xDispPage = $("#selPage").val();
    //-- ページ遷移方向
    var xPageHoukou = 0;
    //-- 検索開始レコード位置
    var xRcdNumber = 0;

	switch (vObj.id) {
	case "imgPagePrev2":
		xDispPage = 1;						//-- 先頭ページ
		break;
	case "imgPagePrev":
		xDispPage = xDispPage - 1;			//-- 現在のページ - 1
		xPageHoukou = 2;
		xRcdNumber = $("#hidRcdNumber").val();
		break;
	case "selPage":
//		xDispPage = vObj.value;				//-- 現在のページ
        xPageHoukou = 1;
		xRcdNumber = $("#selMeisaiDispCnt").val() * (vObj.value - 2);
		break;
	case "imgPageNext":
		xDispPage = eval(xDispPage) + 1;	//-- 現在のページ + 1
		xPageHoukou = 1;
		xRcdNumber = $("#hidRcdNumber").val();
		break;
	case "imgPageNext2":
		xDispPage = $("#hidPageMax").val();	//-- 最終ページ
		xPageHoukou = 1;
		xRcdNumber = $("#selMeisaiDispCnt").val() * ($("#hidPageMax").val() - 2);
		break;
	case "selMeisaiDispCnt":
		xDispPage = 1;						//-- 先頭ページ
		break;
	}
	
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strSysDate            : "<% = apstrSysDate %>"
		, lngEigyosho           : $("#hidEigyosho" ).val()
		, strEigyoshoNm         : afAjaxSearch_EscapeSJIS($("#hidEigyoshoNm").val())
		, lngKigyo              : $("#hidKigyo").val()
		, strKigyoNm            : afAjaxSearch_EscapeSJIS($("#hidKigyoNm").val())
		, intTenpo              : $("#hidTenpo" ).val()
		, strTenpoNm            : afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val())
		, intHaiso              : $("#hidHaiso").val()
		, strHaisoNm            : afAjaxSearch_EscapeSJIS($("#hidHaisoNm").val())
		, intKobetu             : $("#hidKobetu").val()
		, intJyoui              : $("#hidJyoui").val()
		, intTorihiki           : $("#hidTorihiki").val()
		, intKensaku            : $("#hidKensaku").val()
		, intDisplayInfo        : $("#hidDisplayInfo").val()
        , lngDispPage			: xDispPage
        , lngMeisaiDispCnt		: $("#selMeisaiDispCnt" ).val()
        , intPageHoukou		    : xPageHoukou
        , intRcdNumber		    : xRcdNumber
        , intShoriMode          : "<% = apintDefault_ShoriMode %>"
        , intUseTuikaHaisoKbn   : $("#hidUseTuikaHaisoKbn").val()
	}

	asMeisaiDisplay(xDataMap);
}



<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asMeisaiDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	asDebugShowMap(vDataMap);
	$("#divMeisai").load
		(  "../tmf870/meisai_ajax_search.asp"
		  , vDataMap
		  , function(text, status) {asDisplay_CallBack(text, status);}
		);
}
function asDisplay_CallBack(text, status) {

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
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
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
'*	JS関数名    : asOpenPopupHaisoSettei
'*	機能概要    : 配送設定画面(ajax)
'*	引数        : vObj      ：ページ遷移アクション起点オブジェクト(何行目のボタンか)
'*	　　        : vBtnKbn   ：設定修正ボタンは0、個別設定ボタンは1
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
%>
function asOpenPopupHaisoSettei(vObj, vBtnKbn) {

    var xIDidx = (vObj.id).substr((vObj.id).indexOf("_"), 4);

    var xTuikaHaisoKbn;
    if(vObj.name == "btnTujyoSettei") {
        //通常配送
        xTuikaHaisoKbn = <%=P_CON_TUJYO_HAISO%>;
        $("#idHaisoLayerTitle").html("配送設定");
    }else{
        //追加配送
        xTuikaHaisoKbn = <%=P_CON_TUIKA_HAISO%>;
        $("#idHaisoLayerTitle").html("即受け追加受注設定");
    }

	// 明細Divをクリア
	$("#idHaisoSetteiLayerMeisai").html("");
	$("#idHaisoSetteiLayer").hide();
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	$(window).scrollLeft(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, strSysDate        : "<% = apstrSysDate %>"
		, intBtnKubun       : vBtnKbn
		, intKubun          : $("#hidKubun" + xIDidx).val()
		, lngKigyoCD        : $("#hidKigyoCD"+ xIDidx).val()
		, lngSEigyoshoCD    : $("#hidSEigyoshoCD" + xIDidx).val()
		, intTenpoCD        : $("#hidTenpoCD" + xIDidx).val()
		, intHaisoCD        : $("#hidHaisoCD" + xIDidx).val()
		, strHaisoNm        : afAjaxSearch_EscapeSJIS($("#hidHaisoNm").val())
		, strSelfNm         : afAjaxSearch_EscapeSJIS($("#hidSelfNm" + xIDidx).val())
		, strJyouiNm        : afAjaxSearch_EscapeSJIS($("#hidJyouiNm" + xIDidx).val())
		, strJyouiKigyoNm   : afAjaxSearch_EscapeSJIS($("#hidJyouiKigyoNm" + xIDidx).val())
		, intTuikaHaisoKbn  : xTuikaHaisoKbn
	}
	asDebugShowMap(xDataMap)
	$("#idHaisoSetteiLayerMeisai").load
		(  "../tmf870/HaisoSettei_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupHaisoSetteiLayer_CallBack(text, status);}
		);
}
function asOpenPopupHaisoSetteiLayer_CallBack(text, status) {

    var xIdx

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
	        // 明細Divをクリア
        	$("#divMeisai").html("");
        	$("#divMeisai").hide();
            //レイヤーを閉じる
	        cfClosePopup();
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
	        // 明細Divをクリア
        	$("#divMeisai").html("");
        	$("#divMeisai").hide();
            //レイヤーを閉じる
	        cfClosePopup();
			afShowMessage("<%= MSG_INF007%>");
			break;
		case 'not_update':	// 検索データ無し
            //レイヤーを閉じる
	        cfClosePopup();
        	afAjaxWaitHide();
			alert("ご不便をお掛けして大変申し訳ありません。\n\n該当の取引先企業様の発注システムとの連携が現時点で対応していないため、\n登録や更新処理ができない状態となっております。\n設定登録や更新処理を行う際は、アスピット（代表078-845-2460）まで\nお手数ですがご連絡下さい。\n\n※連携可能になれば当メッセージは表示されずに、お客様側で設定が可能となります。");
			break;
		case 'no_common':	// 上位を含む通常配送設定がない場合
            //レイヤーを閉じる
	        cfClosePopup();
        	afAjaxWaitHide();
			alert("基本配送が設定されていないため\n即受け追加受注の登録更新処理はできません。");
			break;
		default:
		    // レイヤーを表示
		    afShowLayer("idHaisoSetteiLayer");
            // 正常終了
            $("img[name=imgSystem]").css("display", "block");
	        for(xIdx = 0; xIdx < 7; xIdx++){
		        afOnChangeLeadTime("idSelLeadTime_"  + xIdx, xIdx);
	        }
	        afCheckBoxOn();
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
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : asOpenPopupShimejikanSettei
'*	機能概要    : 締時間設定画面(ajax)
'*	引数        : vObj      ：ページ遷移アクション起点オブジェクト(何行目のボタンか)
'*	　　        : vBtnKbn   ：設定修正ボタンは0、個別設定ボタンは1
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'************************************************************************
%>
function asOpenPopupShimejikanSettei(vObj, vBtnKbn) {

    var xIDidx = (vObj.id).substr((vObj.id).indexOf("_"), 4);

    var xTuikaHaisoKbn;
    if(vObj.name == "btnTujyoSettei") {
        //通常配送
        xTuikaHaisoKbn = <%=P_CON_TUJYO_HAISO%>;
        $("#idShimejikanLayerTitle").html("締時間設定");
    }else{
        //追加配送
        xTuikaHaisoKbn = <%=P_CON_TUIKA_HAISO%>;
        $("#idShimejikanLayerTitle").html("即受け追加受注締時間設定");
    }

	// 明細Divをクリア
	$("#idShimejikanSetteiLayerMeisai").html("");
	$("#idShimejikanSetteiLayer").hide();
	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	$(window).scrollLeft(0);
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, strSysDate        : "<% = apstrSysDate %>"
		, intBtnKubun       : vBtnKbn
		, intKubun          : $("#hidKubun" + xIDidx).val()
		, lngKigyoCD        : $("#hidKigyoCD"+ xIDidx).val()
		, lngSEigyoshoCD    : $("#hidSEigyoshoCD" + xIDidx).val()
		, intTenpoCD        : $("#hidTenpoCD" + xIDidx).val()
		, intHaisoCD        : $("#hidHaisoCD" + xIDidx).val()
		, strHaisoNm        : afAjaxSearch_EscapeSJIS($("#hidHaisoNm").val())
		, strSelfNm         : afAjaxSearch_EscapeSJIS($("#hidSelfNm" + xIDidx).val())
		, strJyouiNm        : afAjaxSearch_EscapeSJIS($("#hidJyouiNm" + xIDidx).val())
		, strJyouiKigyoNm   : afAjaxSearch_EscapeSJIS($("#hidJyouiKigyoNm" + xIDidx).val())
		, intTuikaHaisoKbn  : xTuikaHaisoKbn
	}

	asDebugShowMap(xDataMap)
	$("#idShimejikanSetteiLayerMeisai").load
		(  "../tmf870/ShimejikanSettei_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupShimejikanSetteiLayer_CallBack(text, status);}
		);
}
function asOpenPopupShimejikanSetteiLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
	        // 明細Divをクリア
        	$("#divMeisai").html("");
        	$("#divMeisai").hide();
            //レイヤーを閉じる
	        cfClosePopup();
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
	        // 明細Divをクリア
        	$("#divMeisai").html("");
        	$("#divMeisai").hide();
            //レイヤーを閉じる
	        cfClosePopup();
			afShowMessage("<%= MSG_INF007%>");
			break;
		case 'not_update':	// 登録更新が出来ない企業
            //レイヤーを閉じる
	        cfClosePopup();
        	afAjaxWaitHide();
			alert("ご不便をお掛けして大変申し訳ありません。\n\n該当の取引先企業様の発注システムとの連携が現時点で対応していないため、\n登録や更新処理ができない状態となっております。\n設定登録や更新処理を行う際は、アスピット（代表078-845-2460）まで\nお手数ですがご連絡下さい。\n\n※連携可能になれば当メッセージは表示されずに、お客様側で設定が可能となります。");
			break;
		case 'no_common':	// 上位を含む通常配送設定がない場合
            //レイヤーを閉じる
	        cfClosePopup();
        	afAjaxWaitHide();
			alert("基本配送が設定されていないため\n即受け追加受注の登録更新処理はできません。");
			break;
		default:	// 正常終了
		    // レイヤーを表示
            $("img[name=imgSystem]").css("display", "block");
		    afShowLayer("idShimejikanSetteiLayer");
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
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

//*****以下レイヤー用スクリプト*****

<%
'************************************************************************
'*	JS関数名    : afHaisoHanei
'*	機能概要    : 上位情報反映処理（配送設定）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
%>
function afHaisoHanei() {
    
    var xIdx
    var xWkVal
    
    //移行完了後企業のみ
    if($("#hidListTblIkomaeCnt").val() > 0){
        //ピッキング日
        for(xIdx = 0; xIdx < 7; xIdx++){
            $("#idSelPickDay_" + xIdx).val($("#hidJyouiPickDay_" + xIdx).val());
        }
    }
    
    //リードタイム
    for(xIdx = 0; xIdx < 7; xIdx++){
        if($("#hidJyouiLeadTime_" + xIdx).val() < 0 || $("#hidJyouiLeadTime_" + xIdx).val() > 14){
            $("#idSelLeadTime_" + xIdx).val(-1);
        }else{
            $("#idSelLeadTime_" + xIdx).val($("#hidJyouiLeadTime_" + xIdx).val());
        }
        afOnChangeLeadTime("idSelLeadTime_"  + xIdx, xIdx);
    }
    
    //移行完了後企業かつ通常配送時のみ
    if($("#hidListTblIkomaeCnt").val() > 0 && $("#hidTuikaHaisoKbn").val() == "<%=P_CON_TUJYO_HAISO %>"){
        //特殊休日設定
        for(xIdx = 0; xIdx < $("#hidJyouiHoliDayCnt").val(); xIdx++){
            xWkVal = $("#hidJyouiTokushuDay_" + xIdx).val();
            //チェックOn
            $("#idchkHoliday" + xWkVal).attr({'checked':'checked'});
        }
        
        //祝祭日休業設定
        if($("#hidJyouiSaijituDay").val() == 1){
            $("input[name='rdoHoliDay']").val([<%=P_CON_HOLIDAY_OFF %>]);
        }else{
            $("input[name='rdoHoliDay']").val([<%=P_CON_HOLIDAY_ON %>]);
        }
    }

    //明細変更フラグ設定
    asMeisaiModify();
}

<%
'************************************************************************
'*	JS関数名    : afShimejikanHanei
'*	機能概要    : 上位情報反映処理（締時間設定）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function afShimejikanHanei() {
    
    var xIdx
    var xWkVal

    //締時間
    for(xIdx = 0; xIdx < 7; xIdx++){
        $("#idSelShimejikan_" + xIdx).val($("#hidJyouiShimejikan_" + xIdx).val());
    }

    //明細変更フラグ設定
    asSMeisaiModify();
}

<%
'************************************************************************
'*	JS関数名    : asLayerSetteiReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vHS_Flg : 配送設定は0、締時間設定は1
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asLayerSetteiReset(vHS_Flg) {
var xIdx
    if(vHS_Flg == 0) {
        //配送設定時
        frmHaiso.reset();
		for(xIdx = 0; xIdx < 7; xIdx++){
    		afOnChangeLeadTime("idSelLeadTime_"  + xIdx, xIdx);
    	}
    }else{
        //締時間設定時
        frmShimejikan.reset();
    }
}


<%
'************************************************************************
'*	JS関数名    : afIkkatuHanei
'*	機能概要    : 一括反映処理
'*	引数        : vHS_Flg : 配送設定は0、締時間設定は1
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function afIkkatuHanei(vHS_Flg){

    var xIdx = 0;
    var xFlg = false;

    if(vHS_Flg == 0) {
        //配送設定一括反映
        //リードタイム
        if ($("select[name='selIkkatuLeadTime']").val() != -1){
            xFlg = true;
            //一括用の値が空白以外の場合
            $('[name=selLeadTime]').each(function(){
                $(this).val($("select[name='selIkkatuLeadTime']").val());
                //onChangeイベント(チェック処理)
                afOnChangeLeadTime($(this).attr("id"), xIdx);
                xIdx = xIdx + 1;
	        });
        }

        //移行完了後企業のみ
        if($("#hidListTblIkomaeCnt").val() > 0){
            //ピッキング日
            if ($("select[name='selIkkatuPickDay']").val() != -1){
                xFlg = true;
                //一括用の値が空白以外の場合
                $('[name=selPickDay]').each(function(){
                    if ($(this).is(':visible') == true){
                        //表示されている場合のみ反映
                        $(this).val($("select[name='selIkkatuPickDay']").val());
                    }
	            });
            }
        }
        
        if(!xFlg){
            if($("#hidListTblIkomaeCnt").val() > 0){
                alert("リードタイム、もしくはピッキング日を選択してください");
            }else{
                alert("リードタイムを選択してください");
            }
            $("select[name='selIkkatuLeadTime']").focus();
        }else{
            //明細変更フラグ設定
            asMeisaiModify();
        }
    }else{
        //締時間設定一括反映　
        if ($("select[name='selIkkatuShimejikan']").val() != ""){
            //一括用の値が空白以外の場合
            $('[name=selShimejikan]').each(function(){
                $(this).val($("select[name='selIkkatuShimejikan']").val());

                //明細変更フラグ設定
                asSMeisaiModify();
	        });
        }else{
            alert("締時間を選択してください");
            $("select[name='selIkkatuShimejikan']").focus();
        }
    }
}


<%
'************************************************************************
'*	JS関数名    : afCheckBoxOn
'*	機能概要    : 画面起動時の休日設定チェックボックス設定
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function afCheckBoxOn(){
var xIdx
var xWkVal
    for(xIdx = 0; xIdx < $("#hidHoliDayCnt").val(); xIdx++){
        xWkVal = $("#hidChkHoliDayVal_" + xIdx).val();
        //チェックOn
        $("#idchkHoliday" + xWkVal).attr({'checked':'checked'});
        //デフォルト値変更
        $("#idchkHoliday" + xWkVal).attr({'defaultChecked':true});
    }  
}
<%
'************************************************************************
'*	JS関数名    : afOnChangeLeadTime
'*	機能概要    : リードタイムセレクトボックス変更時処理
'*	引数        : vObjId：ページ遷移アクション起点オブジェクトID
'*	　　        : vSelIdx：ページ遷移アクション起点インデックス
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function afOnChangeLeadTime(vObjId, vSelIdx){

    var xWkVal 

    xRetFlg = true

    if($("#" + vObjId).val() == -1){
        //空白設定時
        //締時間・ピッキング日を非表示
        $("#idlblShimejikan_" + vSelIdx).html("");
        $("#idlblShimejikan_" + vSelIdx).val("");
        $("#idSelPickDay_" + vSelIdx).val(-1);
        $("#idSelPickDay_" + vSelIdx).css("display", "none");
    }else{
        //空白以外選択時
        //選択曜日算出
        xWkVal = (($("#" + vObjId).val() - 14 - vSelIdx) * -1) % 7;
        //選択曜日の締時間表示
        $("#idlblShimejikan_" + vSelIdx).html($("#hidShimejikan_" + xWkVal).val());
        $("#idlblShimejikan_" + vSelIdx).val($("#hidShimejikan_" + xWkVal).val());

        if($("#idlblShimejikan_" + vSelIdx).val() == ""){
            //選択曜日の締時間無
            $("#idSelPickDay_" + vSelIdx).val(-1);
            $("#idSelPickDay_" + vSelIdx).css("display", "none");
        }else{
            //選択曜日の締時間有
            $("#idSelPickDay_" + vSelIdx).css("display", "block");
        }
    }    
}

<%
'************************************************************************
'*	JS関数名    : asHaisoUpdateConfirm
'*	機能概要    : 配送設定更新確認処理
'*	引数        : 無し
'*	備考        : 通常配送と追加配送の設定に矛盾が無いかを確認
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
%>
function asHaisoUpdateConfirm(){
    
    var xstrLeadTimeList	= [];  //リードタイム
	var xstrPickDayList	    = [];  //ピッキング日
	var xstrSP_HoliDayList	= [];  //特殊休日設定
	
	//入力チェック
    if(afHaisoInputCheck() == false){
        //エラー
        return;
    }
    
    //更新確認
	if (!confirm("更新します。よろしいですか？")) {
		return;
    }
    
	// ajaxWait画像を表示
	afAjaxWaitShow();
	
	
    //リードタイム・ピッキング日
    for(xIdx = 0; xIdx < 7; xIdx++){
        //設定された値を格納
        xstrLeadTimeList.push($("#idSelLeadTime_" + xIdx).val());
        if($("#hidListTblIkomaeCnt").val() > 0){
            xstrPickDayList.push($("#idSelPickDay_" + xIdx).val());
        }else{
            //移行前企業の場合は「-1(休み)」を設定しておく
            xstrPickDayList.push("-1");
        }
    }

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
	      strLogName        : "<% = apstrLogName %>"
		, strSysDateTime    : "<% = apstrSysDateTime %>"
		, intDelUpdFlg      : <%=P_CON_MODIFY_FLG_UPDATE %>
		, intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_HAISO %>
		, intBtnKubun       : $("#hidBtnKubun").val()
		, intTenpoKubun     : $("#hidKubun").val()
		, lngKigyoCD        : $("#hidKigyoCD").val()
		, lngSEigyoshoCD    : $("#hidSEigyoshoCD").val()
		, intTenpoCD        : $("#hidTenpoCD").val()
		, intHaisoCD        : $("#hidHaisoCD").val()
	    , strLeadTimeList	: xstrLeadTimeList.join("\n")
	    , strPickDayList	: xstrPickDayList.join("\n")
	    , strSP_HoliDayList	: xstrSP_HoliDayList.join("\n")
		, intKyugyoVal      : $("input[name='rdoHoliDay']:checked").val()
		, intIkomaeCnt      : $("#hidListTblIkomaeCnt").val()
		, intTuikaHaisoKbn  : $("#hidTuikaHaisoKbn").val()
	}

	asDebugShowMap(xDataMap)
	$("#idHaisoSetteiLayerConfirm").load
	    (  "../tmf870/meisai_Confirm_ajax.asp"
	      , xDataMap
	      , function(text, status) {asUpdateConfirm_CallBack(text, status, <%=P_CON_HAISOSHIME_KBN_HAISO %>);}
	    );
}

<%
'************************************************************************
'*	JS関数名    : asShimejikanUpdateConfirm
'*	機能概要    : 締時間設定更新確認処理
'*	引数        : 無し
'*	備考        : 通常配送と追加配送の設定に矛盾が無いかを確認
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
%>
function asShimejikanUpdateConfirm(){
    var xstrShimejikanList	=[];  //締時間
    
    
    //入力チェック
    if(afShimejikanInputCheck() == false){
        //チェックエラー
        return;
    }
    
    //更新確認
	if (!confirm("更新します。よろしいですか？")) {
		return;
    }
    
    
    //締時間のセット
    $("#idFrmShimejikan select").each(function(){
		xstrShimejikanList.push($(this).val());
	});
    
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
	      strLogName        : "<% = apstrLogName %>"
	    , strSysDateTime    : "<% = apstrSysDateTime %>"
	    , intDelUpdFlg      : <% = P_CON_MODIFY_FLG_UPDATE %>
	    , intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_SHIMEJIKAN %>
	    , intTenpoKubun     : $("#hidSKubun").val()
	    , lngKigyoCD        : $("#hidSKigyoCD").val()
	    , lngSEigyoshoCD    : $("#hidSSEigyoshoCD").val()
	    , intTenpoCD        : $("#hidSTenpoCD").val()
	    , intHaisoCD        : $("#hidSHaisoCD").val()
	    , strShimejikanList	: xstrShimejikanList.join("\n")
	    , intTuikaHaisoKbn  : $("#hidSTuikaHaisoKbn").val()
	}

	asDebugShowMap(xDataMap)
	$("#idShimejikanSetteiLayerConfirm").load
	    (  "../tmf870/meisai_Confirm_ajax.asp"
	      , xDataMap
	      , function(text, status) {asUpdateConfirm_CallBack(text, status, <%=P_CON_HAISOSHIME_KBN_SHIMEJIKAN %>);}
	    );
}


<%
'************************************************************************
'*	JS関数名    : asUpdateConfirm_CallBack
'*	機能概要    : 更新確認処理のCallBack関数
'*	引数        : xHaisoShimeKbn 1:配送 2:締時間
'*	備考        : 配送設定の時も締時間設定の時も共通で使用する
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
%>
function asUpdateConfirm_CallBack(text, status, xHaisoShimeKbn) {
	var xLayerId;
	var xFunc;
	
	if (xHaisoShimeKbn == <%=P_CON_HAISOSHIME_KBN_HAISO %>){
	    <%'配送設定の場合' %>
	    xLayerId = "#idHaisoSetteiLayerConfirm";
	    xFunc    = afHaisoUpdate;
	}else{
	    <%'締時間設定の場合' %>
	    xLayerId = "#idShimejikanSetteiLayerConfirm";
	    xFunc    = afShimejikanUpdate;
	}
	
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		try {
			var xResult = $.parseJSON(text);
			switch(xResult.intResultCode){
		        case <%=P_CON_LAYER_DELETE_ERROR %>:	// エラー
	                // 明細Divをクリア
        	        $("#divMeisai").html("");
        	        $("#divMeisai").hide();
        	        $(xLayerId).html("");
                    //レイヤーを閉じる
	                cfClosePopup();
			        afShowMessage(xResult.strResultMessage);

	                // ajaxWait画面非表示化
	                afAjaxWaitHide();
			        break;

		        case <%=P_CON_LAYER_RESULT_CHECK_OK %>:	// 更新チェックOK
		            $(xLayerId).html("");

	                // ajaxWait画面非表示化
	                afAjaxWaitHide();

                    
		            //更新処理
                    xFunc();
			        break;

		        default:	// 更新チェックNG
		            $(xLayerId).html("");

	                // ajaxWait画面非表示化
	                afAjaxWaitHide();
			        alert(xResult.strResultMessage);
			        break;
            	
		    }
		} catch (e){
		    $(xLayerId).html("");

		    afShowMessage("<%= MSG_ERR001%>");
		    <%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		        $("#divMeisai").html(text);
		        $("#divMeisai").show();
		    <%End If%>
	        cfClosePopup();

            // ajaxWait画面非表示化
            afAjaxWaitHide();
		}
		
	} else {
		// ajaxエラー
	    $(xLayerId).html("");

		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		    $("#divMeisai").html(text);
		    $("#divMeisai").show();
		<%End If%>
	    cfClosePopup();

        // ajaxWait画面非表示化
        afAjaxWaitHide();
	}

}

<%
'************************************************************************
'*	JS関数名    : afHaisoUpdate
'*	機能概要    : 更新処理(配送設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
%>
function afHaisoUpdate(){

    var xIdx
	var xstrLeadTimeList	= [];  //リードタイム
	var xstrPickDayList	    = [];  //ピッキング日
	var xstrSP_HoliDayList	= [];  //特殊休日設定

    //リードタイム・ピッキング日
    for(xIdx = 0; xIdx < 7; xIdx++){
        //設定された値を格納
        xstrLeadTimeList.push($("#idSelLeadTime_" + xIdx).val());
        if($("#hidListTblIkomaeCnt").val() > 0){
            xstrPickDayList.push($("#idSelPickDay_" + xIdx).val());
        }else{
            //移行前企業の場合は「-1(休み)」を設定しておく
            xstrPickDayList.push("-1");
        }

    }

    //特殊休日設定
    $("input[name='chkHoliday']").each(function(){
        if ($(this).attr("checked") == true){
            //ID名称を格納
            xstrSP_HoliDayList.push($(this).attr("id"));
        }
    });

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, strSysDateTime    : "<% = apstrSysDateTime %>"
		, intDelUpdFlg      : <%=P_CON_MODIFY_FLG_UPDATE %>
		, intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_HAISO %>
		, intBtnKubun       : $("#hidBtnKubun").val()
		, intTenpoKubun     : $("#hidKubun").val()
		, lngKigyoCD        : $("#hidKigyoCD").val()
		, lngSEigyoshoCD    : $("#hidSEigyoshoCD").val()
		, intTenpoCD        : $("#hidTenpoCD").val()
		, intHaisoCD        : $("#hidHaisoCD").val()
	    , strLeadTimeList	: xstrLeadTimeList.join("\n")
	    , strPickDayList	: xstrPickDayList.join("\n")
	    , strSP_HoliDayList	: xstrSP_HoliDayList.join("\n")
		, intKyugyoVal      : $("input[name='rdoHoliDay']:checked").val()
		, intIkomaeCnt      : $("#hidListTblIkomaeCnt").val()
		, intTuikaHaisoKbn  : $("#hidTuikaHaisoKbn").val()
	}

	asDebugShowMap(xDataMap)
	$("#idHaisoSetteiLayerMeisai").load
		(  "../tmf870/meisai_Update_ajax.asp"
		  , xDataMap
		  , function(text, status) {asHaiso_ShimejikanUpdate_CallBack(text, status);}
		);

}

<%
'************************************************************************
'*	JS関数名    : afHaisoInputCheck
'*	機能概要    : 入力チェック(配送設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正) by 森川
'*              : Rev 15.6.19 No.15_010 配送設定チェック改修 by 安田
'*              : Rev 22.9.29 No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
%>
function afHaisoInputCheck(){

    var xIdx;
    var xErrFlg; //true:エラーなし、false：エラーあり
    var xErrMsg;

    xErrFlg = false;
    
    //リードタイム必須チェック
    for(xIdx = 0; xIdx < 7; xIdx++){
        if($("#idSelLeadTime_" + xIdx).val() != -1){
            xErrFlg = true;
            break;
        }
    }
    if(!xErrFlg){
        alert("リードタイム受注曜日を設定してください");
        $("#idSelLeadTime_0").focus();
        return false;
    }
    
    //リードタイム逆転設定(先付設定)チェック
    var xKeepDay = 99; //前回のリードタイム発注日数
                       //※最初の逆転チェックでエラーとならないよう、初期値に99をセット
    var xKeepIdx;
    xErrFlg = true

    for(xIdx = 0; xIdx < 7; xIdx++){
        if($("#idSelLeadTime_" + xIdx).val() != -1){
            if($("#idSelLeadTime_" + xIdx).val() - xKeepDay > xIdx){
                xErrFlg = false;
                break;
            }else{
                if(xKeepDay == 99){xKeepIdx = xIdx;}
                xKeepDay = $("#idSelLeadTime_" + xIdx).val() - xIdx;
            }
        }
    }
    
    if($("#idSelLeadTime_" + xKeepIdx).val() - xKeepDay > 7 + xKeepIdx){
        xIdx = xKeepIdx;
        xErrFlg = false;
    }
    
    if(!xErrFlg){
        //逆転設定があった場合、NG
        alert("リードタイム受注曜日を正しく設定してください");
        $("#idSelLeadTime_" + xIdx).focus();
        return false;
    }
    
    //締時間未設定チェック        
    xErrFlg = true;

    for(xIdx = 0; xIdx < 7; xIdx++){
        if($("#idSelLeadTime_" + xIdx).val() != -1){
            //リードタイム選択時
            if($("#idlblShimejikan_" + xIdx).val() == ""){
                xErrFlg = false;
                break;
            }
        }
    }
    if(!xErrFlg){
        alert("締時間が未設定です。\n「検索条件開く」を押し、「検索条件」を「締時間」に変更後、検索実行してから、\n締時間の設定を行ってください。");
        $("#idSelLeadTime_" + xIdx).focus();
        return false;
    }
    
    //ピッキング設定チェック
    switch ($("#hidPickingExistKbn").val()){
        case "<%=P_CON_PICKING_SETTEI_NONE %>":
            <%'ピッキング設定がない場合' %>
            for(xIdx = 0; xIdx < 7; xIdx++){
                if($("#idSelPickDay_" + xIdx).val() != -1){
                    if ($("#hidTuikaHaisoKbn").val()=="<%=P_CON_TUJYO_HAISO %>"){
                        <%'通常配送変更時' %>
                        xErrMsg = "即受け追加受注でピッキング日が設定されていないので\nピッキング日の設定はできません。";
                        xErrMsg = xErrMsg + "\nピッキング日を設定する場合は一度即受け追加受注の設定を削除してください。";
                    } else {
                        <%'追加配送設定時' %>
                        xErrMsg="通常受注でピッキング日が設定されていないので\nピッキング日の設定はできません。";
                    }
                    alert(xErrMsg);
                    csFocus($("#idSelPickDay_" + xIdx));
                    return false;
                }
            }
            break;
        case "<%=P_CON_PICKING_SETTEI_EXIST %>":
            <%'ピッキング設定がある場合' %>
            xErrFlg = false;
            for(xIdx = 0; xIdx < 7; xIdx++){
                if($("#idSelPickDay_" + xIdx).val() != -1){
                    xErrFlg = true;
                }
            }
            if(!xErrFlg){
                if ($("#hidTuikaHaisoKbn").val()=="<%=P_CON_TUJYO_HAISO %>"){
                    <%'通常配送変更時' %>
                    xErrMsg = "即受け追加受注でピッキング日が設定されているので\nピッキング日を設定してください。";
                } else {
                    <%'追加配送設定時' %>
                    xErrMsg="通常受注でピッキング日が設定されているので\nピッキング日を設定してください。";
                }
                alert(xErrMsg);
                csFocus($("#idSelPickDay_0"));
                return false;
            }
            break;
        default:
            <%'配送設定データ自体が無い場合はチェックを行わない' %>
            break;
    }

    //移行完了後企業かつ通常配送時のみ
    if($("#hidListTblIkomaeCnt").val() > 0 && $("#hidTuikaHaisoKbn").val() == "<%=P_CON_TUJYO_HAISO %>"){
        //特殊休日設定全選択チェック
        xErrFlg = false;

        $("input[name='chkHoliday']").each(function(){
            if ($(this).attr("checked") != true){
                xErrFlg = true;
                return;
            }
        });
        if(!xErrFlg){
            alert("特殊休日設定を全てチェックすることは出来ません");
            $("#idchkHoliday1_1").focus();
            return false;
        }
    }

    //リードタイム「当日」かつ 締時間「24:00～28:00」の場合は更新できないようにする。
    if (!afCheckShimeTimeConfirm(1,1,"#idSelLeadTime_","#hidShimejikan_","#idSelLeadTime_")) {
        return false;
    }

    //更新時に配下の店舗や営業所に配送の個別設定無しかつ締時間個別設定がある場合にリードタイムと締時間の組み合わせを確認する
    //店舗設定レイヤー以外
    if ($("#hidLayerKbn").val() !== "3") { 
        if (!afCheckHaikaUpdate(1,"#idSelLeadTime_", "")) {
            return false;
        }
    }

}




<%
'************************************************************************
'*	JS関数名    : afShimejikanUpdate
'*	機能概要    : 更新処理(締時間設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
%>
function afShimejikanUpdate(){


	var xstrShimejikanList	= [];  //締時間

    $("#idFrmShimejikan select").each(function(){

		xstrShimejikanList.push($(this).val());
	});

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, strSysDateTime    : "<% = apstrSysDateTime %>"
		, intDelUpdFlg      : <%=P_CON_MODIFY_FLG_UPDATE %>
		, intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_SHIMEJIKAN %>
		, intTenpoKubun     : $("#hidSKubun").val()
		, lngKigyoCD        : $("#hidSKigyoCD").val()
		, lngSEigyoshoCD    : $("#hidSSEigyoshoCD").val()
		, intTenpoCD        : $("#hidSTenpoCD").val()
		, intHaisoCD        : $("#hidSHaisoCD").val()
	    , strShimejikanList	: xstrShimejikanList.join("\n")
		, intTuikaHaisoKbn  : $("#hidSTuikaHaisoKbn").val()
	}

	asDebugShowMap(xDataMap)
	$("#idShimejikanSetteiLayerMeisai").load
		(  "../tmf870/meisai_Update_ajax.asp"
		  , xDataMap
		  , function(text, status) {asHaiso_ShimejikanUpdate_CallBack(text, status);}
		);
}
function asHaiso_ShimejikanUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
	        // 明細Divをクリア
        	$("#divMeisai").html("");
        	$("#divMeisai").hide();
            //レイヤーを閉じる
	        cfClosePopup();
			afShowMessage("<%= MSG_ERR001%>");
			break;
		default:	// 正常終了
	        $("img[name=imgSystem]").css("display", "none");
            //明細画面リロード
            afPageMove(document.getElementById("selPage"));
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
	    cfClosePopup();
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : afShimejikanInputCheck
'*	機能概要    : 入力チェック(締時間設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 22.9.29 No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
%>
function afShimejikanInputCheck(){

    var xIdx
    var xErrFlg
    var xNo

    xIdx = 0;

    //締時間必須チェック
    if($("#hidSListTblIkomaeCnt").val() > 0){
        xErrFlg = false;

        //移行完了後企業の場合は１つでも設定されていればOK
        $("#idFrmShimejikan select").each(function(){
            if($(this).val() != ""){
                xErrFlg = true;
                return false;
            }
	    });
    }else{
        xErrFlg = true;

        //移行完了前企業の場合は全て設定する必要あり
        $("#idFrmShimejikan select").each(function(){
            if($(this).val() == ""){
                xErrFlg = false;
                return false;
            }
            xIdx = xIdx + 1;
	    });
    }

    if(!xErrFlg){
        alert("締時間を設定してください");
        $("#idSelShimejikan_" + xIdx).focus();
        return false;
    }

    //リードタイム「当日」かつ 締時間「24:00～28:00」の場合は更新できないようにする。

    if (!afCheckShimeTimeConfirm(2,1,"#hidNohinbiCheck_","#idSelShimejikan_","#idSelShimejikan_")) {
        return false;
    }

    //更新時に配下の店舗や営業所に配送の個別設定無しかつ締時間個別設定がある場合にリードタイムと締時間の組み合わせを確認する
    //店舗設定レイヤー以外
    if ($("#hidLayerKbn").val() !== "3") {
        if ( !afCheckHaikaUpdate(2,"", "#idSelShimejikan_")) {
            return false;
        }
    }

    return xErrFlg;
}

<%
'************************************************************************
'*	JS関数名    : afHaisoDeleteConfirm
'*	機能概要    : 個別設定削除前確認処理(配送設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'*              : Rev 22.9.29 No.339_配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
%>
function afHaisoDeleteConfirm(){

    if (afCheckShimeTimeConfirm(1,2,"#hidJyouiLeadTime_","#hidShimejikan_","") && afCheckKobetsuDeleteEigyosho(1,"#hidJyouiLeadTime_","#hidHaikaShimeTime_")) {

        if ($("#hidTuikaHaisoKbn").val() == "<%=P_CON_TUIKA_HAISO %>" && $("#hidKubun").val() == "<%=P_CON_KBN_KIGYO %>" ){
            //追加配送 AND 企業設定 の場合
            //削除確認
            if (!confirm("上位設定に準拠します。よろしいですか？")) {
                return;
            }
            //締時間削除処理
            afHaisoDelete();
        }else{

            // 一番上にScrollTopさせる
            $(window).scrollTop(0);
            // ajaxWait画像を表示
            afAjaxWaitShow();

            // Ajax実行
            $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

            var xDataMap = {
                strLogName        : "<% = apstrLogName %>"
                , strSysDateTime    : "<% = apstrSysDateTime %>"
                , intDelUpdFlg      : <%=P_CON_MODIFY_FLG_DELETE %>
                , intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_HAISO %>
                , intTenpoKubun     : $("#hidKubun").val()
                , lngKigyoCD        : $("#hidKigyoCD").val()
                , lngSEigyoshoCD    : $("#hidSEigyoshoCD").val()
                , intTenpoCD        : $("#hidTenpoCD").val()
                , intHaisoCD        : $("#hidHaisoCD").val()
                , intIkomaeCnt      : $("#hidListTblIkomaeCnt").val()
                , intTuikaHaisoKbn  : $("#hidTuikaHaisoKbn").val()
            }

            asDebugShowMap(xDataMap)
            $("#idHaisoSetteiLayerConfirm").load
                (  "../tmf870/meisai_Confirm_ajax.asp"
                  , xDataMap
                  , function(text, status) {asDeleteConfirm_CallBack(text, status, <%=P_CON_HAISOSHIME_KBN_HAISO %>);}
                );
        }
    } 
}

<%
'************************************************************************
'*	JS関数名    : afShimejikanDeleteConfirm
'*	機能概要    : 個別設定削除確認処理(締時間設定)
'*	引数        : 無し
'*	備考        : 上位締時間設定の有無を確認、追加配送設定の有無を確認（通常配送設定削除時のみ）
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正等) by 森川
'*              : Rev 22.9.29 No.339_配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
%>
function afShimejikanDeleteConfirm(){

    if (afCheckShimeTimeConfirm(2,2,"#hidNohinbiCheck_","#hidJyouiShimejikan_","") && afCheckKobetsuDeleteEigyosho(2,"#hidJyouiShimejikan_","#hidHaikaLeadTime_")) {

        if ($("#hidSTuikaHaisoKbn").val() == "<%=P_CON_TUIKA_HAISO %>" && $("#hidSKubun").val() == <%=P_CON_KBN_KIGYO %>){
            //追加配送 And 企業の場合
            //削除確認
            if (!confirm("上位の締時間設定が存在しない為、\nこの設定を削除すると発注入力済みのものが\n締められない可能性がありますが、よろしいでしょうか？")) {
	            return;
            }
	        //締時間削除処理
            afShimejikanDelete();
        }else{
            //通常配送 Or 企業以外の場合
	        // ajaxWait画像を表示
	        afAjaxWaitShow();

	        // Ajax実行
	        $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	        var xDataMap = {
		          strLogName        : "<% = apstrLogName %>"
		        , strSysDateTime    : "<% = apstrSysDateTime %>"
		        , intDelUpdFlg      : <%=P_CON_MODIFY_FLG_DELETE %>
		        , intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_SHIMEJIKAN %>
		        , intTenpoKubun     : $("#hidSKubun").val()
		        , lngKigyoCD        : $("#hidSKigyoCD").val()
		        , lngSEigyoshoCD    : $("#hidSSEigyoshoCD").val()
		        , intTenpoCD        : $("#hidSTenpoCD").val()
		        , intHaisoCD        : $("#hidSHaisoCD").val()
		        , intTuikaHaisoKbn  : $("#hidSTuikaHaisoKbn").val()
	        }

	        asDebugShowMap(xDataMap)
	        $("#idShimejikanSetteiLayerConfirm").load
		        (  "../tmf870/meisai_Confirm_ajax.asp"
		          , xDataMap
		          , function(text, status) {asDeleteConfirm_CallBack(text, status, <%=P_CON_HAISOSHIME_KBN_SHIMEJIKAN %>);}
		        );
         }
    }
}

<%
'************************************************************************
'*	JS関数名    : asDeleteConfirm_CallBack
'*	機能概要    : 削除前確認処理のCallBack関数
'*	引数        : xHaisoShimeKbn 1:配送 2:締時間
'*	備考        : 配送設定の時も締時間設定の時も共通で使用する
'*  更新履歴    : Rev 14.9.29 新規作成 by 森川
'************************************************************************
%>
function asDeleteConfirm_CallBack(text, status, xHaisoShimeKbn) {
	var xLayerId;
	var xFunc;
	
	if (xHaisoShimeKbn == <%=P_CON_HAISOSHIME_KBN_HAISO %>){
	    <%'配送設定の場合' %>
	    xLayerId = "#idHaisoSetteiLayerConfirm";
	    xFunc    = afHaisoDelete;
	}else{
	    <%'締時間設定の場合' %>
	    xLayerId = "#idShimejikanSetteiLayerConfirm";
	    xFunc    = afShimejikanDelete;
	}
	
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		try {
			var xResult = $.parseJSON(text);
			switch(xResult.intResultCode){
		        case <%=P_CON_LAYER_DELETE_ERROR %>:	// エラー
	                // 明細Divをクリア
        	        $("#divMeisai").html("");
        	        $("#divMeisai").hide();
        	        $(xLayerId).html("");
                    //レイヤーを閉じる
	                cfClosePopup();
			        afShowMessage(xResult.strResultMessage);

	                // ajaxWait画面非表示化
	                afAjaxWaitHide();
			        break;

		        case <%=P_CON_LAYER_RESULT_CHECK_OK %>:	// 削除チェックOK
		        case <%=P_CON_LAYER_RESULT_DATA_NONE %>:	// 上位設定無し
		            $(xLayerId).html("");

	                // ajaxWait画面非表示化
	                afAjaxWaitHide();

                    if (confirm(xResult.strResultMessage)){
		                //削除処理
                        xFunc();
                    }
			        break;
                
		        default:	// 削除チェックNG
		            $(xLayerId).html("");

	                // ajaxWait画面非表示化
	                afAjaxWaitHide();
			        alert(xResult.strResultMessage);
			        break;
            	
		    }
		} catch (e){
		    $(xLayerId).html("");

		    afShowMessage("<%= MSG_ERR001%>");
		    <%If apblnConst_DebugMode Then%>
		    // エラー内容をHTML表示
		        $("#divMeisai").html(text);
		        $("#divMeisai").show();
		    <%End If%>
	        cfClosePopup();

            // ajaxWait画面非表示化
            afAjaxWaitHide();
		}
		
	} else {
		// ajaxエラー
	    $(xLayerId).html("");

		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		    $("#divMeisai").html(text);
		    $("#divMeisai").show();
		<%End If%>
	    cfClosePopup();

        // ajaxWait画面非表示化
        afAjaxWaitHide();
	}

}

<%
'************************************************************************
'*	JS関数名    : afHaisoDelete
'*	機能概要    : 個別設定削除処理(配送設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'*              : Rev 14.9.29 追加配送設定機能を追加(文言修正等) by 森川
'************************************************************************
%>
function afHaisoDelete(){
    

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, strSysDateTime    : "<% = apstrSysDateTime %>"
		, intDelUpdFlg      : <%=P_CON_MODIFY_FLG_DELETE %>
		, intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_HAISO %>
		, intTenpoKubun     : $("#hidKubun").val()
		, lngKigyoCD        : $("#hidKigyoCD").val()
		, lngSEigyoshoCD    : $("#hidSEigyoshoCD").val()
		, intTenpoCD        : $("#hidTenpoCD").val()
		, intHaisoCD        : $("#hidHaisoCD").val()
		, intIkomaeCnt      : $("#hidListTblIkomaeCnt").val()
		, intTuikaHaisoKbn  : $("#hidTuikaHaisoKbn").val()
	}

	asDebugShowMap(xDataMap)
	$("#idHaisoSetteiLayerMeisai").load
		(  "../tmf870/meisai_Update_ajax.asp"
		  , xDataMap
		  , function(text, status) {asHaiso_ShimejikanDelete_CallBack(text, status);}
		);
}


<%
'************************************************************************
'*	JS関数名    : afShimejikanDelete
'*	機能概要    : 個別設定削除処理(締時間設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'*              : Rev 14.5.19 追加配送設定機能追加 by 内田
'************************************************************************
%>
function afShimejikanDelete(){

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, strSysDateTime    : "<% = apstrSysDateTime %>"
		, intDelUpdFlg      : <%=P_CON_MODIFY_FLG_DELETE %>
		, intHaisoShimeKbn  : <%=P_CON_HAISOSHIME_KBN_SHIMEJIKAN %>
		, intTenpoKubun     : $("#hidSKubun").val()
		, lngKigyoCD        : $("#hidSKigyoCD").val()
		, lngSEigyoshoCD    : $("#hidSSEigyoshoCD").val()
		, intTenpoCD        : $("#hidSTenpoCD").val()
		, intHaisoCD        : $("#hidSHaisoCD").val()
		, intTuikaHaisoKbn  : $("#hidSTuikaHaisoKbn").val()
	}

	asDebugShowMap(xDataMap)
	$("#idShimejikanSetteiLayerMeisai").load
		(  "../tmf870/meisai_Update_ajax.asp"
		  , xDataMap
		  , function(text, status) {asHaiso_ShimejikanDelete_CallBack(text, status);}
		);
}

function asHaiso_ShimejikanDelete_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
	        // 明細Divをクリア
        	$("#divMeisai").html("");
        	$("#divMeisai").hide();
            //レイヤーを閉じる
	        cfClosePopup();
			afShowMessage("<%= MSG_ERR001%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
	        $("img[name=imgSystem]").css("display", "none");
            //明細画面リロード
            afPageMove(document.getElementById("selPage"));
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		    $("#divMeisai").html(text);
		    $("#divMeisai").show();
		<%End If%>
	    cfClosePopup();
	}

	// ajaxWait画面非表示化
	afAjaxWaitHide();

}

<%
'************************************************************************
'*	JS関数名    : afJyouiimg
'*	機能概要    : 上位反映ボタン切り替え
'*	引数        : vFlg              : MouseOverは0、onMouseOutは1
'*	            : vintHaisoShimeKbn : 配送設定は0、締時間設定は1
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function afJyouiimg(vFlg, vintHaisoShimeKbn){

    if(vintHaisoShimeKbn == 0){
        if(vFlg == 0){
            document.imgHanei_H.src='../tmf870/images/hanei-on.gif';
        }else{
            document.imgHanei_H.src='../tmf870/images/hanei-off.gif';
        }
    }else{
        if(vFlg == 0){
            document.imgHanei_S.src='../tmf870/images/hanei-on.gif';
        }else{
            document.imgHanei_S.src='../tmf870/images/hanei-off.gif';
        }
    }
}


<%
'************************************************************************
'*	JS関数名    : asMeisaiModify
'*	機能概要    : 明細変更フラグ設定処理(配送設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asMeisaiModify(){

    $("#hidInputMeisaiModify").val('true');
    return true;

}

<%
'************************************************************************
'*	JS関数名    : asSMeisaiModify
'*	機能概要    : 明細変更フラグ設定処理(締時間設定)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.30 新規作成 by 内田
'************************************************************************
%>
function asSMeisaiModify(){

    $("#hidSInputMeisaiModify").val('true');
    return true;

}

<%
'************************************************************************
'*	JS関数名    : afCheckShimeTimeConfirm
'*	機能概要    : リードタイムと締時間の組み合わせ確認
'*	引数        : vHaisoKbn     : 1 = 配送設定 2 = 締時間設定
'*              : vButtonKbn    : 1 = 更新ボタン 2 = 個別設定削除ボタン
'*              : vLeadTime     : リードタイム(納品日)のidのプレフィックス
'*              : vShimeTime    : 締時間のidのプレフィックス
'*              : vFocusID      : フォーカス対象のセレクトボックスのidのプレフィックス
'*	備考        : リードタイム「当日」かつ 締時間「24:00～28:00」となる場合のチェック
'*  更新履歴    : Rev 22.9.29 新規作成 by 村山
'************************************************************************
%>
function afCheckShimeTimeConfirm(vHaisoKbn,vButtonKbn,vLeadTime,vShimeTime,vFocusID) {

    var xYoubiList = ['日曜日','月曜日','火曜日','水曜日','木曜日','金曜日','土曜日'];
    var xYoubiText = "";
    var xCount = 0;
    var xIdx = 0;
    var xFocusNum = -1;
    var xShimejikanList = [];

    if (vHaisoKbn === 1) {
        xShimejikanList.push('24:00 (00:00)','24:30 (00:30)','25:00 (01:00)','25:30 (01:30)','26:00 (02:00)','26:30 (02:30)','27:00 (03:00)','27:30 (03:30)','28:00 (04:00)');
    } else {
        xShimejikanList.push('00:00','00:30','01:00','01:30','02:00','02:30','03:00','03:30','04:00');
    }

    for (xIdx = 0; xIdx < 7; xIdx++) {
        if(((xShimejikanList.indexOf($(vShimeTime + xIdx).val())) !== -1) && ($(vLeadTime + xIdx).val() === "0")) {
            if (xCount > 0) {
                xYoubiText += "、";
            } else {
                xFocusNum = xIdx;
            }
            xYoubiText += xYoubiList[xIdx];
            xCount ++;
        }
    }   
    
    if (xCount > 0) {
        alert(xYoubiText + "の締時間が日付を跨いでいるため、受注日が納品日の翌日となります。設定を見直してください。");
        if (vButtonKbn === 1) {
            $(vFocusID + xFocusNum).focus();
        }
        return false;
    }

    return true;
}

<%
'************************************************************************
'*	JS関数名    : afCheckHaikaUpdate
'*	機能概要    : 更新ボタン押下時に配下のリードタイムと締時間を確認する
'*	引数        : vKensakuKbn   : 1 = 配送設定 2 = 締時間設定
'*              : vLeadTime     : リードタイム(納品日)のidのプレフィックス
'*              : vShimeTime    : 締時間のidのプレフィックス
'*	備考        : 無し
'*  更新履歴    : Rev 22.9.29 新規作成 by 村山
'************************************************************************
%>
function afCheckHaikaUpdate(vKensakuKbn, vLeadTime, vShimeTime) {

    var xIdx = 0;
    var xCount = 0;
    var xIdNumber = 0; //idのプレフィックス後に続く数字
    var xRecordAmount = 0;

    var xHaikaErrorFlg = false;

    var xYoubiList = ['日曜日','月曜日','火曜日','水曜日','木曜日','金曜日','土曜日'];
    var xYoubiText = "";
    var xFocusNum = -1;
    var xShimejikanList = [];
    var xErrorNumList = [];

    xShimejikanList.push('24:00 (00:00)','24:30 (00:30)','25:00 (01:00)','25:30 (01:30)','26:00 (02:00)','26:30 (02:30)','27:00 (03:00)','27:30 (03:30)','28:00 (04:00)'
                        ,'00:00','00:30','01:00','01:30','02:00','02:30','03:00','03:30','04:00');

    xRecordAmount = $("#hidHaikaTblCount").val(); //レコード数

    for (xIdx = 1; xIdx <= xRecordAmount; xIdx++) {
        for (xIdNumber = 0; xIdNumber <= 6; xIdNumber++) {
            if (xShimejikanList.indexOf($("#hidHaikaShimeTime_" + xIdx + "_" + xIdNumber).val()) > -1 && $("#hidHaikaLeadTime_" + xIdx + "_" + xIdNumber).val() === "99") {
                xHaikaErrorFlg = true;
                xErrorNumList.push(xIdNumber);
            }
        }
    }

    xErrorNumList.forEach(function(value, index) {
        if (vKensakuKbn === 1) {
            if ($(vLeadTime + value).val() === "0" && xHaikaErrorFlg) {
                if (xCount > 0) {
                    xYoubiText += "、";
                } else {
                    xFocusNum = value;
                }
                xYoubiText += xYoubiList[value];
                xCount ++;
            }
        } else {
            if (xShimejikanList.indexOf($(vShimeTime + value).val()) > -1 && xHaikaErrorFlg) {
                if (xCount > 0) {
                    xYoubiText += "、";
                } else {
                    xFocusNum = value;
                }
                xYoubiText += xYoubiList[value];
                xCount ++;
            }
        }
    });

    if (xCount > 0) {
        alert(xYoubiText + "の締時間が日付を跨いでいるため、受注日が納品日の翌日となります。設定を見直してください。");
        if (vKensakuKbn === 1) {
            $(vLeadTime + xFocusNum).focus();
        } else {
            $(vShimeTime + xFocusNum).focus();
        }
        return false;
    }

    return true;
}

<%
'************************************************************************
'*	JS関数名    : afCheckKobetsuDeleteEigyosho
'*	機能概要    : 営業所の個別設定削除時のアラートチェック
'*	引数        : vHaisoKbn     : 1 = 配送設定 2 = 締時間設定
'*              : vLeadTime     : リードタイム(納品日)のidのプレフィックス
'*              : vShimeTime    : 締時間のidのプレフィックス
'*	備考        : リードタイム「当日」かつ 締時間「24:00～28:00」となる場合のチェック
'*  更新履歴    : Rev 22.9.29 新規作成 by 村山
'************************************************************************
%>
function afCheckKobetsuDeleteEigyosho(vHaisoKbn,vJyouiID,vHaikaID) {

    if ($("#hidLayerKbn").val() !== "2") {
        return true;
    }

    var xYoubiList = ['日曜日','月曜日','火曜日','水曜日','木曜日','金曜日','土曜日'];
    var xYoubiNumList = [];
    var xYoubiText = "";
    var xCount = 0;
    var xIdx = 0;
    var xFocusNum = -1;
    var xShimejikanList = [];
    xShimejikanList.push('24:00 (00:00)','24:30 (00:30)','25:00 (01:00)','25:30 (01:30)','26:00 (02:00)','26:30 (02:30)','27:00 (03:00)','27:30 (03:30)','28:00 (04:00)'
                        ,'00:00','00:30','01:00','01:30','02:00','02:30','03:00','03:30','04:00');
    var xErrorNumList = [];
    var xRecordAmount = $("#hidHaikaTblCount").val(); //レコード数

    if (vHaisoKbn === 1) {
        for (xIdx = 1; xIdx <= xRecordAmount; xIdx++) {
            if ($("#hidHaikaTenpoExistFlg_" + xIdx).val() === "1") {
                xErrorNumList.push(xIdx);
            }
        }
    }

    xErrorNumList.forEach(function(value, index) {
        if (vHaisoKbn === 1) {
            for (xIdx = 0; xIdx < 7; xIdx++) {
                if (xShimejikanList.indexOf($("#hidHaikaShimeTime_" + value + "_" + xIdx).val()) > -1 && $("#hidJyouiLeadTime_" + xIdx).val() === "0") {
                    xYoubiNumList.push(xIdx);
                }
            }
        } else {
            for (xIdx = 0; xIdx < 7; xIdx++) {
                if (xShimejikanList.indexOf($("#hidJyouiShimejikan_" + xIdx).val()) > -1 && $("#hidHaikaLeadTime_" + value + "_" + xIdx).val() === "0") {
                    xYoubiNumList.push(xIdx);
                }
            }
        }
    });

    //該当曜日の番号配列の重複数字を削除
    xYoubiNumList = xYoubiNumList.filter(function (x, i, self) {
        return self.indexOf(x) === i;
    });

    //アラート表示曜日のテキスト化
    xYoubiNumList.forEach(function(value, index) {
        if (xCount > 0) {
            xYoubiText += "、";
        } 
        xYoubiText += xYoubiList[value];
        xCount ++;
    });
    
    if (xCount > 0) {
        alert(xYoubiText + "の締時間が日付を跨いでいるため、受注日が納品日の翌日となります。設定を見直してください。");
        return false;
    }

    return true;
}



// -->
</script>
<%
End Sub
%>
