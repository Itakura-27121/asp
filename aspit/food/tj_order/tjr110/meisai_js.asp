<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.7.25  配送ﾊﾟﾀｰﾝの集約をラジオボタンにする by 内田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    '企業セレクトを使用
    Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
    '配送パターンセレクトボックスを利用
    Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idHaisoPatternSelector", apblnConst_DebugMode)

    '企業検索レイヤーを利用
    Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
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
			case "imgPreviewAll":	// 『プレビュー(全件)』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
			    // 入力検索条件をチェック
			    if (asCheckInput() == false) {break;};

				// 検索実行
				asMeisaiSearch(<%=P_CON_DENPYO_ALL %>);
				break;

			case "imgPreviewYet":	// 『プレビュー(未出力)』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
			    // 入力検索条件をチェック
			    if (asCheckInput() == false) {break;};

				// 検索実行
				asMeisaiSearch(<%=P_CON_DENPYO_YET %>);
				break;

			case "imgReset":	// 『入力リセット』

                if (confirm(MSG_COMF016)) {
                    //リセット処理
                    asReset(true);
                }
                break;
				
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	// コマンドボタンの表示制御
	$("img[name=imgPreviewAll]").css("display", "block");
	$("img[name=imgPreviewYet]").css("display", "block");
	$("img[name=imgPdfBase]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// divJyoken内要素の表示制御
	asReset(false);
	
    //検索条件入力部表示化
	asSetKensakuDisplay(1);

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.7.25  配送ﾊﾟﾀｰﾝの集約をラジオボタンにする by 内田
'************************************************************************
%>
function asReset(vResetFlg) {

    //配送パターン非活性
    afHaisoPatternDisable(<%=P_CON_PAGE_BREAK_OFF %>);

	if (vResetFlg) {
	    //入力リセット押下時
		frmKensaku.reset();
	    <%' 企業セレクト連動 %>
	    $("#idKigyoSelector").change();
	}

	<%' Cookie値で初期化 %>
	var xValueJyoken;
	var xValue;
	
	<%' 表示条件 %>
	xValueJyoken = asGetCookieWithDefault("rdoJyoken", "<%= P_CON_JYOKEN_TENPO %>");
	$("input[name=rdoJyoken]").val([xValueJyoken]);

	<%' 出力区分 %>
	xValue = asGetCookieWithDefault("rdoOutPutKbn", "<%= P_CON_OUTPUTKBN_KIGYOALL %>");
	$("input[name=rdoOutPutKbn]").val([xValue]);

	<%' 日付指定 %>
	xValue = asGetCookieWithDefault("rdoHiduke", "<%= P_CON_HIDUKE_NOHINBI %>");
	$("input[name=rdoHiduke]").val([xValue]);

	//日付指定クリック処理
	afOnClickRdoHiduke(xValue);

	<%' ロケーション %>
	xValue = asGetCookieWithDefault("rdoLocation", "<%= P_CON_LOCATION_OFF %>");
	$("input[name=rdoLocation]").val([xValue]);

	<%' 表示単位 %>
	xValue = asGetCookieWithDefault("rdoTani", "<%= P_CON_TANI_TANKA %>");
	$("input[name=rdoTani]").val([xValue]);

    afOnClickRdoDisp(xValueJyoken);

	afGetYoubiFrom();
	afGetYoubiTo();
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiFrom
'*	機能概要    : 指定日(開始)の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubiFrom() {
    cfSetWeekdayName_ById("idSelYearFrom", "idSelMonthFrom", "idSelDayFrom","idYoubiFrom")
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiTo
'*	機能概要    : 指定日(終了)の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubiTo() {
    cfSetWeekdayName_ById("idSelYearTo", "idSelMonthTo", "idSelDayTo","idYoubiTo")
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
function asCheckInput(){

    //指定開始日
	//全角文字から半角文字へ変換
	cfConvertToHankaku_ById("idSelYearFrom");
	
	//数値チェック
	if (!cfValidateIsNumeric_ById("idSelYearFrom")){ return false; }
	
	//最小年・最大年のチェック
	if (!cfValidateYearRange_ById("idSelYearFrom")){ return false; }
	
	//日付の妥当性チェック
	if (!cfValidateIsDate_ById("idSelYearFrom","idSelMonthFrom","idSelDayFrom")) {return false;}


    //指定終了日
	//全角文字から半角文字へ変換
	cfConvertToHankaku_ById("idSelYearTo");
	
	//数値チェック
	if (!cfValidateIsNumeric_ById("idSelYearTo")){ return false; }

	//最小年・最大年のチェック
	if (!cfValidateYearRange_ById("idSelYearTo")){ return false; }
	
	//日付の妥当性チェック
	if (!cfValidateIsDate_ById("idSelYearTo","idSelMonthTo","idSelDayTo")) {return false;}


    //日付の大小チェック
    if (!cfValidateDateCompare_ById("idSelYearFrom", "idSelMonthFrom", "idSelDayFrom", "idSelYearTo", "idSelMonthTo", "idSelDayTo")) {return false;}

    //指定日の範囲チェック
    jFrom = new Date(parseInt($("#idSelYearFrom").val()), $("#idSelMonthFrom").val(), $("#idSelDayFrom").val());
	jTo = new Date(parseInt($("#idSelYearTo").val()), $("#idSelMonthTo").val()-1, $("#idSelDayTo").val());
	if (jFrom <= jTo){
		$("#idSelYearFrom").focus();
		alert("一ヶ月以内を指定できます。");
		return false;
	}

}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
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
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TJ%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : afHaisoPatternDisable
'*	機能概要    : 配送パターンセレクタの活性切り替え処理
'*	引数        : vVal イベント発生Value値
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.7.25  配送ﾊﾟﾀｰﾝの集約をラジオボタンにする by 内田
'************************************************************************
%>
function afHaisoPatternDisable(vVal) {

    if (parseInt(vVal) == <%=P_CON_PAGE_BREAK_OFF%>){
        //配送パターンごとに改ページしない時、セレクトボックスを非活性に
        $("#idHaisoPatternSelector").attr('disabled', true);
    } else {
        $("#idHaisoPatternSelector").attr('disabled', false);
    }
}

<%
'************************************************************************
'*	JS関数名    : afOnClickRdoDisp
'*	機能概要    : 表示条件のラジオボタンクリック時処理
'*	引数        : vVal イベント発生Value値
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
function afOnClickRdoDisp(vVal) {

    if (parseInt(vVal) == <%=P_CON_JYOKEN_TENPO%>){
        //店舗別
        //出力区分(全企業を選択し、企業単位・店舗単位を非活性にする)
        $("input[name='rdoOutPutKbn']").val([<%=P_CON_OUTPUTKBN_KIGYOALL%>]);
        $("input[name='rdoOutPutKbn']:eq("+ <%=P_CON_OUTPUTKBN_KIGYO%> +")").attr("disabled","disabled")
        $("input[name='rdoOutPutKbn']:eq("+ <%=P_CON_OUTPUTKBN_TENPO%> +")").attr("disabled","disabled")
        //ロケーション(表示(明細)を非活性にし、表示(明細)が選択されている場合は非表示を選択)
        if ($("input[name='rdoLocation']:checked").val() == <%=P_CON_LOCATION_MEISAI%>){
            $("input[name='rdoLocation']").val([<%=P_CON_LOCATION_OFF%>]);
        }
        $("input[name='rdoLocation']:eq("+ <%=P_CON_LOCATION_MEISAI%> +")").attr("disabled","disabled")
    }else{
        //食材別、分類別
        //出力区分(企業単位・店舗単位を活性にする)
        $("input[name='rdoOutPutKbn']:eq("+ <%=P_CON_OUTPUTKBN_KIGYO%> +")").removeAttr("disabled")
        $("input[name='rdoOutPutKbn']:eq("+ <%=P_CON_OUTPUTKBN_TENPO%> +")").removeAttr("disabled")
        //ロケーション(表示(明細)を活性にする)
        $("input[name='rdoLocation']:eq("+ <%=P_CON_LOCATION_MEISAI%> +")").removeAttr("disabled")
    }
}

<%
'************************************************************************
'*	JS関数名    : afOnClickRdoHiduke
'*	機能概要    : 日付指定のラジオボタンクリック時処理
'*	引数        : vVal イベント発生Value値
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
function afOnClickRdoHiduke(vVal) {

	switch (parseInt(vVal)) {
	case <%=P_CON_HIDUKE_NOHINBI%>:	//納品日指定
		$("#idLblNouhinbi").html("<%=apstrLblNouhinbiDate %>");
		break;
	case <%=P_CON_HIDUKE_HACCHUBI %>:	// 発注日指定
		$("#idLblNouhinbi").html("発注日");
		break;
	default:	// ﾋﾟｯｷﾝｸﾞ日指定
		$("#idLblNouhinbi").html("ﾋﾟｯｷﾝｸﾞ日");
		break;
    }

}

<%
'************************************************************************
'*	JS関数名    : asSetCalenderTitle
'*	機能概要    : カレンダー表示の引数セット
'*	引数        : vVal イベント発生Value値
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
function asSetCalenderTitle(vSelYear, vSelMonth, vSelDay, vFuncName, vStartYear, vEndYear, vTop, vLeft, vFromTo) {

    //指定日付をタイトルに設定
    var xCalendarTitle = $("#idLblNouhinbi").html() + vFromTo;
    
    //カレンダー表示
    csSetCalender(vSelYear, vSelMonth, vSelDay, xCalendarTitle, '', vFuncName, vStartYear, vEndYear, vTop, vLeft);
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : vFlg 0(P_CON_DENPYO_YET):未出力分のみ　1(P_CON_DENPYO_ALL):全件
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.7.25  配送ﾊﾟﾀｰﾝの集約をラジオボタンにする by 内田
'************************************************************************
%>
function asMeisaiSearch(vFlg) {

    var xAllKigyoCD
	var xTanaban
	var xHaisoSyuyaku;
	var xHaisoPatternVal;

	//Cookie値設定
	csSetCookie("rdoJyoken", $("input[name=rdoJyoken]:checked").val());
	csSetCookie("rdoOutPutKbn", $("input[name=rdoOutPutKbn]:checked").val());
	csSetCookie("rdoHiduke", $("input[name=rdoHiduke]:checked").val());
	csSetCookie("rdoLocation", $("input[name=rdoLocation]:checked").val());
	csSetCookie("rdoTani", $("input[name=rdoTani]:checked").val());
    
    // PDF出力設定(Cookie値より取得)
    frmKensaku.hidPage.value = csGetCookie('hidPage');
    frmKensaku.hidDate.value = csGetCookie('hidDate');
    frmKensaku.hidTime.value = csGetCookie('hidTime');	


	//-- 対象期間
	var xStratDate = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	var xEndDate = $("#idSelYearTo").val() + "/" + $("#idSelMonthTo").val() + "/" + $("#idSelDayTo").val();

    //企業CD(選択無しの場合、ﾘｽﾄ内の企業CDを全て取得)
    if($("#idKigyoSelector").val() == 0){
      for (var xIdx = 1; xIdx < $("#idKigyoSelector option" ).length; xIdx++) {
        if (xIdx == 1){
            xAllKigyoCD = $("#idKigyoSelector option:eq(" + xIdx + ")").val();
        }else{
            xAllKigyoCD = xAllKigyoCD + "," + $("#idKigyoSelector option:eq(" + xIdx + ")").val();
        }
      }
    }
	
    //配送パターン
	//配送パターンごとに改ページしない場合、選択無しとする
	if($("input[name=rdoPageBreak]:checked").val() == <%=P_CON_PAGE_BREAK_OFF %>){
	    xHaisoPatternVal = -999;
	    xHaisoSyuyaku = 1
	}else{
	    xHaisoPatternVal = $("#idHaisoPatternSelector").val();
	    xHaisoSyuyaku = 0
	}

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
        , strKitenDay		    : $("#idSelect_Common_KitenDay").val()
        , intFcMode             : $("#idSelect_Common_Mode").val()
        , intJyoken             : $("input[name=rdoJyoken]:checked").val()
        , intOutPutKbn          : $("input[name=rdoOutPutKbn]:checked").val()
        , intHiduke             : $("input[name=rdoHiduke]:checked").val()
        , strHidukeLbl          : afAjaxSearch_EscapeSJIS($("#idLblNouhinbi").html())
        , strStartDate          : xStratDate
        , strEndDate            : xEndDate
        , lngKigyoCD            : $("#idKigyoSelector").val()
        , strAllKigyoCD         : xAllKigyoCD
        , lngTanaban            : $("#idLocationSelector").val()
        , intLocation           : $("input[name=rdoLocation]:checked").val()
        , intHaisoPatternCD     : xHaisoPatternVal
        , intHaisoSyuyaku       : xHaisoSyuyaku
        , intTani               : $("input[name=rdoTani]:checked").val()
        , intDenpyo             : vFlg
	}
	
	asMeisaiDisplay(xDataMap);

}

<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'************************************************************************
%>
function asMeisaiDisplay(vDataMap) {
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	asDebugShowMap(vDataMap);
	$("#divMeisai").load
		(  "../tjr110/meisai_ajax_search.asp"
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
// -->
</script>
<%
End Sub
%>
