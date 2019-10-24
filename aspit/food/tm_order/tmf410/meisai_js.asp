<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'店舗検索レイヤーを使用
	Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)   '登録レイヤー用
	Call csIncludeTenpo_tmf410_SearchHeader_Param(True, apblnConst_DebugMode)   '設定レイヤー用
%>

<script type="text/javascript">
<!--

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
				
				// 入力検索条件をチェック
				if (asCheckInput_Kensaku() == false) {break;};
				
				// クッキー値保存
				asSetCookie();
				
				// 検索実行
				var xMaxCount = $("#sel_MaxCount" ).val();
				asMeisaiSearch(0,0,xMaxCount);
				break;
			case "imgCmdInsert":	// 『新規登録』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 検索実行
				asOpenPopupTourokuLayer(<%=P_CON_NO_SELECT %>,<%=P_CON_NO_SELECT %>);
				break;
			case "imgCmdOBShokuzai":  //ｵｰﾀﾞｰﾌﾞｯｸ（食材指定）
    			location.href="../../../food/tm_order/tmfa20/default.asp";
                break;
            case "imgCmdOBMaster":  //ｵｰﾀﾞｰﾌﾞｯｸ
			    location.href="../../../food/tm_order/tmf260/default.asp";
                break;
            case "imgReset":	//『入力リセット』（ボタン）
				if (confirm(MSG_COMF016)) {
					afReset();
				}
				break;

		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");
	$("img[name=imgCmdOBMaster]").css("display", "block");
	$("img[name=imgCmdOBShokuzai]").css("display", "block");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//曜日の取得
	afGetYoubi();
		
	<%if apstrwkComType = CON_HONBU Then %>
	//業態セレクトの表示設定
	  asDispSelectbox("<%=apintDefaultHBTanni%>");
	<%End if %>
	
	//発注分類指定テキストボックスの表示制御
	asChangeHacchuBunruiTextbox("<%=P_CON_INPUT_SHITEI_VALUE %>");
	
	//使用期間・ラベルの設定
	$(".Shiteibi_Lbl").html($("#hidShiteibi").val());
	
	//複写成功時から遷移した場合
	<%If Trim(CStr(Request("hidTourokuCopyResult"))) = P_CON_COPY_TOUROKU_SUCCESS Then%>
    	afShowMessage("<%=MSG_INF022 %>");
    	// 検索条件入力部表示化
    	asSetKensakuDisplay(0);
    <%Else %>
        // 検索条件入力部表示化
    	asSetKensakuDisplay(1);
    <%End If %>
    
	
	//●発注分類設定単位変更時の処理
	$(".HacchuBunruiTanni").live("change", function(){
	    asDispSelectbox($("*[name=rdoHacchuBunruiTanni]:checked").val());
	})
	
	//●使用期間・日付変更時の処理
	$(".Shiteibi").live("change", function(){
	    afSetShiteibiLbl();
	})
	
	//●発注分類コード・ラジオボタン変更時の処理
	$(".rdo_HB_CDShitei").live("change", function(){
	    asChangeHacchuBunruiTextbox($("*[name=rdoHBShitei]:checked").val());
	})
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : afReset
'*	機能概要    : リセットボタン押下時処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴　  : Rev 13.10.4 新規作成 by 森川
'************************************************************************
%>
function afReset(){
    frmSearch.reset();
    //科目セレクトのリセット
    //document.frmSearch.selKamoku.options[0].selected = true;
    
    //セレクトボックスのセット
	$("#idGyotaiSelector").val(0);
	$("#idTenpoSelector").val(0);
	
    //曜日の取得
	afGetYoubi();
    
    <%if apstrwkComType = CON_HONBU Then %>
	//業態セレクトの表示設定
	  asDispSelectbox("<%=apintDefaultHBTanni%>");
	<%End if %>
	
	//発注分類指定テキストボックスの表示制御
	asChangeHacchuBunruiTextbox("<%=P_CON_INPUT_SHITEI_VALUE %>");
	
	//使用期間・ラベルの設定
	$(".Shiteibi_Lbl").html($("#hidShiteibi").val());
	
	//使用期間チェックボックスの活性化
	asEnableShiyoukikan();
   
    	
}


<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asMeisaiSearch(jDirection,jRcdNumber,jMaxCount) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	//◆店舗Idxの取得
	var xstrTenpo = "," + $("#idTenpoSelector").val();
	if ((xstrTenpo.indexOf(",0,") >= 0)||(xstrTenpo.indexOf("null") >= 0)) {
		xstrTenpo = "0";
		$("#idTenpoSelector").val("0");
	} else {
		xstrTenpo = xstrTenpo.substring(1);
	}
	
	//◆業態CDの取得
	var xstrGyotai = "," + $("#idGyotaiSelector").val();
	if ((xstrGyotai.indexOf(",0,") >= 0)||(xstrGyotai.indexOf("null") >= 0)) {
		xstrGyotai = "0";
		$("#idGyotaiSelector").val("0");
	} else {
		xstrGyotai = xstrGyotai.substring(1);
	}
	
	//◆使用業務区分の設定
	var xGyomuKbn = 0;
	if($("#chkUse_ZaikoHacchu").is(':checked')){
	    xGyomuKbn = xGyomuKbn + 1;
	}
	if($("#chkUse_HacchuOnly").is(':checked')){
	    xGyomuKbn = xGyomuKbn + 10;
	}
	if($("#chkUse_ZaikoOnly").is(':checked')){
	    xGyomuKbn = xGyomuKbn + 100;
	}
	
	
	//◆発注分類コードの設定
	var xHacchuBunruiCd_F
	var xTemp
	var xTempArray　
	if($("*[name=rdoHBShitei]:checked").val() == "<%= P_CON_INPUT_SHITEI_MULTI %>"){
		// 複数選択時
		xTemp = $("#idtxtHacchuBunruiCD").val();
		xTemp = xTemp.replace(/\r\n/g, ",");
		xTemp = xTemp.replace(/\r/g, ",");
		xTemp = xTemp.replace(/\n/g, ",");
		xTemp = xTemp.replace(",,", ",");
		xTempArray = xTemp.split(",");
		for (var i in xTempArray) {
		    if (xTempArray[i] != "") {
			} else {
				xTempArray.splice(i, 1);
			}
		}
		xHacchuBunruiCd_F = xTempArray.join(",");
		//alert(xHacchuBunruiCd_F);
	}else{
		// 複数選択以外
		xHacchuBunruiCd_F = $("#idtxtHacchuBunruiCD_F").val();
	}
		
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount
		, intHacchuBunruiTanni      : $("*[name=rdoHacchuBunruiTanni]:checked").val()
		, strGyotai                 : xstrGyotai
		, strTenpo                  : xstrTenpo
		, strShiteibi               : $("#hidShiteibi").val()
		, chkShiyouKikanEnd         : $("*[name=chkUse_End]:checked").val()
		, chkShiyouKikanNow         : $("*[name=chkUse_Now]:checked").val()
		, chkShiyouKikanBefore      : $("*[name=chkUse_Before]:checked").val()
		, intShiyouGyomuKbn         : xGyomuKbn
		, intHacchuBunruiShitei     : $("*[name=rdoHBShitei]:checked").val()
		, strHacchuBunruiCD_From    : xHacchuBunruiCd_F
		, intHacchuBunruiCD_To      : $("#idtxtHacchuBunruiCD_T").val()
		, strHacchuBunruiNM         : afAjaxSearch_EscapeSJIS($("#idtxtHacchuBunruiNM").val())

	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf410/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		$("div.forMessage").width("900px");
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
'*	JS関数名    : asOpenPopupTourokuLayer
'*	機能概要    : 登録レイヤーの表示(ajax)
'*	引数        : jHacchuBunruiCD   発注分類コード
'*	　　        : jColumnCD         業態コード Or 店舗コード
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asOpenPopupTourokuLayer(jHacchuBunruiCD,jColumnCD) {
	
	// 登録処理結果Divをクリア
	$("#idTourokuLayerResult").html("");
	// 明細Divをクリア
	$("#idTourokuLayerMeisai").html("");
	
	$("#idTourokuLayer").hide();
	// ajaxWait画像を表示
	//alert('【prototype】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	
	var jMode   //処理モードの設定
	if (jHacchuBunruiCD == <%=P_CON_NO_SELECT %> && jColumnCD == <%=P_CON_NO_SELECT %> ){
	    jMode = <%=P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI %>;
	} else{
	    jMode = <%=P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN %>;
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strKitenDay           : "<% = apstrKitenDay %>"
		, intFcMode             : "<% = apintFcMode %>"
		, intShoriMode          : jMode
		, intHacchuBunruiTanni      : $("#hidHacchuBunruiTanni").val()
		, intHacchuBunruiCD     : jHacchuBunruiCD
		, intColumnCD           : jColumnCD
		
	}
	asDebugShowMap(xDataMap)
	$("#idTourokuLayerMeisai").load
		(  "../tmf410/touroku_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupTourokuLayer_CallBack(text, status);}
		);
}
function asOpenPopupTourokuLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	    // 明細Divを表示
	    $("#idTourokuLayerMeisai").show();
		// レイヤーを表示
		afShowLayer("idTourokuLayer");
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
	//asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asPageMove_Meisai
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asPageMove_Meisai(vObj) {
    var xintPageHoukou;
    var xlngRcdNumber = $("#hidMeisai_RcdNumber").val();
    var xintMaxCount  = $("#hidMeisai_MaxCount").val();
    switch (vObj.id) {
    case "imgMeisai_PagePrev2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMeisai_MaxCount").val() - 0) * (-1);
	    break;
    case "imgMeisai_PagePrev":
	    xintPageHoukou = -1;
	    break;
    case "selMeisai_Page":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMeisai_MaxCount").val() - 0) * (vObj.value - 2);
	    break;
    case "imgMeisai_PageNext":
	    xintPageHoukou = 1;
	    break;
    case "imgMeisai_PageNext2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMeisai_MaxCount").val() - 0) * ($("#hidMeisai_PageMax").val() - 2);
	    break;
    }
   
    
    asRedisplay_MeisaiSearch(xintPageHoukou,xlngRcdNumber,xintMaxCount);
    
}

<%
'************************************************************************
'*	JS関数名    : asSetCookie
'*	機能概要    :クッキー値の保存 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asSetCookie(){
    csSetCookie("DefaultMaxCount", $("#sel_MaxCount").val());   //表示件数
    
    <%If apstrwkComType = CON_HONBU Then %>
        csSetCookie("DefaultHacchuBunruiTanni", $("*[name=rdoHacchuBunruiTanni]:checked").val());   //発注分類設定単位
    <%End If %>  
       
    csSetCookie("DefaultShiyouKikan_End", $("*[name=chkUse_End]:checked").val());           //使用期間：使用終了
    csSetCookie("DefaultShiyouKikan_Now", $("*[name=chkUse_Now]:checked").val());           //使用期間：使用中
    csSetCookie("DefaultShiyouKikan_Before", $("*[name=chkUse_Before]:checked").val());     //使用期間：使用開始前

    csSetCookie("DefaultGyomuKbn_ZaikoHacchu", $("*[name=chkUse_ZaikoHacchu]:checked").val());  //使用業務区分：在庫・発注で使用
    csSetCookie("DefaultGyomuKbn_HacchuOnly", $("*[name=chkUse_HacchuOnly]:checked").val());    //使用業務区分：発注でのみ使用
    csSetCookie("DefaultGyomuKbn_ZaikoOnly", $("*[name=chkUse_ZaikoOnly]:checked").val());      //使用業務区分：在庫でのみ使用


}


// -->
</script>
<%
End Sub

Sub asCreateJavascript_AfterMeisaiSearch()
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*	JS関数名    : asRedisplay_MeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ 
'*              : jRcdNumber    検索開始レコード 
'*              : jMaxCount     表示件数
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'************************************************************************
%>
function asRedisplay_MeisaiSearch(jDirection,jRcdNumber,jMaxCount) {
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
	      strLogName                : "<% = apstrLogName %>"
	    , strKitenDay               : "<% = apstrKitenDay %>"
		, intDirection              : jDirection
		, lngRcdNumber              : jRcdNumber
		, intMaxCount               : jMaxCount
		, intHacchuBunruiTanni      : "<% = xintHacchuBunruiTanni %>"
		, strGyotai                 : "<% = xstrGyotai %>"
		, strTenpo                  : "<% = xstrTenpoIdx %>"
		, strShiteibi               : "<% = xstrShiteibi %>"
		, chkShiyouKikanEnd         : "<% = xintUseEndFlg %>"
		, chkShiyouKikanNow         : "<% = xintUseNowFlg %>"
		, chkShiyouKikanBefore      : "<% = xintUseBeforeFlg %>"
		, intShiyouGyomuKbn         : "<% = xintShiyouGyomuKbn %>"
		, intHacchuBunruiShitei     : "<% = xintHacchuBunruiKbn %>"
		, strHacchuBunruiCD_From    : "<% = xstrHacchuBunruiCD_From %>"
		, intHacchuBunruiCD_To      : "<% = xintHacchuBunruiCD_To %>"
		, strHacchuBunruiNM         : afAjaxSearch_EscapeSJIS("<% = xstrHacchuBunruiNm %>")

	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf410/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asRedisplay_MeisaiSearch_CallBack(text, status);}
		);
}
function asRedisplay_MeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
		    $("div.forMessage").width("900px");
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		$("div.forMessage").width("900px");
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
<%End Sub %>