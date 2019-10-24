<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	'地区セレクトボックスを利用
	Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	'配送部門セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idHaisoubumonSelector", apblnConst_DebugMode)
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	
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
			case "imgCmdSearch":	// ■『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asSetCookie()
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				asMeisaiSearch(<%= P_CON_SHORI_MODE_MEISAI%>,<%= P_CON_WK_CREATE%>,0,<%=P_CON_SET_JOKEN%>);
				break;
			
			case "imgCmdPreview":	// ■『プレビュー』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asSetCookie()
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				asMeisaiSearch(<%= P_CON_SHORI_MODE_PREVIEW%>,<%= P_CON_WK_CREATE%>,0,<%=P_CON_NOT_JOKEN%>);
				break;
			case "imgCmdDownload":	//■『ダウンロード』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
								
				// クッキー値保存
				asSetCookie()
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				asMeisaiSearch(<%= P_CON_SHORI_MODE_DOWNLOAD%>,<%= P_CON_WK_CREATE%>,0,<%=P_CON_NOT_JOKEN%>);
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） %>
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
	$("img[name=imgCmdPreview]").css("display", "block");
	$("img[name=imgCmdDownload]").css("display", "block");
	
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//曜日の取得
	afGetYoubi();
	
	//改ページラジオボタンの使用可・不可の設定
	asCtrlKaiPage(<%=apintDefaultOutput %>);
	
	//出力区分変更時の処理
	$(".OutputPattern").live("change", function(){
	asCtrlKaiPage($("*[name=rdoOutput]:checked").val());           
	})
	
	//配送ﾊﾟﾀｰﾝチェックボックス変更時の処理
	$("#idchkHaisouSyuuyaku").live("change", function(){
	if ($("#idchkHaisouSyuuyaku:checked").val() == 1){          //チェック時→配送パターンリスト・配送ﾊﾟﾀｰﾝ改ページチェックボックス非活性化
	    $("#idHaisoPatternSelector").attr('disabled', true);
	    $("#chkKaiPageHaisou").attr('disabled', true);
	} else {                                                    //チェック解除時→配送パターンリスト・配送ﾊﾟﾀｰﾝ改ページチェックボックス活性化
	    $("#idHaisoPatternSelector").attr('disabled', false);
	    $("#chkKaiPageHaisou").attr('disabled', false);
	}
	})
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : afReset
'*	機能概要    : リセットボタン押下時処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
'************************************************************************
%>
function afReset(){
    frmSearch.reset();
    
    //◆ラジオボタンのクッキー値の取得
    var jVal
    //--日付指定
    jVal = csGetCookie("DefaultDay")-0;
    $("#rdoDay_" + jVal ).attr('checked',true);
    //--出力区分
    jVal = csGetCookie("DefaultOutput")-0
    $("#rdoOutput_" + jVal ).attr('checked',true);
    //---改ページラジオボタンの使用可・不可の設定
	asCtrlKaiPage($("*[name=rdoOutput]:checked").val());
	//--改ページ
	jVal = csGetCookie("DefaultKaiPage")-0
    $("#rdoKaiPage_" + jVal ).attr('checked',true); 
    
    
    //科目セレクトのリセット
    document.frmSearch.selKamoku.options[0].selected = true;
    
    //セレクトボックスのセット
	$("#idChikuSelector").val(0);
	$("#idTenpoSelector").val(0);
	
    //曜日の取得
	afGetYoubi();
    
	
	//配送ﾊﾟﾀｰﾝ改ページチェックボックスの活性化
	$("#chkKaiPageHaisou").attr('disabled', false);        
	
	
	//配送パターンリストの活性化
    $("#idHaisoPatternSelector").attr('disabled', false);
    	
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
'************************************************************************
%>
function asCheckInput(){
	
	<%If apstrComType = CON_ASPIT Then %>  
        //指定日(年)・必須チェック
        if (!cfValidateIsBlank_ById("Shitei_Year", "指定年")) {
		return false;
	    }
        
        //指定日(年)・数値チェック
        if (!cfValidateIsNumeric_ById("Shitei_Year")) {
		    return false;
	    }
    
        //指定日(年)・範囲チェック
        	if (!cfValidateYearRange_ById("Shitei_Year")) {
		return false;
	    }
    <%End If %>
    
    //指定日・妥当性チェック
    if (!cfValidateIsDate_ById("Shitei_Year","Shitei_Month","Shitei_Day")){
        return false;
	}	
	
	//地区セレクト・必須チェック
	if ($("select[name='selChiku']").val()==null) {
		alert('地区名を選択してください');
		$("#idChikuSelector").focus();
		return false;
	}
	//店舗セレクト・必須チェック
	if ($("select[name='selTenpo']").val()==null) {
		alert('店舗名を選択してください');
		$("#idTenpoSelector").focus();
		return false;
	}  
	
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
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
'*  更新履歴　  : Rev 13.9.18 新規作成 by 森川
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}



<%
'**********************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : jMode         1:検索実行（明細表示）　2:PDFプレビュー　3:ダウンロード
'*              : jWkCreateFlg  0:Wkを作成しない　1:Wkを作成する
'*              : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ
'*              : jJokenFlg     0:条件による絞り込みなし 1:条件による絞り込みあり
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'**********************************************************************************
%>
function asMeisaiSearch(jMode,jWkCreateFlg,jDirection,jJokenFlg) {
	var jLoad = ''          //読み込みdiv
	
	var jHaisouBCd = ''     //検索対象配送部門CD
	var jTenpoCd   = ''     //検索対象店舗CD
	var jHaisouPCd = ''     //検索対象配送ﾊﾟﾀｰﾝCD
	var jWkCreateDate = ''  //ワーク作成日付
	
	//Wkを作成しない場合--ﾊﾟﾗｰﾒｰﾀの設定
	if(jWkCreateFlg == 0){
	    jHaisouBCd = frmMeisai.hidselMeisaiHaisouBmn.value;
		jTenpoCd   = frmMeisai.hidselMeisaiTenpo.value;
		jHaisouPCd = frmMeisai.hidselMeisaiHaisouPtn.value;
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
	}
	
	// PDF出力 かつ Wkを作成しない場合は明細をクリアしない
	if(jMode != 2 || jWkCreateFlg != 0){
	    // 明細Divをクリア
	    $("#divMeisai").html("");
	    $("#divMeisai").hide();
	}
	
	$("#divMeisaiForPDF").html('');
	$("#divMeisaiForPDF").hide();
	 
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	if(jMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	} else{
	    jLoad = "#divMeisai";
	}
	
	//店舗Idxの取得
	var xstrTenpo = "," + $("#idTenpoSelector").val();
	if ((xstrTenpo.indexOf(",0,") >= 0)||(xstrTenpo.indexOf("null") >= 0)) {
		xstrTenpo = "0";
		$("#idTenpoSelector").val("0");
	} else {
		xstrTenpo = xstrTenpo.substring(1);
	}
	
	//地区CDの取得
	var xstrChiku = "," + $("#idChikuSelector").val();
	if ((xstrChiku.indexOf(",0,") >= 0)||(xstrChiku.indexOf("null") >= 0)) {
		xstrChiku = "0";
		$("#idChikuSelector").val("0");
	} else {
		xstrChiku = xstrChiku.substring(1);
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
		, strKitenDay       : "<% = apstrKitenDay %>"
		, intShoriMode      : jMode
		, intWkCreateFlg    : jWkCreateFlg
		, intDirection      : jDirection
		, intJokenFlg       : jJokenFlg
		, intOutput         : $("input[name=rdoOutput]:checked").val()
		, intDay            : $("*[name=rdoDay]:checked").val()
		, strShiteibi       : $("#Shitei_Year" ).val() + "/" + $("#Shitei_Month" ).val() + "/" + $("#Shitei_Day" ).val()
	    , intHaisoubumon    : $("#idHaisoubumonSelector" ).val()
	    , intKamoku         : $("#idKamokuSelector" ).val()
	    , strKamokuNm       : afAjaxSearch_EscapeSJIS($("#idKamokuSelector option:selected" ).text())
		, strChiku          : xstrChiku
		, strTenpo          : xstrTenpo
		, intHaisouPattern  : $("#idHaisoPatternSelector" ).val()
		, chkHaisouSyuuyaku : $("*[name=chkHaisouSyuuyaku]:checked").val()
		, intKaiPage        : $("*[name=rdoKaiPage]:checked").val()
		, chkKaiPageHaisou  : $("*[name=chkKaiPageHaisou]:checked").val()
		, strWkCreateDate   : jWkCreateDate
		, intSearchHaisouBCd: jHaisouBCd
		, intSearchTenpoCd  : jTenpoCd
		, intSearchHaisouPCd: jHaisouPCd
	}
	asDebugShowMap(xDataMap)
	if (jMode == 3) {
	    //ダウンロード時
	    $(jLoad).load
	        (  "../thr060/meisai_ajax_search.asp"
	           , xDataMap
	           , function(text, status) {asMeisaiSearch_Download_CallBack(text, status);}
	            );
	} else {
	    //明細表示・PDF出力時
	    $(jLoad).load
		    (  "../thr060/meisai_ajax_search.asp"
		      , xDataMap
		      , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		    );
    }
}
function asMeisaiSearch_CallBack(text, status) {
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

function asMeisaiSearch_Download_CallBack(text, status) {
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
		    //ダウンロード・抽出条件の取得
		    var jId = $("#hidSessionId").val();
		    var jDate = $("#hidSystemDate").val();
		    var jDayKbn = $("#hidDay").val();
		    var jHaisouFlg = $("#hidHaiouSyuuyaku").val();
		    var jOutputKbn = $("#hidOutputKbn").val();
			location.href = "../thr060/download.asp?hidSessionID=" + jId + "&hidSystemDate=" + jDate 
			                + "&hidDay=" + jDayKbn + "&hidHaisouFlg=" + jHaisouFlg + "&hidOutputKbn=" + jOutputKbn ;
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
'*	JS関数名    : asjBtnMovePage
'*	機能概要    : 前へ／次へボタン押下時の処理（ページ内遷移）
'*	引数        : jHoukou　ｾﾚｸﾄﾎﾞｯｸｽ・選択値 【-1:前へ　1:次へ】
'*              : jPFlg　  配送ﾊﾟﾀｰﾝｾﾚｸﾄﾎﾞｯｸｽ・表示ﾌﾗｸﾞ【0:非表示　1:表示】
'*              : jTFlg　  店舗ｾﾚｸﾄﾎﾞｯｸｽ・表示ﾌﾗｸﾞ 【0:非表示　1:表示】
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asjBtnMovePage(jHoukou,jPFlg,jTFlg){
	
	// 選択内容をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiHaisouBmn.value = frmMeisai.selHaiouBMeisai.value;
	if (jPFlg == 1) {
	    frmMeisai.hidselMeisaiHaisouPtn.value = frmMeisai.selHaiouPMeisai.value;
	}
	if (jTFlg == 1) {
        frmMeisai.hidselMeisaiTenpo.value     = frmMeisai.selTenpoMeisai.value;
	}
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asMeisaiSearch(<%= P_CON_SHORI_MODE_MEISAI%>,<%= P_CON_WK_NOT_CREATE%>,jHoukou,<%=P_CON_SET_JOKEN%>);
}

<%
'************************************************************************
'*	JS関数名    : asjSelMeisaiHaisouBmnChange
'*	機能概要    : 配送部門ｾﾚｸﾄﾎﾞｯｸｽ変更時の処理（ページ内遷移）
'*	引数        : jValue　ｾﾚｸﾄﾎﾞｯｸｽ・選択値
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asjSelMeisaiHaisouBmnChange(jValue){


	// 選択内容をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiHaisouBmn.value = jValue;
	
	//※配送部門変更時→店舗と配送ﾊﾟﾀｰﾝは選択した配送部門のデータの先頭のものを選択する
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asMeisaiSearch(<%= P_CON_SHORI_MODE_MEISAI%>,<%= P_CON_WK_NOT_CREATE%>,0,<%=P_CON_SET_JOKEN%>);
}

<%
'************************************************************************
'*	JS関数名    : asjSelMeisaiTenpoChange
'*	機能概要    : 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更時の処理（ページ内遷移）
'*	引数        : jValue　ｾﾚｸﾄﾎﾞｯｸｽ・選択値
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asjSelMeisaiTenpoChange(jValue,jPFlg){


	// 選択内容をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiTenpo.value     = jValue;
	frmMeisai.hidselMeisaiHaisouBmn.value = frmMeisai.selHaiouBMeisai.value;
    
    //※店舗変更時→配送ﾊﾟﾀｰﾝは選択した配送部門，店舗のデータの先頭のものを選択する
   
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asMeisaiSearch(<%= P_CON_SHORI_MODE_MEISAI%>,<%= P_CON_WK_NOT_CREATE%>,0,<%=P_CON_SET_JOKEN%>);
}

<%
'************************************************************************
'*	JS関数名    : asjSelMeisaiHaisouPtnChange
'*	機能概要    : 配送ﾊﾟﾀｰﾝｾﾚｸﾄﾎﾞｯｸｽ変更時の処理（ページ内遷移）
'*	引数        : jValue　ｾﾚｸﾄﾎﾞｯｸｽ・選択値
'*              : jTFlg　店舗ｾﾚｸﾄﾎﾞｯｸｽ・表示ﾌﾗｸﾞ 【0:非表示　1:表示】
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asjSelMeisaiHaisouPtnChange(jValue,jTFlg){


	// 選択内容をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiHaisouPtn.value = jValue;
	frmMeisai.hidselMeisaiHaisouBmn.value = frmMeisai.selHaiouBMeisai.value;
	if (jTFlg == 1) {
        frmMeisai.hidselMeisaiTenpo.value     = frmMeisai.selTenpoMeisai.value;
	}

	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asMeisaiSearch(<%= P_CON_SHORI_MODE_MEISAI%>,<%= P_CON_WK_NOT_CREATE%>,0,<%=P_CON_SET_JOKEN%>);
}

<%
'************************************************************************
'*	JS関数名    : asjOutputPDFAll
'*	機能概要    : 全データ出力処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asjOutputPDFAll(){
    // 一番上にScrollTopさせる
	$(window).scrollTop(0);
    
    // Ajax起動処理呼び出し(プレビュー・明細からの呼出)
	asMeisaiSearch(<%= P_CON_SHORI_MODE_PREVIEW%>,<%= P_CON_WK_NOT_CREATE%>,0,<%=P_CON_NOT_JOKEN%>);
}

<%
'************************************************************************
'*	JS関数名    : asjOutputPDFSelect
'*	機能概要    : 選択データ出力処理
'*	引数        : jPFlg　配送ﾊﾟﾀｰﾝｾﾚｸﾄﾎﾞｯｸｽ・表示ﾌﾗｸﾞ【0:非表示　1:表示】
'*              : jTFlg　店舗ｾﾚｸﾄﾎﾞｯｸｽ・表示ﾌﾗｸﾞ 【0:非表示　1:表示】
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asjOutputPDFSelect(jPFlg,jTFlg){
    // 一番上にScrollTopさせる
	$(window).scrollTop(0);
    
    // 選択内容をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiHaisouBmn.value = frmMeisai.selHaiouBMeisai.value;
	if (jPFlg == 1) {
	    frmMeisai.hidselMeisaiHaisouPtn.value = frmMeisai.selHaiouPMeisai.value;
	}
	if (jTFlg == 1) {
        frmMeisai.hidselMeisaiTenpo.value     = frmMeisai.selTenpoMeisai.value;
	}
    
    // Ajax起動処理呼び出し(プレビュー・明細からの呼出)
	asMeisaiSearch(<%= P_CON_SHORI_MODE_PREVIEW%>,<%= P_CON_WK_NOT_CREATE%>,0,<%=P_CON_SET_JOKEN%>);
}


<%
'************************************************************************
'*	JS関数名    : afGetYoubi
'*	機能概要    : 曜日の取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function afGetYoubi(){
		cfSetWeekdayName_ById("Shitei_Year","Shitei_Month","Shitei_Day","Shitei_Youbi");
}

<%
'************************************************************************
'*	JS関数名    : asSetCookie
'*	機能概要    :日付指定・出力区分・改ページセット 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asSetCookie(){
    csSetCookie("DefaultDay", $("*[name=rdoDay]:checked").val());           //日付指定
    csSetCookie("DefaultOutput", $("*[name=rdoOutput]:checked").val());     //出力区分
    csSetCookie("DefaultKaiPage", $("*[name=rdoKaiPage]:checked").val());   //改ページ    
}

<%
'************************************************************************
'*	JS関数名    : asCtrlKaiPage
'*	機能概要    : 改頁ラジオボタンの使用可・不可の切り替え
'*	引数        : 0:使用可　0以外:使用不可
'*	備考        : 
'*  更新履歴    : Rev 13.9.18 新規作成 by森川
'************************************************************************
%>
function asCtrlKaiPage(vFlg) {
	if (vFlg == 0){
	    $("#rdoKaiPage_1").attr('disabled', false); 
    }else{
        $("*[name=rdoKaiPage]:eq(0)").attr("checked",true);
        $("#rdoKaiPage_1").attr('disabled', true);    
    }
}
// -->
</script>
<%
End Sub
%>
