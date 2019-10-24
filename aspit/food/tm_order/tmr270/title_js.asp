<!-- title_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Title()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Title() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
	Dim xParameterList
	Dim xSql
	Dim xKigyoCount
	Dim xKigyoList()	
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
		    case "imgCmdSearchTitle":   //『検索実行』(コマンド)
		        //クッキー保存
		        csSetCookie("C_intDisplayCount_T", $("#sel_MaxCount").val());          //表示件数[sel]
		        
		        // 入力検索条件をチェック										
				if (!asCheckInput()) {
					break;
				}
				//表示件数				
				$("#hidMaxCount").val($("#sel_MaxCount option:selected").val());
				//ページ方向
				$("#hidPageHoukou").val(0);
				// 検索実行				
				asTitleSearch();
				break;
				
		    case "imgCmdInsert": //『新規登録』（コマンド）		        
		        asBeforePopup();		        
			    afShowLayer("idTitleLayer");
				break;			
						    			
			case "imgCmdBack":	// 『戻る』（コマンド）			
				asSubmitCreateMeisai();
				break;
			
			case "imgClear":    //クリア
		        if (confirm(MSG_COMF016)) {
					frmTitle.reset();
				}
				break;							
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
    
     // タイトルコード・指定方法
	$("input[name=rdoRange]").click(asChangeTitleCode);	

	// コマンドボタンの表示制御		
	$("img[name=imgCmdInsert]").css("display", "block");	
	$("img[name=imgCmdSearchTitle]").css("display", "block");
	$("img[name=imgCmdBack]").css("display", "block");
	$("img[name=imgCmdDelete]").css("display", "block");
	$("img[name=imgCmdUpdate]").css("display", "block");
	
	// コマンド部の横幅調整	
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

function asPageButton(vId){
    switch(vId){
    case "imgPagePrev2_MeisaiSearch": // 先頭ページに戻る
		$("#hidPageHoukou").val(0);
		$("#hidMaxCount").val($("#selKensu").val());
		asTitleSearch();
		break;
		
    case "imgPagePrev_MeisaiSearch": // 前ページに戻る
        $("#hidPageHoukou").val(2);
        $("#hidMaxCount").val($("#selKensu").val());
		asTitleSearch();
		break;

	case "imgPageNext_MeisaiSearch": // 次ページに進む
	    $("#hidPageHoukou").val(1);
		$("#hidMaxCount").val($("#selKensu").val());
		asTitleSearch();
		break;
    
    case "imgPageNext2_MeisaiSearch": // 最終ページに進む
		$("#hidRcdNum").val(($("#hidMaxPage").val()-2) * $("#selKensu").val());
        $("#hidPageHoukou").val(1);
        $("#hidMaxCount").val($("#selKensu").val());
        asTitleSearch();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asKensuChange
'*	機能概要    : 件数切替時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asKensuChange(){
    $("#hidPageHoukou").val(0);
    $("#hidMaxCount").val($("#selKensu").val());
    asTitleSearch();
}
<%
'************************************************************************
'*	JS関数名    : asPageChange
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asPageChange(xPage){
    $("#hidRcdNum").val((xPage-2) * $('#selKensu').val());
    $("#hidPageHoukou").val(1);
    $("#hidMaxCount").val($('#selKensu').val());
    asTitleSearch();
}

<%
'************************************************************************
'*	JS関数名    : asBeforePopup
'*	機能概要    : タイトル設定レイヤー表示前処理
'*	引数        : 無し
'*	備考        : 登録時
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asBeforePopup(){
    //表示モード設定
    $("#hidTitleLayerMode").val("0");
    //入力部表示
    $("#divTitleInput").show();
    //メッセージ部非表示
    $("#idCommonMessageBlock_L").hide();
    $("#divTitleList_L").hide();
    //ボタン制御
    $("#imgCmdTouroku").show()
    $("#imgCmdDelete").hide()
    $("#imgCmdUpdate").hide()
    //タイトルコードのラベル表示
    $("#idDivTitleCode").show();
    $("#idDivTitleCode_Label").hide();
    //表示クリア
    frmTitleLayer.reset();          
}

<%
'************************************************************************
'*	JS関数名    : asBeforePopup2
'*	機能概要    : タイトル設定レイヤー表示前処理
'*	引数        : 無し
'*	備考        : 更新/削除時
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asBeforePopup2(vCode,vRyaku,vTitle1,vTitle2){
    //表示モード設定
    $("#hidTitleLayerMode").val("1");
    //入力部表示
    $("#divTitleInput").show();
    //メッセージ部非表示
    $("#idCommonMessageBlock_L").hide();
    $("#divTitleList_L").hide();
    //ボタン制御
    $("#imgCmdTouroku").hide()
    $("#imgCmdDelete").show()
    $("#imgCmdUpdate").show()    
    //表示クリア
    frmTitleLayer.reset();
    //値セット
    $("#idTitleCode").val(vCode);
    $("#idTitleCode_Label").html(vCode);
    $("#idTitleRyaku").val(vRyaku);
    $("#idTitle1").val(vTitle1);
    $("#idTitle2").val(vTitle2);
    //タイトルコードのラベル表示
    $("#idDivTitleCode").hide();
    $("#idDivTitleCode_Label").show();
    //レイヤー表示
    afShowLayer('idTitleLayer');    
}

<%
'************************************************************************
'*	JS関数名    : asChangeTitleCode
'*	機能概要    : タイトルコード指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asChangeTitleCode() {
	var xMethod = $("input[name=rdoRange]:checked").val();
	
	switch (xMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_RANGE_VALUE %>":
	case "<%= P_CON_RANGE_FRONTMATCH %>":
		$("#idCode_To").attr("disabled", "disabled");
		$("#idCode_To").addClass("txtDisabled");
		$("#idCode_To").val('');
        $("#idCode_Multi").val('');        	
		$("#idCode_From").show();
		$("#idCode_Multi").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_RANGE_FANGE %>": 
		$("#idCode_To").removeAttr("disabled");
		$("#idCode_To").removeClass("txtDisabled");
		$("#idCode_To").val('');
        $("#idCode_Multi").val('');
		$("#idCode_From").show();
		$("#idCode_Multi").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_RANGE_MULTI %>": 
		$("#idCode_To").attr("disabled", "disabled");
		$("#idCode_To").addClass("txtDisabled");
		$("#idCode_From").val('');
		$("#idCode_To").val('');
		$("#idCode_From").hide();
		$("#idCode_Multi").show();		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	//alert('【prototype】検索条件の表示を切り替えます');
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
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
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
'*  JS関数名    : asCheckInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asCheckInput(){
	
	<%'コード：コードチェック・半角文字数チェック(4)・大小比較チェック '%>
	var $xObj;
	var $xObj2;
	var xMethod = $("#idfrmTitle input[name=rdoRange]:checked").val();
	switch(xMethod) {
	case "<% = P_CON_RANGE_VALUE %>":       //値指定
	case "<% = P_CON_RANGE_FRONTMATCH %>":  //前方一致
	case "<% = P_CON_RANGE_FANGE %>":       //範囲指定
		$xObj = $("#idCode_From");
		$xObj2 = $("#idCode_To");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		if (!cfValidateIsCode_jQueryObj($xObj)) {
			return false;
		}
		if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
			return false;
		}
		if (xMethod == "<% = P_CON_RANGE_FANGE %>") {
			cfValidateSQL_jQueryObj($xObj2);
			cfConvertToHankaku_jQueryObj($xObj2);
			if (!cfValidateIsCode_jQueryObj($xObj2)) {
				return false;
			}
			if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
				return false;
			}
			if ($xObj.val() != "" && $xObj2.val() != "") {
				if (parseInt($xObj.val()) > parseInt($xObj2.val())) {
					alert("コードの範囲指定が誤っています");
					$xObj.focus();
					return false;
				}
			}
		} else {
			$xObj2.val("");
		}
		break;
	case "<% = P_CON_RANGE_MULTI %>":
		$xObj = $("#idCode_Multi");
		$xObj2 = $("#hidCodeTmp");
		cfValidateSQL_jQueryObj($xObj);
		cfConvertToHankaku_jQueryObj($xObj);
		var xArray = $xObj.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		for (var xIdx in xArray) {
			xTempValue = xArray[xIdx].trim();
			if (xTempValue != "") {
				$xObj2.val(xTempValue);
				if (!cfValidateIsCode_jQueryObj($xObj2)) {
					$xObj.focus();
					return false;
				}
				if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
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
	
	<%'名称：禁則チェック・全角文字数チェック(60) '%>
	$xObj = $("#idTitleName");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateZenkakuLength_jQueryObj($xObj, 60)) {
		return false;
	}
	
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asSubmitCreateMeisai
'*	機能概要    : タイトル新規登録画面へ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asSubmitCreateMeisai(){
    //タイトル登録画面への引継値作成
    $("#hidShoriMode").val(<%= P_CON_SHORI_MODE_MEISAI %>);	            

    //ﾀｲﾄﾙ登録画面作成
    frmReload.submit();
}

<%
'************************************************************************
'*	JS関数名    : asTitleSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 条件をhidden項目に保存
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asTitleSearch() {
    var xTitleCd_From
    
	// 明細Divをクリア			
	//$("#divTitleList").html("");			
	$("#divTitleList").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});		
	
	//発注分類コード取得
    if($("input[name=rdoRange]:checked").val() == <%= P_CON_RANGE_MULTI %>){
		// 複数選択時
		xTitleCd_From = $("#idCode_Multi").val();
		xTitleCd_From = xTitleCd_From.replace(/\r\n/g, ",");
		xTitleCd_From = xTitleCd_From.replace(/\r/g, ",");
		xTitleCd_From = xTitleCd_From.replace(/\n/g, ",");
		xTitleCd_From = xTitleCd_From.replace(",,", ",");
        xTempArray = xTitleCd_From.split(",");
		for (var i in xTempArray) {
		    if (xTempArray[i] != "") {
			} else {
				xTempArray.splice(i, 1);
			}
		}
		xTitleCd_From = xTempArray.join(",");
	}else{
		// 複数選択以外
		xTitleCd_From = $("#idCode_From" ).val()
	}    
	
	//hiddenに保存
	$("#hidTitle_From").val(xTitleCd_From);
	$("#hidTitle_To").val($("#idCode_To").val());
	$("#hidTitle_Range").val($("input[name=rdoRange]:checked").val());
	$("#hidTitle_Name").val($("#idTitleName").val());
	
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName    : "<%= apstrLogName %>"                             // ログ名	
		, strTitle_From : xTitleCd_From                                     // タイトルコード（FROM）
		, strTitle_To   : $("#idCode_To").val()                             // タイトルコード（TO）
		, intTitleRange : $("input[name=rdoRange]:checked").val()           // タイトルコード指定範囲
        , strTitleName  : afAjaxSearch_EscapeSJIS($("#idTitleName").val())  // タイトル名称
		, intMaxCount   : $("#hidMaxCount" ).val()                          // 表示件数
		, intPageHoukou : $("#hidPageHoukou").val()                         // ページ方向
		, lngRcdNum     : $("#hidRcdNum").val()                             // レコード数	
	}
	asDebugShowMap(xDataMap)
	$("#divTitleList").load
		(  "../tmr270/title_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asTitleSearch_CallBack(text, status);}
		);
}
<%
'************************************************************************
'*	JS関数名    : asTitleSearch_Before
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 条件をhidden項目から取得
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asTitleSearch_Before() {    
	// 明細Divをクリア
	$("#divTitleList").html("");
	$("#divTitleList").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});	
	
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName    : "<%= apstrLogName %>"                             // ログ名	
		, strTitle_From : $("#hidTitle_From").val()                         // タイトルコード（FROM）
		, strTitle_To   : $("#hidTitle_To").val()                           // タイトルコード（TO）
		, intTitleRange : $("#hidTitle_Range").val()                        // タイトルコード指定範囲
        , strTitleName  : afAjaxSearch_EscapeSJIS($("#hidTitle_Name").val())// タイトル名称
		, intMaxCount   : $("#hidMaxCount").val()                           // 表示件数
		, intPageHoukou : $("#hidPageHoukou").val()                         // ページ方向
		, lngRcdNum     : $("#hidRcdNum").val()                             // レコード数	
	}
	asDebugShowMap(xDataMap)
	$("#divTitleList").load
		(  "../tmr270/title_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asTitleSearch_CallBack(text, status);}
		);
}
function asTitleSearch_CallBack(text, status) {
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
			$("#divTitleList").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divTitleList").html(text);
		$("#divTitleList").show();
		<% End If%>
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
