<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
	'大部類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaibunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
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
		    case "imgCmdInsert":    // 『新規作成』（コマンド）
		        asSinkiSubmit();
		        break;
		        
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asjGetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#idselMaxCount option:selected").val());
				$("#hidPlayMode").val(0);
				asMeisaiSearch(true);
				break;
		    
		    case "imgCmdDownload":	// 『ダウンロード』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asjGetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				// 検索実行
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#idselMaxCount option:selected").val());
				$("#hidPlayMode").val(1);
				asMeisaiSearch(true);
				
				break;
            
            case "imgCmdUpload":	// 『アップロード』（コマンド）
                asUpload(0);
				break;
			
			case "imgCmdUpdateHistory": // 『アップロード履歴』（コマンド）
				asUploadHistoryDirect();
				break;
					
			case "imgCmdKoumoku":	// 『表示項目設定』（コマンド）
			    frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU%>;
				frmReload.submit();
				break;
		    
		    case "imgCmdKoumoku_DL":	// 『表示項目設定』（コマンド）
			    frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU_DL%>;
				frmReload.submit();
				break;
		    
		    case "imgFirstPage": // 先頭ページに戻る
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(false);
				break;

		    case "imgPrevPage": // 前ページに戻る
		        $("#hidPageHoukou").val(2);
		        $("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(false);
				break;

			case "imgNextPage": // 次ページに進む
			    $("#hidPageHoukou").val(1);
			    $("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(false);
				break;
		    
		    case "imgLastPage": // 最終ページに進む			
				$("#hidRcdNum").val(($("#hidMaxPage").val()-2) * $('#selKensu').val());
                $("#hidPageHoukou").val(1);
                $("#hidMaxCount").val($('#selKensu').val());
                asMeisaiSearch(false);
				break;
		    
		    case "imgReset":    //入力リセット
				frmJyoken.reset();
				//仕入先セレクトの"選択無し"を選択（連動したセレクトの中身が変わらない為）
                document.getElementById("idShiiresakiSelector").fireEvent("onclick");
				//大分類セレクトの"選択無し"を選択（連動したセレクトの中身が変わらない為）
                document.getElementById("idDaibunruiSelector").fireEvent("onclick");
				asjSetCookie();
				break;
		    case "imgCmdEndDaySettei":  // 『取扱終了設定』
		        <% If aplngRequest_StartMode = P_CON_START_MODE_SENNI_TMFK00 Then %>
                    location.href = "../../../food/tm_order/tmfk00/default.asp";
		        <% Else %>
    		        asPopupFunction("TMFK00");
		        <% End If %>
    		    break;
		    case "imgCmdConfirm":  // 『設定状況確認』
		        <% If aplngRequest_StartMode = P_CON_START_MODE_SENNI_TMFK20 Then %>
		            location.href = "../../../food/tm_order/tmfk20/default.asp";
		        <% Else %>
                    asPopupFunction("TMFK20");
		        <% End If %>
                break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
    
    //■食材コードのラジオボタン変更時処理
	$("input[name=rdoFoodRange]").click(asChangeRange);
	
	//初期化処理
	asjSetCookie();
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdUpload]").css("display", "block");
	$("img[name=imgCmdUpdateHistory]").css("display", "block");
	$("img[name=imgCmdKoumoku]").css("display", "block");
	$("img[name=imgCmdKoumoku_DL]").css("display", "block");
	$("img[name=imgCmdDownload]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");
	$("img[name=imgCmdEndDaySettei]").css("display", "block");
	$("img[name=imgCmdConfirm]").css("display", "block");

	// コマンド部の横幅調整
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	Javascript関数名: asSinkiSubmit
'*	機能概要		: 『新規登録』押下
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asSinkiSubmit() {
	
    if (apWindowTMF430 != null && !apWindowTMF430.closed) {
        apWindowTMF430.close();
    }
    apWindowTMF430
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowTMF430"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTMF430_Sinki.hidStartMode.value = 2;
    frmOpenTMF430_Sinki.submit();
}

<%
'************************************************************************
'*	Javascript関数名: asjGetCookie
'*	機能概要		: クッキー保存
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asjGetCookie() {
	csSetCookie("idselMaxCount", $("#idselMaxCount").val());                    //表示件数[sel]
	csSetCookie("rdoFoodRange", $("input[name=rdoFoodRange]:checked").val());   //食材範囲指定[rdo]
}

<%
'************************************************************************
'*	Javascript関数名: asjSetCookie
'*	機能概要		: クッキー値設定
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asjSetCookie() {

    var xValue;

	// 表示件数
	xValue = asGetCookieWithDefault("idselMaxCount", "<%= P_CON_MAX_COUNT_DEFAULT %>");
    $("#idselMaxCount").val(xValue);
    
    // 食材範囲指定
	xValue = asGetCookieWithDefault("rdoFoodRange", "<% = P_CON_RAD_FOODRANGE_DEFAULT %>");
	$("input[name=rdoFoodRange]").val([xValue]);
	asChangeRange();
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asCheckInput(){
	var xFoodCd         // ﾏﾙﾁ食材コード
	var xFoodCd_Arr     // ﾏﾙﾁ食材コード配列
	
	//■企業食材コード（不正文字チェック,桁数チェック,大小比較）
	//--『複数指定』の場合
	if ($("input[name=rdoFoodRange]:checked").val() == <%= P_CON_FOODRANGE_MULTI %>) {
	    
	    // SQL文字チェック
		cfValidateSQL_ById('idFoodCode_Multi');
		// 全角⇒半角
        cfConvertToHankaku_ById('idFoodCode_Multi');
        
		// 改行ごとに配列化して各要素に対してチェックを行う
		xFoodCd =  $("#idFoodCode_Multi").val();
		xFoodCd = xFoodCd.replace(/\r\n/g, ",");
		xFoodCd = xFoodCd.replace(/\r/g, ",");
		xFoodCd = xFoodCd.replace(/\n/g, ",");
		xFoodCd = xFoodCd.replace(",,", ",");	
        xFoodCd_Arr = xFoodCd.split(",");

		for (var i in xFoodCd_Arr) {
			if (xFoodCd_Arr[i] != "") {
				$("#hidFoodCode_Multi").val($.trim(xFoodCd_Arr[i]));
                
                // 桁数チェック
				if (!cfValidateLength_ById("hidFoodCode_Multi",13)) {
					$("#idFoodCode_Multi").focus();
					return false;
				}
				
				// 英数値チェック
				if (!cfValidateIsSyokuzaiCd_ById('hidFoodCode_Multi','食材コード',true)){
					$("#idFoodCode_Multi").focus();
					return false;
				}
			} else {
				xFoodCd_Arr.splice(i, 1);
			}
		}
		if (xFoodCd_Arr.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			$("#idFoodCode_Multi").focus();
			return false;
		}	
	} else {
	//--『複数指定』以外の場合
	    // SQL文字チェック
		cfValidateSQL_ById('idFoodCode_From');
		// 全角⇒半角
        cfConvertToHankaku_ById('idFoodCode_From');
        // 桁数チェック
		if (!cfValidateLength_ById("idFoodCode_From",13)) {
			$("#idFoodCode_From").focus();
			return false;
		}
		// 英数値チェック
		if (!(cfValidateIsSyokuzaiCd_ById('idFoodCode_From','食材コードTo',true))){
			return false;
		}
	    //--『範囲指定』以外の場合
		if ($("input[name=rdoFoodRange]:checked").val() == <%= P_CON_FOODRANGE_FANGE %>) {
		    // SQL文字チェック
            cfValidateSQL_ById('idFoodCode_To');
            // 全角⇒半角
            cfConvertToHankaku_ById('idFoodCode_To');
            // 桁数チェック
            if (!cfValidateLength_ById("idFoodCode_To",13)) {
				$("#idFoodCode_To").focus();
				return false;
			}
			// 英数値チェック
			if (!(cfValidateIsSyokuzaiCd_ById('idFoodCode_To','食材コードTo',true))){
				return false;
			}
			// 大小比較
			if (!(afValidateValCompare_ById('idFoodCode_From', 'idFoodCode_To'))) {
				return false;
			}						
		}
	}
	
	//■企業食材名称（不正文字チェック、桁数チェック）
	cfValidateSQL_ById('idFoodName');
	if (cfValidateZenkakuLength_ById('idFoodName', '50')==false){
		return false;
	}	
}

//機能概要 文字大小比較チェック
function afValidateValCompare_ById(xId1,xId2) {
	return afValidateValCompare_jQueryObj($("#"+xId1), $("#"+xId2))
}
function afValidateValCompare(xObj1,xObj2) {
	return afValidateValCompare_jQueryObj($(xObj1), $(xObj2))
}
function afValidateValCompare_jQueryObj($Obj1, $Obj2) {

	var xValue1=$Obj1.val();
	var xValue2=$Obj2.val();
	if (xValue1!="" && xValue2!=""){
		if (xValue1 > xValue2){
			alert("範囲指定が誤っています");
			csFocus($Obj1);
			return false;
		}
	}
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeRange
'*	機能概要    : 企業食材コードの指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asChangeRange() {
	var xRange = $("input[name=rdoFoodRange]:checked").val();
	
	switch (xRange) {
	//【値指定】【前方一致】
	case "<%= P_CON_FOODRANGE_VALUE %>":
	case "<%= P_CON_FOODRANGE_FRONTMATCH %>":
		$("#idFoodCode_To").attr("disabled", "disabled");
		$("#idFoodCode_To").addClass("txtDisabled");
		$("#idFoodCode_To").val('');
        $("#idFoodCode_Multi").val('');
		$("#idFoodCode_From").show();
		$("#idFoodCode_Multi").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_FOODRANGE_FANGE %>": 
		$("#idFoodCode_To").removeAttr("disabled");
		$("#idFoodCode_To").removeClass("txtDisabled");
		$("#idFoodCode_To").val('');
        $("#idFoodCode_Multi").val('');
		$("#idFoodCode_From").show();
		$("#idFoodCode_Multi").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_FOODRANGE_MULTI %>": 
		$("#idFoodCode_To").attr("disabled", "disabled");
		$("#idFoodCode_To").addClass("txtDisabled");
		$("#idFoodCode_From").val('');
		$("#idFoodCode_To").val('');
		$("#idFoodCode_From").hide();
		$("#idFoodCode_Multi").show();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asPageChange
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asPageChange(xPage){
    $("#hidRcdNum").val((xPage-2) * $('#selKensu').val());
    $("#hidPageHoukou").val(1);
    $("#hidMaxCount").val($('#selKensu').val());
    asMeisaiSearch(false);
}
<%
'************************************************************************
'*	JS関数名    : asKensuChange
'*	機能概要    : 件数切替時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asKensuChange(){
    $("#hidPageHoukou").val(0);
    $("#hidMaxCount").val($('#selKensu').val());
    asMeisaiSearch(false);
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		// 画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を開く'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		// 画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を閉じる'
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : xWkFlg     ワーク作成フラグ
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
%>
function asMeisaiSearch(xWkFlg) {
    var xFood_From
    
    // 食材コード取得
    if($("input[name=rdoFoodRange]:checked").val() == <%= P_CON_FOODRANGE_MULTI %>){
		//--複数選択時
		xFood_From = $("#idFoodCode_Multi").val();
		xFood_From = xFood_From.replace(/\r\n/g, ",");
		xFood_From = xFood_From.replace(/\r/g, ",");
		xFood_From = xFood_From.replace(/\n/g, ",");
		xFood_From = xFood_From.replace(",,", ",");
	}else{
		//--複数選択以外
		xFood_From = $("#idFoodCode_From").val()
	}
    
	// 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	var xDataMap = {
		  strLogName      : "<% = apstrLogName %>"
		, strDateTime     : $("#hidDateTime").val()
		, intMaxCount     : $("#hidMaxCount").val()
		, blnKigyou       : $("#chkKensaku_<%=P_CON_MEISAI_KENSAKU_KIGYOU %>").attr("checked")
		, blnUsed         : $("#chkKensaku_<%=P_CON_MEISAI_KENSAKU_USED %>").attr("checked")
		, blnUnused       : $("#chkKensaku_<%=P_CON_MEISAI_KENSAKU_UNUSED %>").attr("checked")
		, blnAllused      : $("#chkKensaku_<%=P_CON_MEISAI_KENSAKU_ALLUNUSED %>").attr("checked")
		, blnUnmatch      : $("#chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_UNMATCH %>").attr("checked")
		, blnZero         : $("#chkKensaku_<%=P_CON_MEISAI_KENSAKU_TANKA_ZERO %>").attr("checked")		
		, lngShiiresaki   : $("#idShiiresakiSelector").val()
		, lngDaibunrui    : $("#idDaibunruiSelector").val()
		, lngChubunnrui   : $("#idChuBunruiSelector").val()
		, strShiiresaki   : afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector option:selected").text())
		, strDaibunrui    : afAjaxSearch_EscapeSJIS($("#idDaibunruiSelector option:selected").text())
		, strChubunnrui   : afAjaxSearch_EscapeSJIS($("#idChuBunruiSelector option:selected").text())
		, strFoodCd_From  : xFood_From
		, strFoodCd_To    : $("#idFoodCode_To").val()
		, intFoodCd_Range : $("input[name=rdoFoodRange]:checked").val()
		, strFoodName     : afAjaxSearch_EscapeSJIS($("#idFoodName").val())
		, intPageHoukou   : $("#hidPageHoukou").val()
		, lngRcdNum       : $("#hidRcdNum").val()
		, intMode         : $("#hidPlayMode").val()
		, strWkFlg        : xWkFlg
	}
	asDebugShowMap(xDataMap)
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmf480/meisai_ajax_search.asp"
        ,data       : xDataMap
	    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
	});
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    
    $("#hidShowMeisai").val(0);
    switch (responseText) {
		case 'err':	// エラー
            afShowMessage("<%= MSG_ERR057%>");
            break;
        case 'timeout': // エラー（リトライ可能）
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			// 検索実行時（明細表示）
		    if($("#hidPlayMode").val() == 0){
		        afShowMessage("<%= MSG_INF007%>");
			}
			else{
    		//ダウンロード
	    		afShowMessage("ダウンロードデータはありませんでした。");
		    }
			break;
		default:	// 検索正常終了
		    // 検索実行時（明細表示）
		    if($("#hidPlayMode").val() == 0){
		        // 明細表示中
		        $("#hidShowMeisai").val(1);
    		    
			    // 明細Divを表示化
			    $("#divMeisai").show();
    			
			    // 画面サイズ調整
		        asScrollTables();
			    break;
			}
			else{
    		//ダウンロード
	    		frmShokuzaiDownload.submit();
		    	break;
		    }
		}
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
		// ajaxエラー
    afShowMessage("<%= MSG_ERR057%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


<%
'************************************************************************
'*	JS関数名    : asScrollTables
'*	機能概要    : 明細表示時、スクロール部リサイズ
'*	引数        : xWkFlg     ワーク作成フラグ
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
function asScrollTables() {
  var xWidth = $(window).width();
  if(xWidth-$("#divMeisai_Header").offset().left-30 <= 0 ){
        $("#divMeisai_Header").width(30);
  }else{
        $("#divMeisai_Header").width(xWidth-$("#divMeisai_Header").offset().left-5);
  }
}

<%
'************************************************************************
'*	JS関数名    : window.onresize
'*	機能概要    : 画面サイズ変更時、スクロール部調整
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
%>
window.onresize=function(){

    if($("#hidShowMeisai").val() == 1){
        var xWidth = $(window).width();
        $("#divMeisai_Header").width(xWidth-$("#divMeisai_Header").offset().left-5);
    }
};

// -->
</script>
<%
End Sub
%>
