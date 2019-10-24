<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'*              : Rev 15.6.10  No.15_010 先付締設定対応 by 安田
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    If apstrWkComType = CON_SIIRE Then
    '仕入先ログイン
	    '企業セレクトを使用
	    Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
	    '店舗セレクトボックスを利用
	    Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)

	    '企業検索レイヤーを利用
	    Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
	    '店舗検索レイヤーを利用
	    Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
    Else
    '仕入先ログイン以外
	    If apintFcMode = G_CON_FC_MODE_SEE or apintFcMode = G_CON_FC_MODE_SER Then
	        '企業セレクトボックスを利用
	        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	    End If
        If apstrWkComType <> CON_TENPO Then
	        '店舗セレクトボックスを利用
	        Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
        End If
	    '仕入先セレクトボックスを利用
	    Call csIncludeCalendarShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)

	    '店舗検索レイヤーを利用
	    Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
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
				
			    // 入力検索条件をチェック
			    if (asCheckInput() == false) {break;};
			    
	            // PDF出力設定(Cookie値より取得)
	            frmKensaku.hidPage.value = csGetCookie('hidPage');
	            frmKensaku.hidDate.value = csGetCookie('hidDate');
	            frmKensaku.hidTime.value = csGetCookie('hidTime');	

				// 検索実行
				asMeisaiSearch(0, 1, 1);
				break;

			case "imgPreview":	// 『プレビュー』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
			    // 入力検索条件をチェック
			    if (asCheckInput() == false) {break;};
                
	            // PDF出力設定(Cookie値より取得)
	            frmKensaku.hidPage.value = csGetCookie('hidPage');
	            frmKensaku.hidDate.value = csGetCookie('hidDate');
	            frmKensaku.hidTime.value = csGetCookie('hidTime');	

				// 検索実行
				asMeisaiSearch(1, 1, 0);
				break;

			case "imgBackUrl":  //『戻る』（コマンド）
				
				frmBackUrl.submit();
				break;

			case "imgReset":	// 『入力リセット』

				if (confirm(MSG_COMF016)) {
    				asReset(true);
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgPreview]").css("display", "block");
	$("img[name=imgPdfBase]").css("display", "block");
    <%If apstrBackUrl <> "" Then %>
        $("img[name=imgBackUrl]").css("display", "block");
    <%End If %>
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// divJyoken内要素の表示制御
	asReset(false);
	
    //「通常とは異なる締め処理」リンク押下
	$("#linkShimeSetsumei").live("click", function(){
	    window.open("../tmrc00/pdf/通常とは異なる締め処理説明.pdf"
                   ,""
                   ,"width=1000,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	})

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
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
	    //入力リセット押下時
		frmKensaku.reset();
	    <%' 企業セレクト連動 %>
	    $("#idKigyoSelector").change();
	    <%' 店舗セレクト連動 %>
	    $("#idTenpoSelector").change();
	}
	
	afGetYoubiFrom();
	
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiFrom
'*	機能概要    : 対象期間の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubiFrom() {
    cfSetWeekdayName_ById("idSelYearFrom", "idSelMonthFrom", "idSelDayFrom","idYoubiFrom")
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
%>
function asCheckInput(){

	//全角文字から半角文字へ変換
	cfConvertToHankaku_ById("idSelYearFrom");
	
	//数値チェック
	if (!cfValidateIsNumeric_ById("idSelYearFrom")){ return false; }
	
	//最小年・最大年のチェック
	if (!cfValidateYearRange_ById("idSelYearFrom")){ return false; }
	
	//日付の妥当性チェック
	if (!cfValidateIsDate_ById("idSelYearFrom","idSelMonthFrom","idSelDayFrom")) {return false;}

    <%If apstrWkComType = CON_SIIRE Then %>
	    <%'店舗名：必須チェック%>
	    xValues = $("#idTenpoSelector").val() || [];
	    if (xValues.length == 0) {
		    <%'店舗名を選択してください%>
		    alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
		    $("#idTenpoSelector").focus();
		    return false;
	    }
    <%End If %>
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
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
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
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
'*	引数        : vPdfFlg       ：0→検索実行　1→プレビュー
'*	            : vWkCreateFlg  ：0→WK作成しない　1→WK作成する
'*	            : vAddJyokenFlg ：検索条件に店舗(仕入先)CD　0→含めない　1→含める
'*	備考        : 無し
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
%>
function asMeisaiSearch(vPdfFlg, vWkCreateFlg, vAddJyokenFlg) {

    var SelectedTenpoCode
    var SelectedTenpoName
    var SelectedShiiresakiCD
    var xIdx
    var xjTenpoCd
    var xjWkCreateDate
    var xLoad
    
    var xSelTenpoCD
    var xSelTenpoNm
    var xSelShiireCD
    var xSelShiireNm
    var xSelKigyoCD
    var xSelKigyoNm
    var xSelHyoujiTani
    
	//-- 対象期間
	var xTaishoDate = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	
    SelectedShiiresakiCD = -99999;

    <%If apstrWkComType = CON_SIIRE Then %>
        //仕入先ログインの場合
        if ($('#idTenpoSelector option[value="0"]').attr('selected') == true){
            //選択無しが含まれている場合
            //セレクトボックス内の全店舗CD取得(閉店店舗済みの店舗CD一覧となっているため)
            for (var xIdx = 1; xIdx < $("#idTenpoSelector option" ).length; xIdx++) {
                if (xIdx == 1){
                    SelectedTenpoCode = $("#idTenpoSelector option:eq(" + xIdx + ")").val();
                }else{
                    SelectedTenpoCode = SelectedTenpoCode + "," + $("#idTenpoSelector option:eq(" + xIdx + ")").val();
                }
            }

            //店舗名称取得
            SelectedTenpoName = "選択無し";
        }else{
            //選択無しが含まれていない場合
            //店舗CD取得
            SelectedTenpoCode = $("#idTenpoSelector" ).val().join(",")
            //店舗名称取得
            SelectedTenpoName = $("#idTenpoSelector option:selected" ).map(function() {
                return $(this).text();
            }).get().join(",");
        }
    <%Else %>
        //仕入先ログイン以外の場合(M_取引設定を参照するため仕入先CDを取得)
        if($("#idShiiresakiSelector").val() == 0){
            //選択無しの場合、リスト内の全仕入先CD取得
            for (var xIdx = 1; xIdx < $("#idShiiresakiSelector option" ).length; xIdx++) {
                if($("#idShiiresakiSelector option:eq(" + xIdx + ")").val().length < 9){
                    //配送部門は除く
                    if (xIdx == 1){
                        SelectedShiiresakiCD = $("#idShiiresakiSelector option:eq(" + xIdx + ")").val();
                    }else{
                        SelectedShiiresakiCD = SelectedShiiresakiCD + "," + $("#idShiiresakiSelector option:eq(" + xIdx + ")").val();
                    }
                }
            }
        }else{
            //選択無し以外の場合、選択仕入先CD取得(配送部門は除く)
            if($("#idShiiresakiSelector").val().length < 9){
                SelectedShiiresakiCD = $("#idShiiresakiSelector").val();
            }
        }

    <%End If %>

    //引継ぎ値の設定
    if(vWkCreateFlg == 1){
        //WKを作成する場合(検索・プレビュー)は引継ぎなし
	    xjTenpoCD = "";
	    xjShiireCD = "";
	    xjWkCreateDate = "";

	    xSelTenpoCD = "";
	    xSelTenpoNm = "";
	    xSelShiireCD = "";
	    xSelShiireNm = "";
	    xSelKigyoCD = "";
	    xSelKigyoNm = "";
	    xSelHyoujiTani = "";
    }else{
        //WKを作成しない場合(データ出力等)は引継ぎ値設定
	    xjTenpoCD = $("#hidselMeisaiTenpo" ).val();
	    xjShiireCD = $("#hidselMeisaiShiire" ).val();
	    xjWkCreateDate = $("#hidWkCreateDate" ).val();

	    xSelTenpoCD = $("#hidselTenpo").val();
	    xSelTenpoNm = $("#hidselTenpoNm").val();
	    xSelShiireCD = $("#hidselShiire").val();
	    xSelShiireNm = $("#hidselShiireNm").val();
	    xSelKigyoCD = $("#hidselKigyo").val();
	    xSelKigyoNm = $("#hidselKigyoNm").val();
	    xSelHyoujiTani = $("#hidselHyoujiTani").val();
    }

	$("#divMeisaiForPDF").html('');

	xLoad = "#divMeisai";
	
	// PDF出力 かつ Wk未作成時は明細をクリアしない
    if(vPdfFlg == 1 && vWkCreateFlg == 0){
    	xLoad = "#divMeisaiForPDF";
    }else{
	    // 明細Divをクリア
	    $("#divMeisai").html("");
	    $("#divMeisai").hide();
    }

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strSysDate            : "<% = apstrSysDateTime %>"
        , strKitenDay		    : $("#idSelect_Common_KitenDay").val()
        , intPdfflg             : vPdfFlg
        , intPattern            : $("input[name=rdoKensaku]:checked").val()
        , strStartDate          : xTaishoDate
        , intFcMode             : "<% = apintFcMode %>"
        , intAddJyokenFlg      : vAddJyokenFlg
        , intWkCreateFlg        : vWkCreateFlg
	    , strWkCreateDate       : xjWkCreateDate
        
    <%If apstrWkComType = CON_SIIRE Then %>
        //仕入先
        , lngKigyoCD            : $("#idKigyoSelector").val()
		, intTenpo              : SelectedTenpoCode
		, strTenpoNm            : afAjaxSearch_EscapeSJIS(SelectedTenpoName)
        , intHyojiTani          : "<% = P_CON_KENSAKU_SHIIRESAKI_TANI %>"
	    , lngSelKigyoCD         : xSelKigyoCD
	    , intSelHyoujiTani      : xSelHyoujiTani
    <%ElseIf apstrWkComType = CON_TENPO Then %>
        //店舗
        , lngShiireCD           : $("#idShiiresakiSelector").val()
		, strShiireNm           : afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector option:selected" ).text())
        , intHyojiTani          : "<% = P_CON_KENSAKU_TENPO_TANI %>"
	    , intSelHyoujiTani      : xSelHyoujiTani
    <%Else %>
	    <%Select Case apintFcMode %>
	    <%Case G_CON_FC_MODE_NORMAL, G_CON_FC_MODE_SVR %>
            //企業、SVR
		    , intTenpo              : $("#idTenpoSelector" ).val()
    		, strTenpoNm            : afAjaxSearch_EscapeSJIS($("#idTenpoSelector option:selected" ).text())
            , lngShiireCD           : $("#idShiiresakiSelector").val()
    		, strShiireNm           : afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector option:selected" ).text())
            , intHyojiTani          : $("input[name=rdoHyojiTani]:checked").val()
	    <%Case G_CON_FC_MODE_SEE, G_CON_FC_MODE_SER %>
            //FCジー・FCザー
            , lngKigyoCD            : $("#idKigyoSelector").val()
    		, strKigyoNm            : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected" ).text())
		    , intTenpo              : $("#idTenpoSelector" ).val()
    		, strTenpoNm            : afAjaxSearch_EscapeSJIS($("#idTenpoSelector option:selected" ).text())
            , lngShiireCD           : $("#idShiiresakiSelector").val()
    		, strShiireNm           : afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector option:selected" ).text())
            , intHyojiTani          : $("input[name=rdoHyojiTani]:checked").val()
	    <%End Select %>
	    , strSearchTenpoCD      : xjTenpoCD
	    , strSearchShiireCD     : xjShiireCD
	    , strWkCreateDate       : xjWkCreateDate
	    , strSelTenpoCD         : xSelTenpoCD
	    , strSelTenpoNm         : afAjaxSearch_EscapeSJIS(xSelTenpoNm)
	    , lngSelShiireCD        : xSelShiireCD
	    , strSelShiireNm        : afAjaxSearch_EscapeSJIS(xSelShiireNm)
	    , lngSelKigyoCD         : xSelKigyoCD
	    , strSelKigyoNm         : afAjaxSearch_EscapeSJIS(xSelKigyoNm)
	    , intSelHyoujiTani      : xSelHyoujiTani
    <%End If %>
        , lngDispPage			: 1
        , strListShiireCD       : SelectedShiiresakiCD
	}
	
	asMeisaiDisplay(xDataMap, xLoad);

}

<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.11.21  新規作成 by 内田
'************************************************************************
%>
function asMeisaiDisplay(vDataMap, vLoad) {
	
	asDebugShowMap(vDataMap);
	$(vLoad).load
		(  "../tmrc00/meisai_ajax_search.asp"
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
		case 'time_out':	// タイムアウト(念のためVBSでもタイムアウト監視)
			afShowMessage("データ量が多すぎます。条件を絞り込んで再度実行してください。");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			break;
		}
	} else if (status == "timeout") {
	    // ajaxタイムアウトエラー
		afShowMessage("データ量が多すぎます。条件を絞り込んで再度実行してください。");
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

// ==========================================
// 機能概要: PDF(選択先)出力ボタン押下
// ==========================================
function asjOutPDFOnClick(jTani){
	var jSelIdx;
	var jValue;

	jSelIdx = frmMeisai.hidSelPos.value; 

	// 現在選択値を隠し項目にセット
	if(jTani == <%=P_CON_KENSAKU_TENPO_TANI %>){
	    jValue = $("#idSelTenpo option:eq(" + jSelIdx + ")").val();
	    $("#hidselMeisaiTenpo").val(jValue);
	}else{
	    jValue = $("#idSelShiire option:eq(" + jSelIdx + ")").val();
	    $("#hidselMeisaiShiire").val(jValue);
	}

	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含む)
	asMeisaiSearch(1, 0, 1);

}

// ==========================================
// 機能概要: PDF(全データ)出力ボタン押下
// ==========================================
function asjOutPDFAllOnClick(){
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含まない)
	asMeisaiSearch(1, 0, 0);
}


// ==========================================
// 機能概要: 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiTenpoChange(jValue){


	// 選択店舗をhidden項目に格納し、検索条件とする
	$("#hidselMeisaiTenpo").val(jValue);

	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asMeisaiSearch(0, 0, 1);
}

// ==========================================
// 機能概要: 仕入先ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiShiireChange(jValue){


	// 選択店舗をhidden項目に格納し、検索条件とする
	$("#hidselMeisaiShiire").val(jValue);

	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asMeisaiSearch(0, 0, 1);
}

// ==========================================
// 機能概要: 次へ/前へ押下(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjBtnMovePage(jHoukou, jTani){
	// jHoukou:0 前へ
	// jHoukou:1 次へ


	var jSelIdx;
	var jValue;
	
	jSelIdx = $("#hidSelPos").val(); 
	if(jHoukou == 0) {
		jSelIdx = parseInt(jSelIdx) - 1;
	} else {
		jSelIdx = parseInt(jSelIdx) + 1;
	}

	// 現在選択値の次(前)の値を隠し項目にセット
	if(jTani == <%=P_CON_KENSAKU_TENPO_TANI %>){
	    jValue = $("#idSelTenpo option:eq(" + jSelIdx + ")").val();
	    $("#hidselMeisaiTenpo").val(jValue);
	}else{
	    jValue = $("#idSelShiire option:eq(" + jSelIdx + ")").val();
	    $("#hidselMeisaiShiire").val(jValue);
	}
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asMeisaiSearch(0, 0, 1);
	
}

// -->
</script>
<%
End Sub
%>
