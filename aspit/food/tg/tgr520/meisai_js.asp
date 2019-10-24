<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************	
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------	
    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", agblnDebugMode)                      '店舗セレクト
    Call csIncludeHacchuBunrui_tg_SelectHeader_Param("idHacchuTenpoSelector", agblnDebugMode)    '発注分類セレクト（店舗）            
%>

<script type="text/javascript">
<!--

    <%'ParameterObj'%>
	var apMeisaiParameter;
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){	

    apMeisaiParameter = cfCreateParameterObj();

	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
		    case "imgCmdPreview":   // 『プレビュー』（コマンド）		        
		        //※直接印刷の場合
	            // 入力検索条件をチェック
		        if (asCheckInput(0) == false) {break;};			           				
		        // クッキー値保存
		        asGetCookie();
	            asSetValue(0);      // 帳票出力処理用のhidden項目作成
	            asBatchKickAndPreviewAjax(0);	// バッチ起動+帳票出力処理
		        break;
		    case "imgPreview":
		        //※検索実行後場合
		        // 出力有りをチェック
		        if (afCheckOutPut() == false) {break;};        		        	            
	            asSetValue(1);          // 帳票出力処理用のhidden項目作成	          
	            asBatchKickAndPreviewAjax(1);	// バッチ起動+帳票出力処理
		        break;
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asGetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput(0) == false) {break;};								
				
				// 検索実行				
				asMeisaiSearch();
				
				//検索後ﾌﾗｸﾞ=1
				$("#hidSearchFlg").val("1");
				break;
			case "imgReset":    //リセット
		        if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}							
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
	
	asInitialize(false);
	
	// コマンド部の横幅調整	
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asCheckOutPut
'*	機能概要    : 出力有の必須チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function afCheckOutPut() {
    var xIdx

    //画面表示外にOB表出力有無=1のデータがあればチェックOK
    if($("#hidOutPutExistsFlg").val() == "1"){
        return true;
    }

    //明細の数分ループしてチェック
    for(xIdx = 0; xIdx <= $(".chkOutPut").length; xIdx++){
        if( $("#chkOutPut_" + xIdx).attr("checked") == true){
            return true;
            break;
        }
    }
    
    //アラートメッセージ
    alert("出力対象が選択されていません。");
    return false;
}

<%
'************************************************************************
'*	JS関数名    : asBatchKickAndPreviewAjax
'*	機能概要    : バッチキック＋ﾌﾟﾚﾋﾞｭｰ処理
'*	引数        : vMode 0:明細更新無し　1:明細更新有り
'*	備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asBatchKickAndPreviewAjax(vMode , vShoriId){
    // 明細Divをクリア
    $("#divChouhyou").hide();
    // コマンドボタンプレビュー時はデータ表示の矛盾を防ぐため検索明細をクリアしておく
    if(vMode == 0){
        $("#divMeisai").empty();
    }
    // ajaxWait画像を表示	
    afAjaxWaitShow();

    var xRecursiveCallMilliSeconds = 5000;
    
    vShoriId = vShoriId ? vShoriId : 0;  <%' 処理IDは初回時(=undefined)の場合は0にする '%>
	var xDataMap = {
	     strLogName        : "<%= agstrLogName %>"             // ログ名
       , strShoriId        : vShoriId
	   , strKitenDay       : $("#hidV_strKitenDay").val()      // 基点日
	   , lngTenpoCode      : $("#hidV_intTenpoCd").val()       // 店舗CD	
	}	

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asBatchKickAndPreviewAjax"
        ,url        : "../tgr520/preview_ajax_kick_batch_and_wait.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                asPreviewAjax(vMode);
                break;
            case <% cwStr(P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT) %>:
                <%' 処理中の場合は5秒後にもう1度再帰呼び出しを行う '%>
                setTimeout(function(){
                    asBatchKickAndPreviewAjax(vMode , json.strShoriId);
                }, xRecursiveCallMilliSeconds);
                break;
            default:
                <%' エラー '%>
                afShowMessage(json.strResultMessage);
                asSetKensakuDisplay(0);
                afAjaxWaitHide();
                break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR001 %>");
            <%If agblnDebugMode Then%>
            // エラー内容をHTML表示		
            $("#divChouhyou").html(text);
            $("#divChouhyou").show();
            <%End If%>
            asSetKensakuDisplay(0);
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });

}


<%
'************************************************************************
'*	JS関数名    : asPreviewAjax
'*	機能概要    : ﾌﾟﾚﾋﾞｭｰ処理
'*	引数        : vMode 0:明細更新無し　1:明細更新有り
'*	備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asPreviewAjax(vMode) {
	// 明細Divをクリア
	$("#divChouhyou").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});	

	var xDataMap = {
		  strLogName        : "<%= agstrLogName %>"             // ログ名
		, intFcMode         : "<% = apintFcMode %>"             // FCモード		
		, intTenpo          : $("#hidV_intTenpoCd").val()       // 店舗CD	
		, strHacchuCd       : $("#hidV_strHacchuCd").val()      // 発注分類ｺｰﾄﾞ（カンマ区切り）
		, intPreviewMode    : $("#hidV_intPreviewMode").val()   // 出力ｺｰﾄﾞ
		, strKizyunDay      : $("#hidV_strKizyunDay").val()     // 基準日
		, strGyomuOr        : $("#hidV_GyomuOr").val()          // 使用業務区分(発注・在庫)
		, strGyomuHacchu    : $("#hidV_GyomuHacchu").val()      // 使用業務区分(発注でのみ使用)
		, strGyomuZaiko     : $("#hidV_GyomuZaiko").val()       // 使用業務区分(在庫でのみ使用)	
		, strKeppinOrFriwake : $("#hidV_KeppinOrFriwake").val() // 対象食材(欠品・振分商品のみ)
	    , intMeisaiCount    : $("#lngMeisaiDisplayCount").val() // 表示明細件数
	    , intMode           : vMode                             // プレビュー前の更新処理=1  通常=0
		, strKitenDay       : $("#hidV_strKitenDay").val()      // 基点日
		, intKessanDay      : $("#hidV_intKessanDay").val()     // 決算日
		, intGatsudoFlg     : $("#hidV_intGatsudoFlg").val()    // 月度フラグ
        , strZaikoShimeGetsuStartDay   : $("#hidV_ZaikoShimeGetsuStartDay").val()   // 在庫締年月度開始日
        , strZaikoKikanYokugetsuEndDay : $("#hidV_ZaikoKikanYokugetsuEndDay").val() // 在庫期間翌月終了日
	}	
	
    <%' 帳票出力設定をパラメータへ追加(Cookieより取得) %>
    xDataMap.hidPage = csLoadCookie("hidPage", "");
    xDataMap.hidDate = csLoadCookie("hidDate", "");
    xDataMap.hidTime = csLoadCookie("hidTime", "");
    
    //明細情報取得
	if(vMode == 1){
	    $.extend(xDataMap, apMeisaiParameter.getDataMap());
	}

	asDebugShowMap(xDataMap)
	$("#divChouhyou").load
		(  "../tgr520/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreviewAjax_CallBack(text, status);}
		);
}
function asPreviewAjax_CallBack(text, status) {    
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
		    afShowMessage("<%= MSG_ERR057%>");
		    break;
		case 'err_retry_possible':	// エラー(リトライ可能)
		    afShowMessage("<%= MSG_ERR001%>");
		    break;
		case 'err_report':	// エラー(帳票出力時)
			afShowMessage("<%= MSG_ERR055 %>");
			break;						
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001 %>");
		<%If agblnDebugMode Then%>
		// エラー内容をHTML表示		
		$("#divChouhyou").html(text);
		$("#divChouhyou").show();
		<%End If%>
	}
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asSetValue
'*	機能概要    : ﾌﾟﾚﾋﾞｭｰ条件をセット
'*	引数        : vMode 0…直接ﾌﾟﾚﾋﾞｭｰ　1…検索後ﾌﾟﾚﾋﾞｭｰ
'*	備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asSetValue(vMode){
var xstrHacchuCd = ""

    if(vMode == 0){
        //●発注分類名称
        if($("#idHacchuTenpoSelector option:selected").val() != 0){
            $("#idHacchuTenpoSelector option:selected").each(function() {
                if (xstrHacchuCd == ""){
                    xstrHacchuCd = ("0000" + $(this).val()).slice(-5);
                }else{
                    xstrHacchuCd = xstrHacchuCd + "," + ("0000" + $(this).val()).slice(-5);
                }
            });
        }else{
            xstrHacchuCd = "0"
        }
        $("[name=hidV_lngKigyoCd]").val($("#idKigyoSelector").val());
        $("[name=hidV_intUnit]").val($("input[name=rdoUnit]:checked").val());
        $("[name=hidV_intGyotaiCd]").val($("#idGyotaiSelector").val());
        $("[name=hidV_intTenpoCd]").val($("#idTenpoSelector").val());
        $("[name=hidV_strHacchuCd]").val(xstrHacchuCd);
        $("[name=hidV_intTitleCd]").val(0);
        $("[name=hidV_intFormat]").val($("input[name=rdoFormat]:checked").val());
        $("[name=hidV_intPreviewMode]").val($("input[name=rdoOutput]:checked").val());        
        $("[name=hidV_intFoodInfo]").val($("input[name=rdoShokuzai]:checked").val());
        $("[name=hidV_strKizyunDay]").val(($("#idRecordYear").val() +"/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val()));
        $("[name=hidV_GyomuOr]").val($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"));
        $("[name=hidV_GyomuHacchu]").val($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"));
        $("[name=hidV_GyomuZaiko]").val($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"));
        $("[name=hidV_KeppinOrFriwake]").val($("#chkKeppinOrFriwake").attr("checked"));
    }else{
        $("[name=hidV_lngKigyoCd]").val($("#hidlngKigyo").val());
        $("[name=hidV_intUnit]").val($("#hidUnit").val());
        $("[name=hidV_intGyotaiCd]").val($("#hidGyotai").val());
        $("[name=hidV_intTenpoCd]").val($("#hidTenpo").val());
        $("[name=hidV_strHacchuCd]").val($("#hidHacchuCode").val());    
        $("[name=hidV_intTitleCd]").val($("#hidintTitleCode").val());
        $("[name=hidV_intFormat]").val($("#hidintFormat").val());
        $("[name=hidV_intPreviewMode]").val($("#hidintOutPutOrder").val());        
        $("[name=hidV_intFoodInfo]").val($("#hidintShokuzaiInfo").val());
        $("[name=hidV_strKizyunDay]").val($("#hidstrKizyunbi").val());
        $("[name=hidV_GyomuOr]").val($("#hidstrGyomu_Or").val());
        $("[name=hidV_GyomuHacchu]").val($("#hidstrGyomu_Hacchu").val());
        $("[name=hidV_GyomuZaiko]").val($("#hidstrGyomu_Zaiko").val());
        $("[name=hidV_KeppinOrFriwake]").val($("#hidstrKeppinOrFriwake").val());
    }
    // PDF出力設定(Cookie値より取得)
    frmPreview.hidPage.value = csGetCookie('hidPage');
    frmPreview.hidDate.value = csGetCookie('hidDate');
    frmPreview.hidTime.value = csGetCookie('hidTime');
}


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg){
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmJyoken.reset();
        
        // 発注分類を初期値にする
        $("#idHacchuTenpoSelector").val(0);
    }

    // 表示初期化
    afGetYoubi();

    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
	    $("img[name=imgCmdSearch]").css("display", "block");		
        $("img[name=imgPdfBase]").css("display", "block");
        $("img[name=imgCmdPreview]").css("display", "block");
    }
}

<%
'************************************************************************
'*	関数名      : asGetCookie
'*	機能概要	: クッキー生成
'*	引数		: なし
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asGetCookie() {
    csSetCookie("C_intDisplayCount", $("#intDisplayCount").val());              //表示件数[sel]
    csSetCookie("C_intOutput", $("input[name=rdoOutput]:checked").val());       //出力順[rdo]
    csSetCookie("C_strGyomu_Or", $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"));          //使用業務区分（発注・在庫）[chk]	
    csSetCookie("C_strGyomu_Hacchu", $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"));  //使用業務区分（在庫のみ）[chk]
    csSetCookie("C_strGyomu_Zaiko", $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"));    //使用業務区分（発注のみ）[chk]
}

<%
'************************************************************************
'*	関数名      : afGetYoubi
'*	機能概要    : 曜日名表示(基準日)
'*	引数		: なし
'*	備考		:
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function afGetYoubi() {    
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
}

<%
'************************************************************************
'*	関数名      : afGetYoubi2
'*	機能概要    : 曜日名表示(基準日)
'*	引数		: なし
'*	備考		:
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function afGetYoubi2() {    
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 0:警告有り　1:警告なし
'*	備考        : true:チェックOK、false:チェックNG
'*  備考        : 業態名と発注分類名、もしくは店舗名と発注分類名が
'*              : 未入力の場合警告ダイアログ表示
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asCheckInput(vMode){  
    
	// 基準日・妥当性チェック
    if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) { return false; }

    //基準日チェック（未来(在庫期間翌月終了日)判定）
    var KizyunDate = $("#idRecordYear").val() + "/" + $("#idRecordMonth").val() + "/" + $("#idRecordDay").val() 
    if( KizyunDate > $("#strYokugetsuEndDay").val()){
        alert("<% cwStr(cfFormatDateNengappi(apstrYokugetsuEndDay)) %>以前の日付が指定可能です。");
        $("#idRecordYear").focus();
        return false;
    }

    //基準日チェック（過去日(昨日)判定）
    if( KizyunDate < "<% cwStr(cfFormatDateYMD(DateAdd("d",-1,cfSetDatetime))) %>"){
        alert("昨日以降の日付が指定可能です。");
        $("#idRecordYear").focus();
        return false;
    }
    
    //必須チェック
    if (($("#idHacchuTenpoSelector").val() == null)) {
        alert(cfReplaceMessage(MSG_ERR001, '発注分類'));
        $("#idHacchuTenpoSelector").focus();
        return false
    }

    //使用業務区分の未選択チェック
	if( ($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == false) &&
        ($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == false) &&
	    ($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == false)){
	        alert("使用業務区分を選択してください。");
	        $("#chkGyomu_<%=P_CON_GYOMU_OR %>").focus();
	        return false;
    }
	return true
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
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
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '検索条件を開く'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '検索条件を閉じる'
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asMeisaiSearch() {
    var xTenpo
	var xstrOutPutOrder         //出力順
	var xstrKizyunbi            //基準日
	var xstrKizyunbi2
	var xstrTenpoName           //店舗名
	var xstrHacchuName = ""     //発注分類名称
	var xstrGyomuKubun = ""     //使用業務区分
	var xstrHacchuCd = "0"       //発注分類コード
	var xCount	
	// 明細Divをクリア
	//$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
    xTenpo  = $("#idTenpoSelector").val();
	//表示件数
	$("#hidMaxCount").val($("#intDisplayCount option:selected").val());
	
	//----------------------------------------------------------
	// 検索条件表示用の文字列を作成
	//----------------------------------------------------------
    //●出力順
	xstrOutPutOrder = $("input[name=rdoOutput]:checked").parent().text().trim();
	//●店舗名
	xstrTenpoName = $("#idTenpoSelector option:selected").text();

	//●発注分類名称
    if($("#idHacchuTenpoSelector option:selected").val() != 0){
        xCount=0;
        $("#idHacchuTenpoSelector option:selected").each(function() {
            xCount += 1;
            if (xstrHacchuName == ""){
                xstrHacchuName = $(this).text();
                xstrHacchuCd = ("0000" + $(this).val()).slice(-5);
            }else{
                xstrHacchuCd = xstrHacchuCd + "," + ("0000" + $(this).val()).slice(-5);
            }
        });
        xCount -= 1;
        if(xCount != 0){
            xstrHacchuName = xstrHacchuName + "、他" + xCount + "発注分類";                
        }
    }else{
        xstrHacchuName = "全ての発注分類"
    }
    //●基準日
    xstrKizyunbi = ($("#idRecordYear").val() +"/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val())
	
    //●使用業務区分
    if($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == true){
	    xstrGyomuKubun = "在庫・発注で使用、"
	}
    if($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == true){
	    xstrGyomuKubun = xstrGyomuKubun + "発注でのみ使用、"
	}
	if($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == true){
	    xstrGyomuKubun = xstrGyomuKubun + "在庫でのみ使用、"
	}
	if(xstrGyomuKubun != "" ){
    	xstrGyomuKubun = xstrGyomuKubun.slice(0,-1);
	}
	if($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == true &&
	    $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == true &&
	    $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == true){
	    xstrGyomuKubun = "全て"
	}
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<%= agstrLogName %>"                         // ログ名
		, intFcMode         : "<%= apintFcMode %>"                          // FCモード	
		, intTenpo          : xTenpo                                        // 選択店舗CD
		, strKitenDay       : $("#idSelect_Common_KitenDay").val()          // 基点日
		, lngDisplayCount   : $("#intDisplayCount").val()                   // 表示件数
	    , strOutPutOrder    : afAjaxSearch_EscapeSJIS(xstrOutPutOrder)      // 出力順   
	    , strTenpoName      : afAjaxSearch_EscapeSJIS(xstrTenpoName)        // 店舗名
	    , strHacchuName     : afAjaxSearch_EscapeSJIS(xstrHacchuName)       // 発注分類名称
	    , strGyomuKubun	    : afAjaxSearch_EscapeSJIS(xstrGyomuKubun)       // 使用業務区分	    
	    , strHacchuCd       : xstrHacchuCd                                  // 発注分類コード
	    , intOutPutOrder    : $("input[name=rdoOutput]:checked").val()      // 出力順
	    , strKizyunbi       : xstrKizyunbi                                  // 基準日
	    , strGyomu_Or       : $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked")       //発注・在庫で使用
	    , strGyomu_Hacchu   : $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked")   //発注でのみ使用
	    , strGyomu_Zaiko    : $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked")    //在庫でのみ使用
	    , strKeppinOrFriwake : $("#chkKeppinOrFriwake").attr("checked")                 //欠品・振分商品のみ
        , strTaishoShokuzai : afAjaxSearch_EscapeSJIS($("#chkKeppinOrFriwake:checked").parent().text().trim())    //欠品・振分商品のみ
	}	
	asDebugShowMap(xDataMap)
    $("#divMeisai").load

		(  "../tgr520/meisai_ajax_search.asp"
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
		    afShowMessage("<%= MSG_ERR057%>");
			break;
		case 'err_retry_possible':	// エラー(リトライ可能)
            afShowMessage("<%= MSG_ERR001%>");
            break;
		case 'data_none':	// データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		case 'preview':
			break;
		default:	// 正常終了
		    apMeisaiParameter.initialize();
		    apMeisaiParameter.addFormDefById("lngCurrentPage");
		    apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
		    apMeisaiParameter.addFormDefById("strWorkCreateDate");
		    apMeisaiParameter.addFormDefById("lngRecordCnt");
		    apMeisaiParameter.addFormDefById("hidCurrentPage");
		    apMeisaiParameter.addFormDefById("hidMaxPage");
		    apMeisaiParameter.addFormDefById("strSourceId");
		    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
		    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
		        apMeisaiParameter.addFormDefById("chkOutPut_" + xIdx);
		        if($("#hidintOutPutOrder").val() == "<% cwStr(P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY) %>"){
		            apMeisaiParameter.addFormDefById("chkKaiPage_" + xIdx);
		        }
		        apMeisaiParameter.addFormDefById("rowNumber_" + xIdx);
		    }
		    apMeisaiParameter.addFormDefById("hidFcMode");
		    apMeisaiParameter.addFormDefById("hidTenpo");
		    apMeisaiParameter.addFormDefById("hidKitenDay");
		    apMeisaiParameter.addFormDefById("hidOutPutOrder");
		    apMeisaiParameter.addFormDefById("hidstrKizyunbi");
		    apMeisaiParameter.addFormDefById("hidHacchuName");
		    apMeisaiParameter.addFormDefById("hidGyomuKubun");
		    apMeisaiParameter.addFormDefById("hidHacchuCode");
		    apMeisaiParameter.addFormDefById("hidintOutPutOrder");
		    apMeisaiParameter.addFormDefById("hidstrGyomu_Or");
		    apMeisaiParameter.addFormDefById("hidstrGyomu_Hacchu");
		    apMeisaiParameter.addFormDefById("hidstrGyomu_Zaiko");
		    apMeisaiParameter.addFormDefById("hidstrKeppinOrFriwake");
			// 明細Divを表示化			
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
	    afShowMessage("<%= MSG_ERR057%>");
		<%If agblnDebugMode Then%>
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
'*	JS関数名    : asMeisaiReSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : vObj : イベント発生元オブジェクト
'*	備考        : 再検索時処理
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function asMeisaiReSearch(vObj) { 
    var xstrSiireCode_csv = "" //仕入先CD(明細表示分)
	var xstrOutPut_csv    = "" //出力有り(明細表示分)
	var xstrNextPage_csv  = "" //改ページ有り(明細表示分)
	       
	// 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()

	if (vObj != undefined) {
	    $("#strSourceId").val(vObj.id);
	    switch (vObj.id) {
	        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidCurrentPage").val(1);
	            break;
	        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
	            break;
	        case "lngCurrentPage":              <%'指定ページへ移動'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val());
	            break;
	        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
	            break;
	        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
                $("#hidCurrentPage").val($("#hidMaxPage").val());
	            break;
	        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
                $("#hidCurrentPage").val(1);
	            break;
	    }
	}
	
	var xDataMap = apMeisaiParameter.getDataMap();
	xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
	xDataMap["lngCurrentPage"]  = xDataMap["hidCurrentPage"];
	xDataMap["intTenpo"]        = $("#hidTenpo").val();           // 選択店舗CD
	xDataMap["strKitenDay"]     = $("#hidKitenDay").val();        // 基点日
	xDataMap["strHacchuCd"]     = $("#hidHacchuCode").val();      // 発注分類コード
	xDataMap["intOutPutOrder"]  = $("#hidintOutPutOrder").val();  // 出力順
	xDataMap["strKizyunbi"]     = $("#hidstrKizyunbi").val();     // 基準日
	xDataMap["strGyomu_Or"]     = $("#hidstrGyomu_Or").val();     // 発注・在庫で使用
	xDataMap["strGyomu_Hacchu"] = $("#hidstrGyomu_Hacchu").val(); // 発注でのみ使用
	xDataMap["strGyomu_Zaiko"]  = $("#hidstrGyomu_Zaiko").val();  // 在庫でのみ使用
	xDataMap["strKeppinOrFriwake"] = $("#hidstrKeppinOrFriwake").val();  //欠品・振分商品のみ

	asDebugShowMap(xDataMap)
    // Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    $("#divMeisaiMain").load
		(  "../tgr520/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*	JS関数名    : afValidateIsDate_ById
'*	JS関数名    : afValidateIsDate
'*	JS関数名    : afValidateIsDate_jQueryObj
'*	JS関数名    : afValidateYearRange_jQueryObj
'*	機能概要    : 日付妥当性チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************
%>
function afValidateIsDate_ById(xIdYear,xIdMonth,xIdDay) {
	return afValidateIsDate_jQueryObj($("#"+xIdYear), $("#"+xIdMonth), $("#"+xIdDay));
}
function afValidateIsDate(xObjYear,xObjMonth,xObjDay) {
	return afValidateIsDate_jQueryObj($(xObjYear), $(xObjMonth), $(xObjDay));
}
function afValidateIsDate_jQueryObj($ObjYear,$ObjMonth,$ObjDay) {
	var xYear=$ObjYear.val();
	var xMonth=$ObjMonth.val();
	var xDay=$ObjDay.val();
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	
	if (xYear==''){	
		return false;
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		return false;
	}
	if (!afValidateYearRange_jQueryObj($ObjYear)) {
		return false;
	}
	return true;
}
function afValidateYearRange_jQueryObj($Obj) {
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	var xValue = $Obj.val();
	if (xValue < J_MIN_YEAR || J_MAX_YEAR < xValue) {
		return false;
	}
	return true;
}

//機能概要 数値チェック
function afValidateIsNumeric_ById(xId) {
	return afValidateIsNumeric_jQueryObj($("#"+xId))
}
function afValidateIsNumeric(xObj) {
	return afValidateIsNumeric_jQueryObj($(xObj))
}
function afValidateIsNumeric_jQueryObj($Obj) {
	var xValue=$Obj.val();
	var xFugou="";
	var xDotChk=0;
	
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && $Obj.val()!=""){
		xValue = "0";
	}
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			return false;
		}
	}
	if (xFugou=="-"){
		$Obj.val(xFugou + xValue);
	}else{
		$Obj.val(xValue);
	}
	return true;
}

//機能概要 最小年・最大年のチェック
function afValidateYearRange_ById(xId) {
	return afValidateYearRange_jQueryObj($("#"+xId));
}
function afValidateYearRange(xObj) {
	return afValidateYearRange_jQueryObj($(xObj));
}
function afValidateYearRange_jQueryObj($Obj) {
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	var xValue = $Obj.val();
	if (xValue < J_MIN_YEAR || J_MAX_YEAR < xValue) {
		return false;
	}
	return true;
}
// -->
</script>
<%
End Sub
%>
