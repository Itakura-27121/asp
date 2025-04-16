<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.04.05 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.9.19  V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------

	'営業所セレクト
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
	'企業セレクト
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector",apblnConst_DebugMode) 
	'店舗セレクト
	Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector",apblnConst_DebugMode)
	'科目セレクト
	Call csIncludeKamokuSelectHeader_Shiiresaki("idKamokuSelector",apblnConst_DebugMode)
    '配送ルートグループセレクト
	Call csIncludeHaisouRouteGroupSelectHeader_Shiiresaki("selRoutegp",apblnConst_DebugMode)
    '配送ルートセレクト
	Call csIncludeHaisouRouteSelectHeader_Shiiresaki("selRoute",apblnConst_DebugMode)
	'配送ﾊﾟﾀｰﾝセレクト
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idHaisouPatternSelector",apblnConst_DebugMode)

	'営業所検索レイヤー
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(false, apblnConst_DebugMode)
	'企業検索レイヤー
	Call csIncludeKigyoSearchHeader_Shiiresaki(false,apblnConst_DebugMode)
	'店舗検索レイヤー
	Call csIncludeTenpoSearchHeader_Shiiresaki(false,apblnConst_DebugMode)

%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>
    
<%'編集フラグ'%>
var apblnModified;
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
				asSetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};

				// 検索実行
				asMeisaiSearch(<%=P_CON_AJAX_MEISAI_MODE %>);
				break;
			case "imgCmdPublish":	// 『発行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asSetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
								
			    // 帳票発行
				asMeisaiSearch(<%=P_CON_AJAX_PUBLISH_MODE %>);
				break;
			case "imgCmdBack":  //『戻る』（コマンド)
				frmBackUrl.submit();
				break;
			case "imgReset":	//『入力リセット』（ボタン）
				if (confirm(MSG_COMF016)) {
					afReset();
				}
				break;
            case "imgCmdTorihikiSettingMaster":    <%' 『取引設定マスタ』（ボタン） '%>
                location.href="../../../food/tm_order/tmfd90/default.asp";
                break;
			
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
        
    
    <%
    '---------------------------------------------------'
    ' ページ移動時確認関数の上書き                      '
    '---------------------------------------------------'
    %>
    cfConfirmForPageClosing = function() {
        if (apblnModified) {
            if (!confirm('<%cwStr(Replace(MSG_COMF001, "{0}", P_CON_TITLE_BROWSER)) %>')) {
                return false;
            }
        }
        return true;
    };
    
    <%
    '---------------------------------------------------'
    ' 編集フラグの有効可                                '
    '---------------------------------------------------'
    %>
    $("#divMeisai input, #divMeisai select").live("change", function(){
        apblnModified = true;
    });

    //出力形式変更時の処理
    $(".rdoOutputForm").change(function(){
        asOnchangeOutputForm($("input[name=rdoOutputForm]:checked").val())
        asDispControl_DispOrder();   <%' 表示順 表示制御 '%>
    });
	
    asInitializeKensaku(false);

    //配送ルートセレクトボックス変更時の連動処理
    $("#selRoutegp").change(function(){
        asDispControl_DispOrder();   <%' 表示順 表示制御 '%>
    });
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>
<%
'************************************************************************
'*	JS関数名    : asInitializeKensaku
'*	機能概要    : 検索条件入力部の初期処理
'*  引数        : vResetFlg : リセットフラグ
'*	備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
%>
function asInitializeKensaku(vResetFlg){
    afGetYoubi_From();
    afGetYoubi_To();
    asOnchangeOutputForm($("*[name=rdoOutputForm]:checked").val());
    asDispControl_DispOrder();
    
    if (!vResetFlg){
        // コマンドボタンの表示制御
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPublish]").show();
        $("img[name=imgCmdTorihikiSettingMaster]").show();
        <%If apstrBackUrl <> "" Then 
        '画面遷移時は『戻る』ボタン表示%>
        $("img[name=imgCmdBack]").show();
        <%End If %>
    	
        // コマンド部の横幅調整
	    csSetCommandWidth();
    }
}

<%
'************************************************************************
'*	JS関数名    : afReset
'*	機能概要    : リセットボタン押下時処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'************************************************************************
%>
function afReset(){
    
    frmSearch.reset();
    
    //◆クッキー値の取得
    var jVal;
    //--表示件数
    jVal = csGetCookie("DefaultMaxCount")-0;
    $("#sel_MaxCount").val(jVal);
    //--出力形式
    jVal = csGetCookie("DefaultOutputForm")-0;
    $("#rdoOutputForm_" + jVal ).attr('checked',true);
    //--出力区分
    jVal = csGetCookie("DefaultOutputKubun")-0;
    $("#rdoOutputKubun_" + jVal ).attr('checked',true);
    //--出力順
    jVal = csGetCookie("DefaultOutputOrder")-0;
    $("#rdoOutputOrder_" + jVal ).attr('checked',true);
    //--科目計表示
    if ( (csGetCookie("DefaultDisp_KamokuSum")-0) =="1"){
        $("#chkDisp_KamokuSum").attr('checked',true);
    }
    //--総計表示
    if ( (csGetCookie("DefaultDisp_AllSum")-0) =="1"){
        $("#chkDisp_AllSum").attr('checked',true);
    }
    //--納品明細書出力
    if ((csGetCookie("DefaultOutput_NohinMain")-0) =="1"){
        $("#chkOutput_NohinMain").attr('checked',true);
    }
    //--納品明細書（控）出力
    if((csGetCookie("DefaultOutput_NohinSub")-0) =="1"){
        $("#chkOutput_NohinSub").attr('checked',true);
    }
    //--業者情報出力
    if((csGetCookie("DefaultOutputInfo_Gyosha")-0) =="1"){
        $("#chkOutputInfo_Gyosha").attr('checked',true);
    }
    //--伝票発行
    jVal = csGetCookie("DefaultDenpyoPublish")-0;
    $("#rdoDenpyoPublish_" + jVal ).attr('checked',true);
    //--配送ﾊﾟﾀｰﾝ出力
    if((csGetCookie("DefaultOutput_HaisouPattern")-0) =="1"){
        $("#chkOutput_HaisouPattern").attr('checked',true);
    }
    //--配送ﾊﾟﾀｰﾝ毎に改ページ
    if((csGetCookie("DefaultKaiPage_HaisouPattern")-0) =="1"){
        $("#chkKaiPage_HaisouPattern").attr('checked',true);
    }
    
    
    //◆セレクトボックスのセット
    $("#idKigyoSelector").val(0);
    cfLoadSelect_idTenpoSelector();
    cfLoadSelect_idKamokuSelector();
    cfLoadSelect_idHaisouPatternSelector();
    
    
    //◆初期化処理
    asInitializeKensaku(true);
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubi
'*	機能概要    : 曜日の取得
'*	引数        : 無し
'*	備考        : _From：対象期間From用
'*	            : _To  ：対象期間To用
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'************************************************************************
%>
function afGetYoubi_From(){
		cfSetWeekdayName_ById("From_Year","From_Month","From_Day","From_Youbi");
}
function afGetYoubi_To(){
		cfSetWeekdayName_ById("To_Year","To_Month","To_Day","To_Youbi");
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
%>
function asCheckInput(){
	
	//◆売上日
	<%if apstrComType = CON_ASPIT Then %>
        //売上日(開始年)・数値チェック
        if (!cfValidateIsNumeric_ById("From_Year")) {
		    return false;
	    }
        //売上日(開始年)・範囲チェック
        if (!cfValidateYearRange_ById("From_Year")) {
		    return false;
	    }
	    
        //売上日(終了年)・数値チェック
        if (!cfValidateIsNumeric_ById("To_Year")) {
		    return false;
	    }
        //売上日(終了年)・範囲チェック
        if (!cfValidateYearRange_ById("To_Year")) {
		    return false;
	    }
	<%End If %>
	//--From・妥当性チェック
	if (!cfValidateIsDate_ById("From_Year", "From_Month", "From_Day")) {
	    return false;
	}
	
	//--To・妥当性チェック
	if (!cfValidateIsDate_ById("To_Year", "To_Month", "To_Day")) {
	    return false;
	}
	//--日付大小チェック
	if (!cfValidateDateCompare_ById("From_Year", "From_Month", "From_Day","To_Year", "To_Month", "To_Day")) {
	    return false;
	}
	
	//◆店舗セレクト
	if ($("select[name='selTenpo']").val()==null) {
		alert(cfReplaceMessage(MSG_ERR001, "店舗"));
		asFocus($("#idTenpoSelector"));
		return false;
	}  
	
	//◆出力対象
	if ($("input[name=rdoOutputForm]:checked").val() =="<%=P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO %>"){
	//一覧(6行×4)明細出力の場合のみ
	    if (!$("#chkOutput_NohinMain").is(':checked') && !$("#chkOutput_NohinSub").is(':checked')){
	        alert('出力対象を一つ以上選択してください');
	        asFocus($("#chkOutput_NohinMain"));
	        return false;
	    }
	}
	
	//◆配送ﾊﾟﾀｰﾝセレクト
	if ($("select[name='selHaisouPattern']").val()==null) {
		alert(cfReplaceMessage(MSG_ERR001, "配送パターン"));
		asFocus($("#idHaisouPatternSelector"));
		return false;
	}
	
	//◆出荷金額
	if ($("#binDenshiChoboFlg").val() == "1"){
		let $xKingakuFrom = $("#strSyukkaKingakuFrom");
		let $xKingakuTo = $("#strSyukkaKingakuTo");
		if ($xKingakuFrom.val() != ""){
			//全角文字から半角文字へ変換
			cfConvertToHankaku_jQueryObj($xKingakuFrom);
			//数値チェック
			if (!cfValidateIsNumeric_jQueryObj($xKingakuFrom, '出荷金額(From)')){
				return false;
			}
		}
		if ($xKingakuTo.val() != ""){
			//全角文字から半角文字へ変換
			cfConvertToHankaku_jQueryObj($xKingakuTo);
			//数値チェック
			if (!cfValidateIsNumeric_jQueryObj($xKingakuTo, '出荷金額(To)')){
				return false;
			}
		}
		if ($xKingakuFrom.val() != "" && $xKingakuTo.val() != ""){
			//数値大小比較チェック
			if (!cfValidateNumCompare_jQueryObj($xKingakuFrom, $xKingakuTo, '出荷金額')){
				return false;
			}
		}
	}
	
}

<%
'************************************************************************
'*  JS関数名    : asFocus
'*  機能概要    : フォーカス設定用
'*  引数        : xJQueryObj:jQueryオブジェクト
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'************************************************************************
%>
function asFocus(xJQueryObj) {
	<% If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then %>
	setTimeout(function(){xJQueryObj.focus();}, 600);
	<% Else %>
	xJQueryObj.focus();
	<% End If %>
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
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
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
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
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetCookie
'*	機能概要    :クッキー値の保存
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'************************************************************************
%>
function asSetCookie(){
    csSetCookie("DefaultMaxCount", $("#sel_MaxCount").val());                                           //表示件数
    csSetCookie("DefaultOutputForm", $("*[name=rdoOutputForm]:checked").val());                         //出力形式
    csSetCookie("DefaultDenpyoFilter", $("*[name=rdoDenpyoFilter]:checked").val());                     //伝票
    csSetCookie("DefaultOutputKubun", $("*[name=rdoOutputKubun]:checked").val());                       //出力区分
    csSetCookie("DefaultOutputOrder", $("*[name=rdoOutputOrder]:checked").val());                       //出力順
    csSetCookie("DefaultDisp_KamokuSum", $("*[name=chkDisp_KamokuSum]:checked").val());                 //科目計表示
    csSetCookie("DefaultDisp_AllSum", $("*[name=chkDisp_AllSum]:checked").val());                       //総計表示
    csSetCookie("DefaultOutput_NohinMain", $("*[name=chkOutput_NohinMain]:checked").val());             //納品明細書出力
    csSetCookie("DefaultOutput_NohinSub", $("*[name=chkOutput_NohinSub]:checked").val());               //納品明細書（控）出力
    csSetCookie("DefaultOutputInfo_Gyosha", $("*[name=chkOutputInfo_Gyosha]:checked").val());           //業者情報出力
    csSetCookie("DefaultDenpyoPublish", $("*[name=rdoDenpyoPublish]:checked").val());                   //伝票発行
    csSetCookie("DefaultOutput_HaisouPattern", $("*[name=chkOutput_HaisouPattern]:checked").val());     //配送ﾊﾟﾀｰﾝを出力する
    csSetCookie("DefaultKaiPage_HaisouPattern", $("*[name=chkKaiPage_HaisouPattern]:checked").val());   //配送ﾊﾟﾀｰﾝ毎に改ページ
    
}
<%
'************************************************************************
'*	JS関数名    : asOnchangeOutputForm
'*	機能概要    : 出力形式変更時の処理
'*	引数        : 0:単票選択時　0以外:一覧選択時
'*	備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
%>
function asOnchangeOutputForm(vFlg) {
	
	if (vFlg == "0"){
	    //単票選択時の表示
	    $("#UriagebiLbl").text("売上日");
	   	$(".cell_FourDenpyoMeisai").hide();
	   	$(".FourDenpyoItem").hide();
	   	$(".NormalMeisaiItem").show();
	   	$("#Tr_Kamokuselector").show();
	   	$("#Td_OutputKubun").width(675); 
    }else{
        //一覧選択時の表示
        $("#UriagebiLbl").text("<%=apstrUriagebi %>");
      	$("#Td_OutputKubun").width(200);
      	$("#Tr_Kamokuselector").hide();
      	$(".NormalMeisaiItem").hide();
      	$(".FourDenpyoItem").show();
      	$(".cell_FourDenpyoMeisai").show();  
    }
}

<%
'************************************************************************
'*	JS関数名    : asDispControl_DispOrder
'*	機能概要    : 表示順に関する表示制御
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
%>
var apFlg_AllHaisouRouteGroup;   <%' 直前に「全ての配送ルートグループ」が選択されていたかどうかをフラグ保持 (強制選択の判断に使用) '%>
function asDispControl_DispOrder() {

    <%'表示順ラジオボタン活性/非活性制御'%>
    if($("#selRoutegp").length !== 0){
        if($("#selRoutegp").val() == "0"){
            <%' 「全ての配送ルートグループ」選択時   →「配送ルート、企業伝票番号順」は非活性、「企業CD、企業伝票番号順」を強制選択 '%>
            $("#rdoDispOrder_<% cwStr(P_CON_ORDER_HAISOUROUTE_DENPYO) %>").prop("disabled", true);
            $("input[name=rdoDispOrder]").val([<% cwStr(P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO) %>]);
            apFlg_AllHaisouRouteGroup = true;
        }else{
            <%' 「全ての配送ルートグループ」以外選択時→「配送ルート、企業伝票番号順」は 活性、「配送ルート、企業伝票番号順」を強制選択 '%>
            $("#rdoDispOrder_<% cwStr(P_CON_ORDER_HAISOUROUTE_DENPYO) %>").prop("disabled", false);
            if(apFlg_AllHaisouRouteGroup){
                $("input[name=rdoDispOrder]").val([<% cwStr(P_CON_ORDER_HAISOUROUTE_DENPYO) %>]);
            }
            apFlg_AllHaisouRouteGroup = false;
        }
    }

    <%'表示順ラジオボタン横ラベル制御'%>
    if($("input[name=rdoOutputForm]:checked").val() == "<% cwStr(P_CON_OUTPUT_FORM_MEISAI_SINGLE) %>"){
        <%' 単票選択時 '%>
	   	$("label[for=rdoDispOrder_<% cwStr(P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO) %>]").text("企業CD、企業伝票番号順");
    }else{
        <%' 4伝票選択時 '%>
      	$("label[for=rdoDispOrder_<% cwStr(P_CON_ORDER_KIGYO_TENPO_BUMON_DENPYO) %>]").text("企業CD、店舗CD(部門CD)、企業伝票番号順");
    }
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : jMode  :処理モード   1:検索 2:発行
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.4.23 No.19_007  イートアンド新受発注対応 by 松尾み
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 23.4.28  V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.11.14 V2A9-868 納品明細書の改正電子帳簿保存法対応（s-1257）   by 山下
'************************************************************************
%>
function asMeisaiSearch(jMode) {	
                
    <%'編集フラグ'%>
    apblnModified = false;

	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	//選択店舗の取得
	var xstrTenpo = "," + $("#idTenpoSelector").val();
	if ((xstrTenpo.indexOf(",0,") >= 0)||(xstrTenpo.indexOf("null") >= 0)) {
		xstrTenpo = "0";
		$("#idTenpoSelector").val("0");
	} else {
		xstrTenpo = xstrTenpo.substring(1);
	}
	
	//選択配送ﾊﾟﾀｰﾝの取得
	var xstrHaisouPattern = "," + $("#idHaisouPatternSelector").val();
	if ((xstrHaisouPattern.indexOf(",-999,") >= 0)||(xstrHaisouPattern.indexOf("null") >= 0)) {
	    xstrHaisouPattern = "-999";
	    $("#idHaisouPatternSelector").val("-999");
	} else {
	    xstrHaisouPattern = xstrHaisouPattern.substring(1);
	}
	
    //配送ルートグループ・配送ルートの取得
	var xstrHaisouRouteGroup
	var xstrHaisouRoute
	if($("#selRoutegp").length !== 0 && $("#selRoute").length !== 0){
	    xstrHaisouRouteGroup = $("#selRoutegp option:selected").val()
	    xstrHaisouRoute = $("#selRoute option:selected").val()
	}else{
	    xstrHaisouRouteGroup = ""
	    xstrHaisouRoute = ""
	}
	
	
	// ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                 : "<% = apstrLogName %>"
		, strKitenDay                : "<% = apstrKitenDay %>"
		, intShoriMode               : jMode
		, intShoriStep               : 0
		, strWkCreateTime            : $("#hidWkCreateTime").val()
		, intMaxCount                : $("#sel_MaxCount").val()
		, intOutputForm              : $("input[name=rdoOutputForm]:checked").val()
        , intDenpyoFilter            : $("input[name=rdoDenpyoFilter]:checked").val()
        , strHaisouRouteGroup        : xstrHaisouRouteGroup
        , strHaisouRouteGroupName    : afAjaxSearch_EscapeSJIS($("#selRoutegp option:selected").text())
        , strHaisouRoute             : xstrHaisouRoute
        , strHaisouRouteName         : afAjaxSearch_EscapeSJIS($("#selRoute option:selected").text())
		, strUriagebi_From           : $("#From_Year" ).val() + "/" + $("#From_Month" ).val() + "/" + $("#From_Day" ).val()
		, strUriagebi_To             : $("#To_Year" ).val() + "/" + $("#To_Month" ).val() + "/" + $("#To_Day" ).val()
		, lngEigyosho                : $("#idEigyoshoSelector option:selected").val()
		, lngKigyo                   : $("#idKigyoSelector option:selected").val()
		, strKigyoName               : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected").text())
		, strTenpo                   : xstrTenpo
		, strTenpoName               : afAjaxSearch_EscapeSJIS($("#idTenpoSelector option:selected").text())
		, intKamoku                  : $("#idKamokuSelector" ).val()
        , strSyukkaKingakuFrom       : $("#strSyukkaKingakuFrom").val()
        , strSyukkaKingakuTo         : $("#strSyukkaKingakuTo").val()
		, strKamokuName              : afAjaxSearch_EscapeSJIS($("#idKamokuSelector option:selected").text())
		, intOutputKubun             : $("input[name=rdoOutputKubun]:checked").val()
		, intOutputOrder             : $("input[name=rdoOutputOrder]:checked").val()
		, chkDispKamokuSum           : $("input[name=chkDisp_KamokuSum]:checked").val()
		, chkDispAllSum              : $("input[name=chkDisp_AllSum]:checked").val()
		, chkOutputNohinMain         : $("input[name=chkOutput_NohinMain]:checked").val()
		, chkOutputNohinSub          : $("input[name=chkOutput_NohinSub]:checked").val()
		, chkOutputInfoGyosha        : $("input[name=chkOutputInfo_Gyosha]:checked").val()
		, intDenpyoPublishKubun      : $("input[name=rdoDenpyoPublish]:checked").val()
		, strHaisouPattern           : xstrHaisouPattern
		, chkOutputHaisouPattern     : $("input[name=chkOutput_HaisouPattern]:checked").val()
		, chkKaiPageHaisouPattern    : $("input[name=chkKaiPage_HaisouPattern]:checked").val()		
		, strReducedTaxStartDate     : $("#hidReducedTaxStartDate").val()	
		, lngDispOrder               : $("input[name=rdoDispOrder]:checked").val()
		, strDispOrderLabel          : afAjaxSearch_EscapeSJIS($("label[for=" + $("input[name=rdoDispOrder]:checked").attr("id") + "]").text())
		, blnEigyoshoResultFlg		 : $("#blnEigyoshoResultFlg").val()
		, binDenshiChoboFlg	    	 : $("#binDenshiChoboFlg").val()
	}
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	$("#divMeisai").load
		(  "../tjr080/meisai_ajax_search.asp"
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
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
		    if ($("#hidShoriStep").val() == "100"){
		        //処理ステップが100かつ
		        //売上日が軽減税率開始日を跨いでいない、
		        //帳票出力でない、
		        //または跨いでいるが、二度目の帳票出力を終えている場合、処理終了

			    // 明細Divを表示化
			    $("#divMeisai").show();
	        }else{
	            //ワーク作成処理を進める
	            asProceedWkCreateStep();
	        }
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
'*	JS関数名    : asMeisaiPageRedisplay_Preview
'*	機能概要    : ページ遷移・帳票表示処理(ajax)
'*	引数        : jMode         3:ページ遷移　4:選択発行
'*              : jDirection    0:現在の設定のまま　-1:前のデータ　1:次のデータ
'*              : jRcdNumber    検索開始レコード
'*              : jMaxCount     表示件数
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'************************************************************************
%>
function asMeisaiPageRedisplay_Preview(jMode, jDirection, jRcdNumber, jMaxCount) {    
    
    if (jMode != <%=P_CON_AJAX_PAGEMOVE_MODE %>){
        <%'編集フラグ'%>
        apblnModified = false;
    }

	// 明細Divをクリア
	$("#divMeisai").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//◆ワークテーブル更新用のデータの取得
	var xstrSelectFlgTbl        = new Array();     //選択ﾌﾗｸﾞ格納用
	var xstrKigyoCDTbl          = new Array();     //企業CD格納用
	var xstrDenpyoNumberTbl     = new Array();     //伝票番号格納用
	var xstrTargetTableKubunTbl = new Array();     //対象テーブル区分
	$(".MeisaiChangeFlg").each(function() {
		if ($(this).val()==1) {
		    var xIdx = $(".MeisaiChangeFlg").index(this);
		    if ($("#chkSelect" + xIdx).is(':checked')){
			    xstrSelectFlgTbl.push(1);
			}else{
			    xstrSelectFlgTbl.push(0);
			}
			xstrKigyoCDTbl.push($("#hidKigyoCD" + xIdx).val());
			xstrDenpyoNumberTbl.push($("#hidDenpyoNumber" + xIdx).val());
			xstrTargetTableKubunTbl.push($("#hidTargetTableKubun_" + xIdx).val());
			
		}
	});
	
	//処理ステップの設定
	var xShoriStep;
	var xOutputForm = $("#hidOutputForm").val();
	if (jMode == <%=P_CON_AJAX_SELECT_PUBLISH_MODE %> && xOutputForm ==<%=P_CON_OUTPUT_FORM_MEISAI_FOURDENPYO %> ){
	    xShoriStep = 1
	}else{
	    xShoriStep = 100
	}
	
	//読み込みdivの設定
	var jLoad;
	switch(jMode){
	    case <%=P_CON_AJAX_PAGEMOVE_MODE %>:
	    case <%=P_CON_AJAX_ALL_SELECTED_ON %>:
	    case <%=P_CON_AJAX_ALL_SELECTED_OFF %>:
	        jLoad = "#divMeisai_Meisai";
	        break;
	    default:
	        jLoad = "#divMeisai_Preview";
	        break;
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                  : "<% = apstrLogName %>"
		, intShoriMode                : jMode
		, intShoriStep                : xShoriStep
		, intDirection                : jDirection
		, lngRcdNumber                : jRcdNumber
		, intMaxCount                 : jMaxCount
		, strWkCreateTime             : $("#hidWkCreateTime").val()
		, arrSelectFlg                : xstrSelectFlgTbl.toString()
		, arrKigyoCD                  : xstrKigyoCDTbl.toString()
		, arrDenpyoNumber             : xstrDenpyoNumberTbl.toString()
		, arrTargetTableKubun         : xstrTargetTableKubunTbl.toString()
		, intNohinsakiFlg             : $("#hidNohinsakiDispFlg").val()
		, intOutputForm               : xOutputForm
		, intOutputKubun              : $("input[name=rdoOutputKubun]:checked").val()
		, chkOutputNohinMain          : $("#hidOutputNohinMain").val()
        , chkOutputNohinSub           : $("#hidOutputNohinSub").val()
		, chkOutputInfoGyosha         : $("#hidOutputInfoGyosha").val()
        , chkOutputHaisouPattern      : $("#hidOutputHaisouPattern").val()
		, chkKaiPageHaisouPattern     : $("#hidKaiPageHaisouPattern").val()
		, strReducedTaxStartDate      : $("#hidReducedTaxStartDate").val()	
		, lngUriagebiSearchMode       : $("#hidUriagebiSearchMode").val()	
		, lngDispOrder                : $("#hidDispOrder").val()	
		, binDenshiChoboFlg           : $("#binDenshiChoboFlg").val()
		, strUriagebi_To              : $("#hidStrUriagebi_To").val()
		
	}
	asDebugShowMap(xDataMap, "asPageMove_Preview")
	$(jLoad).load
		(  "../tjr080/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiPageRedisplay_Preview_CallBack(text, status);}
		);
}
function asMeisaiPageRedisplay_Preview_CallBack(text, status) {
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
		    if ($("#hidShoriStep").val() == "100"){
		        //処理ステップが100かつ
		        //売上日が軽減税率開始日を跨いでいない、
		        //帳票出力でない、
		        //または跨いでいるが、二度目の帳票出力を終えている場合、処理終了

			    // 明細Divを表示化
		        $("#divMeisai").show();

                <%' 全選択ボタン押下時は編集フラグを立てておく(メニューに戻るボタン押下時のアラート表示で使用) '%>
		        switch($("#hidShoriMode").val()){
		            case "<% cwStr(P_CON_AJAX_ALL_SELECTED_ON) %>":
                        apblnModified = true;
		                break;
		        }

		    }else{
		        if($("#hidShoriStep").val() == "100"){
		            $("#hidShoriLoopCount").val("2");
		        }
	            //ワーク作成処理を進める
	            asProceedWkCreateStep();
	        }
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
'*	JS関数名    : asProceedWkCreateStep
'*	機能概要    : SVJ_納品明細書作成処理(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.7.10  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.9.11  No.19_024  納品明細書の検索項目追加2(s-1003) by 藤本
'************************************************************************
%>
function asProceedWkCreateStep() {

    // ajaxWait画像を表示
	afAjaxWaitShow();
	
	//読み込みdivの設定
	var jMode = $("#hidShoriMode").val();
	var jLoad;
	if (jMode == <%=P_CON_AJAX_PUBLISH_MODE %>){
	    jLoad = "#divMeisai";
	} else{
	    jLoad = "#divMeisai_Preview";
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                 : "<% = apstrLogName %>"
		, strWkCreateTime            : $("#hidWkCreateTime").val()
		, intShoriMode               : jMode
		, intShoriStep               : $("#hidShoriStep").val()
		, intOutputForm              : $("input[name=rdoOutputForm]:checked").val()
		, intOutputOrder             : $("#hidOutputOrder").val()
		, chkDispKamokuSum           : $("#hidDispKamokuSum").val()
        , chkDispAllSum              : $("#hidDispAllSum").val()
        , chkOutputNohinMain         : $("#hidOutputNohinMain").val()
        , chkOutputNohinSub          : $("#hidOutputNohinSub").val()
		, chkOutputInfoGyosha        : $("#hidOutputInfoGyosha").val()
        , chkOutputHaisouPattern     : $("#hidOutputHaisouPattern").val()
		, chkKaiPageHaisouPattern    : $("#hidKaiPageHaisouPattern").val()
		, strReducedTaxStartDate     : $("#hidReducedTaxStartDate").val()	
		, lngUriagebiSearchMode      : $("#hidUriagebiSearchMode_Loop").val()	
		, lngDispOrder               : $("#hidDispOrder").val()	
		, binDenshiChoboFlg          : $("#hinDenshiChoboFlg_Loop").val()
		, strUriagebi_To             : $("#hidUriagebi_to_Loop").val()
	}
	asDebugShowMap(xDataMap, "asProceedWkCreateStep")
	$(jLoad).load
		(  "../tjr080/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asProceedWkCreateStep_CallBack(text, status);}
		);
}
function asProceedWkCreateStep_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
	    switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			// ajaxWait画面非表示化
	        afAjaxWaitHide();
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			// ajaxWait画面非表示化
	        afAjaxWaitHide();
			break;
		default:	// 正常終了                        
		    if ($("#hidShoriStep").val() == "100"){
		        //処理ステップが100かつ
		        //売上日が軽減税率開始日を跨いでいない、
		        //帳票出力でない、
		        //または跨いでいるが、二度目の帳票出力を終えている場合、処理終了

			    // 明細Divを表示化
			    $("#divMeisai").show();
			    // ajaxWait画面非表示化
	            afAjaxWaitHide();
	        }else{
	            asProceedWkCreateStep();
	        }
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
		// ajaxWait画面非表示化
	    afAjaxWaitHide();
	}
	
}

<%
'************************************************************************
'*	JS関数名    : asOnChange_MeisaicheckBox
'*	機能概要    : 明細チェックボックス変更時の処理
'*  引数        : vIdx : インデックス
'*	備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'************************************************************************
%>
function asOnChange_MeisaicheckBox(vIdx){
    //変更フラグを1:Trueにする
    $("#hidChangeFlg"+vIdx).val(1);	
}

<%
'************************************************************************
'*  JS関数名    : asPageMove_Meisai
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'************************************************************************
%>
function asPageMove_Meisai(vObj) {
    var xintPageHoukou;
    var xlngRcdNumber = $("#hidRcdNumber").val();
    var xintMaxCount  = $("#hidMaxCount").val();
    switch (vObj.id) {
    case "imgMeisai_PagePrev2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (-1);
	    break;
    case "imgMeisai_PagePrev":
	    xintPageHoukou = -1;
	    break;
    case "selMeisai_Page":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMaxCount").val() - 0) * (vObj.value - 2);
	    break;
    case "imgMeisai_PageNext":
	    xintPageHoukou = 1;
	    break;
    case "imgMeisai_PageNext2":
	    xintPageHoukou = 1;
	    xlngRcdNumber = ($("#hidMaxCount").val() - 0) * ($("#hidPageMax").val() - 2);
	    break;
	case "selMeisai_MaxCount":
	    xintPageHoukou = 0;
	    xlngRcdNumber  = 0;
	    xintMaxCount   = vObj.value;
    }
   
    
    asMeisaiPageRedisplay_Preview(<%=P_CON_AJAX_PAGEMOVE_MODE %>, xintPageHoukou, xlngRcdNumber, xintMaxCount);
    
}

<%
'************************************************************************
'*	JS関数名    : asClick_ToggleAllCheck
'*	機能概要    : 全選択・解除押下時処理
'*	引数        : 0:全選択解除  1:全選択
'*	備考        : 
'*  更新履歴    : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'************************************************************************
%>
function asClick_ToggleAllCheck(jFlg){
    var ajaxMode;
    if (jFlg == 1) {
        //全選択時
        ajaxMode = <%=P_CON_AJAX_ALL_SELECTED_ON %>;
    } else {
        //全選択解除時
        ajaxMode = <%=P_CON_AJAX_ALL_SELECTED_OFF %>;
    }
    <%' 現在ページのレコード先頭位置：[表示件数] * ([ページ数]-1) '%>
    var CurrentRecordNumber  = ($("#hidMaxCount").val() - 0) * ($("#selMeisai_Page").val() - 1);
    <%' 前ページのレコード先頭位置：[現在ページのレコード先頭位置] - [表示件数] '%>
    var PrevPageRecordNumber = CurrentRecordNumber - ($("#hidMaxCount").val() - 0);

    <%' ページ更新処理 (前のページ先頭位置から[ページ方向：進む]にすることで現在ページ数を維持 '%>
    asMeisaiPageRedisplay_Preview(ajaxMode, 1, PrevPageRecordNumber, $("#hidMaxCount").val());
}


<%
'************************************************************************
'*	JS関数名    : asClick_ToggleAllCheckInPage
'*	機能概要    : ページ内全選択・解除押下時処理
'*	引数        : 0:ページ内全選択解除  1:ページ内全選択
'*	備考        : 
'*  更新履歴    : Rev 14.2.17 新規作成 by森川
'*              : Rev 17.4.3  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 19.10.2  No.19_024  納品明細書の検索項目追加2(s-1003) (2次フェーズ) by 藤本
'************************************************************************
%>
function asClick_ToggleAllCheckInPage(jFlg){
    if (jFlg == 0) {
    //ページ内全選択解除時
        $(".MeisaiCheckBox").each(function(){
            if (!$(this).attr("disabled")){
                $(this).attr("checked",false);
            }
        })
    } else {
    //ページ内全選択時
        <%'編集フラグ'%>
        apblnModified = true;
        $(".MeisaiCheckBox").each(function(){
            if (!$(this).attr("disabled")){
                $(this).attr("checked",true);
            }
        })
    }
    $(".MeisaiChangeFlg").val(1);
}

// -->
</script>
<%
End Sub
%>
