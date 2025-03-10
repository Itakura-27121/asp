<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.22  新規作成 by 田坂
'*              : Rev 14.9.9   商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'*              : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.9  発注分類の連動設定を修正 by 吉村
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              :              数値入力用InputNumber導入（タブレット・スマートフォン） by 吉村
'*              : Rev 17.1.26  No.16_055 iOS10対応(発注分類セレクト-部門セレクト間の連携バグを修正) by 藤本
'*              : Rev 18.9.19 【保守対応】部門DB側チェック追加(help-2478) by tamura
'*              : Rev 19.9.30  【保守対応】 タイムアウト時間延長対応（30s→150s）(help-4615) by 末永
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------

	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)

	'発注分類セレクト(発注用)を利用
	Call csIncludeHacchuBunruiHacchuSelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)
    
	'配送パターンセレクトボックスを利用
	Call csIncludeHaisouPatternSelectHeader_Param("idHaisoPatternSelector", apblnConst_DebugMode)

	'食材大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	'食材中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
    '商品情報表示レイヤーを利用
    Call csIncludeSafetyFoodInfoLayer(apblnConst_DebugMode)

	'仕入先セレクトボックスを利用
	Call csIncludeShiiresaki_thf020_SelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresaki_thf020_SearchHeader_Param(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--
<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apInputNumber;

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){

    //IE8IE9用調整
    asAdjustIE8_IE9();

    if (cfEqDeviceType(G_CON_DEVICE_TABLET) || cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
        <%'数値入力用オブジェクト取得'%>
        apInputNumber = new InputNumber();
    }

    //ﾒﾆｭｰに戻るボタン押下
    $("#imgBackToMenu").removeAttr("onclick");  //共通関数でセットされるonclickを削除
	$("#imgBackToMenu").click(function () {
        if ($("#hidIsExistInputData").val()==='True') {
	        //未更新データチェック
            if (!afIsIgnoreInputData('<%=MSG_COMF009%>')) {
                return;
            }
        } else {
            if(!afAskEnd()){
                return;
            }
        }
        frmMenu.submit();
	});

    //閉じるボタン押下
    $("#imgClose").removeAttr("onclick");  //共通関数でセットされるonclickを削除
	$("#imgClose").click(function () {
        if ($("#hidIsExistInputData").val()==='True') {
	        //未更新データチェック
            if (!afIsIgnoreInputData('<%=MSG_COMF009%>')) {
                return;
            }
        } else {
            if(!afAskEnd()){
                return;
            }
        }
        window.close();
	});

    //項目説明レイヤ表示
    $(".spanDescriptionLink").click(function () {
        cfShowDescription(this, $(this).attr("id"));
    });

	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	            // 『検索実行』（コマンド）
				asMeisaiSearch(<%=P_CON_SHORI_MODE_SEARCH%>);
				break;
			case "imgCmdOrderEnteredSearch":	// 『発注入力済検索』（コマンド）
				asMeisaiSearch(<%=P_CON_SHORI_MODE_SEARCH_ENTERD%>);
				break;
			case "imgCmdUpdate":	            // 『更新』（コマンド）
                //更新押下時処理
                asUpdate();
				break;
			case "imgCmdOrderConditionSetting":	// 『発注条件設定』（コマンド）
                asTransition(<%=P_CON_SHORI_MODE_TRANSITION_THF010%>);
				break;
		    case "imgSubClear":	                // 『入力リセット』
		        var xResetMode  //0:リセットなし 1:通常リセット
		        xResetMode = 0
			    if ($("#hidKensakuMode").val() == 1){   //検索実行後
			        if ($("#idBumonSelector").val() == 0){  //部門セレクタが選択なしの場合(部門セレクタが変わらない場合)
			            if (confirm(MSG_COMF016)) {
			                xResetMode = 1
			            }
			        }else{
			            if (confirm("検索条件をリセットしてよろしいですか？\n※明細が表示されている場合、表示がクリアされます。")) {

			                // 明細Divを非表示化
			                $("#divMeisai").hide();
                
			                //更新ボタン非表示
			                $("img[name=imgCmdUpdate]").hide();

			                //検索前の状態に戻す
			                $("#hidKensakuMode").val(0);

			                xResetMode = 1
			            }
			        }
			    }else{
			        if (confirm(MSG_COMF016)) {
			            xResetMode = 1
			        }
			    }

			    if (xResetMode == 1){
			        frmKensaku.reset();

			        //配下のリロード用にイベントを起こす

			        //仕入先名
			        $("#idShiiresakiSelector").change();
			        //食材大分類
			        $("#idDaiBunruiSelector").change();
			        //食材コード指定区分
			        $("input[name=rdoShokuzai]:checked").click();

			        //リセット後にクッキー値をセット
			        asGetCookie();
			    }

				break;
		}
	
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

    // 発注分類セレクトの連動設定
    var xRequireBindHacchuBuruiToBumon = false;
    var xRequireBindHacchuBuruiToShiiresaki = false;
    var xHacchuBuruiFuncOnchangeBumon = function(){};
    var xHacchuBuruiFuncOnchangeShiiresaki = function(){};
    if ($("#idHacchuBunruiSelector_IdBumonSelect").val()) {
        xRequireBindHacchuBuruiToBumon = true;
        <%If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Then%>
            $("#idBumonSelector").live("focusout", function() {
                xHacchuBuruiFuncOnchangeBumon();
            });
        <% Else %>
            $("#idBumonSelector").change(function(){
                xHacchuBuruiFuncOnchangeBumon();
            });
        <% End If %>
    }
    if ($("#idHacchuBunruiSelector_IdShiiresakiSelect").val()) {
        xRequireBindHacchuBuruiToShiiresaki = true;
        $("#idShiiresakiSelector").change(function(){
            xHacchuBuruiFuncOnchangeShiiresaki();
        });
    }
    if (xRequireBindHacchuBuruiToBumon || xRequireBindHacchuBuruiToShiiresaki) {
        //部門・仕入先の両方またはどちらかと連動時
        var xLoadHacchuBunruiSelectorFunc;
        if (xRequireBindHacchuBuruiToBumon && xRequireBindHacchuBuruiToShiiresaki) {
            //両方と連動の場合待ち合わせが必要
            xLoadHacchuBunruiSelectorFunc = function() {
                if (ag_idBumonSelector_InitFlag || ag_idShiiresakiSelector_InitFlag || 
                    $("#idBumonSelector").prop("disabled") || $("#idShiiresakiSelector").prop("disabled")) {
                    setTimeout(xLoadHacchuBunruiSelectorFunc,100);  //まだ待つ
                } else {
                    $("#idHacchuBunruiSelector").prop("disabled", false);
                    if (ag_idHacchuBunruiSelector_FlagKeepSelected == "1" && !ag_idHacchuBunruiSelector_InitFlag) {
                        ag_idHacchuBunruiSelector_SetValue = $("#idHacchuBunruiSelector").val();
                    }
                    cfLoadSelect_idHacchuBunruiSelector();
                }
            };
        } else {
            //連動が一つの場合、即時初期化
            xLoadHacchuBunruiSelectorFunc = function() {
                $("#idHacchuBunruiSelector").prop("disabled", false);
                if (ag_idHacchuBunruiSelector_FlagKeepSelected == "1" && !ag_idHacchuBunruiSelector_InitFlag) {
                    ag_idHacchuBunruiSelector_SetValue = $("#idHacchuBunruiSelector").val();
                }
                cfLoadSelect_idHacchuBunruiSelector();
            };
        }
        //リセット時は待ち合わせが必要
        var xHacchuBuruiFuncOnReset = function() {
            var xRequireWait = false;
            if (xRequireBindHacchuBuruiToBumon && (ag_idBumonSelector_InitFlag || ag_idBumonSelector_LoadFlag || $("#idBumonSelector").prop("disabled"))) {
                xRequireWait = true;
            }
            if (xRequireBindHacchuBuruiToShiiresaki && (ag_idShiiresakiSelector_InitFlag || ag_idShiiresakiSelector_LoadFlag || $("#idShiiresakiSelector").prop("disabled"))) {
                xRequireWait = true;
            }
            if (xRequireWait) {
                setTimeout(xHacchuBuruiFuncOnReset,100);  //まだ待つ
            } else {
                $("#idHacchuBunruiSelector").prop("disabled", false);
                ag_idHacchuBunruiSelector_InitFlag = true;
                ag_idHacchuBunruiSelector_SetValue = ag_idHacchuBunruiSelector_InitValue;
                cfLoadSelect_idHacchuBunruiSelector();
                xHacchuBuruiFuncOnchangeBumon = function(){xLoadHacchuBunruiSelectorFunc()};
                xHacchuBuruiFuncOnchangeShiiresaki = function(){xLoadHacchuBunruiSelectorFunc()};
            }
        };
        //リセット押下と紐づけ
        $("#" + agSelect_Common_FormId).bind("reset", function() {
            $("#idHacchuBunruiSelector").prop("disabled", true);
            xHacchuBuruiFuncOnchangeBumon = function(){};
            xHacchuBuruiFuncOnchangeShiiresaki = function(){};
            setTimeout(xHacchuBuruiFuncOnReset,100);
        });
        //初期化
        setTimeout(xHacchuBuruiFuncOnReset,100);
    } else {
        //連動なし時
        $("#" + agSelect_Common_FormId).bind("reset", function() {
            ag_idHacchuBunruiSelector_InitFlag = true;
            ag_idHacchuBunruiSelector_SetValue = ag_idHacchuBunruiSelector_InitValue;
            cfLoadSelect_idHacchuBunruiSelector();
        });
        $("#idHacchuBunruiSelector").prop("disabled", false);
        ag_idHacchuBunruiSelector_InitFlag = true;
        ag_idHacchuBunruiSelector_SetValue = ag_idHacchuBunruiSelector_InitValue;
        cfLoadSelect_idHacchuBunruiSelector();
    }

    
    //ボタン表示
    asShowButton();

	// コマンド部の横幅調整
	csSetCommandWidth();

    // タイトル部
    // 現在時刻
    setInterval("asAddCurrentTime()", 1000)

    //クッキー取得
    asGetCookie();
    
    //自動表示判定
    <%If apintReqJidoHyojiKubun = 1 Then %>
        //自動検索実行
        asAutoSearchExecute();
    <%End If %>

	//初期値曜日取得
	afGetYoubi();

    <%' ■■■■■■■■■■■■■■■■■■
      ' 検索条件部
      ' ■■■■■■■■■■■■■■■■■■%>
	<%' 食材コードのラジオボタン変更時処理 %>
	$("input[name=rdoShokuzai]").click(asChangeSyokuzaiCodeShiteiMethod);
	$("#rdoShokuzai_0").click();    //値指定を選択
	
    // 部門セレクトの内容初期化処理を呼ぶ
	cfLoadSelect_idBumonSelector();

    //全項目表示押下時
	$("#idAllDisplay").click(function () {
        //全項目表示ボタン非表示
        $("#idAllDisplay").hide();

        //非表示検索条件項目を表示
        $(".HideSearchCondition").children().css("border-color","#bbbbbb");   //検索後の検索条件部にグレーの枠線が残ってしまう対策
        $(".HideSearchCondition").show();

        //レイアウト調整
        asAdjustLayout();
	});

    //タブレット・スマホ検索ボタン押下
	$("#idSearch,#idSearch_Meisai").click(function () {
        asMeisaiSearch(<%=P_CON_SHORI_MODE_SEARCH%>);
	});

    //タブレット・スマホ検索ボタン押下
	$("#idOrderEnteredSearch,#idOrderEnteredSearch_Meisai").click(function () {
        asMeisaiSearch(<%=P_CON_SHORI_MODE_SEARCH_ENTERD%>);
	});

    //タブレット・スマホ更新ボタン押下
	$("#idUpdate").click(function () {
        asUpdate();
	});

    <%' ■■■■■■■■■■■■■■■■■■
      ' 明細部
      ' ■■■■■■■■■■■■■■■■■■%>

    //OB設定(追加)押下時
    $(".orderbook_add").live("click", function(){
        var xIdx //インデックス(押下された行)
        xIdx = $(".orderbook_add").index(this); //インデックスをセット
        asShowOrderBookAddLayer(xIdx);
	});

    //OB設定(削除)押下時
    $(".orderbook_delete").live("click", function(){
        var xIdx //インデックス(押下された行)
        xIdx = $(".orderbook_delete").index(this); //インデックスをセット
        asDeleteOrderBook(xIdx);
	});

    //OB設定(設定)押下時
    $(".orderbook_setting").live("click", function(){
        var xIdx //インデックス(押下された行)
        xIdx = $(".orderbook_setting").index(this); //インデックスをセット
        asOrderBookSetting(xIdx);
	});

    //食材名押下時
    $(".SHOKUZAIMEI_Meisai_link").live("click", function(){
        asDisplayLayer_Shokuzai(this);
	});

    //ページ変更時
    $("#selMeisai_Page").live("change", function(){
        asPageMove_Meisai(this);
	});

    //表示件数変更時
    $("#selMeisai_MaxCount").live("change", function(){
        onChange_Meisai_MaxCount(this.value);
	});

    //Fixedの明細ヘッダ部をスクロールする
    $(window).scroll(function () {
        //$("#idMeisaiHeader").css("left", -$(window).scrollLeft()+10);
        $("#idFixedAreaMeisai").css("left", -$(window).scrollLeft()+10);
    });
       
    
    //タブレット・スマホ検索条件表示ボタン押下
    $("#idKensakuToggle").click(function () {


        if ($('#tblKensaku').is(':visible')) {
            // 表示されている場合の処理
            $("#tblKensaku").hide()
            $("#divArrowBtnBack").hide();
            asHideBackButton(2);
        } else {
            // 非表示の場合の処理
            $("#tblKensaku").show()
            
            <%If Not afIsTransitionFromMenu Then%>
            asShowBackButton();
            <%End If%>
        }

    });

})

//部門変更時処理
<%If  cfEqDeviceType(G_CON_DEVICE_IPHONE) Then%>
    $("#idBumonSelector").live("focusout", function(e){
        asChangeBumonSelect(e);
    });
<% Else %>
    $("#idBumonSelector").change(function(e){
        asChangeBumonSelect(e);
    });
<% End If %>

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asChangeBumonSelect
'*	機能概要    : 部門セレクト変更時処理
'*	引数        : event : イベントオブジェクト
'*	備考        : 
'*  更新履歴    : Rev 17.1.26 新規作成 by 藤本
'************************************************************************
%>
function asChangeBumonSelect(event){
    if ($("#hidKensakuMode").val() == 1){
        if ($("#idBumonSelector").val() != $("#hidBumonCD").val()){
            if (!afIsIgnoreInputData("入力途中の発注データが存在する場合、\n「更新」を押してから部門変更してください。\nこのまま部門を切り替えると入力中のデータがクリアされます。\n部門を変更しますか？")) {

                $("#idBumonSelector").val($("#hidBumonCD").val());
                
                //イベントキャンセル処理
                event.stopImmediatePropagation();
            }else{            
                
                // 明細Divを非表示化
                $("#divMeisai").hide();
                
                //更新ボタン非表示
                $("img[name=imgCmdUpdate]").hide(); //PC

                //検索前の状態に戻す
                $("#hidKensakuMode").val(0);
            
                //更新データなし
                $("#hidIsExistInputData").val('False')
            }
        }
    }
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubi
'*	機能概要	: 曜日名表示
'*	引数		: 無し
'*	備考		:
'*  更新履歴	: Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function afGetYoubi() {
	cfSetWeekdayName_ById("idKitenbiYear","idKitenbiMonth","idKitenbiDay","idKitenbiYoubi");
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asShowAfterSearchHeader
'*	機能概要    : 検索後ヘッダー部表示(タブレットスマホ)
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asShowAfterSearchHeader() {

    //トップ・メニュー非表示
    $("#divArrowBtnTop").hide();
    $("#divArrowBtnMenu").hide();

    //戻るボタン表示(タブレットスマホ)
    asShowBackButton();
    $("#idArrowBtnArea").addClass('LeftOfDateWidth');

    //------------------------
    //ヘッダの日付部分を取得
    //------------------------

    //基点日を生成
    var xKitembi = '';
    xKitembi = $("#idKitenbiYear").val() + '/' + $("#idKitenbiMonth").val() + '/' + $("#idKitenbiDay").val();
	var xDataMap = {
		  strLogName                          : '<% = apstrLogName %>'                      //プログラムID
		, intShoriMode                        : <%=P_CON_SHORI_MODE_GET_HEADER_DATE_PART%>  //処理モード
		, strKitembi                          : xKitembi                                    //基点日
	}
	asDebugShowMap(xDataMap)

    // Ajax実行
	csAspitLoad({
	    selector   : "#idHeaderDatePart"
        ,name       : "asShowAfterSearchHeader"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>':	                // タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case '<%=G_CON_RESULT_CODE_NG%>':                                   // エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                default:	                                                        // 正常終了
                    //ヘッダ部日付非表示
                    $("#idHeaderDatePart").show();
                    // 明細Divを表示化
                    $("#divMeisai").show();
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
            <%Else%>
                //更新ボタン非表示
                $("#idUpdate").hide();
            <%End If%>
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});


}

<%
'************************************************************************
'*	JS関数名    : asShowButton
'*	機能概要    : ボタン表示
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asShowButton() {
    var xAllLoaded

    //セレクトを読み込むのを待つ
    xAllLoaded = true;
    $(".WaitTarget").each(function(){
	    if ($(this).attr("disabled")){
            xAllLoaded = false;
	    }
    });

    if (!xAllLoaded) {
        setTimeout('asShowButton()',100);
		return;
    }

	// コマンドボタンの表示制御
    //左側
	$("img[name=imgCmdSearch]").css("display", "block");                //検索実行
	$("img[name=imgCmdOrderEnteredSearch]").css("display", "block");    //発注入力済検索

    //右側
	$("img[name=imgCmdOrderStatusList]").css("display", "block");       //発注状況一覧
	$("img[name=imgCmdOrderConditionSetting]").css("display", "block"); //発注条件設定
	$("img[name=imgCmdBackToPreURL]").css("display", "block");          //戻る
}

<%
'************************************************************************
'*	JS関数名    : asAddCurrentTime
'*	機能概要    : 現在時刻を加算する
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
var apCurrentTime   //現在時刻
apCurrentTime = new Date('<%=apstrCurrentTime %>');
function asAddCurrentTime() {
    var xHours
    var xMinutes
    apCurrentTime.setSeconds(apCurrentTime.getSeconds()+1);

    //0埋め
    xHours = ('0' + apCurrentTime.getHours()).slice(-2);
    xMinutes = ('0' + apCurrentTime.getMinutes()).slice(-2);

    $(".GenzainoJikoku_Value").text(xHours + ':' + xMinutes);
}

<%
'************************************************************************
'*	JS関数名    : asAutoSearchExecute
'*	機能概要    : 自動検索実行
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asAutoSearchExecute() {
    var xAllLoaded

    //セレクトを読み込むのを待つ
    xAllLoaded = true;
    $(".WaitTarget").each(function(){
	    if ($(this).attr("disabled")){
            xAllLoaded = false;
	    }
    });

    if (!xAllLoaded) {
        setTimeout('asAutoSearchExecute()',100);
		return;
    }

<% If apintReqJidoHyojiKubun = 1 Then %>
    <%'明細自動表示ON'%>
    var xHacchuBunruiCd = $("#idHacchuBunruiSelector").val();
    if (xHacchuBunruiCd != "0" && xHacchuBunruiCd != "0999998" && xHacchuBunruiCd != "0999999") {
        <%'検索実行クリックイベントを起動'%>
        $("img[name=imgCmdSearch]").click();
    }
<% End If %>
}

<%
'************************************************************************
'*	JS関数名    : asTransition
'*	機能概要    : 他画面へ遷移
'*	引数        : vShoriMode：処理モード
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asTransition(vShoriMode) {
	//未更新データチェック
    if (!afIsIgnoreInputData('<%=MSG_COMF009%>')) {
        return;
    }

    var xIsExistInputData = $("#hidIsExistInputData").val();
    if (xIsExistInputData === undefined) {
        xIsExistInputData = false;
    }

//アクションログ出力の為にAjax
	var xDataMap = {
		  intShoriMode             : vShoriMode
		, blnUnUpdateDataExistsFlag: xIsExistInputData
	}
	asDebugShowMap(xDataMap)

	// Ajax実行
	csAspitLoad({
	    selector   : "#idDummyForActionLog"
        ,name       : "asTransition"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
        }
	});

//遷移
	switch (vShoriMode) {
	case <%=P_CON_SHORI_MODE_TRANSITION_THF010 %>:
        location.href='../thf010/default.asp';
		break;
	default:
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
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

    //レイアウト調整
    asAdjustLayout();
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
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
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : vShoriMode：P_CON_SHORI_MODE_SEARCH(検索)、P_CON_SHORI_MODE_SEARCH_ENTERD(発注入力済検索)
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータ不足対応を追加 by 吉村
'*              : Rev 17.8.10  No.17_043 エラー、検索結果無しの場合における更新ボタン非表示対応 by 松尾
'*              : Rev 18.9.19 【保守対応】部門DB側チェック追加(help-2478) by tamura
'*              : Rev 19.9.30  【保守対応】 タイムアウト時間延長対応（30s→150s）(help-4615) by 末永
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
%>
function asMeisaiSearch(vShoriMode) {
	// 入力検索条件をチェック
	if (!afCheckInput()) {
        return;
    };

	//未更新データチェック
    if (!afIsIgnoreInputData('<%=MSG_COMF006%>')) {
        return false;
    }

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);

	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow();

    //クッキー保存
    asSetCookie();

    //発注分類セレクトのValueを分割
    var xHatchuBunruiTempoGyotaiKubun     = 0   //発注分類店舗業態区分
    var xHatchuBunruiOrderBookSeigyoKubun = 0   //発注分類オーダーブック制御区分
    var xHatchuBunruiCD                   = 0   //発注分類CD
    var xHatchuBunruiMeisho               = ''  //発注分類名称
    if ($("#idHacchuBunruiSelector").val() != 0) {
        xHatchuBunruiTempoGyotaiKubun     = $("#idHacchuBunruiSelector").val().substring(0,1);  //1文字目    ：発注分類店舗業態区分
        xHatchuBunruiOrderBookSeigyoKubun = $("#idHacchuBunruiSelector").val().substring(1,2);  //2文字目    ：発注分類オーダーブック制御区分
        xHatchuBunruiCD                   = $("#idHacchuBunruiSelector").val().substring(2);    //3文字目以降：発注分類CD
        xHatchuBunruiMeisho               = $('#idHacchuBunruiSelector option:selected').text();//             発注分類名称
    }

    //仕入先セレクトのValueを分割
    var xShiiresakiCD = 0;  //仕入先CD
    var xHaisoBumonCD = 0;  //配送部門CD
    if ($("#idShiiresakiSelector").val() != 0) {
        //1文字目が1の場合：2文字目以降は仕入先CD、2の場合：2文字目以降は配送部門CD
        if ($("#idShiiresakiSelector").val().substring(0,1) == 1) {
            xShiiresakiCD = Number($("#idShiiresakiSelector").val().substring(1));  //1~8文字目  ：仕入先CD
        } else {
            xHaisoBumonCD = Number($("#idShiiresakiSelector").val().substring(1));  //1~8文字目  ：配送部門CD
        }
    }

    //配送パターンセレクトのValueを分割
        //仕入先選択で仕入先or配送部門が決定するので配送パターンセレクトは配送パターンCDだけ持ってればOK。分割は不要。

    var xKigyoShokuzaiCD_Multi = '';
	//食材コード:複数選択時
	if($("input[name=rdoShokuzai]:checked").val() == 1){
		xKigyoShokuzaiCD_Multi =  $("#txtSyokuzaiCode").val();
		xKigyoShokuzaiCD_Multi = xKigyoShokuzaiCD_Multi.replace(/\r\n/g, ",");
		xKigyoShokuzaiCD_Multi = xKigyoShokuzaiCD_Multi.replace(/\r/g, ",");
		xKigyoShokuzaiCD_Multi = xKigyoShokuzaiCD_Multi.replace(/\n/g, ",");
		xKigyoShokuzaiCD_Multi = xKigyoShokuzaiCD_Multi.replace(",,", ",");
	}

    //基点日を生成
    var xKitembi = '';
    xKitembi = $("#idKitenbiYear").val() + '/' + $("#idKitenbiMonth").val() + '/' + $("#idKitenbiDay").val();

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                          : '<% = apstrLogName %>'                                  //プログラムID
		, intShoriMode                        : vShoriMode                                              //処理モード
		, strHatchuSoteibi                    : '<% = apstrReqHatchuSoteibi %>'                         //発注想定日
		, intTenpoCD                          : <% = apintReqTenpoCD %>                                 //店舗CD
		, intBumonCD                          : $("#idBumonSelector").val()                             //部門CD
		, intShiteiKamokuCD                   : <% = apintReqShiteiKamokuCD %>                          //指定科目CD
        , strHyojijunSql                      : afAjaxSearch_EscapeSJIS('<%=apHyojijunSql%>')           //表示順SQL
		, intMeisai_MaxCount                  : $("#idHyojiKensu").val()                                //表示件数
		, intHatchuBunruiTempoGyotaiKubun     : xHatchuBunruiTempoGyotaiKubun                           //発注分類店舗業態区分
		, intHatchuBunruiOrderBookSeigyoKubun : xHatchuBunruiOrderBookSeigyoKubun                       //発注分類オーダーブック制御区分
		, intHatchuBunruiCD                   : xHatchuBunruiCD                                         //発注分類CD
		, strHatchuBunruiMeisho               : afAjaxSearch_EscapeSJIS(xHatchuBunruiMeisho)            //発注分類名称
		, lngShiiresakiCD                     : xShiiresakiCD                                           //仕入先CD
		, intHaisoBumonCD                     : xHaisoBumonCD                                           //配送部門CD
		, intHaisoPatternCD                   : $("#idHaisoPatternSelector").val()                      //配送パターンCD
		, intDaiBunruiCD                      : $("#idDaiBunruiSelector").val()                         //大分類CD
		, intChuBunruiCD                      : $("#idChuBunruiSelector").val()                         //中分類CD
		, strKigyoShokuzaiCD_From             : $("#txtSyokuzaiCode_From").val()                        //食材CD(From)
		, strKigyoShokuzaiCD_To               : $("#txtSyokuzaiCode_To").val()                          //食材CD(To)
		, strKigyoShokuzaiCD_Multi            : xKigyoShokuzaiCD_Multi                                  //食材CD(複数)
		, intShokuzaiCD_ShiteiKubun           : $("input[name=rdoShokuzai]:checked").val()              //食材CD指定区分
		, strShokuzaiMeisho                   : afAjaxSearch_EscapeSJIS($("#idShokuzaiMeisho").val())   //食材名称
		, lngMaxDisplayCount                  : <% = apMaxDisplayCount %>                               //抽出最大件数
        , strSenimoto                         : '<%=Request("hidSenimoto")%>'                           //遷移元
        , blnDisplayButton                    : $("#idDisplayButton").attr('checked')                   //ボタン表示(タブレット・スマホ)
		, strKitembi                          : xKitembi                                                //基点日
		, intHyojiJoken                       : $("input[name=rdoHyojiJoken]:checked").val()            //表示条件(P_CON_HYOJIJOKEN_SHUKAN:週間発注入力、P_CON_HYOJIJOKEN_KAKUTEI:確定入力)
		, hidBumonCDExistFlg                  : $("#hidBumonCDExistFlg").val()                          //部門存在フラグ
		, strBumonKitembi                     : $("#idSelect_Common_KitenDay").val()                    //部門基点日(部門チェック用)
	}
	asDebugShowMap(xDataMap)

    //更新ボタン非表示
    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
        $("img[name=imgCmdUpdate]").hide(); //PC
    <%Else%>
        $("#idUpdate").hide();              //タブレットスマホ
    <%End If%>

    // Ajax実行
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,timeoutmsec: "<%=P_CON_AJAX_TIMEOUT%>"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>':	                // タイムアウト
                    $("#hidKensakuMode").val(1);
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case '<%=G_CON_RESULT_CODE_NG %>':	                                // エラー
                    $("#hidKensakuMode").val(1);
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case '<%= P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA%>':	// 発注表示項目データ無し
                    $("#hidKensakuMode").val(1);
                    afShowMessage("<%= MSG_ERR046%>");
                    break;
                case '<%= P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST%>':	        // 発注想定日が過ぎた
                    $("#hidKensakuMode").val(1);
                    afShowMessage("<%= MSG_ERR047%>");
                    break;
                case '<%=P_CON_AJAX_RESULT_SEARCH_NODATA %>':	                    // 検索データ無し
                    $("#hidKensakuMode").val(1);
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                case '<%=P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER %>':	            // 最大表示件数オーバー
                    $("#hidKensakuMode").val(1);
                    afShowMessage('<%= Replace(MSG_INF024,"{0}",apMaxDisplayCount) %>');
                    break;
                case '<%=P_CON_AJAX_RESULT_SEARCH_PARAMETER_SHORTNESS %>':          // パラメータ不足
                    asOnErrorParameterShortness(MSG_ERR022, MSG_ERR023);
                    break;
                case '<%=P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE %>':             // 部門-発注分類選択妥当性エラー
                    $("#hidKensakuMode").val(1);
                    afShowMessage("<%= MSG_ERR062%>");
                    break;
                default:	                                                        // 正常終了

                    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                        // 明細Divを表示化
                        $("#divMeisai").show();

                        //更新ボタン表示
                        $("img[name=imgCmdUpdate]").show(); //PC
                    <%Else%>
                        //更新ボタン表示
                        $("#idUpdate").show();              //タブレットスマホ

                        //検索後ヘッダー部表示
                        asShowAfterSearchHeader()
                        $("#divArrowBtnKensakuToggle").show(); 
                        $("#divArrowBtnBack").hide(); 
                        
                        
                        $(".numberArea").removeClass("txtHatchuryoSelected");
                    <%End If%>

                    $("#hidKensakuMode").val(1);

                break;
            }

            switch (responseText) {
                case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>':	                // タイムアウト
                case '<%=G_CON_RESULT_CODE_NG %>':	                                // エラー
                case '<%= P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA%>':	// 発注表示項目データ無し
                case '<%= P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST%>':	        // 発注想定日が過ぎた
                case '<%=P_CON_AJAX_RESULT_SEARCH_NODATA %>':	                    // 検索データ無し
                case '<%=P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER %>':	            // 最大表示件数オーバー
                    <%If Not cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                        asShowBackButton();
                    <%End If%>
                    }

        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
                 <%If apHyojiKensakuKomoku_ExistsFlag Then%>
                     $(".HideSearchCondition").children().css("border-color","transparent");   //検索後の検索条件部にグレーの枠線が残ってしまう対策

                // 検索条件入力部非表示化
                $(".HideSearchCondition").hide();

                //全項目表示ボタン表示
                $("#idAllDisplay").show();
                <%Else%>
                // 検索条件入力部非表示化
                    asSetKensakuDisplay(0);
                <%End If%>

                //レイアウト調整
                asAdjustLayout();

                //IE8IE9用調整
                asAdjustIE8_IE9()
                
                window.setTimeout(asAdjustLayout, 10);
            <%Else%>
                //検索条件を非表示
                //$("#divKensaku").hide();
                //$('#idSearchHeader').hide();
                $('#tblKensaku').hide();
            <%End If%>


            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}


<%
'************************************************************************
'*	JS関数名    : afCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*  　　　　    : Rev 17.8.10  No.17_043 部門名、仕入先名の未取得チェックを追加 by 松尾
'************************************************************************
%>
function afCheckInput(){
	/*---------------------- */
	/* 発注分類              */
	/*---------------------- */
    if ($("#idHacchuBunruiSelector").val() == null) {
        alert("<%= MSG_INF029%>");
        $("#idHacchuBunruiSelector").focus();
        return false;
    }
        
    //-----------------
    //部門CD
    //-----------------
    if ($("#hidBumonCDExistFlg").val() == 1) {
        if ($("#idBumonSelector").val() == 0) { //セレクトボックスに部門が存在する場合、「選択なし]」を選択しているかチェック
            alert(cfReplaceMessage(MSG_ERR001, '部門'));
            $("#idBumonSelector").focus();
            return false;
        }
    }

	/*---------------------- */
	/* 食材コード            */
	/*---------------------- */
	if ($("input[name=rdoShokuzai]:checked").val() == "1") {
	//複数指定
		// 改行ごとに配列化して各要素に対してチェックを行う
		var xShokuzaiF =  $("#txtSyokuzaiCode").val()
		xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(",,", ",");	
	
		var xTempArray = xShokuzaiF.split(",");
		
		if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			$("#txtSyokuzaiCode").focus();
			return false;
		}		

		for (var i in xTempArray) {
			if (xTempArray[i] != "") {
				$("#hidSyokuzaiCodeTmp").val( $.trim(xTempArray[i]) );
				
				//桁数チェック
				if (!cfValidateHankakuLength_ById("hidSyokuzaiCodeTmp",13)) {
					$("#txtSyokuzaiCode").focus();
					return false;
				}
				
				//英数値チェック(かつ必須チェック)
				if (!cfValidateIsSyokuzaiCd_ById('hidSyokuzaiCodeTmp','食材コード',true)){
					$("#txtSyokuzaiCode").focus();
					return false;
				}

			} else {
				xTempArray.splice(i, 1);
			}
		}
		
	} else {
        //-----------------
        //食材コードFrom
        //-----------------
		//桁数チェック
		if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_From",13)) {
			$("#txtSyokuzaiCode_From").focus();
			return false;
		}

		//食材コードチェック
		if (!cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_From','食材コードFrom',true)){
            return false;
        }
	
		if ($("input[name=rdoShokuzai]:checked").val() == "3") {
		//範囲指定
            //-----------------
            //食材コードTo
            //-----------------
		    //桁数チェック
		    if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_To",13)) {
			    $("#txtSyokuzaiCode_To").focus();
			    return false;
		    }

			//食材コードチェック
			if (!cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_To','食材コードTo',true)){
                return false;
            }

            //大小チェック
            if ($("#txtSyokuzaiCode_From").val() != '' && $("#txtSyokuzaiCode_To").val() != '') {
                if ($("#txtSyokuzaiCode_From").val() > $("#txtSyokuzaiCode_To").val()) {
                    alert("範囲指定が誤っています");
                    $("#txtSyokuzaiCode_From").focus()
                    return false;
                }
            }
		}
	}
	
	/*---------------------- */
	/* 食材名称              */
	/*---------------------- */	
	//SQLチェック
	cfValidateSQL_ById('idShokuzaiMeisho');
	
	//桁数チェック
	if (cfValidateZenkakuLength_ById('idShokuzaiMeisho', 50)==false){return false;}

	/*---------------------- */
	/* 基点日                */
	/*---------------------- */
    //日付妥当性チェック
    if (!cfValidateIsDate_ById('idKitenbiYear','idKitenbiMonth','idKitenbiDay')) {
        return false;
    }

    /*---------------------- */
    /* 未取得チェック        */
    /*---------------------- */
    //部門名
    if ($("#idBumonSelector").length) {
        if ($("#idBumonSelector").val() == "" || $("#idBumonSelector").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, "部門名"));
            $("#idBumonSelector").focus();
            return false;
        }
    }
    //仕入先名
    if ($("#idShiiresakiSelector").length) {
        if ($("#idShiiresakiSelector").val() == "" || $("#idShiiresakiSelector").val() == null) {
            alert(cfReplaceMessage(MSG_ERR001, "仕入先名"));
            $("#idShiiresakiSelector").focus();
            return false;
        }
    }

    return true;
}

<%
'************************************************************************
'*	JS関数名    : afIsIgnoreInputData
'*	機能概要    : 入力中データを無視するかどうか確認する
'*	引数        : 無し
'*	備考        : true：無視する、false：無視しない
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function afIsIgnoreInputData(vConfirmMessage) {
    if ($("#hidIsExistInputData").val()==='True') {
        
        //入力中データが存在する場合のみ確認する
        if (confirm(vConfirmMessage)) {
            <%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                $("#hidIsExistInputData").val('False');
            <%End If%>
            return true;
        }else {
            return false;
        }
    } else {
        return true;
    }
}

<%
'************************************************************************
'*	JS関数名    : asSetCookie
'*	機能概要    : クッキー保存処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asSetCookie() {
    csSetCookie("idHyojiKensu", $("#idHyojiKensu").val());                  //表示件数
    csSetCookie("idDisplayButton", $("#idDisplayButton").attr("checked"));  //入力補助
}

<%
'************************************************************************
'*	JS関数名    : asGetCookie
'*	機能概要    : クッキー取得処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asGetCookie() {
    //表示件数
    var xHyojiKensu
    xHyojiKensu = csGetCookie("idHyojiKensu");
    if (xHyojiKensu == '') {
        //Androidの場合、htmlのselectedでの指定が効かないのでここでセット
        xHyojiKensu = <%=P_CON_MAX_COUNT_DEFAULT%>
    }
    $("#idHyojiKensu").val(xHyojiKensu);

    //入力補助
    var xDisplayButton
    xDisplayButton = csGetCookie("idDisplayButton");
    if (xDisplayButton == '') {
        //htmlのcheckedでの指定が効かないのでここでセット
        xDisplayButton = "true";
    }
    $("#idDisplayButton").attr("checked", "true" == xDisplayButton)
}

<%
'************************************************************************
'*	JS関数名    : asUpdate
'*	機能概要    : 更新ボタン押下時処理(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】パラメータ不足対応を追加 by 吉村
'************************************************************************
%>
function asUpdate() {
    <%Select Case cfGetDeviceTypeWithoutOS()%>
    <%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
        //入力チェックNGの場合はイベントをキャンセルする
        if ($('#hidInputCheckNGFlag').val() == 'true') {
            return false;
        }
    <%End Select%>

    //更新確認メッセージ表示
    //更新してよろしいですか？
    if (!confirm('<%=MSG_COMF003 %>')) {
        return;
    }

	// 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()


	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                : '<% = apstrLogName %>'
		, intShoriMode              : <% = P_CON_SHORI_MODE_UPDATE %>     //処理モード
		, strCreateDateTime         : $('#hidCreateDateTime').val()
		, intTenpoCD                : <% = apintReqTenpoCD %>
		, intBumonCD                : $("#hidBumonCD").val()
		, intShiteiKamokuCD         : <% = apintReqShiteiKamokuCD %>
		, strKitembi                : $("#hidKitembi").val()              //基点日
		, strHatchuSoteibi          : '<% = apstrReqHatchuSoteibi %>'     //発注想定日
		, intSearchResultCount      : $('#idSearchResultCount').val()     //検索件数
	}
	asDebugShowMap(xDataMap)
    // Ajax実行
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asShowAfterSearchHeader"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case '<%=G_CON_RESULT_CODE_NG %>':	                // エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case '<%=P_CON_AJAX_RESULT_UPDATE_NODATA %>':	    // 更新対象データ無し
                    afShowMessage("<%= MSG_INF023%>");
                    break;
                case '<%=P_CON_AJAX_RESULT_UPDATE_DATE_PAST %>':    // 更新時日付跨ぎ
                    afShowMessage("<%= MSG_ERR048%>");
                    break;
                case '<%=P_CON_AJAX_RESULT_SEARCH_PARAMETER_SHORTNESS %>':  // パラメータ不足
                    asOnErrorParameterShortness(MSG_ERR022, MSG_ERR023);
                    break;
                default:	                                        // 正常終了
                    // 明細Divを表示化
                    $("#divMeisai").show();
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理

            //更新ボタン非表示
            $("img[name=imgCmdUpdate]").hide();
            $("#idUpdate").hide();

            //ヘッダ部日付HTMLをクリア
            $("#idHeaderDatePart").html('');

            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : afCheckInputHatchuryo
'*	機能概要    : 入力チェック(発注量、金額)
'*	引数        : vTarget       ：チェック対象セル(thisを渡す)
'*	            : vClassName    ：クラス名(横軸)
'*	            : vIdx_Y        ：インデックス(縦軸)
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 14.12.18 週間発注量制限機能追加 by 森川
'************************************************************************
%>
function afCheckInputHatchuryo(vTarget,vClassName,vIdx_X,vIdx_Y) {
    var xHatchuryoSeigensu  //発注量制限数
    var xShosuKeta          //小数桁
    var xWeeklyHatchuryo    //週間発注量

    //小数点チェック
    if (vTarget.value == '.') {
        alert("正しい数値を入力してください");
        return false;
    }

    //小数桁の設定
    //小数点発注 = 0 の場合、小数点不可であること
    //小数点発注 = 1 の場合、小数点1桁以内であること
    xShosuKeta = $('#idhidShosuHatchu_Y'+vIdx_Y).val();

    //(発注量)整数桁指定,小数桁指定を含んだ数値チェック
    if (!cfValidateIsNumeric2(vTarget,7,xShosuKeta)) {
        return false;
    }

    //発注量制限数チェック
    if ($('#idhidHatchuryoSeigensu_Y'+vIdx_Y).val() != 0) {
        //発注量制限数 <> 0 の場合、「入力数 <= WH_週間発注入力2014.発注量制限数」であること
        xHatchuryoSeigensu = Number($('#idhidHatchuryoSeigensu_Y'+vIdx_Y).val());
        if ($(vTarget).val() > xHatchuryoSeigensu) {
            csFocus($(vTarget));
            alert('発注数量は ' + xHatchuryoSeigensu + ' 以内で入力してください');
            return false;
        }
    }
    
    //週間発注量制限数チェック
    if ($('#idhidHatchuryoSeigensuWeekly_Y'+vIdx_Y).val() != 0) {
        //週間発注量制限数 <> 0 の場合、「入力数 <= WH_週間発注入力2014.週間発注量制限数」であること
        xHatchuryoSeigensu = Number($('#idhidHatchuryoSeigensuWeekly_Y'+vIdx_Y).val());
        //①発注締済量と他配送ﾊﾟﾀｰﾝ（or 単価変更前後）で入力された発注量をセット（自配送ﾊﾟﾀｰﾝの発注量を足した後に10で割るので10をかけておく）
        xWeeklyHatchuryo = (Number($('#idhidHatchuShimezumiryoWeekly_Y'+vIdx_Y).val()) + Number($('#idhidOtherHaisoPatternHatchuryo_Y'+vIdx_Y).val())) * 10;
        for (var xIdx = 0; xIdx < 7 ; xIdx ++){
        //②自配送ﾊﾟﾀｰﾝの一週間分の発注量を足す
            xWeeklyHatchuryo = xWeeklyHatchuryo + Number($('#idHatchuryo_X'+xIdx+'_Y'+vIdx_Y).val()) * 10;
        }
        xWeeklyHatchuryo = xWeeklyHatchuryo / 10  //③小数が入ると誤差が出るので10かけて足し算後に10で割る
        if (xWeeklyHatchuryo > xHatchuryoSeigensu) {
            csFocus($(vTarget));
            alert('週間発注数量は ' + xHatchuryoSeigensu + ' 以内で入力してください');
            return false;
        }
    }

    //(発注量)マイナスチェック
    if (!cfValidateMinus(vTarget)) {
        return false;
    }

    //(納品日毎の金額)整数桁指定,小数桁指定を含んだ数値チェック
    if (!cfValidateIsNumeric2($('#idHatchuKingaku_X'+vIdx_X+'_Y'+vIdx_Y).get(0),7,0)) {
        csFocus($(vTarget));
        return false;
    }

    return true;
}

<%
'************************************************************************
'*	JS関数名    : asUpdateWorkHatchuryo
'*	機能概要    : ワークを更新する
'*	引数        : vIdx_X        ：インデックス(横軸)
'*	            : vIdx_Y        ：インデックス(縦軸)
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
%>
function asUpdateWorkHatchuryo(vIdx_X,vIdx_Y) {

	var xDataMap = {
		  strLogName                            : "<% = apstrLogName %>"
		, intShoriMode                          : <%=P_CON_SHORI_MODE_UPDATE_WORK_HATCHURYO%>
		, strCreateDateTime                     : $("#hidCreateDateTime").val()
		, intTenpoCD                            : <% = apintReqTenpoCD %>                       //店舗CD
		, intBumonCD                            : $("#hidBumonCD").val()                        //部門CD
		, strKitembi                            : $("#hidKitembi").val()                        //基点日
		, intShiteiKamokuCD                     : <% = apintReqShiteiKamokuCD %>                //指定科目CD
		, strShokuzaiCDCsv                      : $('#idhidShokuzaiCD_Y'+vIdx_Y).val()          //食材CD
		, strGyoshaShokuzaiCDCsv                : $('#idhidGyoshaShokuzaiCD_Y'+vIdx_Y).val()    //業者食材CD
		, lngShiiresakiCDCsv                    : $('#idhidShiiresakiCD_Y'+vIdx_Y).val()        //仕入先CD
		, lngHaisoBumonCDCsv                    : $('#idhidHaisoBumonCD_Y'+vIdx_Y).val()        //配送部門CD
		, intHaisoPatternCDCsv                  : $('#idhidHaisoPatternCD_Y'+vIdx_Y).val()      //配送パターンCD
		, strKaishibiCsv                        : $('#idhidKaishibi_Y'+vIdx_Y).val()            //開始日
		, lngHatchuryoCsv                       : $('#idHatchuryo_X'+vIdx_X+'_Y'+vIdx_Y).val()  //発注量
		, strNohimbiCsv                         : vIdx_X                                        //納品日Index
        }

	
	asDebugShowMap(xDataMap);
    // Ajax実行
	csAspitLoad({
	    selector   : "#idDummy"
        ,name       : "asUpdateWorkHatchuryo"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case '<%=G_CON_RESULT_CODE_NG %>':	                // エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                default:	                            // 正常終了
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShokuzai]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "0":
	case "2":

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

	
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		
		
		break;
		
	//【範囲指定】
	case "3": 

		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');


		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【複数指定】
	case "1": 

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").hide();
		$("#txtSyokuzaiCode").show();
		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asShowOrderBookAddLayer
'*	機能概要    : OB設定(追加)押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'************************************************************************
%>
function asShowOrderBookAddLayer(vIdx) {
    <%Select Case cfGetDeviceTypeWithoutOS()%>
    <%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
        //入力チェックNGの場合はイベントをキャンセルする
        if ($('#hidInputCheckNGFlag').val() == 'true') {
            return false;
        }
    <%End Select%>

	// 明細Divをクリア
	$("#idLayer_OrderBookAddMeisai").html("");
	$("#idLayer_OrderBookAdd").hide();

    var xShokuzaiCD;    //企業食材CD
    var xShokuzaiMeisho;//企業食材名称
    xShokuzaiCD     = $('.clshidShokuzaiCD').eq(vIdx).val();  //企業食材CDをセット
    xShokuzaiMeisho = $('.clsShokuzaiMeisho').eq(vIdx).text();//企業食材名称をセット

    //レイヤのヘッダ部表示
    $('#idLayer_OrderBookAdd_ShokuzaiCD').text(xShokuzaiCD);        //企業食材CD
    $('#idLayer_OrderBookAdd_ShokuzaiMeisho').text(xShokuzaiMeisho);//企業食材名称

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                        : '<% = apstrLogName %>'
		, intShoriMode                      : <% = P_CON_SHORI_MODE_ORDERBOOK_HYOJI %>
		, intTenpoCD                        : <% = apintReqTenpoCD %>
		, intBumonCD                        : $("#hidBumonCD").val()
        , intReqHaisoKubun                  : '<%=apintReqHaisoKubun %>'
        , lngReqShiiresakiCD                : '<%=aplngReqShiiresakiCD %>'
	}
	asDebugShowMap(xDataMap)

    // Ajax実行
	csAspitLoad({
	    selector   : "#idLayer_OrderBookAddMeisai"
    ,name       : "asShowOrderBookAddLayer"
    ,procid     : "<%=SESSION("PROCID")%>"
    ,url        : "../thf110/meisai_layer_OrderBookAdd.asp"
    ,data       : xDataMap
    ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        var xHatchuBunruiMeisho;
        xHatchuBunruiMeisho = $("#idHacchuBunruiSelector_OrderBook_Add option:selected").text();

        switch (responseText) {
            case '<%=P_CON_AJAX_RESULT_ORDERBOOK_INSERT_FAILED %>': //オーダーブック登録失敗
                break;
            default:	                                            // 正常終了
                //レイヤ表示
                afShowLayer("idLayer_OrderBookAdd");
                break;
        }
    }
    ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        // ajaxエラー
        afShowMessage("<%= MSG_ERR057%>");
        <%If apblnConst_DebugMode Then%>
        // エラー内容をHTML表示
		$("#divMeisai").html(responseText);
        $("#divMeisai").show();
        <%End If%>
    }
    ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
        // ajaxWait画面非表示化
        afAjaxWaitHide();
    }
	});

}

<%
'************************************************************************
'*	JS関数名    : asDeleteOrderBook
'*	機能概要    : OB設定(削除)押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asDeleteOrderBook(vIdx) {
    <%Select Case cfGetDeviceTypeWithoutOS()%>
    <%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
        //入力チェックNGの場合はイベントをキャンセルする
        if ($('#hidInputCheckNGFlag').val() == 'true') {
            return false;
        }
    <%End Select%>

    //確認メッセージを表示
    if (!confirm($('#hidHatchuBunruiMeisho').val() + 'オーダーブックから削除しますが、よろしいですか？')) {
        return;
    }

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName          : '<% = apstrLogName %>'
		, intShoriMode        : <% = P_CON_SHORI_MODE_ORDERBOOK_DELETE %>
		, intTenpoCD          : <% = apintReqTenpoCD %>
		, intHatchuBunruiCD   : $("#hidHatchuBunruiCD").val()
		, strShokuzaiCD       : $('.clshidShokuzaiCD').eq(vIdx).val()
        , intShokuzaiIdx      : vIdx
	}
	asDebugShowMap(xDataMap)

    // Ajax実行
	csAspitLoad({
	    selector   : "#spanJyokenMessage"
        ,name       : "asDeleteOrderBook"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidResult").val()) {
                case '<%=P_CON_AJAX_RESULT_ORDERBOOK_DELETE_FAILED %>': //オーダーブック削除失敗
                    var xShokuzaiMeisho;
                    xShokuzaiMeisho = $('.clsShokuzaiMeisho').eq($("#hidShokuzaiIdx").val()).text();
                    afShowMessage('「' + xShokuzaiMeisho + '」のオーダーブックからの削除処理に失敗しました。');
                    break;
                default:	                                            // 正常終了
                    //削除ボタン非表示
                    $('.orderbook_delete').eq($("#hidShokuzaiIdx").val()).hide();

                    if ($('#hidDeletedShokuzaiCDCSV').val() != '') {
                        $('#hidDeletedShokuzaiCDCSV').val($('#hidDeletedShokuzaiCDCSV').val() + ',');
                    }
                    $('#hidDeletedShokuzaiCDCSV').val($('#hidDeletedShokuzaiCDCSV').val() + $('.clshidShokuzaiCD').eq($("#hidShokuzaiIdx").val()).val());
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});
}

<%
'************************************************************************
'*	JS関数名    : asOrderBookSetting
'*	機能概要    : OB設定(設定)押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
var sub_WinOrder
function asOrderBookSetting(vIdx) {

    <%Select Case cfGetDeviceTypeWithoutOS()%>
    <%Case G_CON_DEVICE_TABLET%>
        //入力チェックNGの場合はイベントをキャンセルする
        if ($('#hidInputCheckNGFlag').val() == 'true') {
            return false;
        }
    <%End Select%>

//アクションログ出力の為にAjax
	var xDataMap = {
		  intShoriMode        : <% = P_CON_SHORI_MODE_ORDERBOOK_SETTING %>
		, strShokuzaiCD       : $('.clshidShokuzaiCD').eq(vIdx).val()
	}
	asDebugShowMap(xDataMap)

    // Ajax実行
	csAspitLoad({
	    selector   : "#idDummyForActionLog"
        ,name       : "asOrderBookSetting"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
        }
	});

//tmfa20をポップアップ
    var target
    var option

    asWindowChkOrder();

    target = 'tmfa20';

	option = 'width=1010'               //幅
	option = option + ',height=685'     //高さ
	option = option + ',menubar=no'     //メニューバー
	option = option + ',toolbar=no'     //ツールバー
	option = option + ',scrollbars=yes' //スクロールバー
	option = option + ',resizable=yes'  //リサイズ
	option = option + ',status=no'      //ステータスバー
	option = option + ',location=no'    //アドレスバー

    sub_WinOrder = window.open("", target,option);
  
    // formを生成
    var form = document.createElement("form");
    form.action = '../../tm_order/tmfa20/default.asp';
    form.target = target;
    form.method = 'post';

    // input-hidden生成と設定
    var qs = [
              {type:'hidden',name:'hidStartMode',value:'2'}                                         //閉じるボタン表示
             ,{type:'hidden',name:'hidOB_KigyoCd',value:'<%=Session("wk_ComCd")%>'}                 //企業CD
             ,{type:'hidden',name:'hidOB_KsyokuzaiCd',value:$('.clshidShokuzaiCD').eq(vIdx).val()}  //企業食材CD
             ];

    for(var i = 0; i < qs.length; i++) {
        var ol = qs[i];
        var input = document.createElement("input");
        for(var p in ol) {
            input.setAttribute(p, ol[p]);
        }
        form.appendChild(input);
    }
  
    // formをbodyに追加して、サブミットする。その後、formを削除
    var body = document.getElementsByTagName("body")[0];
    body.appendChild(form);
    form.submit();
    body.removeChild(form);
}

<%
'************************************************************************
'*	JS関数名    : asWindowChkOrder
'*	機能概要    : オーダーブックマスタ(食材指定)画面を閉じる
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asWindowChkOrder()
{

	if (sub_WinOrder==null){
		return true;	
	}
	
	if (sub_WinOrder.closed){
		return true;
	}else{
		sub_WinOrder.close();
	}
	
	return true;
}

<%
'************************************************************************
'*  JS関数名    : onChange_Meisai_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
%>
function onChange_Meisai_MaxCount(vintMaxCount) {

    var xShoriMode
    if ($("#hidShoriMode").val() == '<%=P_CON_SHORI_MODE_SEARCH_ENTERD%>' || $("#hidShoriMode").val() == '<%=P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD%>') {
        xShoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD%>;
    } else {
        xShoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
    }

	// divMeisaiMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName                            : "<% = apstrLogName %>"
		, intShoriMode                          : xShoriMode
		, strCreateDateTime                     : $("#hidCreateDateTime").val()
		, intPageHoukou                         : 0
		, intMeisai_MaxCount                    : vintMaxCount
		, lngRcdNumber                          : 0
		, intHatchuBunruiTempoGyotaiKubun       : $("#hidHatchuBunruiTempoGyotaiKubun").val()     //発注分類店舗業態区分
		, intHatchuBunruiOrderBookSeigyoKubun   : $("#hidHatchuBunruiOrderBookSeigyoKubun").val() //発注分類オーダーブック制御区分
		, intHatchuBunruiCD                     : $("#hidHatchuBunruiCD").val()                   //発注分類CD
		, strDeletedShokuzaiCDCSV               : $("#hidDeletedShokuzaiCDCSV").val()             //オーダーブック削除済食材CD
		, intTenpoCD                            : <% = apintReqTenpoCD %>                         //店舗CD
		, intBumonCD                            : $("#hidBumonCD").val()                          //部門CD
		, intShiteiKamokuCD                     : <% = apintReqShiteiKamokuCD %>                  //指定科目CD
        , strHyojijunSql                        : afAjaxSearch_EscapeSJIS('<%=apHyojijunSql%>')   //表示順SQL
		, strKitembi                            : $("#hidKitembi").val()                          //基点日
		, strHatchuSoteibi                      : '<% = apstrReqHatchuSoteibi %>'                 //発注想定日
	}
	asReDisplay_Meisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asPageMove_Meisai
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'************************************************************************
%>
function asPageMove_Meisai(vObj) {
    <%Select Case cfGetDeviceTypeWithoutOS()%>
    <%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
        //入力チェックNGの場合はイベントをキャンセルする
        if ($('#hidInputCheckNGFlag').val() == 'true') {
            return false;
        }
    <%End Select%>

	var xintPageHoukou;
	var xlngRcdNumber = $("#hidMeisai_RcdNumber").val();
	switch (vObj.id) {
	case "imgMeisai_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidMeisai_MaxCount").val() - 0) * (-1);
		break;
	case "imgMeisai_PagePrev":
		xintPageHoukou = 2;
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
	
    var xShoriMode
    if ($("#hidShoriMode").val() == '<%=P_CON_SHORI_MODE_SEARCH_ENTERD%>' || $("#hidShoriMode").val() == '<%=P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD%>') {
        xShoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD%>;
    } else {
        xShoriMode = <%=P_CON_SHORI_MODE_PAGE_MOVE%>;
    }

	// divMeisaiMeisaiへのAjax呼出
	var xDataMap = {
		  strLogName                            : "<% = apstrLogName %>"
		, intShoriMode                          : xShoriMode
		, strCreateDateTime                     : $("#hidCreateDateTime").val()
		, intMeisai_PageHoukou                  : xintPageHoukou
		, intMeisai_MaxCount                    : $("#hidMeisai_MaxCount").val()
		, lngMeisai_RcdNumber                   : xlngRcdNumber
        , blnDisplayButton                      : $("#hidDisplayButton").val()
		, intHatchuBunruiTempoGyotaiKubun       : $("#hidHatchuBunruiTempoGyotaiKubun").val()     //発注分類店舗業態区分
		, intHatchuBunruiOrderBookSeigyoKubun   : $("#hidHatchuBunruiOrderBookSeigyoKubun").val() //発注分類オーダーブック制御区分
		, intHatchuBunruiCD                     : $("#hidHatchuBunruiCD").val()                   //発注分類CD
		, strDeletedShokuzaiCDCSV               : $("#hidDeletedShokuzaiCDCSV").val()             //オーダーブック削除済食材CD
		, intTenpoCD                            : <% = apintReqTenpoCD %>                         //店舗CD
		, intBumonCD                            : $("#hidBumonCD").val()                          //部門CD
		, intShiteiKamokuCD                     : <% = apintReqShiteiKamokuCD %>                  //指定科目CD
        , strHyojijunSql                        : afAjaxSearch_EscapeSJIS('<%=apHyojijunSql%>')   //表示順SQL
		, strKitembi                            : $("#hidKitembi").val()                          //基点日
		, strHatchuSoteibi                      : '<% = apstrReqHatchuSoteibi %>'                 //発注想定日
	}
	asReDisplay_Meisai(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_Meisai
'*  機能概要    : divMeisaiMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 15.10.2  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asReDisplay_Meisai(vDataMap) {

	// 明細Divをクリア
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow()

    // Ajax実行
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asReDisplay_Meisai"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf110/meisai_ajax.asp"
        ,data       : vDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>':	// タイムアウト
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case '<%=G_CON_RESULT_CODE_NG %>':	                // エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                default:	                                        // 正常終了
                    // 明細Divを表示化
                    $("#divMeisai").show();

                    //スクロール時の明細部を隠す
                    asAdjustLayout();

                    //IE8IE9用調整
                    asAdjustIE8_IE9()

                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : asDisplayLayer_Shokuzai
'*	機能概要    : レイヤ表示(食材)(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 14. 9.9  商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*  　　　　    : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'************************************************************************
%>
function asDisplayLayer_Shokuzai(vthis) {
    var xIdx;
    <%Select Case cfGetDeviceTypeWithoutOS()%>
    <%Case G_CON_DEVICE_TABLET,G_CON_DEVICE_SMARTPHONE%>
        //入力チェックNGの場合はイベントをキャンセルする
        if ($('#hidInputCheckNGFlag').val() == 'true') {
            return false;
        }
    <%End Select%>


    //食材コードをセット
    xIdx = $(".clsShokuzaiLink").index(vthis);  //インデックスをセット

	// ajaxWait画像を表示
	afAjaxWaitShow()

    //商品情報レイヤ個別機能処理URL
    var xUrl = "../thf110/meisai_layer_Shokuzai.asp"
    
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName                    : "<% = apstrLogName %>"
		, intShoriMode                  : '<% = P_CON_SHORI_MODE_SHOKUZAI_HYOJI %>'
		, strCreateDateTime             : $('#hidCreateDateTime').val()
		, intTenpoCD                    : <% = apintReqTenpoCD %>
		, intBumonCD                    : $("#hidBumonCD").val()
		, intTekiyoKubun                : $(".clshidTekiyoKubun").eq(xIdx).val()
		, strKitembi                    : $("#hidKitembi").val()                        //基点日
		, strShokuzaiCD                 : $(".clshidShokuzaiCD").eq(xIdx).val()
		, lngShiiresakiCD               : $(".clshidShiiresakiCD").eq(xIdx).val()
		, lngHaisoBumonCD               : $(".clshidHaisoBumonCD").eq(xIdx).val()
		, intHaisoPatternCD             : $(".clshidHaisoPatternCD").eq(xIdx).val()
		, intIndex                      : xIdx
		, blnShokuNoAnshin_DisplayFlag  : $('#hidShokuNoAnshin_DisplayFlag').val()
		, strGyoshaShokuzaiCD           : $(".clshidGyoshaShokuzaiCD").eq(xIdx).val()
		, strKaishibi                   : $(".clshidKaishibi").eq(xIdx).val()
	}

	asDebugShowMap(xDataMap)

    //引数:企業CD,店舗CD,店舗区分,店舗FC区分,食材CD,食材名称,業者CD,業者食材CD,個別機能処理URL,個別機能処理用引継変数
    csOpenSafetyFoodInfoLayer(<% =aplngLogonKigyoCd%>,<% =apintReqTenpoCD%>
                                ,<% =Trim(Session("wk_ComType"))%>, <% =apintTenpoFcKubun %>
                                , $(".clshidShokuzaiCD").eq(xIdx).val(), $(".clsShokuzaiMeisho").eq(xIdx).text()
                                , $(".clshidShiiresakiCD").eq(xIdx).val(), $(".clshidGyoshaShokuzaiCD").eq(xIdx).val()
                                , xUrl, xDataMap);


}

<%
'************************************************************************
'*	JS関数名    : asAdjustLayout
'*	機能概要    : レイアウト調整
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 3.28 新規作成 by 田坂
'************************************************************************
%>
function asAdjustLayout() {
    <%If cfGetDeviceTypeWithoutOS() = G_CON_DEVICE_PC Then%>
        var ua = navigator.userAgent;
        var isIE8 = ua.match(/msie [8.]/i);

        //明細部の高さを調整
        var jdivMeisaiOffset = $("#divMeisai").offset();
        var divMeisai_top;
        var idMeisaiTable_top;
        if ($('#idDivKensaku').css('display') != "none") {
            divMeisai_top = $("#idHeaderTable").height() +  $("#idDivKensaku").height();
            idMeisaiTable_top = $("#idHeaderTable").height() + $("#idDivKensaku").height() + $("#idFixedAreaMeisai").height();
        } else {
            divMeisai_top = $("#idHeaderTable").height();
            idMeisaiTable_top = $("#idHeaderTable").height() + $("#idFixedAreaMeisai").height();
        }

        $("#divMeisai").offset({
            top: divMeisai_top
            ,left: jdivMeisaiOffset.left
        });

        $("#idMeisaiTable").offset({
            top: idMeisaiTable_top
            ,left: jdivMeisaiOffset.left
        });

        //スクロール時の明細部を隠す
        $("#idDivKensaku").width($("#idMeisaiHeader").width()+15);
        $("#idtdMeisaiTop1").width($("#divMeisai").width());
        $("#idtdMeisaiTop2").width($("#idMeisaiHeader").width()-$("#idtdMeisaiTop1").width());
    <%End If%>
}

<%
'************************************************************************
'*	JS関数名    : asAdjustIE8_IE9
'*	機能概要    : IE8、IE9調整
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14. 3.28 新規作成 by 田坂
'************************************************************************
%>
function asAdjustIE8_IE9() {
    var ua = navigator.userAgent;
    var isIE8 = ua.match(/msie [8.]/i);
    var isIE9 = ua.match(/msie [9.]/i);

    if ((isIE8) || (isIE9)) {
        $(".cell_field").addClass('cell_field_IE8IE9');
        $(".cell_field_odd").addClass('cell_field_odd_IE8IE9');
    }
}

// -->
</script>
<%
End Sub
%>
