    <!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.4.15  本部単価,納品先,自社管理項目ﾌﾗｸﾞ追加 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'*              : Rev 17.8.22   No.17_039 セレクトボックス＆検索レイヤをselectbox_deferred版に差し替え by 松尾
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    'selectbox_deferred用の必要JavaScript定義INCLUDE
    Call csInclude_selectbox_deferred()	
%>


<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

<%'セレクトボックス用のdeferred'%>
var apDeferred_Kigyo;
var apDeferred_Chiku;
var apDeferred_Gyotai;
var apDeferred_Tenpo;
var apDeferred_Bumon;
var apDeferred_Shiiresaki;
var apDeferred_Kamoku;
var apDeferred_DaiChuBunrui;
<%'セレクトボックス関連で使用するグローバル変数'%>
var aplngFcMode = $("#idSelect_Common_Mode").val();
var aplngTenpoKubun = $("#idSelect_Common_TenpoKubun").val();
var apstrBaseDate = $("#idSelect_Common_KitenDay").val();
var $apselKigyo = $("#idKigyoSelector");
var $apselChiku = $("#idChikuSelector");
var $apselGyotai = $("#idGyotaiSelector");
var $apselTenpo = $("#idTenpoSelector");

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
	
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgFileHeader" :
				asjChangeHeaderData(4);
				break;
			case "imgDataHeader" :
				asjChangeHeaderData(1);
				break;
			case "imgDataMeisai" :
				asjChangeHeaderData(0);
				break;
			case "imgFileFooter" :
				asjChangeHeaderData(-4);
				break;
			case "imgReset" :	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize_PatternConfig(true);
				}
				break;				
			case "imgCmdUpdate" : <%'『更新』（コマンド）' %>
			    asjUpdate();
				break;
			case "imgCmdUseDLUpdate" : <%'『DL使用一括更新』（コマンド）'%>
				asUpdateUseDLConfig();
				break;
			case "imgBack" : <%'『戻る』（ボタン）' %>
				asBackToSelect();		
				break;
			case "imgDetailConfig" :<%'『詳細設定』（ボタン）' %>
				asjGoDetail();
				break;				
			case "imgOutputConfig" :<%'『定期出力設定』（ボタン）' %>
				asjGoConfigOutput();
				break;
			case "imgChushutsu" : <%'『抽出条件設定』（ボタン）' %>
				asjGoConfigCondition();		
				break;		
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdJoken]").show();
    $("img[name=imgCmdPattern]").show();
	$("img[name=imgCmdConvert]").show();
	$("img[name=imgCmdUpdateHistory]").show();
	$("img[name=imgCmdUpdate]").show();
	$("img[name=imgCmdUseDLUpdate]").show();
	// コマンド部の横幅調整
	csSetCommandWidth();

    
	<%'『実施する』or『実施しない』押下処理(ステップ４)'%>
	$("input[name=rdoDLOutput]").change(function(){
		asChangeOutputMode($(this).val());
    })	
    
    <%'出力間隔選択処理(ステップ４)'%>
	$("input[name=rdoOutputSpan]").change(function(){
		asChangeOutputSpan($(this).val());
    })
    
	<%'抽出区分選択処理(ステップ４)'%>
	$("input[name=rdoChushutsuKbn]").change(function(){
		asChangeChushutsuKbn($(this).val());
		asChangeFileName();
    })    

    <%'入力コード区分変更処理(ステップ５)' %>
 	$("input[name=rdoShokuzaiCodeSitei]").change(function(){
		asChangeShokuzaiCode($(this).val());
    })       
    asInitialize_PatternConfig(false);
    asjChangeHeaderData($("#hidHeaderData").val() - 0);

    
    $("input[name=rdoFileKbn]").change(function(){
		asChangeFileName();
    })

    $("input[name=rdoTenpoKbn]").change(function(){
		asChangeFileName();
    })
 
    $("#chkMikenpinIchiran").click(function(){
		asChangeFileKbn();
    })
    asChangeChushutsuKbn($("input[name=rdoChushutsuKbn]:checked").val());        
    asChangeFileName();
    asChangeFileKbn();
    asControlChushutsuKbn();
    
    <%'背景色についての説明文表示制御' %>
    if ($("#hidExistHonbuTankaFlg").val() == 1) {
		$("#txtHonbuTankaInfo").show();
    }

    <% If Request("hidStep") = 5 Then %>
        <%'
        '--------------------------------------------------------
        ' セレクトボックス(deferred版)用の初期設定
        '--------------------------------------------------------
        %>
        
        <%'セレクトボックス用の抽出条件関数'%>
        <%'・企業セレクトボックス用の抽出条件関数'%>
        var xCriteriaFactory_base = function() {
            return {"lngFcMode":aplngFcMode,"lngTenpoKubun":aplngTenpoKubun,"strBaseDate":apstrBaseDate};
        };
        <%'・地区＆業態＆科目＆食材大中分類セレクトボックス用の抽出条件関数'%>
        var xCriteriaFactory_with_kigyo = function() {
            var xData = xCriteriaFactory_base();
            if ($apselKigyo.length) {
                xData["lngKigyoCode"] = $apselKigyo.val();
            }
            return xData;
        };
        <%'・店舗セレクトボックス用の抽出条件関数'%>
        var xCriteriaFactory_for_tenpo = function() {
            var xData = xCriteriaFactory_base();
            var xKigyoValue = "0";
            if ($apselKigyo.length) {
                xKigyoValue = $apselKigyo.val();
            }
            var xChikuValue = $apselChiku.val();
            if (xChikuValue) {
                xChikuValue = xChikuValue.join(",");
            } else {
                xChikuValue = "0";
            }
            var xGyotaiValue = $apselGyotai.val();
            if (xGyotaiValue) {
                xGyotaiValue = xGyotaiValue.join(",");
            } else {
                xGyotaiValue = "0";
            }
            xData["lngKigyoCode"] = xKigyoValue;
            xData["strChikuPkey"] = xChikuValue;
            xData["strGyotaiPkey"] = xGyotaiValue;
            return xData;
        };
        <%'・部門セレクトボックス用の抽出条件関数'%>
        var xCriteriaFactory_for_bumon = function() {
            var xData = xCriteriaFactory_base();
            if ($apselKigyo.length) {
                xData["lngKigyoCode"] = $apselKigyo.val();
            }
            xData["strTenpoIndex"] = cfGetSelectValueForCriteria($apselTenpo);
            xData["blnDistinct"] = 1;
            return xData;
        };
        <%'・仕入先セレクトボックス用の抽出条件関数'%>
        var xCriteriaFactory_for_shiiresaki = function() {
            var xData = xCriteriaFactory_base();
            if ($apselKigyo.length) {
                xData["lngKigyoCode"] = $apselKigyo.val();
            }
            xData["strTenpoIndex"] = cfGetSelectValueForCriteria($apselTenpo);
            return xData;
        };
    
        <%'セレクトボックス用のdeferredを初期化'%>
        var xPreData = [{"value" : "0", "text" : "選択無し"}];
        <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
            apDeferred_Kigyo        = cfCreateSelectboxDeferred("kigyo", "#idKigyoSelector", "code", "name", xCriteriaFactory_base, $("#idKigyoSelector_InitValue").val().split(","), false, xPreData);
        <% End If %>
        <% If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
        apDeferred_Chiku        = cfCreateSelectboxDeferred("chiku", "#idChikuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, $("#idChikuSelector_InitValue").val().split(","), false, xPreData);
        apDeferred_Gyotai       = cfCreateSelectboxDeferred("gyotai", "#idGyotaiSelector", "pkey", "name", xCriteriaFactory_with_kigyo, $("#idGyotaiSelector_InitValue").val().split(","), false, xPreData);
        apDeferred_Tenpo        = cfCreateSelectboxDeferred("tenpo", "#idTenpoSelector", "index", "name", xCriteriaFactory_for_tenpo, $("#idTenpoSelector_InitValue").val().split(","), false, xPreData);
        <% End If %>
        apDeferred_Bumon        = cfCreateSelectboxDeferred("bumon", "#idBumonSelector", "codename", "name", xCriteriaFactory_for_bumon, $("#idBumonSelector_InitValue").val().split(","), false, xPreData);
        apDeferred_Shiiresaki   = cfCreateSelectboxDeferred("shiiresaki", "#idShiiresakiSelector", "code", "name", xCriteriaFactory_for_shiiresaki, $("#idShiiresakiSelector_InitValue").val().split(","), false, xPreData);
        apDeferred_Kamoku       = cfCreateSelectboxDeferred("kamoku", "#idKamokuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, $("#idKamokuSelector_InitValue").val().split(","), false, xPreData);
        apDeferred_DaiChuBunrui = cfCreateSelectboxDeferred("shokuzai_daichu_bunrui", "#idDaiChuBunruiSelector", "pkey", "name_daichu", xCriteriaFactory_with_kigyo, $("#idDaiChuBunruiSelector_InitValue").val().split(","), false, xPreData);
    
        <%'セレクトボックス用のchangeイベントに紐づけ'%>
        <% If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
        <%'
        '・店舗セレクトボックスの変更時
        '  ↓
        '・部門＆仕入先セレクトボックスを初期化
        '  ↓部門＆仕入先セレクトボックス初期化完了後
        '・ajaxWait画面非表示化
        '%>
        $("#idTenpoSelector").on("change", function() {
            <%'afAjaxWaitShow(); ※チカチカするので封印'%>
            csConsoleLog("#idTenpoSelector : onchange");
            $.when(apDeferred_Bumon(), apDeferred_Shiiresaki())
            .done(afAjaxWaitHide);
        });
        <%'
        '・地区セレクトボックス or 業態セレクトボックスの変更時
        '  ↓
        '・店舗セレクトボックスを初期化
        '  ↓店舗セレクトボックス初期化完了後
        '・店舗セレクト変更時処理を起動
        '%>
        $("#idChikuSelector, #idGyotaiSelector").on("change", function() {
            <%'afAjaxWaitShow(); ※チカチカするので封印'%>
            csConsoleLog("#idChikuSelector, #idGyotaiSelector : onchange");
            apDeferred_Tenpo()
            .then(function(){$apselTenpo.change()});
        });
        <% End If %>
        <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
        <%'
        '・企業セレクトボックスの変更時
        '  ↓
        '・地区＆業態＆科目＆食材大中分類セレクトボックスを初期化
        '  ↓上記のうち地区＆業態セレクトボックス初期化完了後
        '・店舗セレクトボックスを初期化
        '  ↓店舗セレクトボックス初期化完了後
        '・店舗セレクト変更時処理を起動
        '%>
        $("#idKigyoSelector").on("change", function() {
            <%'afAjaxWaitShow(); ※チカチカするので封印'%>
            csConsoleLog("#idKigyoSelector : onchange");
            $.when(
                 apDeferred_Kamoku()
                ,apDeferred_DaiChuBunrui()
                ,$.when(apDeferred_Chiku(), apDeferred_Gyotai())
                  .then(apDeferred_Tenpo)
                  .then(function(){$apselTenpo.change()})
            );
        });    
        <% End If %>

        <%'
        '--------------------------------------------------------
        ' 検索レイヤ(deferred版)の表示用
        '--------------------------------------------------------
        %>
        <% If Trim(Session("wk_ComType")) <> CON_TENPO Then %>
        <%'・地区'%>
        $(document).on("click", "#idChikuSearch", function () {
            csOpenSearchLayer(1, "chiku", "#idChikuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
        });
        <%'・業態'%>
        $(document).on("click", "#idGyotaiSearch", function () {
            csOpenSearchLayer(1, "gyotai", "#idGyotaiSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
        });
        <%'・店舗'%>
        $(document).on("click", "#idTenpoSearch", function () {
            csOpenSearchLayer(1, "tenpo", "#idTenpoSelector", "index", "name", xCriteriaFactory_for_tenpo, null, 350);
        });
        <% End If %>
        <%'・部門'%>
        $(document).on("click", "#idBumonSearch", function () {
            csOpenSearchLayer(1, "bumon", "#idBumonSelector", "codename", "name", xCriteriaFactory_for_bumon, null, 350);
        });
        <%'・仕入先'%>
        $(document).on("click", "#idShiiresakiSearch", function () {
            csOpenSearchLayer(1, "shiiresaki", "#idShiiresakiSelector", "code", "name", xCriteriaFactory_for_shiiresaki, null, 350);
        });
        <%'・科目'%>
        $(document).on("click", "#idKamokuSearch", function () {
            csOpenSearchLayer(1, "kamoku", "#idKamokuSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
        });
        <%'・食材大中分類'%>
        $(document).on("click", "#idDaiChuBunruiSearch", function () {
            csOpenSearchLayer(1, "shokuzai_daichu_bunrui", "#idDaiChuBunruiSelector", "pkey", "name", xCriteriaFactory_with_kigyo, null, 350);
        });

        <%'表示初期化処理 '%>
	    asChangeShokuzaiCode();
        <%'セレクトボックスの初期化 ※リセット時はsubmit()走ってるので初期化時のみ'%>
        <%'
        '・企業セレクトボックスがある場合
        '  →・企業セレクトボックスを初期化
        '      ↓企業セレクトボックス初期化完了後
        '    ・地区＆業態＆科目＆食材大中分類セレクトボックスを初期化
        '      ↓地区＆業態セレクトボックス初期化完了後
        '    ・店舗セレクトボックスを初期化
        '      ↓店舗セレクトボックス初期化完了後
        '    ・部門＆仕入先セレクトボックスボックスを初期化
        '      ↓部門＆仕入先セレクトボックス初期化完了後
        '    ・初期化処理完了フラグを立てる
        '      ↓
        '    ・ajaxWait画面非表示化
        '
        '・企業セレクトボックスがない場合
        '  →・地区＆業態＆科目＆食材大中分類セレクトボックスを初期化
        '      ↓地区＆業態セレクトボックス初期化完了後
        '    ・店舗セレクトボックスを初期化
        '      ↓店舗セレクトボックス初期化完了後
        '    ・部門＆仕入先セレクトボックスボックスを初期化
        '      ↓部門＆仕入先セレクトボックス初期化完了後
        '    ・初期化処理完了フラグを立てる
        '      ↓
        '    ・ajaxWait画面非表示化
        '
        '・企業＆地区＆業態＆店舗セレクトボックスがない場合
        '  →・部門＆仕入先＆科目＆食材大中分類セレクトボックスを初期化
        '      ↓一通りセレクトボックス初期化完了後
        '    ・初期化処理完了フラグを立てる
        '      ↓
        '    ・ajaxWait画面非表示化
        '%>
        agSelectboxDeferred_Initialized = false;
        <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
        apDeferred_Kigyo()
        .then(function() {
            return $.when(
                 apDeferred_Kamoku()
                ,apDeferred_DaiChuBunrui()
                ,$.when(apDeferred_Chiku(), apDeferred_Gyotai())
                  .then(apDeferred_Tenpo)
                  .then(function() {
                    return $.when(apDeferred_Bumon(), apDeferred_Shiiresaki());
                  })
                  .then(function(){
                    agSelectboxDeferred_Initialized = true;
                    csConsoleLog("selectbox : Initialized");
                    afAjaxWaitHide();
                  })
            );
        });
        <% ElseIf Trim(Session("wk_ComType")) <> CON_TENPO Then %>
        $.when(
             apDeferred_Kamoku()
            ,apDeferred_DaiChuBunrui()
            ,$.when(apDeferred_Chiku(), apDeferred_Gyotai())
              .then(apDeferred_Tenpo)
              .then(function() {
                return $.when(apDeferred_Bumon(), apDeferred_Shiiresaki());
              })
              .then(function(){
                agSelectboxDeferred_Initialized = true;
                csConsoleLog("selectbox : Initialized");
                afAjaxWaitHide();
              })
        );
        <% Else %>
        $.when(
             apDeferred_Bumon()
            ,apDeferred_Shiiresaki()
            ,apDeferred_Kamoku()
            ,apDeferred_DaiChuBunrui()
        )
        .then(function(){
            agSelectboxDeferred_Initialized = true;
            csConsoleLog("selectbox : Initialized");
            afAjaxWaitHide();
        });
        <% End If%>
    <% End If %>

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asInitialize_PatternConfig(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		document.frmConfig.hidResetFlg.value = 1;
		document.frmConfig.hidStep.value = 5;
		document.frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
		document.frmConfig.submit();		
	}
	<%'クッキー値の適用 '%>

	<%'表示制御 '%>
	asChangeShokuzaiCode();
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdJoken]").show();
		$("img[name=imgCmdPattern]").show();
		$("img[name=imgCmdConvert]").show();
		$("img[name=imgCmdDownload]").hide();
		$("img[name=imgCmdUpdateHistory]").show();
		$("img[name=imgCmdUpdate]").show();
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}


<%'
'************************************************************************
'*	Javascript関数名: asjToggleTree
'*	機能概要		: ツリーのトグル処理
'*	引数			: vKey：グループ特定用キー
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asjToggleTree(vKey) {
	$(".group_"+vKey).toggle();
}

<%'
'************************************************************************
'*  JS関数名    : asPatternEdit
'*  機能概要    : 編集ボタン押下処理(ajax)
'*  引数        : vPatternCd     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asPatternEdit(vPatternCd) {
	frmConfig.hidStep.value = 2;
	frmConfig.hidPatternShoriMode.value = 1;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.hidPatternCd.value = vPatternCd;
	$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
	
	frmConfig.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asPatternCopy
'*  機能概要    : 複写ボタン押下処理(ajax)
'*  引数        : vPatternCd     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asPatternCopy(vPatternCd) {
	frmConfig.hidStep.value = 2;
	frmConfig.hidPatternShoriMode.value = 2;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.hidPatternCd.value = vPatternCd;
	frmConfig.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asPatternDelete
'*  機能概要    : 削除ボタン押下処理(ajax)
'*  引数        : vVal     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asPatternDelete(vPatternCd,vIdx) {

	if (afGetUseDLPatternList() == vIdx) {
		alert("DL使用パターンは一つ以上必要です。");
		return false;
	}

	if (!confirm(MSG_COMF004)) {
		return;
	}
	frmConfig.hidStep.value = 1;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.hidPatternShoriMode.value = 3;
	frmConfig.hidPatternCd.value = vPatternCd;
	frmConfig.submit();
}
<%'
'************************************************************************
'*	Javascript関数名: asBackToSelect
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asBackToSelect() {
	if (frmConfig.hidStep.value == 2) {
		if (!confirm("入力中のパターン設定は廃棄されます。宜しいですか？")) {
			return false;
		}
		frmConfig.hidStep.value = 1;
		frmConfig.hidPatternShoriMode.value = 0;
	} else if (frmConfig.hidStep.value == 3) {
		if (asCheckPatternDetail() == false) {
			return false;
		}
		frmConfig.hidStep.value = 2;
	} else if (frmConfig.hidStep.value == 4) {
		if (asCheckOutputConfigData() == false) {
			return false;
		}		
		frmConfig.hidStep.value = 3;
	} else if (frmConfig.hidStep.value == 5) {
		if (frmConfig.hidComType.value == "<%=CON_TENPO %>") {
			if (asCheckOutputConfigData() == false) {
				return false;
			}		
			frmConfig.hidStep.value = 3;
		} else {
			if (asjCheckUpdate() == false) {
				return false;
			}
			frmConfig.hidStep.value = 4;
		}
	}
	$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
	frmConfig.hidBackFlg.value = 1;
	frmConfig.submit();
}

<%'
'************************************************************************
'*	Javascript関数名: asjChoiceColumn
'*	機能概要		: 追加ボタン押下時の処理
'*	引数			: vIdx：選択元項目INDEX
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asjChoiceColumn(vIdx) {
	var xColFixType			= $("#hidColFixType_" + vIdx).val();
	var xColName			= $("#hidColName_" + vIdx).val();
	var xColType			= $("#hidColType_" + vIdx).val();
	var xColFormatTarget	= $("#hidFormatTarget_" + vIdx).val();
	var xColLength			= $("#hidColLength_" + vIdx).val();
	var xColScale			= $("#hidColScale_" + vIdx).val();
	var xColHasuFlg			= $("#hidColHasuFlg_" + vIdx).val();
	var xAddCount			= $("#hidAddCount").val() - 0;
	var xHeaderData			= $("#hidHeaderData").val() - 0;
	var xHonbuTankaFlg		= $("#hidHonbuTankaFlg_" + vIdx).val();
	var xJishaKanriFlg		= $("#hidJishaKanriFlg_" + vIdx).val();
	var xNohinsakiFlg		= $("#hidNohinsakiFlg_" + vIdx).val();
	var xClassName	
	if (xHonbuTankaFlg == 1) {
		var xClone = $("#tbodyAddBase_Honbu > *").clone();
	} else {
		var xClone = $("#tbodyAddBase > *").clone();
	}
	<%'行%>
	switch (xHeaderData) {
	case 4:
		xClone.addClass("rowFileHeader");
		break;
	case 1:
		xClone.addClass("rowDataHeader");
		break;
	case 0:
		xClone.addClass("rowDataMeisai");
		break;
	case -4:
		xClone.addClass("rowFileFooter");
		break;
	}	
	
	<%'項目順%>
	xClone.find(".txtOrder_" + xHeaderData).prop("disabled",false)
										   .attr("name","txtAddOrder_"+xAddCount)
										   .attr("id","txtAddOrder_"+xAddCount)
										   .val(asjGetNextOrder());
	<%'項目名%>
	xClone.find(".ColName").html(xColName);
	xClone.find(".hidViewColName").attr("name","hidAddViewColName_"+xAddCount)
								  .attr("id","hidAddViewColName_"+xAddCount)
								  .val(xColName);
	<%'項目型%>
	xClone.find(".hidColType").attr("name","hidAddColType_"+xAddCount)
							  .attr("id","hidAddColType_"+xAddCount)
							  .val(xColType);
	<%'項目区分%>
	xClone.find(".hidIsHeaderData").attr("name","hidAddIsHeaderData_"+xAddCount)
								   .attr("id","hidAddIsHeaderData_"+xAddCount)
								   .val(xHeaderData);	
	<%'固定区分%>
	xClone.find(".hidColFixType").attr("name","hidAddColFixType_"+xAddCount)
								 .attr("id","hidAddColFixType_"+xAddCount)
								 .val(xColFixType);
	<%'ﾌｫｰﾏｯﾄ対象%>
	xClone.find(".hidFormatTarget").attr("name","hidAddFormatTarget_"+xAddCount)
								   .attr("id","hidAddFormatTarget_"+xAddCount)
								   .val(xColFormatTarget);
	<%'出力桁数%>
	xClone.find(".hidColLength").attr("name","hidAddColLength_"+xAddCount)
								.attr("id","hidAddColLength_"+xAddCount)
								.val(xColLength);
	<%'出力小数点桁数%>
	xClone.find(".hidColScale").attr("name","hidAddColScale_"+xAddCount)
							   .attr("id","hidAddColScale_"+xAddCount)
							   .val(xColScale);
	<%'端数処理表示ﾌﾗｸﾞ%>
	xClone.find(".hidColHasuFlg").attr("name","hidAddHasuFlg_"+xAddCount)
								 .attr("id","hidAddHasuFlg_"+xAddCount)
								 .val(xColHasuFlg);
	<%'本部単価項目ﾌﾗｸﾞ' %>
	xClone.find(".hidHonbuTanka").attr("name","hidAddHonbuTankaFlg_"+xAddCount)
								 .attr("id","hidAddHonbuTankaFlg_"+xAddCount)
								 .val(xHonbuTankaFlg);	
	<%'自社管理項目ﾌﾗｸﾞ' %>
	xClone.find(".hidJishaKanri").attr("name","hidAddJishaKanriFlg_"+xAddCount)
								 .attr("id","hidAddJishaKanriFlg_"+xAddCount)
								 .val(xJishaKanriFlg);	
	<%'納品先項目ﾌﾗｸﾞ' %>
	xClone.find(".hidNohinsaki").attr("name","hidAddNohinSakiFlg_"+xAddCount)
							    .attr("id","hidAddNohinSakiFlg_"+xAddCount)
							    .val(xNohinsakiFlg);	
	
	<%'追加する%>
	$("#tbodyChoiceList").append(xClone);
	$("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}

<%
'************************************************************************
'*	Javascript関数名: asjGetNextOrder
'*	機能概要		: 次の項目順取得
'*	引数			: なし
'*	戻り値			: 次の項目順
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'*                  : Rev 19.7.24 No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 藤本
'************************************************************************
%>
function asjGetNextOrder() {
	var xValue = 0;
	var xHeaderData			= $("#hidHeaderData").val() - 0;
	$(".txtOrder_" + xHeaderData).each(function() {
		var xTmp = parseInt($(this).val());
		if (!isNaN(xTmp)) {
			if (xValue < xTmp) {
				xValue = xTmp;
			}
		}
	});
	xValue += 10;
	if (xValue > 9999) {
		xValue = 9999;
	}
	
	return xValue;
}
<%
'************************************************************************
'*	Javascript関数名: asjChangeHeaderData
'*	機能概要		: 選択中のﾍｯﾀﾞﾃﾞｰﾀ区分に応じた表示切替
'*	引数			: xValue:4(ファイルヘッダ),1(伝票ヘッダ),0(明細),-4(ファイルフッタ)
'*	戻り値			: なし
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'************************************************************************
%>
function asjChangeHeaderData(xValue) {
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				return false;
			}
		}
	}
	
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		if ($("#txtAddOrder_" + xIdx).size() > 0) {
			<%'項目順の数値チェック（空白は許可）%>
			xVal = $("#txtAddOrder_" + xIdx).val();
			if (xVal != "") {
				if (!cfValidateIsNumeric_ById("txtAddOrder_" + xIdx)) {
					return false;
				}
			}
		}
	}
	$("#hidHeaderData").val(xValue)
	$("#imgFileHeader").attr("src", "<% = G_CON_IMG_BTN_FILE_HEADER_OFF %>");
	$("#imgDataHeader").attr("src", "<% = G_CON_IMG_BTN_DATA_HEADER_OFF %>");
	$("#imgDataMeisai").attr("src", "<% = G_CON_IMG_BTN_DATA_MEISAI_OFF %>");
	$("#imgFileFooter").attr("src", "<% = G_CON_IMG_BTN_FILE_FOOTER_OFF %>");

	var elum = $("#Koumoku_Honbu");
	if (elum[0] != undefined) {
		elum[0].className = "txtNum4 txtOrder_" + xValue; 	
	}

	elum = $("#Koumoku");
	if (elum[0] != undefined) {
		elum[0].className = "txtNum4 txtOrder_" + xValue; 	
	}


	switch (xValue) {
	case 4:
		$(".rowFileHeader").show();
		$(".rowDataHeader").hide();
		$(".rowDataMeisai").hide();
		$(".rowFileFooter").hide();
		$("#imgFileHeader").attr("src", "<% = G_CON_IMG_BTN_FILE_HEADER_ON %>");
		break;
	case 1:
		$(".rowFileHeader").hide();
		$(".rowDataHeader").show();
		$(".rowDataMeisai").hide();
		$(".rowFileFooter").hide();
		$("#imgDataHeader").attr("src", "<% = G_CON_IMG_BTN_DATA_HEADER_ON %>");
		break;
	case 0:
		$(".rowFileHeader").hide();
		$(".rowDataHeader").hide();
		$(".rowDataMeisai").show();
		$(".rowFileFooter").hide();
		$("#imgDataMeisai").attr("src", "<% = G_CON_IMG_BTN_DATA_MEISAI_ON %>");
		break;
	case -4:
		$(".rowFileHeader").hide();
		$(".rowDataHeader").hide();
		$(".rowDataMeisai").hide();
		$(".rowFileFooter").show();
		$("#imgFileFooter").attr("src", "<% = G_CON_IMG_BTN_FILE_FOOTER_ON %>");
		break;
	}

}

<%
'************************************************************************
'*	Javascript関数名: asjGoDetail
'*	機能概要		: 詳細設定ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
var G_CON_DL_PATTEN_COLUMNS_MAX = <% = G_CON_DL_PATTEN_COLUMNS_MAX %>;

function asjGoDetail() {
	<%'項目数チェック'%>
	if (afCheckColNumber() == false) {
		return false;
	}
	frmConfig.hidStep.value = 3;
	frmConfig.hidShoriMode.value= "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.submit();
}
<%
'************************************************************************
'*	Javascript関数名: afCheckColNumber
'*	機能概要		: ﾊﾟﾀｰﾝ詳細項目数チェック
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function afCheckColNumber() {
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				return false;
			}
		}
	}
	
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		if ($("#txtAddOrder_" + xIdx).size() > 0) {
			<%'項目順の数値チェック（空白は許可）%>
			xVal = $("#txtAddOrder_" + xIdx).val();
			if (xVal != "") {
				if (!cfValidateIsNumeric_ById("txtAddOrder_" + xIdx)) {
					return false;
				}
			}
		}
	}
	var xCount = 0;
	xCount += $("#hidPatternDetailListCnt").val() - 0;
	xCount += $("#hidAddCount").val() - 0;
	xCount -= $("#hidRemoveCount").val() - 0;
	if (xCount == 0) {
		alert(MSG_ERR008_2);
		return false;
	}
	if (xCount > G_CON_DL_PATTEN_COLUMNS_MAX) {
		alert(cfReplaceMessage(MSG_ERR011, "項目", G_CON_DL_PATTEN_COLUMNS_MAX));
		return false;
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjRemoveColumn
'*	機能概要		: 解除ボタン押下時の処理(追加分を除去）
'*	引数			: vObj：削除ボタンオブジェクト
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asjRemoveColumn(vObj) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	var xTrObj = vObj.parentNode.parentNode;
	var xTbodyObj = vObj.parentNode.parentNode.parentNode;
	$(xTrObj).html("")
	xTbodyObj.removeChild(xTrObj);
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjDeletePatternMeisai
'*	機能概要		: 解除ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asjDeletePatternMeisai(vIdx) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	<%'削除フラグを立てる %>
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	<%'隠す %>
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}

<%
'************************************************************************
'*	Javascript関数名: asGoConfigOutput
'*	機能概要		: 小数変更時処理
'*	引数			: vIdx：行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeScale(vIdx) {
	var xVal = $("#txtColScale_" + vIdx).val();
	if (xVal == null) {
		return false;
	}
	xVal = parseInt(xVal) + 1;
	if (1 <= xVal && xVal <= 5) {
		$("#hidFractionKeta_" + vIdx).val(xVal);
		if ($("#hidFractionKbn_" + vIdx).val() == 0) {
			$("#hidFractionKbn_" + vIdx).val(2);
		}
	}  else {
		$("#hidFractionKeta_" + vIdx).val(0);
		$("#hidFractionKbn_" + vIdx).val(0);
	}

}

<%
'************************************************************************
'*	Javascript関数名: asGoConfigOutput
'*	機能概要		: 定期出力設定ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asjGoConfigOutput() {
	if (asCheckPatternDetail() == false) {
		return false;
	}
	frmConfig.hidStep.value = 4;
	
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";

	frmConfig.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asCheckPatternDetail
'*	機能概要		: パターン詳細設定入力チェック
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asCheckPatternDetail() {
	<%'項目数チェック'%>
	if (afCheckColNumber() == false) {
		return false;
	}
	<%'ダウンロードパターン名の入力チェック'%>
	if (!cfValidateIsBlank_ById("txtDLPatternName","ダウンロードパターン名")) {
		$("#txtDLPatternName").get()[0].focus();
		return false;
	}
	if (!cfValidateZenkakuLength_ById("txtDLPatternName",50)) {
		$("#txtDLPatternName").get()[0].focus();
		return false;
	}	
	<%'ダウンロードファイル名の入力チェック（空白は許可）'%>
	cfValidateSQL_ById("txtDLFileName");
	if (!cfValidateZenkakuLength_ById("txtDLFileName",50)) {
		$("#txtDLFileName").get()[0].focus();
		return false;
	}	
	<%'説明の入力チェック'%>
	cfValidateSQL_ById("txtManual");
	if (!cfValidateZenkakuLength_ById("txtManual",100)) {
		$("#txtManual").get()[0].focus();
		return false;
	}		
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）'%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				$("#txtOrder_" + xIdx).get()[0].focus();
				return false;
			}
		}
		<%'ヘッダ項目名の入力チェック（空白は許可）'%>
		cfValidateSQL_ById("txtHeadColName_" + xIdx);
		if (!cfValidateZenkakuLength_ById("txtHeadColName_" + xIdx,30)) {
			$("#txtHeadColName_" + xIdx).get()[0].focus();
			return false;
		}			
		<%'整数桁が文字型の場合のチェック'%>
		xVal = $("#selColType_" + xIdx).val();
		if (xVal == 1) {
			if ($("#txtColScale_" + xIdx).val() != "") {
				<%'文字型の場合、小数桁数は入力できません。%>
				alert(MSG_ERR018);
				$("#selColType_" + xIdx).get()[0].focus();
				return false;
			}
		} else {
		    <%'整数桁の必須チェック'%>
		    if ($("#txtColLength_" + xIdx).val() == "") {
			    if ($("#txtColScale_" +xIdx).val() != "") {
				    alert("桁数を入力してください。");
				    $("#txtColLength_" + xIdx).get()[0].focus();
				    return false;
			    }			
		    }
		}
		<%'整数桁の数値チェック'%>
		if (!cfValidateIsNumeric_ById("txtColLength_" + xIdx)) {
			$("#txtColLength_" + xIdx).get()[0].focus();
			return false;
		}
		if (!cfValidateMinus_ById("txtColLength_" + xIdx)) {
			$("#txtColLength_" + xIdx).get()[0].focus();
			return false;		
		}
		if (!cfValidateIsNumeric_ById("txtColScale_" + xIdx)) {
			$("#txtColScale_" + xIdx).get()[0].focus();
			return false;
		}
		<%'小数点以下端数処理の必須チェック'%>
		if ($("#hidFractionKeta_" + xIdx).val() == 0) {
			if ($("#hidFractionKbn_" +xIdx).val() != 0) {
				alert("小数点以下端数処理方法を選択してください。");
				$("#hidFractionKeta_" + xIdx).get()[0].focus();
				return false;
			}			
		} else {
			if ($("#hidFractionKbn_" + xIdx).val() == 0) {
				alert("小数点以下端数桁数を選択してください。");
				$("#hidFractionKbn_" + xIdx).get()[0].focus();
				return false;
			}
		}
		<%'固定値の入力チェック（空白は許可）'%>
		if ($("#hidViewColName_" + xIdx).val() == "ダミー項目") {
			cfValidateSQL_ById("txtColFixValue_" + xIdx);
			if (!cfValidateZenkakuLength_ById("txtColFixValue_" + xIdx,30)) {
				$("#txtColFixValue_" + xIdx).get()[0].focus();
				return false;
			}
		} else {
			<%'集計チェック' %>
			if ($("#chkIsSummary_" + xIdx).val() != undefined && $("#chkIsSummary_" + xIdx).get()[0].checked == true) {
				if (xVal == 1) {
					<%'文字型の場合、集計できません。'%>
					alert(MSG_ERR017);
					$("#selColType_" + xIdx).get()[0].focus();
					return false;
				}
			}				
		}
	}
}
<%
'************************************************************************
'*	Javascript関数名: asChangeOutputMode
'*	機能概要		: 定期出力是非選択時の表示制御
'*	引数			: vVal：実施しない  : 0
'*                  :       実施する    : 1
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeOutputMode(vVal) {
    asChangeOutputSpan($("input[name=rdoOutputSpan]:checked").val());
  
	if (vVal == 0) {
		$("input[name=rdoOutputSpan]").prop("disabled",true);
		$("#selOutputTime_M").prop("disabled",true);
		$("#selOutputTime_H").prop("disabled",true);
		$("#idSelYear_From").prop("disabled",true);
		$("#idSelMonth_From").prop("disabled",true);
		$("#idSelDay_From").prop("disabled",true);
		$("input[name=rdoChushutsuKbn]").prop("disabled",true);
		$("input[name=rdoEmptyFileKbn]").prop("disabled",true);
		$("input[name=rdoFileConfig]").prop("disabled",true);
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#selOutputSpan_WeekDate").prop("disabled",true);
		$("input[name=rdoFileKbn]").prop("disabled",true);
		$("input[name=rdoTenpoKbn]").prop("disabled",true);
		$("#chkMikenpinIchiran").prop("disabled",true);
		
	} else {
		$("#idSelYear_From").prop("disabled",false);
		$("#idSelMonth_From").prop("disabled",false);
		$("#idSelDay_From").prop("disabled",false);
		$("input[name=rdoChushutsuKbn]").prop("disabled",false);
		$("input[name=rdoEmptyFileKbn]").prop("disabled",false);
		$("input[name=rdoFileConfig]").prop("disabled",false);

		$("input[name=rdoTenpoKbn]").prop("disabled",false);
		if ($("#hidMikenpinDisplayConfig").val() == 2) {
			$("input[name=rdoOutputSpan]").prop("disabled",false);
		} else {
			$("#rdoOutputSpan_Date").prop("disabled",false);
			$("#rdoOutputSpan_WeekDate").prop("disabled",false);
			$("#rdoOutputSpan_Everyday").prop("disabled",false);
		}
		
		if ($("#hidGaibuServerRenkeiFlg").val() == 0) {
			$("input[name=rdoFileKbn]").prop("disabled",false);
		} else {
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").prop("disabled",false);
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_CREATE %>").prop("disabled",false);
		}
		asChangeFileKbn();  				
		asChangeChushutsuKbn($("input[name=rdoChushutsuKbn]:checked").val());


	}
	asControlChushutsuKbn();
}

<%
'************************************************************************
'*	Javascript関数名: asChangeOutputSpan
'*	機能概要		: 出力間隔選択時の処理
'*	引数			: vVal：毎月    : 1
'*                  :       毎週    : 2
'*                  :       毎日    : 3
'*					:		手動のみ: 4
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeOutputSpan(vVal) {

	if (vVal != "4" && $("#hidMikenpinDisplayConfig").val() == 2) {
		$("#chkMikenpinIchiran").prop("disabled",false);	
	}
	switch (vVal) {
	case "1":
		$("#selOutputSpan_Date").prop("disabled",false);
		$("#selOutputSpan_WeekDate").prop("disabled",true);
		$("#selOutputTime_M").prop("disabled",false);
		$("#selOutputTime_H").prop("disabled",false);		
		break;
	case "2":
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#selOutputSpan_WeekDate").prop("disabled",false);
		$("#selOutputTime_M").prop("disabled",false);
		$("#selOutputTime_H").prop("disabled",false);		
		break;
    case "3":
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#selOutputSpan_WeekDate").prop("disabled",true);
		$("#selOutputTime_M").prop("disabled",false);
		$("#selOutputTime_H").prop("disabled",false);		
		break;
	case "4":
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#selOutputSpan_WeekDate").prop("disabled",true);
		$("#chkMikenpinIchiran").prop("checked",true);		
		$("#chkMikenpinIchiran").prop("disabled",true);
		$("#selOutputTime_M").prop("disabled",true);
		$("#selOutputTime_H").prop("disabled",true);
		asChangeFileKbn();
		break;
	}
    
}

<%
'************************************************************************
'*	Javascript関数名: asChangeFileKbn
'*	機能概要		: ファイル作成区分変更時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeFileKbn() {
	switch ($("input[name=chkMikenpinIchiran]:checked").val()) {
	case "1":

		$("#rdoTenpoKbn_<% = P_CON_FLG_CREATE_FILE_TENPOBETSU %>").prop("checked",true);
		$("input[name=rdoTenpoKbn]").prop("disabled", true);
		asChangeFileName();
		break;
	default:
		if ($("input[name=rdoDLOutput]:checked").val() == 1 ) {
			$("input[name=rdoTenpoKbn]").prop("disabled", false);		
		}

	
		break;
	}
}

<%
'************************************************************************
'*	Javascript関数名: asChangeChushutsuKbn
'*	機能概要		: 抽出区分選択時の処理
'*	引数			: vVal：更新分のみ		: 1
'*                  :       最新買掛済分	: 2
'*                  :       修正不可伝票区分: 3
'*                  :       未買掛締分		: 4
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeChushutsuKbn(vVal) {

	switch (vVal) {
	case "1":
	case "3":
		if ($("input[name=rdoDLOutput]:checked").val() == 1 )	 {		
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").prop("disabled",true);
			$("#lblFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").css("color","gray");
			if ($("#hidGaibuServerRenkeiFlg").val() == 0) {
				$("#rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>").prop("disabled",false);
				$("#lblFileKbn_<% = P_CON_KBN_FILE_ADD %>").css("color","black");	
			}
		}
		if ($("#hidGaibuServerRenkeiFlg").val() == 1) {
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>").prop("disabled",true);
			$("#lblFileKbn_<% = P_CON_KBN_FILE_ADD %>").css("color","gray");		
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_CREATE %>").prop("checked",true);	
		}
		if ($("#rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").prop("checked") == true) { 
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>").prop("checked",true);
		}
		break;
	case "2":
	case "4":
		if ($("input[name=rdoDLOutput]:checked").val() == 1 )	 {
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>").prop("disabled",true);
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").prop("disabled",false);
		}
		if ($("#rdoFileKbn_<% = P_CON_KBN_FILE_ADD %>").prop("checked") == true) { 
			$("#rdoFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").prop("checked",true);
		}
		$("#lblFileKbn_<% = P_CON_KBN_FILE_UPDATE %>").css("color","black");
		$("#lblFileKbn_<% = P_CON_KBN_FILE_ADD %>").css("color","gray");		
		break;
	}
}

<%
'************************************************************************
'*	Javascript関数名: asControlChushutsuKbn
'*	機能概要		: 抽出区分初期制御処理（ステップ４）
'*	引数			:
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asControlChushutsuKbn() {
	if ($("#hidSaishinKaikakeSumiFlg").val() == 1) {
		$("#rdoChushutsuKbn_1").prop("disabled",true);
		$("#rdoChushutsuKbn_3").prop("disabled",true);
		$("#rdoChushutsuKbn_4").prop("disabled",true);
		
	}
}

<%
'************************************************************************
'*	Javascript関数名: asChangeFileName
'*	機能概要		: ファイル名変更処理（ステップ４）
'*	引数			:
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asChangeFileName() {
	if ($("input[name=rdoFileKbn]:checked").val() == "<% = P_CON_KBN_FILE_CREATE %>") {
		if($("input[name=rdoTenpoKbn]:checked").val() == "0") {
			$("#lblFileName").text($("input[name=txtDLFileName]").val() + "_9999_YYYYMMDDhhmmss");
		} else {
			$("#lblFileName").text($("input[name=txtDLFileName]").val() + "_YYYYMMDDhhmmss");
		}
	} else {
		if($("input[name=rdoTenpoKbn]:checked").val() == "0") {
			$("#lblFileName").text($("input[name=txtDLFileName]").val() + "_9999");
		} else {
			$("#lblFileName").text($("input[name=txtDLFileName]").val());
		}
	}

}

<%
'************************************************************************
'*	Javascript関数名: asGoConfigCondition
'*	機能概要		: 抽出条件設定ボタン押下時の処理
'*	引数			:
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asjGoConfigCondition() {
	var xComType = <%=Trim(Session("wk_ComType")) %>;
	if (xComType == "<%=CON_TENPO %>" ) {
		<%'パターン詳細設定入力チェック' %>
		if (asCheckPatternDetail() == false) {
			return false;
		}	
	}
	<%'定期出力設定入力チェック' %>
	if (asCheckOutputConfigData() == false) {
		return false;
	}
	frmConfig.hidStep.value = 5;

	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";

	frmConfig.submit();
}

<%
'************************************************************************
'*	Javascript関数名: asCheckOutputConfigData
'*	機能概要		: 定期出力設定入力チェック
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14.12.3 新規作成 by 末永
'************************************************************************
%>
function asCheckOutputConfigData() {
    <%'定期出力実施時は入力チェックを実行'%>
	if ($("*[name=rdoDLOutput]:checked").val() == 1) {
		<%'出力間隔の必須チェック（日指定）'%>
		if ($("*[name=rdoOutputSpan]:checked").val() == 1) {
			if ($("#selOutputSpan_Date").val() == -1) {
			    alert("日付を指定してください。");
			    return false;
			}
	    }
	    <%'出力間隔の必須チェック（曜日指定）'%>
	    if ($("*[name=rdoOutputSpan]:checked").val() == 2) {
			if ($("#selOutputSpan_WeekDate").val() == 0) {
			    alert("曜日を指定してください。");
			    return false;
			}
	    }
		if ($("input[name=rdoOutputSpan]:checked").val() != "4") {
			<%'出力時間の必須チェック（時間）'%>
			if ($("#selOutputTime_H").val() == -1 || $("#selOutputTime_M").val() == -1) {
				alert("出力時間を指定してください。");
				return false;
			}	    
			<%'出力時間の必須チェック（メンテ時間チェック）'%>
			var xTimeValue;
			xTimeValue = $("#selOutputTime_H").val() + $("#selOutputTime_M").val();
			if (xTimeValue == "0530" || xTimeValue == "0600" || xTimeValue == "0630") {
				alert("メンテナンス時間に出力することはできません。\n（５：３０、６：００、６：３０）");
				return false;
			}
		}
		var $xDateY = $("#idSelYear_From");
		var $xDateM = $("#idSelMonth_From");
		var $xDateD = $("#idSelDay_From");	
		<%'出力対象日の必須チェック'%>
		if ($xDateY.val() != "" && $xDateM.val() != "" && $xDateD.val() != "") {
			if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
				return false;
			}
			var xNowDate = new Date();
			var xKitenDate = new Date(xNowDate.getFullYear(),xNowDate.getMonth() - 1, 1);
			var xDate = new Date($xDateY.val(),$xDateM.val() - 1,$xDateD.val());
			if (xDate < xKitenDate && $("#hidDLTargetDate").val() == xKitenDate ) {
				alert("前月初日より前の日付は指定できません。");
				return false;
			}
		} else {
			alert("出力対象日を選択してください。");
			return false;
		}
    }
	<%'disabledになりうる値をhiddenにコピー' %>
	if ($("#chkMikenpinIchiran:checked").val()) {
		$("#chkMikenpinIchiran_Value").val($("#chkMikenpinIchiran").val());		
	}
	return true;
}


<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.12.3  新規作成 by 末永
'************************************************************************
%>
function asjUpdate() {
	if (!asjCheckUpdate() == true) {
		return false;
	}
<%		If Request("hidPatternShoriMode") = "2" Then %>
	if (!confirm(MSG_COMF002)) {
<%		Else %>
	if (!confirm(MSG_COMF003)) {
<%		End If %>
		return false;
	}

	frmConfig.hidStep.value = 1;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.submit();
	return true;
}

<%
'************************************************************************
'*  JS関数名    : asjCheckUpdate
'*  機能概要    : 更新処理前入力チェック
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 16.6.15   No.16_007 ホンダ開発(#208) 検索条件追加対応 by 吉村
'************************************************************************
%>
function asjCheckUpdate() {
	<%'セレクトボックスチェック' %>
	if (asCheckSearchConfig() == false) {
		return false;
	}
	<%'メニューコード・食材コードチェック' %>
	if (asCheckCodeConfig() == false) {
		return false;
	}
    <%'メーカー名（自社管理コード）(禁則チェック・全角文字チェック) %>
    var $xObj = $("#strJishaKanriKoumoku");
    if ($xObj.length > 0) {
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
    }
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asUpdateUseDLConfig
'*	機能概要		: DL使用一括更新押下時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴		: Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
%>
function asUpdateUseDLConfig() {
	if (afGetUseDLPatternList() == "") {
		alert("DL使用パターンは一つ以上必要です。");
		return false;
	}
	<%'処理モードをセット '%>
	frmConfig.hidStep.value = 1;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.hidPatternShoriMode.value = 5;
	frmConfig.submit();
}

<%
'************************************************************************
'*	Javascript関数名: afCheckDLUpdate
'*	機能概要		: DL使用ﾊﾟﾀｰﾝ入力チェック
'*	引数			: なし
'*	備考			:
'*	戻り値			: DL使用ﾊﾟﾀｰﾝIndexリスト(Csv形式)
'*  更新履歴		: Rev 15.8.7  出力項目選択レイヤ追加 by 末永
'************************************************************************
%>
function afGetUseDLPatternList() {
	var xIdx;
	var xUseDLPatternCsv = "";
	for (xIdx = 0; xIdx < $("#hidPatternListCnt").val(); xIdx++) {
		if ($("#chkUseDownload_" + xIdx + ":checked").val() != undefined) {
			if (xUseDLPatternCsv == "") {
				xUseDLPatternCsv = xUseDLPatternCsv + xIdx;
			} else {
				xUseDLPatternCsv = xUseDLPatternCsv + "," + xIdx;
			}
		}
	}
	return xUseDLPatternCsv;
}

<%'
'************************************************************************
'*	Javascript関数名: asCheckConvertKbn
'*	機能概要		: 変換区分をチェックして集計の状態を変更する
'*	引数			: vIdx：レコード識別子
'*	備考			:
'*	更新履歴		: Rev 17.8.22 No.17_039 新規作成 by 松尾
'************************************************************************
%>
function asCheckConvertKbn(vIdx) {
    if ($("#idConvertKbn_" + vIdx).val() == "") {
        $("#chkIsSummary_" + vIdx).prop("disabled", false);
    } else {
        $("#chkIsSummary_" + vIdx).prop("checked", false)
                                  .prop("disabled", true);
    }
}

// -->
</script>
<%
End Sub
%>
