<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) by 田原
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.02.21  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) by 田原
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '企業セレクト・検索レイヤを使用
    Call csIncludeKigyoSelectHeader_Shiiresaki("strKigyoCd", agblnDebugMode)
    Call csIncludeKigyoSearchHeader_Shiiresaki(True, agblnDebugMode)
    '銀行セレクト・検索レイヤを使用
    Call csIncludeJavaScript_BankSelect()
    Call csIncludeJavaScript_BankSearch()
    '銀行支店セレクト・検索レイヤを使用
    Call csIncludeJavaScript_BankBranchSelect()
    Call csIncludeJavaScript_BankBranchSearch()

%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
<%'ParameterObj'%>
var apKensakuParameter;
var apKensakuOnLoadParameter;
var apMeisaiParameter;
var apInsertParameter;
var apEigyoshoInfoSettingKensakuParameter;
var apEigyoshoSettingKensakuParameter;
var apJishaKanriCodeSettingKensakuParameter;
<%'DateObj'%>
var apUpdateDateFrom;
var apUpdateDateTo;
<%'タイマー'%>
var apResizeTimer;
<%'編集フラグ'%>
var apblnModified;
<%'セレクトObj'%>
var apBankSelectMultiple;
var apBankSelect;
var apBankBranchSelectMultiple;
<%'セレクトObjのMap'%>
var apBankSelectMap = {};
var apBankBranchSelectMap = {};
<%'更新用ﾌﾗｸﾞ'%>
var asSakiNameUpdateFlg;
var asSakiAddressUpdateFlg;
var asMotoNameUpdateFlg;
var asMotoAddressUpdateFlg;
var asMotoBankUpdateFlg;
var asEigyoshoInfoEditKigyoFlg;
var asEigyoshoInfoTempUpdateFlg;
var asEigyoshoTempUpdateFlg;
var asJishaKanriCodeTempUpdateFlg;
<%'クリック済みリンクのリスト'%>
var apClickedLinkList = [];
<%'レイヤ表示中の企業インデックス'%>
var apClickedKigyoIndex;
<%'画面固有メッセージ'%>
var P_MSG_COMF001 = "入力内容を初期表示時の内容に戻してよろしいですか？";
<%'営業所情報設定変更チェック用配列'%>
var apBeforeCfConfirmClosePopup;
var apConfirmClosePopupFirstLayer;
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoName = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoRyakusho = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoZipCode = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress1 = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress2 = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoTel = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoFax = [];
var apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankCode = [];
var apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankBranchCode = [];
var apConfirmCloseEigyoshoInfoSettingIntEigyoshoYokinType = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaNumber = [];
var apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaName = [];
<%'営業所情報設定変更時表示制御変数'%>
var apBeforeEigyoshoInfoSettingDisplayCount = 10;
var apEigyoshoInfoSettingModifyFlg = false;
<%'営業所設定変更チェック用配列'%>
var apConfirmCloseEigyoshoSettingCheckAll;
var apConfirmCloseEigyoshoSettingCheckVal = [];
<%'営業所設定変更時表示制御変数'%>
var apEigyoshoSettingModifyFlg = false;
<%'自社管理コード設定変更時表示制御変数'%>
var apBeforeJishaKanriCodeSettingDisplayCount = 10;
var apJishaKanriCodeSettingModifyFlg = false;
<%'基本設定レイヤ用'%>
var apDateZigyosyaNo;
var apDateZigyosyaStart;

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apMeisaiParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter.addCookieDef("lngMeisaiDisplayCount");
    apMeisaiParameter.addCookieDef("lngSettingShiteiMethod");
    apMeisaiParameter.addCookieDef("blnPrecedence");
    apKensakuOnLoadParameter = cfCreateParameterObj();
    apEigyoshoInfoSettingKensakuParameter = cfCreateParameterObj("frmEigyoshoInfoSettingKensaku");    
    <%'DateObj取得'%>
    apDateZigyosyaNo = cfCreateDateObj("dateZigyosyaNo", "事業者登録番号出力適用日");
    apDateZigyosyaStart = cfCreateDateObj("dateZigyosyaStart", "事業者登録番号出力適用日");
    
    

    <%
    '---------------------------------------------------'
    ' ウィンドウリサイズイベントに処理をバインド        '
    '---------------------------------------------------'
    %>
    $(window).resize(function() {
        if (apResizeTimer !== false) {
            clearTimeout(apResizeTimer);
        }
        apResizeTimer = setTimeout(function() {
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
        }, 200);
    });
    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
            
                <%'入力検索条件を検証する '%>
                if (!afValidateInput_MeisaiSearch()) {
                    break;
                }
                if (apblnModified) {
                    if (!confirm(MSG_COMF010)) {
                        break;
                    }
                }
                apblnModified = false;
            
                <%'クッキー値保存 '%>
                apMeisaiParameter.saveCookie();
            
                <%'検索実行 '%>
                asMeisaiSearch();
                break;

            case "imgCmdSeikyusho":    <%'『請求書』（コマンド） '%>
                frmSeikyusho.submit();
                break;

            case "imgCmdNohinMeisaisho":    <%'『納品明細書』（コマンド） '%>
                frmMeisaisho.submit();
                break;

            case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
                asChangeKensakuDisplay();
                break;

            case "imgReset_MeisaiSearch":    <%' 『入力リセット』（ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    asMeisaiSearchInitialize(true);
                }
                break;
            case "imgReset_BaseSetting":    <%' 『入力リセット』（基本設定レイヤ・ボタン） '%>
                if (confirm(P_MSG_COMF001)) {
                    asBaseSettingInitialize();
                }
                break;
            case "imgReset_KigyoSetting":    <%' 『入力リセット』（取引設定レイヤ・ボタン） '%>
                if (confirm(P_MSG_COMF001)) {
                    asKigyoSettingInitialize();
                }
                break;
            case "imgClear_EigyoshoSettingSearch":    <%' 『クリア』（営業所設定レイヤ・ボタン） '%>
                asEigyoshoSettingSearchInitialize();
                break;

            case "imgClear_EigyoshoInfoSettingSearch":    <%' 『クリア』（営業所情報設定レイヤ・ボタン） '%>
                asEigyoshoInfoSettingSearchInitialize();
                break;

            case "imgBaseSettingEigyoshoInfo":    <%'『営業所情報設定』（基本設定レイヤ・ボタン） '%>
                <%'営業所情報設定レイヤの表示'%>
                asEigyoshoInfoEditKigyoFlg = false;
                apEigyoshoInfoSettingModifyFlg = false;
                asOpenPopupEigyoshoInfoSettingLayer("Base_Eigyosho", 0);
                break;
            case "imgKigyoSettingEigyoshoInfo":    <%'『営業所情報設定』（取引設定レイヤ・ボタン） '%>
                <%'営業所情報設定レイヤの表示'%>
                asEigyoshoInfoEditKigyoFlg = true;
                apEigyoshoInfoSettingModifyFlg = false;
                asOpenPopupEigyoshoInfoSettingLayer("Kigyo_Eigyosho", $("#lngSelectedKigyoCode").val());
                break;
            case "imgKigyoSettingEigyoshoSetting":    <%'『営業所設定』（取引設定レイヤ・ボタン） '%>
                <%'営業所設定レイヤの表示'%>
                apEigyoshoSettingModifyFlg = false;
                asOpenPopupEigyoshoSettingLayer($("#lngSelectedKigyoCode").val());
                break;
            case "imgJishaKanriCodeSetting":    <%'『設定』（取引設定レイヤ・ボタン） '%>
                <%'自社管理コード設定レイヤの表示'%>
                apJishaKanriCodeSettingModifyFlg = false;
                $("#divKigyoSettingLayer_main").find("div.divTitleBox3").html("自社管理コード");
                $(".displaySwitchMain").hide();
                $(".displaySwitchJishaKanri").show();
                $("#divKigyoSettingLayer_main").children(".PopupCloser").hide();
                $("[name='imgCmdBack_JishaKanri']").show();
                $("#idMessageBlock_JishaKanriCodeSetting").hide();
                $("#idImgJishaCodeTempSave").hide();
                asJishaKanriCodeSettingSearchInitialize();
                $(window).scrollTop(0);
                break;
            case "imgCmdBack_JishaKanri":    <%' 『戻る』（自社管理コード設定レイヤ・ボタン） '%>
                <%'取引設定レイヤ表示に戻る'%>
                var xModifyFlgJishaKanri;
                if ((apJishaKanriCodeSettingModifyFlg || asGet_JishaKanriCodeSettingMeisaiModify())) {
                    xModifyFlgJishaKanri = true;
                } else {
                    xModifyFlgJishaKanri = false;
                }
                if (!xModifyFlgJishaKanri || (xModifyFlgJishaKanri && confirm(MSG_COMF010))) {
                    $("#divKigyoSettingLayer_main").find("div.divTitleBox3").html("取引設定");
                    $(".displaySwitchMain").show();
                    $(".displaySwitchJishaKanri").hide();
                    $("#divKigyoSettingLayer_main").children(".PopupCloser").show();
                    $("[name='imgCmdBack_JishaKanri']").hide();
                    $("#idMessageBlock_JishaKanriCodeSetting").hide();
                    $("#divJishaKanriCodeSettingLayerMeisaiArea").html("");
                }
                break;
            case "imgClear_JishaKanriCodeSettingSearch":    <%' 『クリア』（自社管理コード設定レイヤ・ボタン） '%>
                asJishaKanriCodeSettingSearchInitialize();
                break;
            case "imgJishaKanriCodeSettingSearch":    <%' 『検索』（自社管理コード設定レイヤ・ボタン） '%>
                if (apJishaKanriCodeSettingModifyFlg || asGet_JishaKanriCodeSettingMeisaiModify()) {
                    if (confirm(MSG_COMF010)) {
                        asJishaKanriSettingMeisaiSearch();
                        break;
                    }
                } else {
                    asJishaKanriSettingMeisaiSearch();                
                }
                break;             
            case "imgKigyoSettingSakiEditNameShow":    <%'『編集』（取引設定レイヤ_請求先情報タブ・表示企業名称編集ボタン） '%>
                <%'表示企業名称の制御'%>
                asToggleKigyoSettingSakiEditName(true);
                break;
            case "imgKigyoSettingSakiEditNameHide":    <%'『ラベルに戻す』（取引設定レイヤ_請求先情報タブ・表示企業名称をラベルに戻すボタン） '%>
                <%'表示企業名称の制御'%>
                asToggleKigyoSettingSakiEditName(false);
                break;
            case "imgKigyoSettingSakiEditAddressShow":    <%'『編集』（取引設定レイヤ_請求先情報タブ・請求先住所編集ボタン） '%>
                <%'請求先企業住所の制御'%>
                asToggleKigyoSettingSakiEditAddress(true);
                break;
            case "imgKigyoSettingSakiEditAddressHide":    <%'『ラベルに戻す』（取引設定レイヤ_請求先情報タブ・請求先住所をラベルに戻すボタン） '%>
                <%'請求先企業住所の制御'%>
                asToggleKigyoSettingSakiEditAddress(false);
                break;
            case "imgKigyoSettingMotoEditNameShow":    <%'『編集』（取引設定レイヤ_請求元情報タブ・表示自社名称編集ボタン） '%>
                <%'表示自社名称の制御'%>
                asToggleKigyoSettingMotoEditName(true);
                break;
            case "imgKigyoSettingMotoEditNameHide":    <%'『ラベルに戻す』（取引設定レイヤ_請求元情報タブ・表示自社名称をラベルに戻すボタン） '%>
                <%'表示自社名称の制御'%>
                asToggleKigyoSettingMotoEditName(false);
                break;
            case "imgKigyoSettingMotoEditAddressShow":    <%'『編集』（取引設定レイヤ_請求元情報タブ・請求元住所編集ボタン） '%>
                <%'請求元企業住所の制御'%>
                asToggleKigyoSettingMotoEditAddress(true);
                break;
            case "imgKigyoSettingMotoEditAddressHide":    <%'『ラベルに戻す』（取引設定レイヤ_請求元情報タブ・請求元住所をラベルに戻すボタン） '%>
                <%'請求元企業住所の制御'%>
                asToggleKigyoSettingMotoEditAddress(false);
                break;
            case "imgKigyoSettingMotoEditBankShow":    <%'『編集』（取引設定レイヤ_請求元情報タブ・取引銀行編集ボタン） '%>
                <%'請求元企業住所の制御'%>
                asToggleKigyoSettingMotoEditBank(true);
                break;
            case "imgKigyoSettingMotoEditBankHide":    <%'『ラベルに戻す』（取引設定レイヤ_請求元情報タブ・取引銀行をラベルに戻すボタン） '%>
                <%'請求元企業住所の制御'%>
                asToggleKigyoSettingMotoEditBank(false);
                break;
            case "imgEigyoshoInfoSettingSearch":    <%'『検索』（営業所情報設定レイヤ・ボタン） '%>
                <%'変更の有無を確認 '%>
                if(!cfConfirmClosePopup()){
                    break;
                }
                <%'変更ﾌﾗｸﾞをOFF '%>
                apEigyoshoInfoSettingModifyFlg = false;
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
                <%'入力検索条件を検証する '%>
                if (!afValidateInput_EigyoshoSearch()) {
                    break;
                }

                <%'営業所情報設定レイヤの明細検索処理'%>
                asEigyoshoInfoSettingMeisaiSearch();
            
                break;
            case "imgEigyoshoSettingSearch":    <%'『検索』（営業所設定レイヤ・ボタン） '%>
                <%'変更の有無を確認 '%>
                if(!cfConfirmClosePopup()){
                    break;
                }
                <%'変更ﾌﾗｸﾞをOFF '%>
                apEigyoshoSettingModifyFlg = false;
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);
                <%'入力検索条件を検証する '%>
                if (!afValidateInput_EigyoshoSearch()) {
                    break;
                }

                <%'営業所情報設定レイヤの明細検索処理'%>
                asEigyoshoSettingMeisaiSearch();
            
                break;

            case "imgBaseSettingUpdate":    <%'『更新』（基本設定レイヤ・ボタン） '%>
                asOnClickBaseSettingUpdate();
                break;
                
            case "imgDateZigyosyaNo_Calender":    <%' 『事業者登録番号出力適用日』（基本設定レイヤ・カレンダー） '%>
                apDateZigyosyaNo = cfCreateDateObj("dateZigyosyaNo", "企業発行適格請求書_事業者登録番号出力適用日", "", $("#hidDateZigyosyaNo_MinYear").val(), $("#hidDateZigyosyaNo_MaxYear").val(), ($("#idZigyosyaKubun_Base").offset().top) - <% cwStr(P_CON_TOP_ZIGYOSYA_TOUROKU_NUM_CALENDER) %>);            
                apDateZigyosyaNo.showCalendar();
                $(".titleBgColor").css("font-size","9pt");
                break;

            case "imgDateZigyosyaStart_Calender":    <%' 『新事業者区分開始日』（基本設定レイヤ・カレンダー） '%>
                apDateZigyosyaStart = cfCreateDateObj("dateZigyosyaStart", "企業発行適格請求書_新事業者区分開始日", "", $("#hidDateZigyosyaStart_MinYear").val(), $("#hidDateZigyosyaStart_MaxYear").val(), ($("#idZigyosyaKubun_BaseNew").offset().top) - <% cwStr(P_CON_TOP_ZIGYOSYA_TOUROKU_NUM_CALENDER) %>);            
                apDateZigyosyaStart.showCalendar();
                break;

            case "imgKigyoSettingUpdate":    <%'『更新』（取引設定レイヤ・ボタン） '%>
                <%'入力値を検証する '%>
                if (!afValidateInput_KigyoSettingUpdate()) {
                    break;
                }
                if (!confirm(MSG_COMF003)) {
                    break;
                }
                <%'登録実行 '%>
                asUpdate_KigyoSetting();
                break;

            case "imgKigyoSettingDelete":    <%'『削除』（取引設定レイヤ・ボタン） '%>
                if (!confirm(MSG_COMF004)) {
                    break;
                }
                <%'削除実行 '%>
                asDelete_KigyoSetting();
                break;

            case "imgTempSaveEigyoshoInfoSetting":    <%'『営業所情報設定_一時保存』（営業所情報設定レイヤ・ボタン） '%>
                <%'入力値を検証する '%>
                if (!afValidateInput_EigyoshoInfoSettingUpdate()) {
                    break;
                }
                if (!confirm(MSG_COMF003)) {
                    break;
                }
                <%'登録実行 '%>
                asUpdate_EigyoshoInfoSetting();
                break;

            case "imgTempSaveEigyoshoSetting":    <%'『営業所設定_一時保存』（営業所設定レイヤ・ボタン） '%>
                if (confirm(MSG_COMF003)) {
                    <%'登録実行 '%>
                    asUpdate_EigyoshoSetting();
                }
                break;
            case "imgJishaKanriCodeDownload_inLayer":    <%'『ダウンロード』（自社管理コード設定レイヤ・ボタン） '%>

                if (apJishaKanriCodeSettingModifyFlg || asGet_JishaKanriCodeSettingMeisaiModify()) {
                    if (confirm(MSG_COMF010)) {
                        asJishaKanriCodeCsvDownload(false);
                    }
                } else {
                    asJishaKanriCodeCsvDownload(false);
                }
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });

    $(document).on("click", "#divResult_MeisaiSearch span.linkKigyoCode", function() {
        var $td = $(this).parent();
        <%'クリック済みリンクの設定'%>
        $td.find("span.linkKigyoCode").css("color","#800080");
        apClickedLinkList.push($td.find("input.hidKigyoCode").val());

        <%'クリックしたインデックスを保持'%>
        apClickedKigyoIndex = $td.find(".hid_kigyo_meisai_index").val();

        <%'取引設定レイヤの表示'%>
        asOpenPopupKigyoSettingLayer($td.find("input.hidKigyoCode").val());
    });

    $(document).on("click", "#imgBtnBaseSetting", function() {
        <%'基本設定レイヤの表示'%>
        asOpenPopupBaseSettingLayer();
    });

    $(document).on("change", "#divBaseSettingLayer #idBank_Base", function() {
        var xShowFlag = ($(this).val() - 0 !== 0);
        <%'基本設定レイヤの取引銀行支店以下の表示設定'%>
        asToggle_BaseSettingBankSelectView(xShowFlag);
    });

    $(document).on("change", "#idZigyosyaKubun_Base", function() {
        var xShowFlag = ($(this).val() - 0 == 1);
        $(".dateZigyosyaNo").prop("disabled",false);
        $("#imgDateZigyosyaNo_Calender").show();
        $("#idSeikyusyoHakkouZigyosyaNo").prop("disabled",false);
        <%'基本設定レイヤの適格請求書発行事業者登録番号の表示制御'%>
        asToggle_BaseSettingZigyosyaNo();
        <%'基本設定レイヤの税額算定区分の表示設定'%>
        asToggle_BaseSettingTaxSanteiKubunSelectView(xShowFlag);
    });

    $(document).on("change", "#idZigyosyaKubun_BaseNew", function() {
        var xShowFlag = ($(this).val() - 0 == 1);
        $(".dateZigyosyaNo").prop("disabled",false);
        $("#imgDateZigyosyaNo_Calender").show();
        $("#idSeikyusyoHakkouZigyosyaNo").prop("disabled",false);
        <%'基本設定レイヤの適格請求書発行事業者登録番号の表示制御'%>
        asToggle_BaseSettingZigyosyaNo();
        <%'基本設定レイヤの税額算定区分の表示設定'%>
        asToggle_BaseSettingTaxSanteiKubunSelectViewNew(xShowFlag);
    });

    $(document).on("change", ".dateZigyosyaStart", function() {
        var xShowFlag = ($(this).val() == "");
        $("#idZigyosyaKubun_BaseNew").val(0);
        <%'基本設定レイヤの適格請求書発行事業者登録番号の表示制御'%>
        asToggle_BaseSettingZigyosyaNo();
        <%'基本設定レイヤの新税額算定区分の表示設定'%>
        asToggle_BaseSettingTaxSanteiKubunSelectViewNew(false);
        <%'基本設定レイヤの新事業者区分の表示設定'%>
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(xShowFlag);
    });

    $(document).on("click", "#idCalender", function() {
        var xShowFlag = ($(this).val() !== "");
        $("#idZigyosyaKubun_BaseNew").val(0);
        asToggle_BaseSettingTaxSanteiKubunSelectViewNew(false);
        <%'基本設定レイヤの新税額算定区分の表示設定'%>
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(xShowFlag);
    });

    $(document).on("change", "input[name='idFtpDataKbn']", function() {
        asToggleKigyoSettingFtpDataKbn();
    });

    $(document).on("change", "input[name='idHacchuCommentKbn']", function() {
        asToggleKigyoSettingHacchuCommentKbn(false);
    });

    $(document).on("change", "input[name='idJishaKanriCodeUseKbn']", function() {
        asToggleJishaKanriCodeUseKbn();
    });

    $(document).on("change", "#idBank_Kigyo", function() {
        asToggleKigyoSettingMotoBankDisplayByBankCd();
    });

    $(document).on("change", "input[name='idSakiNameDisplayKbn']", function() {
        var xShowFlag = ($(this).val() - 0 === 1);
        <%'取引設定レイヤの請求先企業名称表示区分制御'%>
        asToggleKigyoSettingSakiEditNameDisplayKbn(xShowFlag);
    });

    $(document).on("change", "input[name='idSakiAddressDisplayKbn']", function() {
        var xShowFlag = ($(this).val() - 0 !== 0);
        <%'取引設定レイヤの請求先企業住所表示区分制御'%>
        asToggleKigyoSettingSakiEditAddressDisplayKbn(xShowFlag);
    });

    $(document).on("change", "input[name='idMotoNameDisplayKbn']", function() {
        var xShowFlag = ($(this).val() - 0 === 1);
        <%'取引設定レイヤの自社名称表示区分制御'%>
        asToggleKigyoSettingMotoEditNameDisplayKbn(xShowFlag);
    });

    $(document).on("change", "input[name='idMotoAddressDisplayKbn']", function() {
        var xShowFlag = ($(this).val() - 0 !== 0);
        <%'取引設定レイヤの請求元住所表示区分制御'%>
        asToggleKigyoSettingMotoEditAddressDisplayKbn(xShowFlag);
    });

    $(document).on("change", "input[name='idMotoFurikomiDisplayKbn']", function() {
        var xShowFlag = ($(this).val() - 0 !== 0);
        <%'取引設定レイヤの振込先情報表示区分制御'%>
        asToggleKigyoSettingMotoEditBankDisplayKbn(xShowFlag);
    });

    $(document).on("change", "#chkEigyosho_ALL", function() {
        <%'営業所設定レイヤの全ての営業所の制御'%>
        var xCheckEigyoshoValue = ($("#chkEigyosho_ALL").prop("checked"))?1:0;
        $("#lngEigyoshoSettingCheckAll").val(xCheckEigyoshoValue);
        asCheck_AllEigyoshoChecked();
    });

    $(document).on("change", "input[name='lngSettingShiteiMethod']", function() {
        <%'明細検索条件の設定有無の表示制御'%>
        var xShiteiMethod = $(this).val() - 0;
        if(xShiteiMethod === <% cwStr(P_CON_SETTING_ALLSETTING) %>) {
            $("#blnPrecedence").prop("disabled",false);
        } else {
            $("#blnPrecedence").prop("disabled",true);
        }
    });

    $(document).on("click", "#divEigyoshoSearchToggle", function() {
        <%'営業所検索条件の表示制御'%>
        $('.group_0').toggle();
    });

    $(document).on("click", "#divJishaKanriCodeSearchToggle", function() {
        <%'自社管理コード検索条件の表示制御'%>
        if ($("#idImgJishaKanriToggleOpen").css("display") === "none") {
            asToggle_JishaKanriCodeSetting(false);
        } else {
            asToggle_JishaKanriCodeSetting(true);
        }
    });
    
    $(document).on("change", ".input_eigyosho_info_table_td > select", function() {
        <%'営業所情報の銀行表示制御'%>
        asToggle_EigyoshoInfoSettingBankSelectView();
    });

    $(document).on("click", "#imgCmdJishaKanriCodeDownload", function() {
        <%'自社管理コードダウンロードコマンドボタンの押下時処理'%>
        asJishaKanriCodeCsvDownload(true);
    });

    $(document).on("click", "#imgCmdJishaKanriCodeUpload", function() {
        <%'自社管理コードアップロードコマンドボタンの押下時処理'%>
        asOpenPopupUploadLayer();
    });

    $(document).on("click", "#idImgJishaCodeTempSave", function() {
        <%'自社管理コード一時保存ボタンの押下時処理'%>
        asTempSaveJishaKanriCode();
    });

    <%
    '---------------------------------------------------'
    ' ページ移動時確認関数の上書き                      '
    '---------------------------------------------------'
    %>
    cfConfirmForPageClosing = function() {
        if (apblnModified) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        }
        return true;
    };
    
    
    <%
    '---------------------------------------------------'
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>
    <%'コード・指定方法 '%>
    $(document).on("click", "#idKigyoCodeShiteiMethod input[name=lngKigyoCodeShiteiMethod]", asChangeKigyoCodeShiteiMethod);
    
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateZigyosyaNo_Y, #dateZigyosyaNo_M, #dateZigyosyaNo_D", apDateZigyosyaNo.setWeekName);
    $(document).on("change", "#dateZigyosyaStart_Y, #dateZigyosyaStart_M, #dateZigyosyaStart_D", apDateZigyosyaStart.setWeekName);

    <%'表示初期化処理 '%>
    asMeisaiSearchInitialize(false);
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearchInitialize
'*  機能概要    : 明細検索条件表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asMeisaiSearchInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngMeisaiDisplayCount").val(csLoadCookie("lngMeisaiDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#blnPrecedence").prop("checked",csLoadCookie("hidblnPrecedence", 1) - 0 > 0);
    $("#lngSettingShiteiMethod_" + csLoadCookie("hidSettingMethod", 2)).prop("checked",true);
    if(!$("#lngSettingShiteiMethod_2").prop("checked")) {
        $("#blnPrecedence").prop("disabled",true);
        $("#blnPrecedence").prop("checked",false);
    } else {
        $("#blnPrecedence").prop("disabled",false);
    }


    <%'表示制御 '%>
    asChangeKigyoCodeShiteiMethod();
    asToggleDivKensaku(true);
    $("#strKigyoName").val("");
    $("#intKigyoNameShiteiMethod_1").prop("checked",true);
    
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();

        <%'検索実行を初期表示で行う '%>
        asMeisaiSearch_onLoad();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}
<%'
'************************************************************************
'*  JS関数名    : asChangeKigyoCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asChangeKigyoCodeShiteiMethod() {
    var xKigyoCodeShiteiMethod = $("#idKigyoCodeShiteiMethod input[name=lngKigyoCodeShiteiMethod]:checked").val();
    switch (xKigyoCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strKigyoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strKigyoCode").prop("disabled", true).addClass("txtDisabled");
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strKigyoCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoCode").prop("disabled", true).addClass("txtDisabled");
        break;
    }
}


<%
'******
'*----- 明細検索処理のJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    apMeisaiParameter = cfCreateParameterObj("frmKensaku");
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' 選択済み企業をクリア '%>
    apClickedLinkList = [];
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        <%'明細Div・コマンドボタンを表示 '%>
        $("#divMeisai").show();
        $("img[name=imgCmdUpdate]").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("lngMeisaiRecordCnt");
        apMeisaiParameter.addFormDefById("hidMeisaiCurrentPage");
        apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("strSourceId");

        <%'検索条件保持'%>
        apMeisaiParameter.addFormDefById("hidMeisaiDisplayCount");

        apMeisaiParameter.addFormDefById("hidKigyoCodeFrom");
        apMeisaiParameter.addFormDefById("hidKigyoCodeTo");
        apMeisaiParameter.addFormDefById("hidKigyoCodeShiteiMethod");
        apMeisaiParameter.addFormDefById("hidKigyoName");
        apMeisaiParameter.addFormDefById("hidKigyoNameShiteiMethod");
        apMeisaiParameter.addFormDefById("hidSettingMethod");
        apMeisaiParameter.addFormDefById("hidblnPrecedence");

        <%'クッキー保存'%>
        apMeisaiParameter.addCookieDef("lngMeisaiDisplayCount");
        apMeisaiParameter.addCookieDef("hidSettingMethod");
        apMeisaiParameter.addCookieDef("hidblnPrecedence");
        apMeisaiParameter.saveCookie();

        <%'クリック済みリンクの設定'%>
        $("#tblMeisaiSearchResult > tbody> tr").each(function(){
            var xKigyoCode = $(this).find(".hidKigyoCode").val();
            if (apClickedLinkList.indexOf(xKigyoCode) >= 0){
                $(this).find(".linkKigyoCode").css("color","#800080");
            }
        });

        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE) %>:
        <%' 企業仕入先ﾏｽﾀ無し '%>
        asShowMessage('<% Response.Write Replace(MSG_INF005, "{0}","企業仕入先") %>');
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_onLoad
'*  機能概要    : 画面読み込み時の検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asMeisaiSearch_onLoad() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {};
    xDataMap["lngMeisaiDisplayCount"] = $("#lngMeisaiDisplayCount").val();
    xDataMap["lngSettingShiteiMethod"] = $("input[name='lngSettingShiteiMethod']:checked").val();
    xDataMap["blnPrecedence"] = $("input[name='blnPrecedence']").prop("checked") ? 1 : 0;
    xDataMap["strLogName"] = $("#strLogName").val();

    asDebugShowMap(xDataMap, "asMeisaiSearch_onLoad")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMeisaiSearch_onLoad"
        ,url        : "../tmfd90/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    <%'入力値を検証する '%>
    if (vObj != undefined) {
        var xlngDisplayCount = $("#hidMeisaiDisplayCount").val() - 0;
        var xlngPageHoukou;
        var xlngRcdNumber = $("#hidRcdNumber").val() - 0;

        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
                xlngPageHoukou = 2;
                xlngRcdNumber = xlngDisplayCount;
                $("#hidMeisaiCurrentPage").val(1);
                break;
            case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                xlngPageHoukou = 2;
                $("#hidMeisaiCurrentPage").val($("#lngMeisaiCurrentPage").val() - 1);
                break;
            case "lngMeisaiCurrentPage":              <%'指定ページへ移動'%>
                xlngPageHoukou = 2;
                xlngRcdNumber = (xlngDisplayCount * ($("#lngMeisaiCurrentPage").val() - 0));
                $("#hidMeisaiCurrentPage").val($("#lngMeisaiCurrentPage").val());
                break;
            case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                xlngPageHoukou = 1;
                xlngRcdNumber = (xlngDisplayCount * ($("#lngMeisaiCurrentPage").val() - 1));
                $("#hidMeisaiCurrentPage").val($("#lngMeisaiCurrentPage").val() - 0 + 1);
                break;
            case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
                xlngPageHoukou = 2;
                xlngRcdNumber = (xlngDisplayCount * ($("#hidMaxPage").val() - 0));
                $("#hidMeisaiCurrentPage").val($("#hidMaxPage").val());
                break;
            case "hidMeisaiDisplayCount":       <%'表示件数変更'%>
                xlngPageHoukou = 2;
                xlngRcdNumber = xlngDisplayCount;
                $("#hidMeisaiCurrentPage").val(1);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngMeisaiCurrentPage"] = $("#hidMeisaiCurrentPage").val() - 0;
    xDataMap["lngMeisaiDisplayCount"] = xlngDisplayCount;
    xDataMap["lngPageHoukou"] = xlngPageHoukou;
    xDataMap["lngRcdNumber"] = xlngRcdNumber;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%
'******
'*----- 入力リセット・クリアのJavascript関数
'******
%>
<%
'************************************************************************
'*  JS関数名    : asBaseSettingInitialize
'*  機能概要    : 基本設定の入力内容を初期読み込み状態に戻す(基本設定レイヤ)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asBaseSettingInitialize() {
    asOpenPopupBaseSettingLayer();
}

<%
'************************************************************************
'*  JS関数名    : asKigyoSettingInitialize
'*  機能概要    : 取引設定の入力内容を初期読み込み状態に戻す(取引設定レイヤ)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asKigyoSettingInitialize() {
    asOpenPopupKigyoSettingLayer($("#lngSelectedKigyoCode").val());
}

<%
'************************************************************************
'*  JS関数名    : asEigyoshoSettingSearchInitialize
'*  機能概要    : 営業所設定の検索条件をクリア(営業所設定レイヤ)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asEigyoshoSettingSearchInitialize() {
    $("#strEigyoshoCodeFrom").val("");
    $("#strEigyoshoCodeTo").val("");
    $("#strEigyoshoName").val("");
    $("#lngEigyoshoSettingDisplayCount").val(10);
}

<%
'************************************************************************
'*  JS関数名    : asEigyoshoInfoSettingSearchInitialize
'*  機能概要    : 営業所情報設定の検索条件をクリア(営業所設定レイヤ)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asEigyoshoInfoSettingSearchInitialize() {
    $("#strEigyoshoCodeFrom").val("");
    $("#strEigyoshoCodeTo").val("");
    $("#strEigyoshoName").val("");
    $("#lngEigyoshoInfoSettingDisplayCount").val(10);
}

<%
'************************************************************************
'*  JS関数名    : asJishaKanriCodeSettingSearchInitialize
'*  機能概要    : 自社管理コード設定の検索条件をクリア(自社管理コード設定レイヤ)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function asJishaKanriCodeSettingSearchInitialize() {
    cfLoadSelect_idTenpoSelector();
    $("#lngJishaKanriCodeSettingDisplayCount").val(10);
}

<%
'******
'*----- 各種バリデーションのJavascript関数
'******
%>
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 明細検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function afValidateInput_MeisaiSearch(){
    
    <%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idKigyoCodeShiteiMethod input[name=lngKigyoCodeShiteiMethod]:checked").val();
    switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strKigyoCodeFrom");
            $xObj2 = $("#strKigyoCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsCode_jQueryObj($xObj)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateIsCode_jQueryObj($xObj2)) {
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                    return false;
                }
                if ($xObj.val() != "" && $xObj2.val() != "") {
                    if ($xObj.val() - 0 > $xObj2.val() - 0) {
                        alert("コードの範囲指定が誤っています");
                        csFocus($xObj);
                        return false;
                    }
                }
            } else {
                $xObj2.val("");
            }
            break;
    }
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strKigyoName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_EigyoshoSearch
'*  機能概要    : 営業所検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function afValidateInput_EigyoshoSearch(){
    
    <%'コード：コードチェック・半角文字数チェック(3)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    $xObj = $("#strEigyoshoCodeFrom");
    $xObj2 = $("#strEigyoshoCodeTo");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsCode_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 3)) {
        return false;
    }
    cfValidateSQL_jQueryObj($xObj2);
    if (!cfValidateIsCode_jQueryObj($xObj2)) {
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj2, 3)) {
        return false;
    }
    if ($xObj.val() != "" && $xObj2.val() != "") {
        if ($xObj.val() - 0 > $xObj2.val() - 0) {
            alert("コードの範囲指定が誤っています");
            csFocus($xObj);
            return false;
        }
    }
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strEigyoshoName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : asOnClickBaseSettingUpdate
'*  機能概要    : 基本設定更新処理(基本設定レイヤ)
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
%>
function asOnClickBaseSettingUpdate() {
    <%'入力値を検証する '%>
    if (!afValidateInput_BaseSettingUpdate()) {
        return false;
    }                
    <%'アラートを表示する '%>
    switch ($("#idZigyosyaKubun_Base").val()) {
    case "<% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON) '未選択 %>":
        alert("事業者区分が未設定で更新されます。");
        break;
    }
    
    if (!confirm(MSG_COMF003)) {
        return false;
    }
    <%'登録実行 '%>
    asUpdate_BaseSetting();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_BaseSettingUpdate
'*  機能概要    : 基本設定更新処理の入力値を検証する(基本設定レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) by 田原
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
%>
function afValidateInput_BaseSettingUpdate() {
    var $xObj;

    <%'自社表示名称：必須チェック・禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idShiireName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "自社表示名称")) {
        $xObj.focus();
        return false;
    }
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        $xObj.focus();
        return false;
    }
    <%'仕入先略称 ：必須チェック・禁則チェック・全角文字数チェック(30) '%>
    $xObj = $("#idShiireRyakusho");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "仕入先略称")) {
        $xObj.focus();
        return false;
    }
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
        $xObj.focus();
        return false;
    }
    <%'郵便番号：必須チェック・半角文字数チェック(8) '%>
    $xObj = $("#idZipCode");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "郵便番号")) {
        $xObj.focus();
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
        $xObj.focus();
        return false;
    }
    <%'住所1  ：必須チェック・禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idAddress1");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "住所1")) {
        $xObj.focus();
        return false;
    }
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        $xObj.focus();
        return false;
    }
    <%'住所2  ：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idAddress2");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        $xObj.focus();
        return false;
    }

    <%'電話番号：必須チェック・半角文字数チェック(13) '%>
    $xObj = $("#idTel");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "電話番号")) {
        $xObj.focus();
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
        $xObj.focus();
        return false;
    }

    <%'FAX番号：必須チェック・半角文字数チェック(13) '%>
    $xObj = $("#idFax");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
        $xObj.focus();
        return false;
    }

    <%'銀行選択有のチェック '%>
    if ($("#idBank_Base").val() - 0 > 0) {
        <%'銀行支店：必須チェック・半角文字数チェック(13) '%>
        $xObj = $("#idBankBranch_Base");
        if (!cfValidateSelected_jQueryObj($xObj, "銀行支店")) {
            $xObj.focus();
            return false;
        }
        <%'口座番号：必須チェック・半角文字数チェック(7) ・マイナスチェック・０より大チェック'%>
        $xObj = $("#idKouzaNumber");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "口座番号")) {
            $xObj.focus();
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            $xObj.focus();
            return false;
        }
        if (!cfValidateIsNumeric_jQueryObj($xObj)) {
            $xObj.focus();
            return false;
        }
        if (!cfValidateMinus_jQueryObj($xObj)) {
            $xObj.focus();
            return false;
        }
        if ($xObj.val() - 0 === 0) {
            alert("0より大きな数値を入力してください");
            $xObj.focus();
            return false;
        }
        
        <%'口座名：必須チェック・全角文字数チェック(50) '%>
        $xObj = $("#idKouzaName");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "口座名")) {
            $xObj.focus();
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            $xObj.focus();
            return false;
        }
    }

    <%'適格請求書発行事業者登録番号：半角文字数チェック(13)・数値チェック'%>
        $xObj = $("#idSeikyusyoHakkouZigyosyaNo");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
        $xObj.focus();
        return false;
    }
    <%'数字以外が入力されていた場合はエラーとする (共通関数ではゼロサプレス制御が入るため個別にて実施) '%>
    $xObj.val($xObj.val().trim());
    if($xObj.val() !== "" && $xObj.val().match(/^\d+$/) == null){
        alert("正しい数値を入力してください。");
        $xObj.focus();
        return false;
    }

    <%'事業者区分が「課税事業者」かつ適格請求書発行事業者登録番号が未設定の場合チェック '%>
    $xObj = $("#idZigyosyaKubun_Base");
    if($xObj.val() == 1 && $("#idSeikyusyoHakkouZigyosyaNo").val() == ""){
        alert("事業者区分が「課税事業者」の場合は、適格請求書発行事業者登録番号を入力してください。");
        $("#idSeikyusyoHakkouZigyosyaNo").focus();
        return false;
    }
    
    <%'事業者登録番号出力適用日：日付妥当性チェック '%>
    var $xDateZigyosyaNoY = $("#dateZigyosyaNo_Y");
    var $xDateZigyosyaNoM = $("#dateZigyosyaNo_M");
    var $xDateZigyosyaNoD = $("#dateZigyosyaNo_D");
    if ($xDateZigyosyaNoY.val() != "" && $xDateZigyosyaNoM.val() != "" && $xDateZigyosyaNoD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xDateZigyosyaNoY, $xDateZigyosyaNoM, $xDateZigyosyaNoD)) {
            return false;
        }
    }

    <%'新事業者区分開始日：日付妥当性チェック '%>
    var $xDateZigyosyaStartY = $("#dateZigyosyaStart_Y");
    var $xDateZigyosyaStartM = $("#dateZigyosyaStart_M");
    var $xDateZigyosyaStartD = $("#dateZigyosyaStart_D");
    var $xDate = new Date($xDateZigyosyaStartY,$xDateZigyosyaStartM, $xDateZigyosyaStartD);
    if ($xDateZigyosyaStartY.val() != "" && $xDateZigyosyaStartM.val() != "" && $xDateZigyosyaStartD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xDateZigyosyaStartY, $xDateZigyosyaStartM, $xDateZigyosyaStartD)) {
            return false;
        }
    }if ($xDateZigyosyaStartY.val() == "" || $xDateZigyosyaStartM.val() == "" || $xDateZigyosyaStartD.val() == ""){
        if(!($xDateZigyosyaStartY.val() == "" && $xDateZigyosyaStartM.val() == "" && $xDateZigyosyaStartD.val() == "")){
            alert("日付の設定が誤っています。");
            $xDateZigyosyaStartY.focus();
            return false;
        }
    }

    <%'事業者区分が「未設定」かつ新事業者開始日が設定されているかチェック '%>
    $xObj = $("#idZigyosyaKubun_Base");
    if($xObj.val() == 0 && ($xDateZigyosyaStartY.val() != "" || $xDateZigyosyaStartM.val() != "" || $xDateZigyosyaStartD.val() != "")){
        alert("事業者区分が未設定で新事業者区分開始日が設定されています。");
        $xObj.focus();
        return false;
    }


    <%'新事業者区分開始日が設定されている状態で新事業者区分が「未設定」場合チェック '%>
    if($(".dateZigyosyaStart").val() != "" && $("#idZigyosyaKubun_BaseNew").val() == 0){
        alert("新事業者区分が未設定です。");
        $("#idZigyosyaKubun_BaseNew").focus();
        return false;
    }

    <%'新事業者区分が「課税事業者」かつ適格請求書発行事業者登録番号が未設定の場合チェック '%>
    $xObj = $("#idZigyosyaKubun_BaseNew");
    if($xObj.val() == 1 && $("#idSeikyusyoHakkouZigyosyaNo").val() == ""){
        alert("新事業者区分が「課税事業者」の場合は、適格請求書発行事業者登録番号を入力してください。");
        $("#idSeikyusyoHakkouZigyosyaNo").focus();
        return false;
    }

    <%'適格請求書発行事業者登録番号：数字のみ可（13桁）チェック'%>
    $xObj = $("#idSeikyusyoHakkouZigyosyaNo");
    var  intLength = $xObj.val().length ;
    //活性　または　非活性かつ1桁以上の場合のみチェック
    if(!$xObj.prop("disabled") || ($xObj.prop("disabled") && intLength >= 1)){
        if(intLength != 13){
            alert("適格請求書発行事業者登録番号は13桁で入力してください。");
            $xObj.focus();
            return false;
        }
    }
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_KigyoSettingUpdate
'*  機能概要    : 取引設定更新処理の入力値を検証する(取引設定レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function afValidateInput_KigyoSettingUpdate() {
    var $xObj;

    <%' -----取引設定情報タブ----- '%>
    <%'自動出荷区分：必須チェック '%>
    if ($("input[name='idJidoSyukkaKbn']:checked").val() === undefined) {
        alert("自動出荷区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'ＦＴＰ出荷データ更新区分 ：必須チェック '%>
    if ($("input[name='idFtpDataKbn']:checked").val() === undefined) {
        alert("ＦＴＰ出荷データ更新区分 を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'発注時コメント使用区分：必須チェック '%>
    if ($("input[name='idHacchuCommentKbn']:checked").val() === undefined) {
        alert("発注時コメント使用区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'発注コメントメール受信区分：必須チェック '%>
    if ($("input[name='idHacchuMailKbn']:checked").val() === undefined) {
        alert("発注コメントメール受信区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'追加配送区分：必須チェック '%>
    if ($("input[name='idTsuikaHaisoKbn']:checked").val() === undefined) {
        alert("追加配送区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'N価使用区分：必須チェック '%>
    if ($("input[name='idNKaUseKbn']:checked").val() === undefined) {
        alert("N価使用区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'企業営業所設定区分：必須チェック '%>
    if ($("input[name='idKigyoEigyoshoKbn']:checked").val() === undefined) {
        alert("企業営業所設定区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'出荷ﾃﾞｰﾀ自動企業食材CD設定区分：必須チェック '%>
    if ($("input[name='idSyukkaDataAutoSyokuzaiCdKbn']:checked").val() === undefined) {
        alert("出荷ﾃﾞｰﾀ自動企業食材CD設定区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }
    <%'自社管理コード使用区分：必須チェック '%>
    if ($("input[name='idJishaKanriCodeUseKbn']:checked").val() === undefined) {
        alert("自社管理コード使用区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_TORIHIKI) %>);
        return false;
    }

    <%' -----請求先時情報タブ----- '%>
    <%'企業名称表示区分：必須チェック '%>
    if ($("input[name='idSakiNameDisplayKbn']:checked").val() === undefined) {
        alert("企業名称表示区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
        return false;
    }
    <%'表示企業名称 ：必須チェック・禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idSakiName");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_saki_name").css("display") !== "none" &&
        $(".span_kigyo_setting_saki_name_display").css("display") !== "none" &&
        $("input[name='idSakiNameDisplayKbn']:checked").val() - 0 !== <% cwstr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_KIGYO_NAME) %>) {
        if (!cfValidateIsBlank_jQueryObj($xObj, "表示企業名称")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'請求先住所表示区分：必須チェック '%>
    if ($("input[name='idSakiAddressDisplayKbn']:checked").val() === undefined) {
        alert("請求先住所表示区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
        return false;
    }
    <%'郵便番号：必須チェック・禁則チェック・半角文字数チェック(8) '%>
    $xObj = $("#idSakiZipCode");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_saki_address").css("display") !== "none" &&
        $(".span_kigyo_setting_saki_address_display").css("display") !== "none") {
        if (!cfValidateIsBlank_jQueryObj($xObj, "郵便番号")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'住所1  ：必須チェック・禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idSakiAddress1");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_saki_address").css("display") !== "none" &&
        $(".span_kigyo_setting_saki_address_display").css("display") !== "none") {
        if (!cfValidateIsBlank_jQueryObj($xObj, "住所1")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'住所2  ：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idSakiAddress2");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_saki_address").css("display") !== "none" &&
        $(".span_kigyo_setting_saki_address_display").css("display") !== "none") {
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'FCｵｰﾅｰ名表示設定：必須チェック '%>
    if ($("input[name='idSakiFcKbn']:checked").val() === undefined) {
        alert("FCｵｰﾅｰ名表示設定を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_SEIKYUSAKI) %>);
        return false;
    }

    <%' -----請求元時情報タブ----- '%>
    <%'自社名表示区分：必須チェック '%>
    if ($("input[name='idMotoNameDisplayKbn']:checked").val() === undefined) {
        alert("自社名表示区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
        return false;
    }
    <%'表示自社名称 ：必須チェック・禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idMotoName");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_moto_name").css("display") !== "none" &&
        $(".span_kigyo_setting_moto_name_display").css("display") !== "none" &&
        $("input[name='idMotoNameDisplayKbn']:checked").val() - 0 !== <% cwstr(P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_JISYA_NAME) %>) {
        if (!cfValidateIsBlank_jQueryObj($xObj, "表示自社名称")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'請求元住所表示区分：必須チェック '%>
    if ($("input[name='idMotoAddressDisplayKbn']:checked").val() === undefined) {
        alert("請求先住所表示区分を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
        return false;
    }
    <%'郵便番号：必須チェック・禁則チェック・半角文字数チェック(8) '%>
    $xObj = $("#idMotoZipCode");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_moto_address").css("display") !== "none" &&
        $(".span_kigyo_setting_moto_address_display").css("display") !== "none") {
        if (!cfValidateIsBlank_jQueryObj($xObj, "郵便番号")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'住所1  ：必須チェック・禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idMotoAddress1");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_moto_address").css("display") !== "none" &&
        $(".span_kigyo_setting_moto_address_display").css("display") !== "none") {
        if (!cfValidateIsBlank_jQueryObj($xObj, "住所1")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'住所2  ：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idMotoAddress2");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_moto_address").css("display") !== "none" &&
        $(".span_kigyo_setting_moto_address_display").css("display") !== "none") {
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'電話番号：必須チェック・禁則チェック・半角文字数チェック(13) '%>
    $xObj = $("#idMotoTel");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_moto_address").css("display") !== "none" &&
        $(".span_kigyo_setting_moto_address_display").css("display") !== "none") {
        if (!cfValidateIsBlank_jQueryObj($xObj, "電話番号")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'Fax番号：禁則チェック・半角文字数チェック(13) '%>
    $xObj = $("#idMotoFax");
    cfValidateSQL_jQueryObj($xObj);
    if($(".input_kigyo_setting_moto_address").css("display") !== "none" &&
        $(".span_kigyo_setting_moto_address_display").css("display") !== "none") {
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
    }
    <%'振込先情報表示設定：必須チェック '%>
    if ($("input[name='idMotoFurikomiDisplayKbn']:checked").val() === undefined) {
        alert("振込先情報表示設定を選択してください。");
        asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
        return false;
    }
    <%'銀行選択有のチェック '%>
    if ($("#idBank_Kigyo").val() - 0 > 0 && $(".input_kigyo_setting_moto_bank").css("display") !== "none" &&
        $(".span_kigyo_setting_moto_bank_display").css("display") !== "none") {
        <%'銀行支店：必須チェック・半角文字数チェック(13) '%>
        $xObj = $("#idBankBranch_Kigyo");
        if (!cfValidateSelected_jQueryObj($xObj, "銀行支店")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        <%'口座番号：必須チェック・半角文字数チェック(7) ・マイナスチェック・０より大チェック'%>
        $xObj = $("#idMotoBankAccountNumber");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "口座番号")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateIsNumeric_jQueryObj($xObj)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateMinus_jQueryObj($xObj)) {
            $xObj.focus();
            return false;
        }
        if ($xObj.val() - 0 === 0) {
            alert("0より大きな数値を入力してください");
            $xObj.focus();
            return false;
        }
        <%'口座名：必須チェック・全角文字数チェック(50) '%>
        $xObj = $("#idMotoBankAccountName");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "口座名")) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            asChangeTab(<% cwstr(P_CON_TAB_SEIKYUMOTO) %>);
            $xObj.focus();
            return false;
        }
    }

    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_EigyoshoInfoSettingUpdate
'*  機能概要    : 営業所情報設定更新処理の入力値を検証する(営業所情報設定レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function afValidateInput_EigyoshoInfoSettingUpdate() {
    var $xObj;
    var xIdx = 0;
    var xResult = true;

    $("#tblResult_EigyoshoInfoSettingMeisaiSearch > tbody > tr").each(function(){
        <%'非表示行はスキップ '%>
        if ($("#idEigyoshoName_" + xIdx).parent("span").css("display") === "none") {
            xIdx++;
            return true;
        }
        <%'営業所名：必須チェック・禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#idEigyoshoName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "営業所名")) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        <%'営業所略称 ：必須チェック・禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#idEigyoshoRyakusho_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "営業所略称")) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        <%'郵便番号：必須チェック・半角文字数チェック(8) '%>
        $xObj = $("#idEigyoshoZipCode_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "郵便番号")) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        <%'住所1  ：必須チェック・禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#idEigyoshoAddress1_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "住所1")) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        <%'住所2  ：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#idEigyoshoAddress2_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            $xObj.focus();
            xResult = false;
            return false;
        }

        <%'電話番号：必須チェック・半角文字数チェック(13) '%>
        $xObj = $("#idEigyoshoTel_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsBlank_jQueryObj($xObj, "電話番号")) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            $xObj.focus();
            xResult = false;
            return false;
        }

        <%'FAX番号：半角文字数チェック(13) '%>
        $xObj = $("#idEigyoshoFax_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            $xObj.focus();
            xResult = false;
            return false;
        }

        <%'銀行選択有のチェック '%>
        if ($("#idEigyoshoBankCode_" + xIdx).val() - 0 > 0) {
            <%'銀行支店：必須チェック '%>
            $xObj = $("#idEigyoshoBankBranchCode_" + xIdx);
            if (!cfValidateSelected_jQueryObj($xObj, "銀行支店")) {
                $xObj.focus();
                xResult = false;
                return false;
            }
            <%'口座番号：必須チェック・0より大チェック '%>
            $xObj = $("#idEigyoshoKouzaNumber_" + xIdx);
            if (!cfValidateIsBlank_jQueryObj($xObj, "口座番号")) {
                $xObj.focus();
                xResult = false;
                return false;
            }
            if ($xObj.val() - 0 === 0) {
                alert("0より大きな数値を入力してください");
                $xObj.focus();
                xResult = false;
                return false;
            }
            <%'口座名：必須チェック '%>
            $xObj = $("#idEigyoshoKouzaName_" + xIdx);
            if (!cfValidateIsBlank_jQueryObj($xObj, "口座名")) {
                $xObj.focus();
                xResult = false;
                return false;
            }
        }

        <%'口座番号：禁則チェック・半角文字数チェック(7)・マイナスチェック '%>
        $xObj = $("#idEigyoshoKouzaNumber_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        if (!cfValidateIsNumeric_jQueryObj($xObj)) {
            $xObj.focus();
            xResult = false;
            return false;
        }
        if (!cfValidateMinus_jQueryObj($xObj)) {
            $xObj.focus();
            xResult = false;
            return false;
        }

        <%'口座名：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#idEigyoshoKouzaName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            $xObj.focus();
            xResult = false;
            return false;
        }

        xIdx++;
    });

    return xResult;
}

<%
'******
'*----- 各種レイヤ呼び出しのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupKigyoSettingLayer
'*  機能概要    : 取引設定レイヤ表示(ajax)
'*  引数        : vKigyoCode : 企業コード
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asOpenPopupKigyoSettingLayer(vKigyoCode) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {  "strLogName" : $("#strLogName").val() 
                     ,"lngKigyoCode"     : vKigyoCode
    }
    asDebugShowMap(xDataMap, "asOpenPopupKigyoSettingLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divMain_Setting").html("");
    $("#idMessageBlock_KigyoSetting").hide();
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Setting"
        ,name       : "asOpenPopupKigyoSettingLayer"
        ,url        : "../tmfd90/kensakuLoad_registLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidKigyoSearchResult_KigyoSettingLayer").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    asShowLayer("divKigyoSettingLayer_main");
                    <%'取引設定レイヤ読み込み時の初期表示制御 '%>
                    asInitKigyoSettingDisplay()
                    $(".displaySwitchJishaKanri").hide();
                    $("[name=imgCmdBack_JishaKanri]").hide();
                    $("#lngJishaKanriCodeSettingDisplayCount").val(10);
                    
                    <%'一時保存ﾌﾗｸﾞをリセット '%>
                    asEigyoshoInfoTempUpdateFlg = false;
                    asEigyoshoTempUpdateFlg = false;
                    asJishaKanriCodeTempUpdateFlg = false;

                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' タイムアウトエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' サーバーエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupKigyoSettingLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupKigyoSettingLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupBaseSettingLayer
'*  機能概要    : 基本設定レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asOpenPopupBaseSettingLayer() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {  "strLogName" : $("#strLogName").val() 
    }
    asDebugShowMap(xDataMap, "asOpenPopupBaseSettingLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divBase_Setting").html("");
    $("#idMessageBlock_BaseSetting").hide();
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divBase_Setting"
        ,name       : "asOpenPopupBaseSettingLayer"
        ,url        : "../tmfd90/kensakuLoad_baseSettingLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidBaseSettingSearchResult_BaseSettingLayer").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    asShowLayer("divBaseSettingLayer");
                    <%'銀行セレクトボックス初期化 '%>
                    asInitialize_BankSelect("Base");
                    <%'基本設定レイヤの初期表示設定 '%>
                    asInitBaseSettingDisplay();
                    <%'営業所情報設定の一時保存ﾌﾗｸﾞをリセット '%>
                    asEigyoshoInfoTempUpdateFlg = false;
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' タイムアウトエラー '%>
                    asShowMessage_BaseSetting("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' サーバーエラー '%>
                    asShowMessage_BaseSetting("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_BaseSetting("<% Response.Write MSG_ERR001 %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupBaseSettingLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupBaseSettingLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
});
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupEigyoshoInfoSettingLayer
'*  機能概要    : 営業所情報設定レイヤ表示(ajax)
'*  引数        : vLayerName : 呼び出しレイヤ名称
'*                             Base_Eigyosho:基本設定
'*                             Kigyo_Eigyosho:取引設定
'*                vSelectedKigyoCode : 選択した企業コード
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asOpenPopupEigyoshoInfoSettingLayer(vLayerName, vSelectedKigyoCode) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {  "strLogName" : $("#strLogName").val()
                    , "strLayerName" : vLayerName
                    , "lngSelectedKigyoCode" : vSelectedKigyoCode
    }
    var xLayerTitle;
    if (vLayerName ===  "Base_Eigyosho") {
        xDataMap["strWorkCreateDate"] = $("#strBaseSettingWorkCreateDate").val();
        xLayerTitle = "営業所情報設定（基本設定）";
    } else {
        xDataMap["strWorkCreateDate"] = $("#strKigyoSettingWorkCreateDate").val();
        xLayerTitle = "営業所情報設定（企業個別設定）";
    }
    $("#divEigyoshoInfoSettingLayer").find("div.divTitleBox3").html(xLayerTitle);

    asDebugShowMap(xDataMap, "asOpenPopupEigyoshoInfoSettingLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divEigyoshoInfo_Setting").html("");
    $("#idMessageBlock_EigyoshoInfoSetting").hide();
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divEigyoshoInfo_Setting"
        ,name       : "asOpenPopupEigyoshoInfoSettingLayer"
        ,url        : "../tmfd90/kensakuLoad_eigyoshoInfoSettingLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidEigyoshoInfoSettingSearchLayer").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    cfOpenPopupAtLevel("divEigyoshoInfoSettingLayer", <% cwStr(P_CON_BANK_SELECT_LAYER_LEVEL_TWO) %>);

                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' タイムアウトエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' サーバーエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupEigyoshoInfoSettingLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupEigyoshoInfoSettingLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
});
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupEigyoshoSettingLayer
'*  機能概要    : 営業所設定レイヤ表示(ajax)
'*  引数        : vSelectedKigyoCode : 選択した企業コード
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23   No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asOpenPopupEigyoshoSettingLayer(vSelectedKigyoCode) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {  "strLogName" : $("#strLogName").val()
                    , "lngSelectedKigyoCode" : vSelectedKigyoCode
    }
    xDataMap["strWorkCreateDate"] = $("#strKigyoSettingWorkCreateDate").val();
    asDebugShowMap(xDataMap, "asOpenPopupEigyoshoSettingLayer")
    <%' レイヤ明細Divをクリア '%>
    $("#divEigyosho_Setting").html("");
    $("#idMessageBlock_EigyoshoSetting").hide();
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divEigyosho_Setting"
        ,name       : "asOpenPopupEigyoshoSettingLayer"
        ,url        : "../tmfd90/kensakuLoad_eigyoshoSettingLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidEigyoshoSettingSearchLayer").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    cfOpenPopupAtLevel("divEigyoshoSettingLayer", <% cwStr(P_CON_BANK_SELECT_LAYER_LEVEL_TWO) %>);

                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' タイムアウトエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' サーバーエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupEigyoshoSettingLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupEigyoshoSettingLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
});
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_BankSelect
'*  機能概要    : 銀行・銀行支店セレクトボックス初期化処理
'*  引数        : vLayerName : 銀行セレクトボックス用レイヤ名称
'*                             Base:基本設定（レイヤ２/単一）
'*                             Kigyo:基本設定（レイヤ２/単一）
'*                             Base_Eigyosho:基本設定営業所情報設定（レイヤ３/複数）
'*                             Kigyo_Eigyosho:取引設定営業所情報設定（レイヤ３/複数）
'*               vDisplayCount : 表示件数
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asInitialize_BankSelect(vLayerName,vDisplayCount){
    var xLayerLevel;
    var xSelectedBankCode;
    var xSelectedBankBranchCode;
    var xstrBankSelectId;
    var xstrBankButtunSelectId;
    var xstrBankBranchSelectId;
    var xstrBankButtonBranchSelectId;

    <%' レイヤによってセレクタを変更 '%>
    if(vLayerName == "Base" || vLayerName == "Kigyo") {
        xLayerLevel = <% cwStr(P_CON_BANK_SELECT_LAYER_LEVEL_TWO) %>;
        <%' 銀行セレクトObj取得 '%>
        xstrBankSelectId = "idBank_" + vLayerName;
        xstrBankButtunSelectId = "btnSearch_Bank_" + vLayerName;
        xSelectedBankCode = $("#hidMeisaiSearchResult_bankCode_"+ vLayerName).val();
        apBankSelectMap[xstrBankSelectId] = cfInitializeBankSelect({
            strSelectId            : xstrBankSelectId
            ,strInitValue           : xSelectedBankCode
            ,lngFlagNoSelect        : 1
            ,lngNoSelectLabelType   : <% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>
            ,lngValueType           : <% cwStr(G_CON_BANK_SELECT_VALUE_TYPE_CODE) %>
            ,blnDebugMode           : <% cwStr(cfIIf(agblnDebugMode, "true", "false")) %>
            });
        <%' 銀行支店セレクトObj取得 '%>
        xstrBankBranchSelectId = "idBankBranch_" + vLayerName;
        xstrBankButtonBranchSelectId = "btnSearch_BankBranch_" + vLayerName;
        xSelectedBankBranchCode = $("#hidMeisaiSearchResult_bankBranchCode_"+ vLayerName).val();
        apBankBranchSelectMap[xstrBankBranchSelectId] = cfInitializeBankBranchSelect({
            strSelectId            : xstrBankBranchSelectId
            ,strInitValue           : xSelectedBankBranchCode
            ,lngFlagNoSelect        : 2
            ,lngNoSelectLabelType   : <% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>
            ,lngValueType           : <% cwStr(G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE) %>
            ,lngFlagKeepSelected    : 0
            ,objBankSelect          : apBankSelectMap[xstrBankSelectId]
            ,blnDebugMode           : <% cwStr(cfIIf(agblnDebugMode, "true", "false")) %>
            });
    
        <%' ボタンと銀行検索レイヤの紐づけ '%>
        csBindSelectBox_BankSearch("#"+xstrBankButtunSelectId, apBankSelectMap[xstrBankSelectId], xLayerLevel, null, 350);
        <%' ボタンと銀行支店検索レイヤの紐づけ '%>
        csBindSelectBox_BankBranchSearch("#"+xstrBankButtonBranchSelectId, apBankBranchSelectMap[xstrBankBranchSelectId], xLayerLevel, null, 350);

        <%' tdと銀行検索レイヤの紐づけ '%>
        csBindSelectBox_BankSearch(".cell_header_bank_search_" + vLayerName, apBankSelectMap[xstrBankSelectId], xLayerLevel, null, 350);
        <%' tdと銀行支店検索レイヤの紐づけ '%>
        csBindSelectBox_BankBranchSearch(".cell_header_bank_branch_search_" + vLayerName, apBankBranchSelectMap[xstrBankBranchSelectId], xLayerLevel, null, 350);

        
    } else {
        xLayerLevel = <% cwStr(P_CON_BANK_SELECT_LAYER_LEVEL_THREE) %>;
        var xDisplayCount = $("#lngEigyoshoInfoSettingDisplayCount").val() - 0;
        if(vDisplayCount !== undefined) {
            xDisplayCount = vDisplayCount - 0
        }    
        for (var xIdx = 0; xIdx <= xDisplayCount - 1; xIdx++) {
            <%' 銀行セレクトObj取得 '%>
            xstrBankSelectId = "idEigyoshoBankCode_" + xIdx;
            xstrBankButtunSelectId = "btnSearch_Bank_" + xIdx;
            xSelectedBankCode = $("#hidMeisaiSearchResult_bankCode_" + xIdx).val();
            apBankSelectMap[xstrBankSelectId] = cfInitializeBankSelect({
                strSelectId            : xstrBankSelectId
                ,strInitValue           : xSelectedBankCode
                ,lngFlagNoSelect        : 1
                ,lngNoSelectLabelType   : <% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>
                ,lngValueType           : <% cwStr(G_CON_BANK_SELECT_VALUE_TYPE_CODE) %>
                ,blnDebugMode           : <% cwStr(cfIIf(agblnDebugMode, "true", "false")) %>
                });
            <%' 銀行支店セレクトObj取得 '%>
            xstrBankBranchSelectId = "idEigyoshoBankBranchCode_" + xIdx;
            xstrBankButtonBranchSelectId = "btnSearch_BankBranch_" + xIdx;
            xSelectedBankBranchCode = $("#hidMeisaiSearchResult_bankBranchCode_" + xIdx).val();
            apBankBranchSelectMap[xstrBankBranchSelectId] = cfInitializeBankBranchSelect({
                strSelectId            : xstrBankBranchSelectId
                ,strInitValue           : xSelectedBankBranchCode
                ,lngFlagNoSelect        : 2
                ,lngNoSelectLabelType   : <% cwStr(G_CON_NOSELECT_LABEL_TYPE_DEFAULT) %>
                ,lngValueType           : <% cwStr(G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE) %>
                ,lngFlagKeepSelected    : 0
                ,objBankSelect          : apBankSelectMap[xstrBankSelectId]
                ,blnDebugMode           : <% cwStr(cfIIf(agblnDebugMode, "true", "false")) %>
                });
    
            <%' ボタンと銀行検索レイヤの紐づけ '%>
            csBindSelectBox_BankSearch("#"+xstrBankButtunSelectId, apBankSelectMap[xstrBankSelectId], xLayerLevel, null, 350);
            <%' ボタンと銀行支店検索レイヤの紐づけ '%>
            csBindSelectBox_BankBranchSearch("#"+xstrBankButtonBranchSelectId, apBankBranchSelectMap[xstrBankBranchSelectId], xLayerLevel, null, 350);
        }
    }
}

<%
'******
'*----- 基本設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_BaseSetting
'*  機能概要    : 基本設定レイヤに指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asShowMessage_BaseSetting(vMessage) {
    $("#spanMessage_BaseSetting").html(vMessage);
    $("#idMessageBlock_BaseSetting").show();
    asShowLayer("divBaseSettingLayer");
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_BaseSetting
'*  機能概要    : 基本設定更新処理（基本設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asUpdate_BaseSetting() {
    <%' パラメータ取得のためのオブジェクトをフレームより作成 '%>
    var apSettingParameter = cfCreateParameterObj("frmBaseSetting");
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apSettingParameter.getDataMap();
    xDataMap["lngEigyoshoInfoTempUpdateFlg"] = asEigyoshoInfoTempUpdateFlg ? 1 : 0;
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_BaseSetting");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asUpdate_BaseSetting"
        ,url        : "../tmfd90/kensakuAjax_baseSettingUpdate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divBase_Setting").html("");
            cfConfirmClosePopup = function() {return true};
            }
            asShowMessage_BaseSetting(json.strResultMessage);
            asEigyoshoInfoTempUpdateFlg = false;
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_BaseSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#idMessageBlock_BaseSetting").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asInitBaseSettingDisplay
'*  機能概要    : 基本設定レイヤの初期表示設定（基本設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
%>
function asInitBaseSettingDisplay(){
    <%'銀行の表示制御 '%>
    var xSelectedBancCode = $("#hidMeisaiSearchResult_bankCode_Base").val();
    if(xSelectedBancCode === "0") {
        asToggle_BaseSettingBankSelectView(false);
    } else {
        asToggle_BaseSettingBankSelectView(true);
    }

    <%'新税額算定区分と新事業者区分の表示制御 '%>
   	var xDate  = $(".dateZigyosyaStart").val();
    var xDisabled = false;
    if (xDate == "") {
        xDisabled = true;
    }
    if (xDisabled) {
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(true);
    } else {
        asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(false);
    }

    <%'税額算定区分の表示制御 '%>
    switch($("#idZigyosyaKubun_Base").val() - 0){
    case <% cwstr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_MENZEI) %>:
        <% '企業発行適格請求書_事業者区分が免税事業者の場合 %>
        asToggle_BaseSettingTaxSanteiKubunSelectView(false);
        break;
    case <% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON) %>:
        <% '企業発行適格請求書_事業者区分が未選択の場合 %>
        asToggle_BaseSettingTaxSanteiKubunSelectView(false);
        break;
    default:
        <% '企業発行適格請求書_事業者区分が課税事業者の場合 %>
        asToggle_BaseSettingTaxSanteiKubunSelectView(true);
        break;
    }

    <%'新税額算定区分の表示制御 '%>
    switch($("#idZigyosyaKubun_BaseNew").val() - 0){
    case <% cwstr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_MENZEI) %>:
        <% '企業発行適格請求書_新事業者区分が免税事業者の場合 %>
        asToggle_BaseSettingTaxSanteiKubunSelectViewNew(false);
        break;
    case <% cwStr(P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON) %>:
        <% '企業発行適格請求書_新事業者区分が未選択の場合 %>
        asToggle_BaseSettingTaxSanteiKubunSelectViewNew(false);
        break;
    default:
        <% '企業発行適格請求書_新事業者区分が課税事業者の場合 %>
        asToggle_BaseSettingTaxSanteiKubunSelectViewNew(true);
        break;
        }

    <%'適格請求書発行事業者登録番号の表示制御 '%>
    asToggle_BaseSettingZigyosyaNo();

    <%'閉じる前の確認要求(共通関数を上書き) '%>
    cfConfirmClosePopup = function() {
        var xFlgModify = false;

        if( $(".PopupWrapperSecond").is(":visible") ){
            <%'二段目のレイヤであれば、閉じる前の確認要求は不要のため、処理を抜ける'%>
            return true;
        }
        if ($("#idShiireName").val() !== cfConfirmClosePopup.strShiireName) {
            xFlgModify = true;
        }
        if ($("#idShiireRyakusho").val() !== cfConfirmClosePopup.strShiireRyakusho) {
            xFlgModify = true;
        }
        if ($("#idZipCode").val() !== cfConfirmClosePopup.strZipCode) {
            xFlgModify = true;
        }
        if ($("#idAddress1").val() !== cfConfirmClosePopup.strAddress1) {
            xFlgModify = true;
        }
        if ($("#idAddress2").val() !== cfConfirmClosePopup.strAddress2) {
            xFlgModify = true;
        }
        if ($("#idTel").val() !== cfConfirmClosePopup.strTel) {
            xFlgModify = true;
        }
        if ($("#idFax").val() !== cfConfirmClosePopup.strFax) {
            xFlgModify = true;
        }
        if ($("#idBank_Base").val() !== cfConfirmClosePopup.strBankBase) {
            xFlgModify = true;
        }
        if ($("#idBankBranch_Base").val() !== cfConfirmClosePopup.strBankBranchBase) {
            xFlgModify = true;
        }
        if ($("input[name=intYokinType]:checked").val() !== cfConfirmClosePopup.intYokinType) {
            xFlgModify = true;
        }
        if ($("#idKouzaNumber").val() !== cfConfirmClosePopup.strKouzaNumber) {
            xFlgModify = true;
        }
        if ($("#idKouzaName").val() !== cfConfirmClosePopup.strKouzaName) {
            xFlgModify = true;
        }        
        if ($("#idZigyosyaKubun_Base").val() !== cfConfirmClosePopup.strZigyosyaKubunBase) {
            xFlgModify = true;
        }        
        if ($("input[name=intTaxSanteiKubun]:checked").val() !== cfConfirmClosePopup.intTaxSanteiKubun) {
            xFlgModify = true;
        }     
        if ($("#idZigyosyaKubun_BaseNew").val() !== cfConfirmClosePopup.strZigyosyaKubunBaseNew) {
            xFlgModify = true;
        }        
        if ($("input[name=intTaxSanteiKubunNew]:checked").val() !== cfConfirmClosePopup.intTaxSanteiKubunNew) {
            xFlgModify = true;
        } 
        if ($("#dateZigyosyaNo_Y").val() !== cfConfirmClosePopup.intDateZigyosyaNoY) {
            xFlgModify = true;
        }        
        if ($("#dateZigyosyaNo_M").val() !== cfConfirmClosePopup.intDateZigyosyaNoM) {
            xFlgModify = true;
        }        
        if ($("#dateZigyosyaNo_D").val() !== cfConfirmClosePopup.intDateZigyosyaNoD) {
            xFlgModify = true;
        }  
        if ($("#dateZigyosyaStart_Y").val() !== cfConfirmClosePopup.intDateZigyosyaStartY) {
            xFlgModify = true;
        }        
        if ($("#dateZigyosyaStart_M").val() !== cfConfirmClosePopup.intDateZigyosyaStartM) {
            xFlgModify = true;
        }        
        if ($("#dateZigyosyaStart_D").val() !== cfConfirmClosePopup.intDateZigyosyaStartD) {
            xFlgModify = true;
        } 
        if (asEigyoshoInfoTempUpdateFlg === true) {
            xFlgModify = true;
        }
        if (xFlgModify) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        }
        cfConfirmClosePopup = function() {return true};
        return true;
    };
    
    apDateZigyosyaNo.setWeekName();
    apDateZigyosyaStart.setWeekName();
    cfConfirmClosePopup.strShiireName = $("#idShiireName").val();
    cfConfirmClosePopup.strShiireRyakusho = $("#idShiireRyakusho").val();
    cfConfirmClosePopup.strZipCode = $("#idZipCode").val();
    cfConfirmClosePopup.strAddress1 = $("#idAddress1").val();
    cfConfirmClosePopup.strAddress2 = $("#idAddress2").val();
    cfConfirmClosePopup.strTel = $("#idTel").val();
    cfConfirmClosePopup.strFax = $("#idFax").val();
    cfConfirmClosePopup.strBankBase = apBankSelectMap["idBank_Base"].strInitValue;
    cfConfirmClosePopup.strBankBranchBase = apBankBranchSelectMap["idBankBranch_Base"].strInitValue;
    cfConfirmClosePopup.intYokinType = $("input[name=intYokinType]:checked").val();
    cfConfirmClosePopup.strKouzaNumber = $("#idKouzaNumber").val();
    cfConfirmClosePopup.strKouzaName = $("#idKouzaName").val();
    cfConfirmClosePopup.strZigyosyaKubunBase = $("#idZigyosyaKubun_Base").val();
    cfConfirmClosePopup.intTaxSanteiKubun = $("input[name=intTaxSanteiKubun]:checked").val();
    cfConfirmClosePopup.strZigyosyaKubunBaseNew = $("#idZigyosyaKubun_BaseNew").val();
    cfConfirmClosePopup.intTaxSanteiKubunNew = $("input[name=intTaxSanteiKubunNew]:checked").val();
    cfConfirmClosePopup.intDateZigyosyaNoY = $("#dateZigyosyaNo_Y").val();
    cfConfirmClosePopup.intDateZigyosyaNoM = $("#dateZigyosyaNo_M").val();
    cfConfirmClosePopup.intDateZigyosyaNoD = $("#dateZigyosyaNo_D").val();
    cfConfirmClosePopup.intDateZigyosyaStartY = $("#dateZigyosyaStart_Y").val();
    cfConfirmClosePopup.intDateZigyosyaStartM = $("#dateZigyosyaStart_M").val();
    cfConfirmClosePopup.intDateZigyosyaStartD = $("#dateZigyosyaStart_D").val();

}

<%'
'************************************************************************
'*  JS関数名    : asToggle_BaseSettingBankSelectView
'*  機能概要    : 基本設定レイヤの銀行支店～口座名の表示制御（基本設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:表示/活性
'*                             false:非表示/非活性
'*  備考        : レイヤ読み込み時・銀行セレクトボックス変更時に使用
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggle_BaseSettingBankSelectView(vActiveFlag){
    if(vActiveFlag === true) {
        $("#tdCellHeaderBankBranchSearchBase").addClass("cell_header_bank_branch_search_Base");
        $("#imgBaseSettingBankBranchRequired").show();
        $("#btnSearch_BankBranch_Base").show();
        $("input[name='intYokinType']").prop("disabled",false);
        if($("input[name='intYokinType']:checked").val() === undefined) {
            $("#intYokinType_0").prop("checked",true);
        }
        $("#idKouzaNumber").prop("disabled",false);
        $("#imgBaseSettingKouzaNumberRequired").show();
        $("#idKouzaName").prop("disabled",false);
        $("#imgBaseSettingKouzaNameRequired").show();
        
    } else {
        $("#tdCellHeaderBankBranchSearchBase").removeClass("cell_header_bank_branch_search_Base");
        $("#imgBaseSettingBankBranchRequired").hide();
        $("#btnSearch_BankBranch_Base").hide();
        $("input[name='intYokinType']").prop("disabled",true);
        $("#idKouzaNumber").prop("disabled",true);
        $("#imgBaseSettingKouzaNumberRequired").hide();
        $("#idKouzaName").prop("disabled",true);
        $("#imgBaseSettingKouzaNameRequired").hide();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_BaseSettingTaxSanteiKubunSelectView
'*  機能概要    : 基本設定レイヤの税額算定区分の表示制御（基本設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:表示/活性
'*                             false:非表示/非活性
'*  備考        : レイヤ読み込み時・事業者区分セレクトボックス変更時に使用
'*  更新履歴    : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
%>
function asToggle_BaseSettingTaxSanteiKubunSelectView(vActiveFlag){
    if(vActiveFlag) {
        $("input[name='intTaxSanteiKubun']").prop("disabled",false);      
    } else {
        $("input[name='intTaxSanteiKubun']").prop("disabled",true);
        if($("#idZigyosyaKubun_Base").val()-0 !==1 && $("#idZigyosyaKubun_BaseNew").val()-0 !==1){
            $(".dateZigyosyaNo").prop("disabled",true);
            $("#imgDateZigyosyaNo_Calender").hide();
            $("#idSeikyusyoHakkouZigyosyaNo").prop("disabled",true);
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_BaseSettingTaxSanteiKubunSelectViewNew
'*  機能概要    : 基本設定レイヤの新税額算定区分の表示制御（基本設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:表示/活性
'*                             false:非表示/非活性
'*  備考        : レイヤ読み込み時・新事業者区分セレクトボックス変更時に使用
'*  更新履歴    : Rev 24.2.21   V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
'************************************************************************
%>
function asToggle_BaseSettingTaxSanteiKubunSelectViewNew(vActiveFlag){
    if(vActiveFlag) {
        $("input[name='intTaxSanteiKubunNew']").prop("disabled",false);      
    } else {
        $("input[name='intTaxSanteiKubunNew']").prop("disabled",true);
        if($("#idZigyosyaKubun_Base").val()-0 !==1 && $("#idZigyosyaKubun_BaseNew").val()-0 !==1){
            $(".dateZigyosyaNo").prop("disabled",true);
            $("#imgDateZigyosyaNo_Calender").hide();
            $("#idSeikyusyoHakkouZigyosyaNo").prop("disabled",true);
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_BaseSettingZigyosyaKubun_BaseSelectNew
'*  機能概要    : 基本設定レイヤの新事業者区分の表示制御（基本設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:表示/活性
'*                             false:非表示/非活性
'*  備考        : レイヤ読み込み時・新事業者区分開始日セレクトボックス変更時に使用
'*  更新履歴    : Rev 24.2.21   V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
'************************************************************************
%>
function asToggle_BaseSettingZigyosyaKubun_BaseSelectNew(vActiveFlag){
    if($("#dateZigyosyaStart_Y").val() != ""  && $("#dateZigyosyaStart_M").val() != "" && $("#dateZigyosyaStart_D").val() != ""){
        var $xDateZigyosyaStart = "" + $("#dateZigyosyaStart_Y").val() + "/" + $("#dateZigyosyaStart_M").val() + "/" + $("#dateZigyosyaStart_D").val() + "";
        var $xnowDate = $("#strBaseSettingWorkCreateDate").val().substring(0, 10);

        //新事業者区分開始日 <= システム日付の場合
        if($xDateZigyosyaStart <= $xnowDate){
            if($("#idZigyosyaKubun_BaseNew").val()-0 != 1){
                $("#idSeikyusyoHakkouZigyosyaNo").attr("disabled", "disabled");
                $(".dateZigyosyaNo").attr("disabled", "disabled");
                $("#imgDateZigyosyaNo_Calender").hide();
            }
            else{
                $("#idSeikyusyoHakkouZigyosyaNo").removeAttr("disabled");
                $(".dateZigyosyaNo").removeAttr("disabled");
                $("#imgDateZigyosyaNo_Calender").show();
            }
        }
        else{
            if(vActiveFlag) {
                $("#idZigyosyaKubun_BaseNew").attr("disabled", "disabled");
                $("#intTaxSanteiKubunNew").attr("disabled", "disabled");
            } else {
                $("#idZigyosyaKubun_BaseNew").removeAttr("disabled");
                $("#intTaxSanteiKubunNew").removeAttr("disabled");
            }
        }
    }
    else{
        if(vActiveFlag) {
            $("#idZigyosyaKubun_BaseNew").attr("disabled", "disabled");
            $("#intTaxSanteiKubunNew").attr("disabled", "disabled");
        } else {
            $("#idZigyosyaKubun_BaseNew").removeAttr("disabled");
            $("#intTaxSanteiKubunNew").removeAttr("disabled");
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_BaseSettingZigyosyaNo
'*  機能概要    : 基本設定レイヤの適格請求書発行事業者登録番号の表示制御（基本設定レイヤ）
'*  引数        : なし
'*  備考        : レイヤ読み込み時・新事業者区分開始日、新事業者区分セレクトボックス変更時に使用
'*  更新履歴    : Rev 24.4.4   V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by 横尾
'************************************************************************
%>
function asToggle_BaseSettingZigyosyaNo(){
	if($("#dateZigyosyaStart_Y").val() != ""  && $("#dateZigyosyaStart_M").val() != "" && $("#dateZigyosyaStart_D").val() != ""){
        var $xDateZigyosyaStart = "" + $("#dateZigyosyaStart_Y").val() + "/" + $("#dateZigyosyaStart_M").val() + "/" + $("#dateZigyosyaStart_D").val() + "";
        var $xnowDate = $("#strBaseSettingWorkCreateDate").val().substring(0, 10);

	    //新事業者区分開始日 <= システム日付の場合
        if($xDateZigyosyaStart <= $xnowDate){
            if($("#idZigyosyaKubun_BaseNew").val()-0 != 1){
                $("#idSeikyusyoHakkouZigyosyaNo").attr("disabled", "disabled");
                $(".dateZigyosyaNo").attr("disabled", "disabled");
                $("#imgDateZigyosyaNo_Calender").hide();
            }
            else{
                $("#idSeikyusyoHakkouZigyosyaNo").removeAttr("disabled");
                $(".dateZigyosyaNo").removeAttr("disabled");
                $("#imgDateZigyosyaNo_Calender").show();
            }
        }
	}
	if($("#dateZigyosyaStart_Y").val() == ""  && $("#dateZigyosyaStart_M").val() == "" && $("#dateZigyosyaStart_D").val() == ""){
	    if($("#idZigyosyaKubun_Base").val()-0 != 1){
	        $("#idSeikyusyoHakkouZigyosyaNo").attr("disabled", "disabled");
	        $(".dateZigyosyaNo").attr("disabled", "disabled");
	        $("#imgDateZigyosyaNo_Calender").hide();
	    }
	    else{
	        $("#idSeikyusyoHakkouZigyosyaNo").removeAttr("disabled");
	        $(".dateZigyosyaNo").removeAttr("disabled");
	        $("#imgDateZigyosyaNo_Calender").show();
	    }	
	}
}

<%
'************************************************************************
'*  JS関数名    : asControl_TekikakuSeikyushoJigyoshaNumberOutputKubun()
'*  機能概要    : 適格請求書発行事業者登録番号出力区分の活性・非活性制御
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 以下２項目の値状態より制御が確定する
'*              : ・消費税計算区分 
'*              : ・適格請求書仕入先登録番号
'*  更新履歴    : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
%>
function asControl_TekikakuSeikyushoJigyoshaNumberOutputKubun(){

    const xTaishoTourokuNumber = $("#hidTekikakuSeikyushoJigyoshaNumber").val();
    
    let $control = $("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]");
    if (xTaishoTourokuNumber == "") {
        <%' 適格請求書仕入先登録番号が空だった場合は適格請求書発行事業者登録番号出力区分を全非活性とする '%>
        <%' (強制的に「出力しない」に戻す)' %>
        $control.prop("disabled",true);
        $control.val(['<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>']);
    } else {
        $control.prop("disabled",false);

        <%' 消費税計算区分が1(：伝票単位)以外だった場合は適格請求書発行事業者登録番号出力区分のうち[納品明細書に出力]のみを非活性とする '%>
        <%' (非活性後、選択されていたら強制的に「出力しない」に戻す)' %>
        
        const xTaxKeisanKubun = $("#selShohizeiKeisanKubun").val();
        $control = $("#lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>");
        if (xTaxKeisanKubun != "<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>") {
            $control.prop("disabled",true);
            if ($control.prop("checked")) {
                $("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]").val(['<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>']);
            }
        } else {
            $control.prop("disabled",false);
        }

        <%' 消費税計算区分が企業請求単位、伝票単位のいずれでも無い場合は適格請求書発行事業者登録番号出力区分のうち[支払通知書に出力]のみを非活性とする '%>
        <%' (非活性後、選択されていたら強制的に「出力しない」に戻す)' %>

        $control = $("#lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>");

        if (xTaxKeisanKubun != "<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>" && xTaxKeisanKubun != "<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO) %>" ){
            $control.prop("disabled",true);
            if ($control.prop("checked")){
                $("input[name=lngTekikakuSeikyushoJigyoshaNumberOutputKubun]").val(['<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>']);
            }
        } else {
            $control.prop("disabled",false);
        }

    }
}

<%
'******
'*----- 取引設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asInitKigyoSettingDisplay
'*  機能概要    : 取引設定レイヤ読み込み時の初期表示制御（取引設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asInitKigyoSettingDisplay(){
    <%'銀行セレクトボックス初期化 '%>
    asInitialize_BankSelect("Kigyo");

    var xSakiNameShowFlag = $("input[name='idSakiNameDisplayKbn']:checked").val() - 0 === 1 ? true : false;
    var xSakiAddressShowFlag = $("input[name='idSakiAddressDisplayKbn']:checked").val() - 0 !== 0 ? true : false;
    var xMotoNameShowFlag = $("input[name='idMotoNameDisplayKbn']:checked").val() - 0 === 1 ? true : false;
    var xMotoAddressShowFlag = $("input[name='idMotoAddressDisplayKbn']:checked").val() - 0 !== 0 ? true : false;
    var xMotoBankShowFlag = $("input[name='idMotoFurikomiDisplayKbn']:checked").val() - 0 !== 0 ? true : false;

    <%'タイトルの表示 '%>
    $("#divKigyoSettingLayer_main").find("div.divTitleBox3").html("取引設定");

    <%'請求先企業名の表示設定 '%>
    asToggleKigyoSettingSakiEditNameDisplayKbn(xSakiNameShowFlag);
    <%'請求先住所の表示設定 '%>
    asToggleKigyoSettingSakiEditAddressDisplayKbn(xSakiAddressShowFlag);
    <%'自社名称の表示設定 '%>
    asToggleKigyoSettingMotoEditNameDisplayKbn(xMotoNameShowFlag);
    <%'請求元住所の表示設定 '%>
    asToggleKigyoSettingMotoEditAddressDisplayKbn(xMotoAddressShowFlag);
    <%'請求元振込先の表示設定 '%>
    asToggleKigyoSettingMotoEditBankDisplayKbn(xMotoBankShowFlag);
    <%'FTP出荷ﾃﾞｰﾀ更新区分制御 '%>
    asToggleKigyoSettingFtpDataKbn();
    <%'発注時コメント使用区分制 '%>
    asToggleKigyoSettingHacchuCommentKbn(true);
    <%'自社管理コード使用区分の設定ボタン表示制御 '%>
    asToggleJishaKanriCodeUseKbn();
    <%'注意書きを非表示 '%>
    $(".tab_caution").hide();
    <%'消費税計算区分のセレクトボックスchange処理を実行'%>
    asShohizeiKeisanKubunChange();

    <%'閉じる前の確認要求(共通関数を上書き) '%>
    cfConfirmClosePopup = function() {
        var xFlgModify = false;
        <%'二段目のレイヤであれば、閉じる前の確認要求は不要のため、処理を抜ける'%>
        if( $(".PopupWrapperSecond").is(":visible") ){
            return true;
        }
        <%'取引設定情報タブ '%>
        if ($("input[name=idJidoSyukkaKbn]:checked").val() !== cfConfirmClosePopup.intJidoSyukkaKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idFtpDataKbn]:checked").val() !== cfConfirmClosePopup.intFtpDataKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idHacchuCommentKbn]:checked").val() !== cfConfirmClosePopup.intHacchuCommentKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idHacchuMailKbn]:checked").val() !== cfConfirmClosePopup.intHacchuMailKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idTsuikaHaisoKbn]:checked").val() !== cfConfirmClosePopup.intTsuikaHaisoKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idNKaUseKbn]:checked").val() !== cfConfirmClosePopup.intNKaUseKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idKigyoEigyoshoKbn]:checked").val() !== cfConfirmClosePopup.intKigyoEigyoshoKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idSyukkaDataAutoSyokuzaiCdKbn]:checked").val() !== cfConfirmClosePopup.intSyukkaDataAutoSyokuzaiCdKbn) {
            xFlgModify = true;
        }
        if ($("input[name=idJishaKanriCodeUseKbn]:checked").val() !== cfConfirmClosePopup.intJishaKanriCodeUseKbn) {
            xFlgModify = true;
        }

        <%'請求先情報タブ '%>
        if ($("input[name=idSakiNameDisplayKbn]:checked").val() !== cfConfirmClosePopup.intSakiNameDisplayKbn) {
            xFlgModify = true;
        }
        if ($("#idSakiName").val() !== cfConfirmClosePopup.strSakiName) {
            xFlgModify = true;
        }
        if ($("input[name=idSakiAddressDisplayKbn]:checked").val() !== cfConfirmClosePopup.intSakiAddressDisplayKbn) {
            xFlgModify = true;
        }
        if ($("#idSakiZipCode").val() !== cfConfirmClosePopup.strSakiZipCode) {
            xFlgModify = true;
        }
        if ($("#idSakiAddress1").val() !== cfConfirmClosePopup.strSakiAddress1) {
            xFlgModify = true;
        }
        if ($("#idSakiAddress2").val() !== cfConfirmClosePopup.strSakiAddress2) {
            xFlgModify = true;
        }
        if ($("input[name=idSakiFcKbn]:checked").val() !== cfConfirmClosePopup.intSakiFcKbn) {
            xFlgModify = true;
        }

        <%'請求元情報タブ '%>
        if ($("input[name=idMotoNameDisplayKbn]:checked").val() !== cfConfirmClosePopup.intMotoNameDisplayKbn) {
            xFlgModify = true;
        }
        if ($("#idMotoName").val() !== cfConfirmClosePopup.strMotoName) {
            xFlgModify = true;
        }
        if ($("input[name=idMotoAddressDisplayKbn]:checked").val() !== cfConfirmClosePopup.intMotoAddressDisplayKbn) {
            xFlgModify = true;
        }
        if ($("#idMotoZipCode").val() !== cfConfirmClosePopup.strMotoZipCode) {
            xFlgModify = true;
        }
        if ($("#idMotoAddress1").val() !== cfConfirmClosePopup.strMotoAddress1) {
            xFlgModify = true;
        }
        if ($("#idMotoAddress2").val() !== cfConfirmClosePopup.strMotoAddress2) {
            xFlgModify = true;
        }
        if ($("#idMotoTel").val() !== cfConfirmClosePopup.strMotoTel) {
            xFlgModify = true;
        }
        if ($("#idMotoFax").val() !== cfConfirmClosePopup.strMotoFax) {
            xFlgModify = true;
        }
        if ($("input[name=idMotoFurikomiDisplayKbn]:checked").val() !== cfConfirmClosePopup.intMotoFurikomiDisplayKbn) {
            xFlgModify = true;
        }
        if ($("#idBank_Kigyo").val() !== cfConfirmClosePopup.strBankKigyo) {
            xFlgModify = true;
        }
        if ($("#idBankBranch_Kigyo").val() !== cfConfirmClosePopup.strBankBranchKigyo) {
            xFlgModify = true;
        }
        if ($("input[name=idMotoYokinType]:checked").val() !== cfConfirmClosePopup.intMotoYokinType) {
            xFlgModify = true;
        }
        if ($("#idMotoBankAccountNumber").val() !== cfConfirmClosePopup.strMotoBankAccountNumber) {
            xFlgModify = true;
        }
        if ($("#idMotoBankAccountName").val() !== cfConfirmClosePopup.strMotoBankAccountName) {
            xFlgModify = true;
        }
        if ($("input[name=idMotoEigyoshoOutputKbn]:checked").val() !== cfConfirmClosePopup.intMotoEigyoshoOutputKbn) {
            xFlgModify = true;
        }
        if (asEigyoshoInfoTempUpdateFlg === true) {
            xFlgModify = true;
        }
        if (asEigyoshoTempUpdateFlg === true) {
            xFlgModify = true;
        }
        if (asJishaKanriCodeTempUpdateFlg === true) {
            xFlgModify = true;
        }
        if (apJishaKanriCodeSettingModifyFlg === true) {
            xFlgModify = true;
        }
        if (asGet_JishaKanriCodeSettingMeisaiModify()) {
            xFlgModify = true;
        }
        if (xFlgModify) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        }
        cfConfirmClosePopup = function() {return true};
        return true;
    };
    cfConfirmClosePopup.intJidoSyukkaKbn = $("input[name=idJidoSyukkaKbn]:checked").val();
    cfConfirmClosePopup.intFtpDataKbn = $("input[name=idFtpDataKbn]:checked").val();
    cfConfirmClosePopup.intHacchuCommentKbn = $("input[name=idHacchuCommentKbn]:checked").val();

    cfConfirmClosePopup.intHacchuMailKbn = $("input[name=idHacchuMailKbn]:checked").val();

    cfConfirmClosePopup.intTsuikaHaisoKbn = $("input[name=idTsuikaHaisoKbn]:checked").val();
    cfConfirmClosePopup.intNKaUseKbn = $("input[name=idNKaUseKbn]:checked").val();
    cfConfirmClosePopup.intKigyoEigyoshoKbn = $("input[name=idKigyoEigyoshoKbn]:checked").val();
    cfConfirmClosePopup.intSyukkaDataAutoSyokuzaiCdKbn = $("input[name=idSyukkaDataAutoSyokuzaiCdKbn]:checked").val();
    cfConfirmClosePopup.intJishaKanriCodeUseKbn = $("input[name=idJishaKanriCodeUseKbn]:checked").val();

    cfConfirmClosePopup.intSakiNameDisplayKbn = $("input[name=idSakiNameDisplayKbn]:checked").val();
    cfConfirmClosePopup.strSakiName = $("#idSakiName").val();
    cfConfirmClosePopup.intSakiAddressDisplayKbn = $("input[name=idSakiAddressDisplayKbn]:checked").val();
    cfConfirmClosePopup.strSakiZipCode = $("#idSakiZipCode").val();
    cfConfirmClosePopup.strSakiAddress1 = $("#idSakiAddress1").val();
    cfConfirmClosePopup.strSakiAddress2 = $("#idSakiAddress2").val();
    cfConfirmClosePopup.intSakiFcKbn = $("input[name=idSakiFcKbn]:checked").val();

    cfConfirmClosePopup.intMotoNameDisplayKbn = $("input[name=idMotoNameDisplayKbn]:checked").val();
    cfConfirmClosePopup.strMotoName = $("#idMotoName").val();
    cfConfirmClosePopup.intMotoAddressDisplayKbn = $("input[name=idMotoAddressDisplayKbn]:checked").val();
    cfConfirmClosePopup.strMotoZipCode = $("#idMotoZipCode").val();
    cfConfirmClosePopup.strMotoAddress1 = $("#idMotoAddress1").val();
    cfConfirmClosePopup.strMotoAddress2 = $("#idMotoAddress2").val();
    cfConfirmClosePopup.strMotoTel = $("#idMotoTel").val();
    cfConfirmClosePopup.strMotoFax = $("#idMotoFax").val();
    cfConfirmClosePopup.intMotoFurikomiDisplayKbn = $("input[name=idMotoFurikomiDisplayKbn]:checked").val();
    cfConfirmClosePopup.strBankKigyo = apBankSelectMap["idBank_Kigyo"].strInitValue;
    cfConfirmClosePopup.strBankBranchKigyo = apBankBranchSelectMap["idBankBranch_Kigyo"].strInitValue;
    cfConfirmClosePopup.intMotoYokinType = $("input[name=idMotoYokinType]:checked").val();
    cfConfirmClosePopup.strMotoBankAccountNumber = $("#idMotoBankAccountNumber").val();
    cfConfirmClosePopup.strMotoBankAccountName = $("#idMotoBankAccountName").val();
    cfConfirmClosePopup.intMotoEigyoshoOutputKbn = $("input[name=idMotoEigyoshoOutputKbn]:checked").val();
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_KigyoSettingBankSelectView
'*  機能概要    : 取引設定レイヤ読み込み時の銀行支店～口座名の表示制御（取引設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asInitialize_KigyoSettingBankSelectView(){
    var xSelectedBancCode = $("#hidMotoFurikomiDisplayKbn").val();
    if(xSelectedBancCode === "0") {
        asToggle_KigyoSettingBankSelectView(false);
    } else {
        asToggle_KigyoSettingBankSelectView(true);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_KigyoSettingBankSelectView
'*  機能概要    : 取引設定レイヤの銀行支店～口座名の表示制御（取引設定レイヤ）
'*  引数        : vActiveFlag：表示制御フラグ
'*                             true:表示/活性
'*                             false:非表示/非活性
'*  備考        : レイヤ読み込み時・銀行セレクトボックス変更時に使用
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggle_KigyoSettingBankSelectView(vActiveFlag){
    if(vActiveFlag === true) {
        $("#imgKigyoSettingBankBranchRequired").show();
        $(".lbl_kigyo_setting_moto_bank").hide();
        $(".input_kigyo_setting_moto_bank").show();
    } else {
        $("#imgKigyoSettingBankBranchRequired").hide();
        $(".lbl_kigyo_setting_moto_bank").show();
        $(".input_kigyo_setting_moto_bank").hide();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_KigyoSetting
'*  機能概要    : 取引設定レイヤにメッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asShowMessage_KigyoSetting(vMessage) {
    $("#spanMessage_KigyoSetting").html(vMessage);
    $("#idMessageBlock_KigyoSetting").show();
    asShowLayer("divKigyoSettingLayer_main");
    $("[name=imgCmdBack_JishaKanri]").hide();
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asChangeTab
'*  機能概要    : タブ操作
'*  引数        : vKey : クリックされたタブ
'*              :        (1:P_CON_TAB_TORIHIKI(取引設定情報),
'*              :         2:P_CON_TAB_SEIKYUSAKI(請求先情報),
'*              :         3:P_CON_TAB_SEIKYUMOTO(請求元情報))
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*             : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
%>
function asChangeTab(vKey) {            
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    $(".tbl_Tab").hide();
    $(".cell_tab").removeClass("cell_tab_on, cell_tab_off");
    switch(vKey){
        case <% cwstr(P_CON_TAB_TORIHIKI) %>:
            $("#tbl_Torihiki").show();
            $("#cell_Torihiki").addClass("cell_tab_on");
            $("#cell_Seikyusaki").addClass("cell_tab_off");
            $("#cell_Seikyumoto").addClass("cell_tab_off");
            $(".tab_caution").hide();
            $(".sample-container").removeClass("hidden-SettingKengenText");
            $(".sample-container").addClass("visible-SettingKengenText");
            break;
        case <% cwStr(P_CON_TAB_SEIKYUSAKI) %>:
            $("#tbl_Seikyusaki").show();
            $("#cell_Torihiki").addClass("cell_tab_off");
            $("#cell_Seikyusaki").addClass("cell_tab_on");
            $("#cell_Seikyumoto").addClass("cell_tab_off");
            $(".tab_caution").show();
            $(".sample-container").addClass("hidden-SettingKengenText");
            $(".sample-container").removeClass("visible-SettingKengenText");
            break;
        case <% cwStr(P_CON_TAB_SEIKYUMOTO) %>:
            $("#tbl_Seikyumoto").show();
            $("#cell_Torihiki").addClass("cell_tab_off");
            $("#cell_Seikyusaki").addClass("cell_tab_off");
            $("#cell_Seikyumoto").addClass("cell_tab_on");
            $(".tab_caution").show();
            $(".sample-container").addClass("hidden-SettingKengenText");
            $(".sample-container").removeClass("visible-SettingKengenText");
            break;
        default:
    }
    asShowLayer("divKigyoSettingLayer_main");
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingFtpDataKbn
'*  機能概要    : 取引設定レイヤ_取引情報タブ_FTP出荷ﾃﾞｰﾀ更新区分制御
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingFtpDataKbn() {
    var xUseFlag = ($("input[name='idFtpDataKbn']:checked").val() - 0 !== 0);
    <%'取引設定レイヤのFTP出荷ﾃﾞｰﾀ更新区分制御'%>

    if(xUseFlag) {
        $("img[name='imgKigyoSettingEigyoshoSetting']").show();
        $("img[name='imgKigyoSettingEigyoshoSettingGray']").hide();
    } else {
        $("img[name='imgKigyoSettingEigyoshoSetting']").hide();
        $("img[name='imgKigyoSettingEigyoshoSettingGray']").show();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingHacchuCommentKbn
'*  機能概要    : 取引設定レイヤ_取引情報タブ_発注時コメント使用区分制
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingHacchuCommentKbn(vOnLoadFlg) {
    var xUseFlag = ($("input[name='idHacchuCommentKbn']:checked").val() - 0 !== 0);
    <%'発注時コメント使用区分制御'%>
    if(xUseFlag) {
        $("input[name='idHacchuMailKbn']").prop("disabled", false);
        if(!vOnLoadFlg) {
            $("#idHacchuMailKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON) %>").prop("checked", true);
        }
    } else {
        $("input[name='idHacchuMailKbn']").prop("disabled", true);
        $("#idHacchuMailKbn_<% cwStr(P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF) %>").prop("checked", true);
    }
}

<%
'************************************************************************
'*  JS関数名    : asShohizeiKeisanKubunChange()
'*  機能概要    : 取引設定レイヤ_取引情報タブ_消費税計算区分のセレクトボックス変更時の処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴　　: Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
%>
function asShohizeiKeisanKubunChange(){
    <%' 適格請求書発行事業者登録番号出力区分の制御処理を実施 '%>
    asControl_TekikakuSeikyushoJigyoshaNumberOutputKubun();

    <% '消費税計算区分の選択値を取得' %>
    var selectedValShohizei = $("#selShohizeiKeisanKubun").val();
    <% '請求システム出力区分の選択中のインデックスを保持 %>
    var selectedIndexSeikyu = $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex");
    <% '請求システム出力区分の要素数を取得' %>
    var count = $("#strSeikyuSystemSyutsuryokuKubun").children().length;
    for (var i=0; i<count; i++) {
        <% '請求システム出力区分のカスタムデータ属性を取得' %>
        var seikyuKubun = $("#strSeikyuSystemSyutsuryokuKubun option:eq("+ i +")");
        if($.inArray(selectedValShohizei, seikyuKubun.data("val")) !== -1){
            <% 'カスタムデータ属性と消費税計算区分の選択値が一致していたらセレクトを表示' %>
            seikyuKubun.show();
        }else{
            <% 'セレクトを非表示' %>
            seikyuKubun.hide();
        }
    }
    <% '現在選択中の請求システム出力区分が表示されているか' %>
    if($("#strSeikyuSystemSyutsuryokuKubun option:selected").css("display") == "none"){
        <% '表示されていない場合、消費税計算区分に応じて一番上の値を選択' %>
        switch (Number(selectedValShohizei)){
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 0);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 0);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 1);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 2);
                break;
            case <% cwstr(P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO) %>:
                $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", 3);
                break;
        }
    }else{
        <% '表示されている場合、選択値はそのまま' %>
        $("#strSeikyuSystemSyutsuryokuKubun").prop("selectedIndex", selectedIndexSeikyu)
    }
}

<%
'************************************************************************
'*  JS関数名    : asToggleJishaKanriCodeUseKbn
'*  機能概要    : 取引設定レイヤ_自社管理コード使用区分の設定ボタン表示制御
'*  引数        : なし
'*  備考        : なし
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asToggleJishaKanriCodeUseKbn() {
    var xUseFlag = ($("input[name='idJishaKanriCodeUseKbn']:checked").val() - 0 !== 0);
    <%'自社管理コード使用区分の設定ボタン制御'%>

    if(xUseFlag) {
        $("img[name='imgJishaKanriCodeSetting']").show();
        $("img[name='imgJishaKanriCodeSettingGray']").hide();
    } else {
        $("img[name='imgJishaKanriCodeSetting']").hide();
        $("img[name='imgJishaKanriCodeSettingGray']").show();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingSakiEditNameDisplayKbn
'*  機能概要    : 取引設定レイヤ_請求先情報タブ_企業名称表示区分制御
'*  引数        : vDisplayFlg：表示(Boolean)
'*                             True:企業表示名称を表示する
'*                             False:企業表示名称を表示しない
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingSakiEditNameDisplayKbn(vDisplayFlg) {
    if(vDisplayFlg) {
        $(".span_kigyo_setting_saki_name_display").show();
        if($(".input_kigyo_setting_saki_name").css("display") === "none") {
            asSakiNameUpdateFlg = false;
        }else {
            asSakiNameUpdateFlg = true;
        }
    } else {
        $(".span_kigyo_setting_saki_name_display").hide();
        asSakiNameUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingSakiEditName
'*  機能概要    : 取引設定レイヤ_請求先情報タブ_表示企業名称テキストボックス表示制御
'*  引数        : vEditFlg：編集表示フラグ(Boolean)
'*                          True:ラベルを隠しテキストボックスを表示する
'*                          False:テキストボックスを隠しラベルを表示する
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingSakiEditName(vEditFlg) {
    if(vEditFlg) {
        $(".lbl_kigyo_setting_saki_name").hide();
        $(".input_kigyo_setting_saki_name").show();
        asSakiNameUpdateFlg = true;
    } else {
        $(".lbl_kigyo_setting_saki_name").show();
        $(".input_kigyo_setting_saki_name").hide();
        asSakiNameUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingSakiEditAddressDisplayKbn
'*  機能概要    : 取引設定レイヤ_請求先情報タブ_請求先住所表示区分制御
'*  引数        : vDisplayFlg：表示(Boolean)
'*                             True:請求先住所を表示する
'*                             False:請求先住所を表示しない
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingSakiEditAddressDisplayKbn(vDisplayFlg) {
    if(vDisplayFlg) {
        $(".span_kigyo_setting_saki_address_display").show();
        if($(".input_kigyo_setting_saki_address").css("display") === "none") {
            asSakiAddressUpdateFlg = false;
        }else {
            asSakiAddressUpdateFlg = true;
        }
    } else {
        $(".span_kigyo_setting_saki_address_display").hide();
        asSakiAddressUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingSakiEditAddress
'*  機能概要    : 取引設定レイヤ_請求先情報タブ_表示企業住所テキストボックスを表示する
'*  引数        : vEditFlg：編集表示フラグ(Boolean)
'*                          True:ラベルを隠しテキストボックスを表示する
'*                          False:テキストボックスを隠しラベルを表示する
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingSakiEditAddress(vEditFlg) {
    if(vEditFlg) {
        $(".lbl_kigyo_setting_saki_address").hide();
        $(".input_kigyo_setting_saki_address").show();
        asSakiAddressUpdateFlg = true;
    } else {
        $(".lbl_kigyo_setting_saki_address").show();
        $(".input_kigyo_setting_saki_address").hide();
        asSakiAddressUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingMotoEditNameDisplayKbn
'*  機能概要    : 取引設定レイヤ_請求元情報タブ_表示自社名称表示区分制御
'*  引数        : vDisplayFlg：表示(Boolean)
'*                             True:自社表示名称を表示する
'*                             False:企自社表示名称を表示しない
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingMotoEditNameDisplayKbn(vDisplayFlg) {
    if(vDisplayFlg) {
        $(".span_kigyo_setting_moto_name_display").show();
        if($(".input_kigyo_setting_moto_name").css("display") === "none") {
            asMotoNameUpdateFlg = false;
        }else {
            asMotoNameUpdateFlg  = true;
        }
    } else {
        $(".span_kigyo_setting_moto_name_display").hide();
        asMotoNameUpdateFlg  = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingMotoEditName
'*  機能概要    : 取引設定レイヤ_請求元情報タブ_表示企業名称テキストボックス表示制御
'*  引数        : vEditFlg：編集表示フラグ(Boolean)
'*                          True:ラベルを隠しテキストボックスを表示する
'*                          False:テキストボックスを隠しラベルを表示する
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingMotoEditName(vEditFlg) {
    if(vEditFlg) {
        $(".lbl_kigyo_setting_moto_name").hide();
        $(".input_kigyo_setting_moto_name").show();
        asMotoNameUpdateFlg = true;
    } else {
        $(".lbl_kigyo_setting_moto_name").show();
        $(".input_kigyo_setting_moto_name").hide();
        asMotoNameUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingMotoEditAddressDisplayKbn
'*  機能概要    : 取引設定レイヤ_請求先情報タブ_請求元住所表示区分制御
'*  引数        : vDisplayFlg：表示(Boolean)
'*                             True:請求元住所を表示する
'*                             False:請求元住所を表示しない
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingMotoEditAddressDisplayKbn(vDisplayFlg) {
    if(vDisplayFlg) {
        $(".span_kigyo_setting_moto_address_display").show();
        if($(".input_kigyo_setting_moto_address").css("display") === "none") {
            asMotoAddressUpdateFlg = false;
        }else {
            asMotoAddressUpdateFlg = true;
        }
    } else {
        $(".span_kigyo_setting_moto_address_display").hide();
        asMotoAddressUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingMotoEditAddress
'*  機能概要    : 取引設定レイヤ_請求元情報タブ_表示企業住所テキストボックス表示制御
'*  引数        : vEditFlg：編集表示フラグ(Boolean)
'*                          True:ラベルを隠しテキストボックスを表示する
'*                          False:テキストボックスを隠しラベルを表示する
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingMotoEditAddress(vEditFlg) {
    if(vEditFlg) {
        $(".lbl_kigyo_setting_moto_address").hide();
        $(".input_kigyo_setting_moto_address").show();
        asMotoAddressUpdateFlg = true;
    } else {
        $(".lbl_kigyo_setting_moto_address").show();
        $(".input_kigyo_setting_moto_address").hide();
        asMotoAddressUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingMotoEditBankDisplayKbn
'*  機能概要    : 取引設定レイヤ_請求先情報タブ_振込先情報表示設定制御
'*  引数        : vDisplayFlg：表示(Boolean)
'*                             True:振込先情報を表示する
'*                             False:振込先情報を表示しない
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingMotoEditBankDisplayKbn(vDisplayFlg) {
    if(vDisplayFlg) {
        $(".span_kigyo_setting_moto_bank_display").show();
        if($(".input_kigyo_setting_moto_bank").css("display") === "none") {
            asMotoBankUpdateFlg = false;
        }else {
            asMotoBankUpdateFlg = true;
        }
    } else {
        $(".span_kigyo_setting_moto_bank_display").hide();
        asMotoBankUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingMotoEditBank
'*  機能概要    : 取引設定レイヤ_請求元情報タブ_取引銀行テキストボックス表示制御
'*  引数        : vEditFlg：編集表示フラグ(Boolean)
'*                          True:ラベルを隠しテキストボックスを表示する
'*                          False:テキストボックスを隠しラベルを表示する
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingMotoEditBank(vEditFlg) {
    if(vEditFlg) {
        $(".lbl_kigyo_setting_moto_bank").hide();
        $(".input_kigyo_setting_moto_bank").show();
        $(".img_kigyo_setting_moto_bank_table_header").show();
        asMotoBankUpdateFlg = true;
    } else {
        $(".lbl_kigyo_setting_moto_bank").show();
        $(".input_kigyo_setting_moto_bank").hide();
        asMotoBankUpdateFlg = false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleKigyoSettingMotoBankDisplayByBankCd
'*  機能概要    : 取引設定レイヤ_請求元情報タブ_取引銀行セレクトボックスによる表示制御
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggleKigyoSettingMotoBankDisplayByBankCd(){
    if($(".input_kigyo_setting_moto_bank").css("display") !== "none") {
        if($("#idBank_Kigyo").val() - 0 > 0) {
            $(".img_kigyo_setting_moto_bank_table_header").show();
        } else {
            $(".img_kigyo_setting_moto_bank_table_header").hide();
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_KigyoSetting
'*  機能概要    : 取引設定更新処理（取引設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asUpdate_KigyoSetting() {
    <%' パラメータ取得のためのオブジェクトをフレームより作成 '%>
    var apSettingParameter = cfCreateParameterObj("frmKigyoSetting");
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apSettingParameter.getDataMap();
    xDataMap["lngSakiNameUpdateFlg"] = asSakiNameUpdateFlg ? 1 : 0;
    xDataMap["lngSakiAddressUpdateFlg"] = asSakiAddressUpdateFlg ? 1 : 0;
    xDataMap["lngMotoNameUpdateFlg"] = asMotoNameUpdateFlg ? 1 : 0;
    xDataMap["lngMotoAddressUpdateFlg"] = asMotoAddressUpdateFlg ? 1 : 0;
    xDataMap["lngMotoBankUpdateFlg"] = asMotoBankUpdateFlg ? 1 : 0;
    xDataMap["lngEigyoshoTempUpdateFlg"] = asEigyoshoTempUpdateFlg ? 1 : 0;
    xDataMap["lngJishaKanriCodeTempUpdateFlg"] = asJishaKanriCodeTempUpdateFlg ? 1 : 0;
    xDataMap["lngEigyoshoInfoTempUpdateFlg"] = asEigyoshoInfoTempUpdateFlg ? 1 : 0;
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_KigyoSetting");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asUpdate_KigyoSetting"
        ,url        : "../tmfd90/kensakuAjax_kigyoSettingUpdate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divMain_Setting").html("");
                cfConfirmClosePopup = function() {return true};
                $("#tdKigyoMeisaiSettingFlg_" + apClickedKigyoIndex).html("済");
            }
            asShowMessage_KigyoSetting(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_KigyoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#idMessageBlock_KigyoSetting").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();

            <%' 選択企業のインデックスをクリア '%>
            apClickedKigyoIndex = "";
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDelete_KigyoSetting
'*  機能概要    : 取引設定削除処理（取引設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asDelete_KigyoSetting() {
    <%' パラメータ取得のためのオブジェクトをフレームより作成 '%>
    var apSettingParameter = cfCreateParameterObj("frmKigyoSetting");
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apSettingParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_KigyoSetting");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asDelete_KigyoSetting"
        ,url        : "../tmfd90/kensakuAjax_kigyoSettingDelete.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divMain_Setting").html("");
                cfConfirmClosePopup = function() {return true};
                $("#tdKigyoMeisaiSettingFlg_" + apClickedKigyoIndex).html("");
            }
            asShowMessage_KigyoSetting(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_KigyoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#idMessageBlock_KigyoSetting").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();

            <%' 選択企業のインデックスをクリア '%>
            apClickedKigyoIndex = "";
        }
    });
}


<%
'******
'*----- 営業所情報設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asEigyoshoInfoSettingMeisaiSearch
'*  機能概要    : 営業所情報検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asEigyoshoInfoSettingMeisaiSearch() {
    <%' 営業所情報明細Divを非表示 '%>
    $("#divEigyoshoInfoSettingMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    apEigyoshoInfoSettingKensakuParameter = cfCreateParameterObj("frmEigyoshoInfoSettingKensaku");
    var xDataMap = apEigyoshoInfoSettingKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asEigyoshoInfoSettingMeisaiSearch")
    <%' 営業所情報明細Divをクリア '%>
    $("#divEigyoshoInfoSettingMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divEigyoshoInfoSettingMeisai"
        ,name       : "asEigyoshoInfoSettingMeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_eigyoshoInfoMeisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asEigyoshoInfoSettingMeisaiSearch_success
        ,error      : asEigyoshoInfoSettingMeisaiSearch_error
        ,complete   : asEigyoshoInfoSettingMeisaiSearch_complete
    });
}
function asEigyoshoInfoSettingMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidEigyoshoInfoSettingMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            var xRecordCount = $("#lngEigyoshoInfoSettingRecordCnt").val() - 0;

            <%'ｴﾗｰメッセージを非表示 '%>
            $("#idMessageBlock_EigyoshoInfoSetting").hide();
            <%'営業所情報明細Divを表示 '%>
            $("#divEigyoshoInfoSettingMeisai").show();
            <%'銀行セレクトボックス初期化 '%>
            asInitialize_BankSelect($("#hidLayerName").val(), xRecordCount);
            <%'銀行支店～口座名の表示制御 '%>
            asToggle_EigyoshoInfoSettingBankSelectView();
            <%'営業所情報一覧の表示制御 '%>
            asInitialize_EigyoshoInfoSettingMeisaiSearchResultView();
            <%'営業所検索条件の表示制御'%>
            if($("#tblEigyoshoSearch").is(":visible")) {
                $('.group_0').toggle();
            }
            <%'検索完了時の表示条件を保持'%>
            apBeforeEigyoshoInfoSettingDisplayCount = $("#hidEigyoshoInfoSettingDisplayCount").val();
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_EigyoshoInfoSetting("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_EigyoshoInfoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_EigyoshoInfoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}
function asEigyoshoInfoSettingMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_EigyoshoInfoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divEigyoshoInfoSettingMeisai").html(responseText);
    $("#divEigyoshoInfoSettingMeisai").show();
    <%End If%>
    }
function asEigyoshoInfoSettingMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    //    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asInitialize_EigyoshoInfoSettingMeisaiSearchResultView
'*  機能概要    : 営業所情報検索実行結果の表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asInitialize_EigyoshoInfoSettingMeisaiSearchResultView() {
    var xRecordCount = $("#lngEigyoshoInfoSettingRecordCnt").val() - 0;

    if (asEigyoshoInfoEditKigyoFlg === true) {
        <%' 取引設定->営業所情報表示時の制御 '%>
        $(".tbl_eigyosho_setting_edit_base").hide();
        $(".tbl_eigyosho_setting_edit_kigyo").show();
        $(".lbl_eigyosho_info_table_td").show();
        $(".input_eigyosho_info_table_td").hide();

        for (var xIdx=0; xIdx < xRecordCount; xIdx++) {
            <%' [編集][ラベルに戻す]イベント '%>
            $(document).on("click", "#imgEigyoshoInfoEditDataShow_" + xIdx, (function(vIdx) {
                return function() {
                    var $xTr = $(this).parents("tr");
                    $xTr.find(".lbl_eigyosho_info_table_td").hide();
                    $xTr.find(".input_eigyosho_info_table_td").show();
                    $("#idEigyoshoInfoUpdateFlg_" + vIdx).val(1);
                    asToggle_EigyoshoInfoSettingBankSelectView();
                }
            })(xIdx));

            $(document).on("click", "#imgEigyoshoInfoEditDataHide_" + xIdx, (function(vIdx) {
                return function() {
                    var $xTr = $(this).parents("tr");
                    $xTr.find(".lbl_eigyosho_info_table_td").show();
                    $xTr.find(".input_eigyosho_info_table_td").hide();
                    $("#idEigyoshoInfoUpdateFlg_" + vIdx).val(0);
                    asToggle_EigyoshoInfoSettingBankSelectView();
                }
            })(xIdx));

            <%' 初期表示時の表示方法 '%>
            if($("#idEigyoshoInfoUpdateFlg_"+xIdx).val() - 0 === 0){
                $("#idEigyoshoInfoUpdateFlg_"+xIdx).parents("tr").find(".lbl_eigyosho_info_table_td").show();
                $("#idEigyoshoInfoUpdateFlg_"+xIdx).parents("tr").find(".input_eigyosho_info_table_td").hide();
            } else {
                $("#idEigyoshoInfoUpdateFlg_"+xIdx).parents("tr").find(".lbl_eigyosho_info_table_td").hide();
                $("#idEigyoshoInfoUpdateFlg_"+xIdx).parents("tr").find(".input_eigyosho_info_table_td").show();
            }
        }
    } else {
        <%' 基本設定->営業所情報表示時の制御 '%>
        $(".tbl_eigyosho_setting_edit_base").show();
        $(".tbl_eigyosho_setting_edit_kigyo").hide();
        $(".lbl_eigyosho_info_table_td").hide();
        $(".input_eigyosho_info_table_td").show();
    }

    <%'閉じる前の確認要求(共通関数を上書き) '%>
    if(apBeforeCfConfirmClosePopup !== cfConfirmClosePopup) {
        apConfirmClosePopupFirstLayer = cfConfirmClosePopup;
    }
    cfConfirmClosePopup = function() {
        var xFlgModify = false;
        <%'銀行検索が表示されている場合は閉じる '%>
        if($(".PopupWrapperAtLevel").is(":visible")){
            return true;
        }

        <%'すでに別ページで変更があった場合 '%>
        if (apEigyoshoInfoSettingModifyFlg) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        }

        for (var xIdx=0; xIdx < xRecordCount; xIdx++) {
            if ($("#idEigyoshoName_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoName[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoRyakusho_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoRyakusho[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoZipCode_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoZipCode [xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoAddress1_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress1[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoAddress2_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress2[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoTel_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoTel[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoFax_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoFax[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoBankCode_"+xIdx).val() - 0 !== apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankCode[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoBankBranchCode_"+xIdx).val() - 0 !== apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankBranchCode[xIdx]) {
                xFlgModify = true;
            }
            if ($("input[name=intEigyoshoYokinType_"+xIdx+"]:checked").val() !== apConfirmCloseEigyoshoInfoSettingIntEigyoshoYokinType[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoKouzaNumber_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaNumber[xIdx]) {
                xFlgModify = true;
            }
            if ($("#idEigyoshoKouzaName_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaName[xIdx]) {
                xFlgModify = true;
            }
        }
        if (xFlgModify) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        }
        cfConfirmClosePopup = function() {return true};
        cfConfirmClosePopup = apConfirmClosePopupFirstLayer;
        return true;
    };
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoName = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoRyakusho = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoZipCode = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress1 = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress2 = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoTel = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoFax = [];
    apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankCode = [];
    apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankBranchCode = [];
    apConfirmCloseEigyoshoInfoSettingIntEigyoshoYokinType = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaNumber = [];
    apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaName = [];

    for (var xIdx=0; xIdx < xRecordCount; xIdx++) {
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoName.push($("#idEigyoshoName_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoRyakusho.push($("#idEigyoshoRyakusho_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoZipCode.push($("#idEigyoshoZipCode_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress1.push($("#idEigyoshoAddress1_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress2.push($("#idEigyoshoAddress2_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoTel.push($("#idEigyoshoTel_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoFax.push($("#idEigyoshoFax_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankCode.push(apBankSelectMap["idEigyoshoBankCode_"+xIdx].strInitValue - 0);
        apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankBranchCode.push(apBankBranchSelectMap["idEigyoshoBankBranchCode_"+xIdx].strInitValue - 0);
        apConfirmCloseEigyoshoInfoSettingIntEigyoshoYokinType.push($("input[name=intEigyoshoYokinType_"+xIdx+"]:checked").val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaNumber.push($("#idEigyoshoKouzaNumber_"+xIdx).val());
        apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaName.push($("#idEigyoshoKouzaName_"+xIdx).val());
    }
    <%'改ページ時にapConfirmClosePopupFirstLayerを上書きしないように閉じる前確認関数を一時保存 '%>
    apBeforeCfConfirmClosePopup = cfConfirmClosePopup;

}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_EigyoshoInfoSettingMeisaiSearch
'*  機能概要    : 営業所明細再表示処理（営業所情報設定レイヤ明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asReDisplay_EigyoshoInfoSettingMeisaiSearch(vObj) {
    <%'入力チェック'%>
    if (!afValidateInput_EigyoshoInfoSettingUpdate()) {

        <%'入力チェックNGの場合、表示ページと表示件数のセレクトボックスの値を戻す'%>
        $("#lngEigyoshoInfoSettingCurrentPage").val($("#hidEigyoshoInfoSettingCurrentPage").val());
        var xDisplayCountSelectedIndex = $("#hidEigyoshoInfoSettingDisplayCount").val(apBeforeEigyoshoInfoSettingDisplayCount).prop("selectedIndex");
        $("#hidEigyoshoInfoSettingDisplayCount option:eq("+xDisplayCountSelectedIndex+")").prop('selected', true);

        return ;
    }

    <%'入力内容の変更の有無のチェック'%>
    if(asGet_EigyoshoInfoSettingMeisaiModify()) {
        apEigyoshoInfoSettingModifyFlg = true;
    }

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_EigyoshoInfoSettingMeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidEigyoshoInfoSettingCurrentPage").val(1);
                break;
            case "imgPagePrev_EigyoshoInfoSettingMeisaiSearch":    <%'前ページに戻る'%>
                $("#hidEigyoshoInfoSettingCurrentPage").val($("#lngEigyoshoInfoSettingCurrentPage").val() - 1);
                break;
            case "lngEigyoshoInfoSettingCurrentPage":              <%'指定ページへ移動'%>
                $("#hidEigyoshoInfoSettingCurrentPage").val($("#lngEigyoshoInfoSettingCurrentPage").val());
                break;
            case "imgPageNext_EigyoshoInfoSettingMeisaiSearch":    <%'次ページに進む'%>
                $("#hidEigyoshoInfoSettingCurrentPage").val($("#lngEigyoshoInfoSettingCurrentPage").val() - 0 + 1);
                break;
            case "imgPageNext2_EigyoshoInfoSettingMeisaiSearch":   <%'最終ページに進む'%>
                $("#hidEigyoshoInfoSettingCurrentPage").val($("#hidEigyoshoInfoSettingMaxPage").val());
                break;
            case "hidEigyoshoInfoSettingDisplayCount":             <%'表示件数変更'%>
                $("#hidEigyoshoInfoSettingCurrentPage").val(1);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divEigyoshoInfoSettingMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apEigyoshoInfoSettingKensakuParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    apEigyoshoInfoSettingKensakuParameter = cfCreateParameterObj("frmResult_EigyoshoInfoSettingMeisaiSearch");
    var xDataMap = apEigyoshoInfoSettingKensakuParameter.getDataMap();
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["lngEigyoshoInfoSettingDisplayCount"] = $("#hidEigyoshoInfoSettingDisplayCount").val();
    xDataMap["lngEigyoshoInfoSettingCurrentPage"] = $("#hidEigyoshoInfoSettingCurrentPage").val();
    xDataMap["strEigyoshoInfoSettingWorkCreateDate"] = $("#hidEigyoshoInfoSettingWorkCreateDate").val();
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_EigyoshoInfoSettingMeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divEigyoshoInfoSettingMeisai"
        ,name       : "asEigyoshoInfoSettingMeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_eigyoshoInfoMeisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asEigyoshoInfoSettingMeisaiSearch_success
        ,error      : asEigyoshoInfoSettingMeisaiSearch_error
        ,complete   : asEigyoshoInfoSettingMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_EigyoshoInfoSetting
'*  機能概要    : 営業所情報設定レイヤにメッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asShowMessage_EigyoshoInfoSetting(vMessage) {
    $("#spanMessage_EigyoshoInfoSetting").html(vMessage);
    $("#idMessageBlock_EigyoshoInfoSetting").show();
    asShowLayer("divEigyoshoInfoSettingLayer");
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_EigyoshoInfoSetting
'*  機能概要    : 営業所情報設定更新処理（営業所情報設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asUpdate_EigyoshoInfoSetting() {
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    apEigyoshoInfoSettingKensakuParameter = cfCreateParameterObj("frmResult_EigyoshoInfoSettingMeisaiSearch");
    var xDataMap = apEigyoshoInfoSettingKensakuParameter.getDataMap();
    xDataMap["lngEigyoshoInfoEditKigyoFlg"] = asEigyoshoInfoEditKigyoFlg ? 1 : 0;
    xDataMap["strEigyoshoInfoSettingWorkCreateDate"] = $("#hidEigyoshoInfoSettingWorkCreateDate").val();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_EigyoshoInfoSetting");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
         name       : "asUpdate_EigyoshoInfoSetting"
        ,url        : "../tmfd90/kensakuAjax_eigyoshoInfoSettingUpdate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%'レイヤ内Divをクリア'%>
            $("#divEigyoshoInfo_Setting").html("");
            asShowMessage_EigyoshoInfoSetting(json.strResultMessage);
            <%'一時保存ﾌﾗｸﾞをON '%>
            asEigyoshoInfoTempUpdateFlg = true;
            cfConfirmClosePopup = apConfirmClosePopupFirstLayer;
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_EigyoshoInfoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#idMessageBlock_EigyoshoInfoSetting").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_EigyoshoInfoSettingBankSelectView
'*  機能概要    : 営業所情報設定レイヤの銀行支店～口座名の表示制御（営業所情報設定レイヤ）
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asToggle_EigyoshoInfoSettingBankSelectView(){
    var xIdx = 0;

    $("#tblResult_EigyoshoInfoSettingMeisaiSearch > tbody > tr").each(function(){
        if($("#idEigyoshoBankCode_"+ xIdx).val() - 0 !== 0) {
            $("#btnSearch_BankBranch_"+ xIdx).show();
            $("input[name='intEigyoshoYokinType_"+ xIdx +"']").prop("disabled",false);
            if($("input[name='intEigyoshoYokinType_"+ xIdx +"']:checked").val() === undefined) {
                $("#intEigyoshoYokinType_0_" + xIdx).prop("checked",true);
            }
            $("#idEigyoshoKouzaNumber_" + xIdx).prop("disabled",false);
            $("#idEigyoshoKouzaName_" + xIdx).prop("disabled",false);
        
        } else {
            $("#btnSearch_BankBranch_"+ xIdx).hide();
            $("input[name='intEigyoshoYokinType_"+ xIdx +"']").prop("disabled",true);
            $("#idEigyoshoKouzaNumber_" + xIdx).prop("disabled",true);
            $("#idEigyoshoKouzaName_" + xIdx).prop("disabled",true);
        }
        xIdx++;
    });

}

<%'
'************************************************************************
'*  JS関数名    : asGet_EigyoshoInfoSettingMeisaiModify
'*  機能概要    : 営業所情報設定の変更の有無を取得
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asGet_EigyoshoInfoSettingMeisaiModify() {
    var xRecordCount = $("#lngEigyoshoInfoSettingRecordCnt").val() - 0;
    var xFlgModify = false;

    for (var xIdx=0; xIdx < xRecordCount; xIdx++) {
        if ($("#idEigyoshoName_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoName[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoRyakusho_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoRyakusho[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoZipCode_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoZipCode [xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoAddress1_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress1[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoAddress2_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoAddress2[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoTel_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoTel[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoFax_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoFax[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoBankCode_"+xIdx).val() - 0 !== apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankCode[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoBankBranchCode_"+xIdx).val() - 0 !== apConfirmCloseEigyoshoInfoSettingIntEigyoshoBankBranchCode[xIdx]) {
            xFlgModify = true;
        }
        if ($("input[name=intEigyoshoYokinType_"+xIdx+"]:checked").val() !== apConfirmCloseEigyoshoInfoSettingIntEigyoshoYokinType[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoKouzaNumber_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaNumber[xIdx]) {
            xFlgModify = true;
        }
        if ($("#idEigyoshoKouzaName_"+xIdx).val() !== apConfirmCloseEigyoshoInfoSettingStrEigyoshoKouzaName[xIdx]) {
            xFlgModify = true;
        }
    }
    return xFlgModify;
}

<%
'******
'*----- 営業所設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asEigyoshoSettingMeisaiSearch
'*  機能概要    : 営業所検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asEigyoshoSettingMeisaiSearch() {
    <%' 営業所明細Divを非表示 '%>
    $("#divEigyoshoSettingMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    apEigyoshoSettingKensakuParameter = cfCreateParameterObj("frmEigyoshoSettingKensaku");
    var xDataMap = apEigyoshoSettingKensakuParameter.getDataMap();
    xDataMap["lngEigyoshoSettingCheckAll"] = ($("#chkEigyosho_ALL").prop("checked"))?1:0;
    asDebugShowMap(xDataMap, "asEigyoshoSettingMeisaiSearch")
    <%' 営業所明細Divをクリア '%>
    $("#divEigyoshoSettingMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divEigyoshoSettingMeisai"
        ,name       : "asEigyoshoSettingMeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_eigyoshoMeisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asEigyoshoSettingMeisaiSearch_success
        ,error      : asEigyoshoSettingMeisaiSearch_error
        ,complete   : asEigyoshoSettingMeisaiSearch_complete
    });
}
function asEigyoshoSettingMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidEigyoshoSettingMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'営業所明細Divを表示 '%>
            $("#divEigyoshoSettingMeisai").show();
            <%'全ての営業所のチェック制御 '%>
            asCheck_AllEigyoshoChecked();
            <%'営業所検索条件の表示制御'%>
            asInitialize_EigyoshoSettingMeisaiSearchResultView();

            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_EigyoshoSetting("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_EigyoshoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_EigyoshoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}
function asEigyoshoSettingMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_EigyoshoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divEigyoshoSettingMeisai").html(responseText);
    $("#divEigyoshoSettingMeisai").show();
    <%End If%>
    }
function asEigyoshoSettingMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    //    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_EigyoshoSettingMeisaiSearchResultView
'*  機能概要    : 営業所設定検索実行結果の表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asInitialize_EigyoshoSettingMeisaiSearchResultView() {
    var xRecordCount = $("#lngEigyoshoSettingRecordCnt").val() - 0;

    <%'検索条件の表示制御 '%>
    if($("#tblEigyoshoSearch").is(":visible")) {
        $('.group_0').toggle();
    }

    <%'閉じる前の確認要求(共通関数を上書き) '%>
    if(apBeforeCfConfirmClosePopup !== cfConfirmClosePopup) {
        apConfirmClosePopupFirstLayer = cfConfirmClosePopup;
    }
    cfConfirmClosePopup = function() {
        var xFlgModify = false;
        <%'すでに別ページで変更があった場合 '%>
        if (apEigyoshoSettingModifyFlg) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        } else {

            if ($("#chkEigyosho_ALL").is(":checked") !== apConfirmCloseEigyoshoSettingCheckAll) {
                xFlgModify = true;
            }
            for (var xIdx=0; xIdx < xRecordCount; xIdx++) {
                if ($("#chkEigyosho_"+xIdx).is(":checked") !== apConfirmCloseEigyoshoSettingCheckVal[xIdx]) {
                    xFlgModify = true;
                }
            }
            if (xFlgModify) {
                if (!confirm(MSG_COMF010)) {
                    return false;
                }
            }
        }
        cfConfirmClosePopup = function() {return true};
        cfConfirmClosePopup = apConfirmClosePopupFirstLayer;
        return true;
    };
    apConfirmCloseEigyoshoSettingCheckAll = $("#chkEigyosho_ALL").is(":checked");
    apConfirmCloseEigyoshoSettingCheckVal = [];

    for (var xIdx=0; xIdx < xRecordCount; xIdx++) {
        apConfirmCloseEigyoshoSettingCheckVal.push($("#chkEigyosho_"+xIdx).is(":checked"));
    }
    <%'改ページ時にapConfirmClosePopupFirstLayerを上書きしないように閉じる前確認関数を一時保存 '%>
    apBeforeCfConfirmClosePopup = cfConfirmClosePopup;

}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_EigyoshoSettingMeisaiSearch
'*  機能概要    : 営業所明細再表示処理（営業所設定レイヤ明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asReDisplay_EigyoshoSettingMeisaiSearch(vObj) {
    <%'入力内容の変更の有無のチェック'%>
    if(asGet_EigyoshoSettingMeisaiModify()) {
        apEigyoshoSettingModifyFlg = true;
    }

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_EigyoshoSettingMeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidEigyoshoSettingCurrentPage").val(1);
                break;
            case "imgPagePrev_EigyoshoSettingMeisaiSearch":    <%'前ページに戻る'%>
                $("#hidEigyoshoSettingCurrentPage").val($("#lngEigyoshoSettingCurrentPage").val() - 1);
                break;
            case "lngEigyoshoSettingCurrentPage":              <%'指定ページへ移動'%>
                $("#hidEigyoshoSettingCurrentPage").val($("#lngEigyoshoSettingCurrentPage").val());
                break;
            case "imgPageNext_EigyoshoSettingMeisaiSearch":    <%'次ページに進む'%>
                $("#hidEigyoshoSettingCurrentPage").val($("#lngEigyoshoSettingCurrentPage").val() - 0 + 1);
                break;
            case "imgPageNext2_EigyoshoSettingMeisaiSearch":   <%'最終ページに進む'%>
                $("#hidEigyoshoSettingCurrentPage").val($("#hidEigyoshoSettingMaxPage").val());
                break;
            case "hidEigyoshoSettingDisplayCount":       <%'表示件数変更'%>
                $("#hidEigyoshoSettingCurrentPage").val(1);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divEigyoshoSettingMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apEigyoshoSettingKensakuParameter(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    apEigyoshoSettingKensakuParameter = cfCreateParameterObj("frmResult_EigyoshoSettingMeisaiSearch");
    var xDataMap = apEigyoshoSettingKensakuParameter.getDataMap();
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["lngEigyoshoSettingDisplayCount"] = $("#hidEigyoshoSettingDisplayCount").val();
    xDataMap["lngEigyoshoSettingCurrentPage"] = $("#hidEigyoshoSettingCurrentPage").val();
    xDataMap["strEigyoshoSettingWorkCreateDate"] = $("#hidEigyoshoSettingWorkCreateDate").val();
    xDataMap["lngEigyoshoSettingCheckAll"] = ($("#chkEigyosho_ALL").prop("checked"))?1:0;
    asDebugShowMap(xDataMap, "asReDisplay_EigyoshoSettingMeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_EigyoshoSettingMeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divEigyoshoSettingMeisai"
        ,name       : "asEigyoshoSettingSettingMeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_eigyoshoMeisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asEigyoshoSettingMeisaiSearch_success
        ,error      : asEigyoshoSettingMeisaiSearch_error
        ,complete   : asEigyoshoSettingMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_EigyoshoSetting
'*  機能概要    : 営業所設定レイヤにメッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asShowMessage_EigyoshoSetting(vMessage) {
    $("#spanMessage_EigyoshoSetting").html(vMessage);
    $("#idMessageBlock_EigyoshoSetting").show();
    asShowLayer("divEigyoshoSettingLayer");
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asUpdate_EigyoshoSetting
'*  機能概要    : 営業所設定更新処理（営業所設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asUpdate_EigyoshoSetting() {
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    apEigyoshoSettingKensakuParameter = cfCreateParameterObj("frmResult_EigyoshoSettingMeisaiSearch");
    var xDataMap = apEigyoshoSettingKensakuParameter.getDataMap();
    xDataMap["strEigyoshoSettingWorkCreateDate"] = $("#hidEigyoshoSettingWorkCreateDate").val();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asUpdate_EigyoshoSetting");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asUpdate_EigyoshoSetting"
        ,url        : "../tmfd90/kensakuAjax_eigyoshoSettingUpdate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%'レイヤ内Divをクリア'%>
            $("#divEigyosho_Setting").html("");
            asShowMessage_EigyoshoSetting(json.strResultMessage);
            <%'一時保存ﾌﾗｸﾞをON '%>
            asEigyoshoTempUpdateFlg = true;
            cfConfirmClosePopup = apConfirmClosePopupFirstLayer;
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_EigyoshoSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#idMessageBlock_EigyoshoSetting").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asCheck_AllEigyoshoChecked
'*  機能概要    : [全ての営業所]が選択されている場合の制御（営業所設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asCheck_AllEigyoshoChecked() {
    var xAllCheckeFlg = ($("#lngEigyoshoSettingCheckAll").val() - 0 !== 0);
    if(xAllCheckeFlg) {
        $("input[name^='chkEigyosho_']").prop("disabled",true);
        $("#chkEigyosho_ALL").prop("disabled",false);
        $("#chkEigyosho_ALL").prop("checked", true);
    } else {
        $("input[name^='chkEigyosho_']").prop("disabled",false);
        $("#chkEigyosho_ALL").prop("checked", false);
    }

}

    <%'
'************************************************************************
'*  JS関数名    : asGet_EigyoshoSettingMeisaiModify
'*  機能概要    : 営業所設定の変更の有無を取得
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'************************************************************************
%>
function asGet_EigyoshoSettingMeisaiModify() {
    var xRecordCount = $("#lngEigyoshoSettingRecordCnt").val() - 0;
    var xFlgModify = false;

    if ($("#chkEigyosho_ALL").is(":checked") !== apConfirmCloseEigyoshoSettingCheckAll) {
        xFlgModify = true;
    }
    for (var xIdx=0; xIdx < xRecordCount; xIdx++) {
        if ($("#chkEigyosho_"+xIdx).is(":checked") !== apConfirmCloseEigyoshoSettingCheckVal[xIdx]) {
            xFlgModify = true;
        }
    }
    return xFlgModify;
}

<%
'******
'*----- 自社管理コード設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asJishaKanriSettingMeisaiSearch
'*  機能概要    : 自社管理コード検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asJishaKanriSettingMeisaiSearch() {
    <%' 自社管理コード明細Divを非表示 '%>
    $("#divJishaKanriCodeSettingLayerMeisaiArea").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' 自社管理コード明細Divをクリア '%>
    $("#divJishaKanriCodeSettingLayerMeisaiArea").html("");
    <%'パラメータ取得 '%>
    apJishaKanriCodeSettingKensakuParameter = cfCreateParameterObj("frmJishaKanriSearch");
    var xDataMap = apJishaKanriCodeSettingKensakuParameter.getDataMap();
    xDataMap["intAjaxMode"] = <%=P_CON_IDX_JISHAKANRICODE_AJAX_SEARCH%>;
    asDebugShowMap(xDataMap, "asJishaKanriSettingMeisaiSearch")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divJishaKanriCodeSettingLayerMeisaiArea"
        ,name       : "asJishaKanriSettingMeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_jishaKanriCode.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asJishaKanriSettingMeisaiSearch_success
        ,error      : asJishaKanriSettingMeisaiSearch_error
        ,complete   : asJishaKanriSettingMeisaiSearch_complete
    });
}
function asJishaKanriSettingMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidJishaKanriSettingMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'自社管理コード明細Divを表示 '%>
            $("#idImgJishaCodeTempSave").show();
            $("#divJishaKanriCodeSettingLayerMeisaiArea").show();
            <%'自社管理コード検索条件の表示制御'%>
            asToggle_JishaKanriCodeSetting(true);
            $("#idMessageBlock_JishaKanriCodeSetting").hide();
            $("#idImgJishaCodeTempSave").show();
            <%'検索完了時の表示条件を保持'%>
            apBeforeJishaKanriCodeSettingDisplayCount = $("#hidJishaKanriCodeSettingDisplayCount").val();

            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_JishaKanriSetting("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_JishaKanriSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            break;
        default:
            <%' エラー '%>
            <%'自社管理コード明細Divを表示 '%>
            $("#divJishaKanriCodeSettingLayerMeisaiArea").show();
            <%'自社管理コード検索条件の表示制御'%>
            asToggle_JishaKanriCodeSetting(true);
            $("#idImgJishaCodeTempSave").hide();
            break;
    }
}
function asJishaKanriSettingMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_JishaKanriSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divJishaKanriSettingMeisai").html(responseText);
    $("#divJishaKanriSettingMeisai").show();
    <%End If%>
}
function asJishaKanriSettingMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    $('.group_0').toggle();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asToggle_JishaKanriCodeSetting
'*  機能概要    : 自社管理コード設定レイヤ内の検索条件表示制御
'*  引数        : vFlg true:閉じる false:開く
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asToggle_JishaKanriCodeSetting(vFlg){
    if (vFlg) {
        $("#tblJishaKanriCodeSearch").show();
        $("#idImgJishaKanriToggleClose").removeClass("img_nodisp");
        $("#idImgJishaKanriToggleOpen").addClass("img_nodisp");
    } else {
        $("#tblJishaKanriCodeSearch").hide();
        $("#idImgJishaKanriToggleClose").addClass("img_nodisp");
        $("#idImgJishaKanriToggleOpen").removeClass("img_nodisp");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_JishaKanriCodeSettingMeisaiSearch
'*  機能概要    : 自社管理コード明細再表示処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asReDisplay_JishaKanriCodeSettingMeisaiSearch(vObj) {

    <%'入力チェック'%>
    if (!afValidateJishaKanriCodeMeisai()) {
        <%'入力チェックNGの場合、表示ページと表示件数のセレクトボックスの値を戻す'%>
        $("#lngJishaKanriCodeSettingCurrentPage").val($("#hidJishaKanriCodeSettingCurrentPage").val());
        var xDisplayCountSelectedIndex = $("#hidJishaKanriCodeSettingDisplayCount").val(apBeforeJishaKanriCodeSettingDisplayCount).prop("selectedIndex");
        $("#hidJishaKanriCodeSettingDisplayCount option:eq("+xDisplayCountSelectedIndex+")").prop('selected', true);
        return false;
    }

    <%'入力内容の変更の有無のチェック'%>
    if(asGet_JishaKanriCodeSettingMeisaiModify()) {
        apJishaKanriCodeSettingModifyFlg = true;
    }

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_JishaKanriCodeSettingMeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidJishaKanriCodeSettingCurrentPage").val(1);
                break;
            case "imgPagePrev_JishaKanriCodeSettingMeisaiSearch":    <%'前ページに戻る'%>
                $("#hidJishaKanriCodeSettingCurrentPage").val($("#lngJishaKanriCodeSettingCurrentPage").val() - 1);
                break;
            case "lngJishaKanriCodeSettingCurrentPage":              <%'指定ページへ移動'%>
                $("#hidJishaKanriCodeSettingCurrentPage").val($("#lngJishaKanriCodeSettingCurrentPage").val());
                break;
            case "imgPageNext_JishaKanriCodeSettingMeisaiSearch":    <%'次ページに進む'%>
                $("#hidJishaKanriCodeSettingCurrentPage").val($("#lngJishaKanriCodeSettingCurrentPage").val() - 0 + 1);
                break;
            case "imgPageNext2_JishaKanriCodeSettingMeisaiSearch":   <%'最終ページに進む'%>
                $("#hidJishaKanriCodeSettingCurrentPage").val($("#hidJishaKanriCodeSettingMaxPage").val());
                break;
            case "hidJishaKanriCodeSettingDisplayCount":             <%'表示件数変更'%>
                $("#hidJishaKanriCodeSettingCurrentPage").val(1);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divJishaKanriCodeSettingMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apJishaKanriCodeSettingKensakuParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    apJishaKanriCodeSettingKensakuParameter = cfCreateParameterObj("frmJishaKanriSearch");
    var xDataMap = apJishaKanriCodeSettingKensakuParameter.getDataMap();
    xDataMap["lngJishaKanriCodeSettingDisplayCount"] = $("#hidJishaKanriCodeSettingDisplayCount").val();
    xDataMap["lngJishaKanriCodeSettingCurrentPage"] = $("#lngJishaKanriCodeSettingCurrentPage").val();
    xDataMap["strJishaKanriCodeSettingWorkCreateDate"] = $("#hidStrJishKanriSettingWorkCreateDate").val();
    xDataMap["intAjaxMode"] = <%=P_CON_IDX_JISHAKANRICODE_AJAX_PAGINATION%>;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_JishaKanriCodeSettingMeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divJishaKanriCodeSettingLayerMeisaiArea"
        ,name       : "asReDisplay_JishaKanriCodeSettingMeisaiSearch"
        ,url        : "../tmfd90/kensakuLoad_jishaKanriCode.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asJishaKanriSettingMeisaiSearch_success
        ,error      : asJishaKanriSettingMeisaiSearch_error
        ,complete   : asJishaKanriSettingMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asGet_JishaKanriCodeSettingMeisaiModify
'*  機能概要    : 自社管理コード設定の変更の有無を取得
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asGet_JishaKanriCodeSettingMeisaiModify() {
    var xModifyFlg = false;
    var xFirstRowNumber = $("#hidPageFirstRowNumber").val() - 0;

    $(".inputJishaKanriCode").each(function (i) {
        if ($(this).val() !== $("#idJishaKanriCodeOriginal_" + xFirstRowNumber).val()) {
            xModifyFlg = true;
            return false; 
        }
        xFirstRowNumber += 1;
    });
    return xModifyFlg;
}

<%'
'************************************************************************
'*  JS関数名    : asTempSaveJishaKanriCode
'*  機能概要    : 自社管理コード一時保存処理（自社管理コード設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asTempSaveJishaKanriCode(){
    //入力チェック
    if (afValidateJishaKanriCodeMeisai()) {

        if (confirm("更新してよろしいですか？")) {
            asInsert_TempJishaKanriCodeSetting()
        }
    }  
}

<%'
'************************************************************************
'*  JS関数名    : afValidateJishaKanriCodeMeisai
'*  機能概要    : 自社管理コード明細の入力チェック
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function afValidateJishaKanriCodeMeisai(){
    var xFlg = true;

    $(".inputJishaKanriCode").each(function (i) {
        //数値チェック
        if (!cfValidateIsNumeric2_ById($(this).attr("id"), 8, 0, "")) {
            xFlg = false;
            return false;
        }
        if ($("#" + $(this).attr("id")).val() - 0 < 0 || ($("#" + $(this).attr("id")).val()).indexOf("-") >= 0) {
            alert("負数は入力できません。");
            xFlg = false;
            return false;
        }
    });

    return xFlg;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_TempJishaKanriCodeSetting
'*  機能概要    : 自社管理コード一時保存処理（自社管理コード設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asInsert_TempJishaKanriCodeSetting() {
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    apJishaKanriCodeSettingKensakuParameter = cfCreateParameterObj("frmJishaKanriSearch");
    var xDataMap = apJishaKanriCodeSettingKensakuParameter.getDataMap();
    xDataMap["intAjaxMode"] = <%=P_CON_IDX_JISHAKANRICODE_AJAX_TEMPSAVE%>;
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asInsert_TempJishaKanriCodeSetting");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asInsert_TempJishaKanriCodeSetting"
        ,url        : "../tmfd90/kensakuLoad_JishaKanriCode.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%'レイヤ内Divをクリア'%>
            $("#divJishaKanriCodeSettingLayerMeisaiArea").html("");
            asShowMessage_JishaKanriCodeSetting(json.strResultMessage);
            $(".displaySwitchJishaKanri").hide();
            $("#idImgJishaCodeTempSave").hide();
            $("#idMessageBlock_JishaKanriCodeSetting").show();
            <%'一時保存ﾌﾗｸﾞをON '%>
            asJishaKanriCodeTempUpdateFlg = true;
            <%'入力内容変更ﾌﾗｸﾞをOFF '%>
            apJishaKanriCodeSettingModifyFlg = false;
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_JishaKanriCodeSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#idMessageBlock_JishaKanriCodeSetting").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_JishaKanriCodeSetting
'*  機能概要    : 自社管理コード設定レイヤにメッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asShowMessage_JishaKanriCodeSetting(vMessage) {
    $("#spanMessage_JishaKanriCodeSetting").html(vMessage);
    $("#idMessageBlock_JishaKanriCodeSetting").show();
    asShowLayer("divJishaKanriCodeSettingLayerMeisaiArea");
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asShowMessage_JishaKanriSetting
'*  機能概要    : 自社管理コード設定レイヤに指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asShowMessage_JishaKanriSetting(vMessage) {
    $("#idMessageBlock_JishaKanriSettingMeisai").html(vMessage);
    $("#spanMessage_JishaKanriSettingMeisai").show();
    asShowLayer("divJishaKanriCodeMeisaiLayer");
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asJishaKanriCodeCsvDownload
'*  機能概要    : 自社管理コードCSVダウンロード
'*  引数        : vFlg ： true:コマンドボタン呼び出し false:レイヤ内ボタン呼び出し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asJishaKanriCodeCsvDownload(vFlg){

    <% 'CSVダウンロード用値を渡す' %>
    if (vFlg) {
        $("#hidCreateDateTime_download").val("");
        frmJishaKanriCodeCsvDownload.submit();
    } else {
        asJishaKanriCodeMeisaiDownLoad();
    } 
}

<%'
'************************************************************************
'*  JS関数名    : asJishaKanriCodeMeisaiDownLoad
'*  機能概要    : 自社管理コード明細ダウンロード実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'************************************************************************
%>
function asJishaKanriCodeMeisaiDownLoad() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    apJishaKanriCodeSettingKensakuParameter = cfCreateParameterObj("frmJishaKanriSearch");
    var xDataMap = apJishaKanriCodeSettingKensakuParameter.getDataMap();
    xDataMap["intAjaxMode"] = <%=P_CON_IDX_JISHAKANRICODE_AJAX_DOWNLOAD%>;
    asDebugShowMap(xDataMap, "asJishaKanriCodeMeisaiDownLoad")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divJishaKanriCodeSettingLayerMeisaiArea"
        ,name       : "asJishaKanriCodeMeisaiDownLoad"
        ,url        : "../tmfd90/kensakuLoad_jishaKanriCode.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) {
            if ($("#hidDownloadMeisaiResult").val() == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                $("#hidCreateDateTime_download").val($("#hidStrJishKanriSettingWorkCreateDate").val());
                frmJishaKanriCodeCsvDownload.submit();
            }
        }
        ,error      : function(json, textStatus, jqXHR) {
            asShowMessage_JishaKanriCodeSetting("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(json, textStatus, jqXHR) {
            $("#idImgJishaCodeTempSave").hide();
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupJishaKanriCodeUploadLayer
'*  機能概要    : 自社管理コードアップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function asOpenPopupJishaKanriCodeUploadLayer() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {}
    <%' レイヤ明細Divをクリア '%>
    $("#divJishaKanriCode_UploadLayer").html("");
    $("#idMessageBlock_JishaKanriCodeUploadLayer").hide();
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divJishaKanriCode_UploadLayer"
        ,name       : "asOpenPopupJishaKanriCodeUploadLayer"
        ,url        : "../tmfd90/upload_iframe.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidJishaKanriCodeUploadLayer").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    cfOpenPopupAtLevel("divJishaKanriCodeUploadLayer", <% cwStr(P_CON_BANK_SELECT_LAYER_LEVEL_TWO) %>);

                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' タイムアウトエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' サーバーエラー '%>
                    asShowMessage_KigyoSetting("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupJishaKanriCodeUploadLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupJishaKanriCodeUploadLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
});
    }
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function asOpenPopupUploadLayer() {

    <%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();

    <%' 明細Divをクリア '%>
    csAspitLoad({
        selector   : "#divJishaKanriCode_UploadLayer"
        ,name       : "asOpenPopupUploadLayer"
        ,url        : "../tmfd90/upload_layer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            cfOpenPopupAtLevel("divJishaKanriCodeUploadLayer", <% cwStr(P_CON_BANK_SELECT_LAYER_LEVEL_TWO) %>);
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_KigyoSetting("<% Response.Write MSG_ERR001 %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(responseText, "asOpenPopupUploadLayer");
            if (responseText && responseText.length > 1024) {
                asConsoleLog(responseText.substr(responseText.length - 1024), "asOpenPopupUploadLayer");
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asUploadJishaKanriCode
'*  機能概要    : 自社管理コードアップロード(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function asUploadJishaKanriCode() {
    document.frmUploadLayer.submit();
    return;
}

<%
'************************************************************************
'*	JS関数名    : submitStop
'*	機能概要    : Enter、Backspaceによるsubmit制御
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'***************************************************f*********************
%>
function submitStop(e){
    return false;
}


// -->
</script>
<%
End Sub
%>
