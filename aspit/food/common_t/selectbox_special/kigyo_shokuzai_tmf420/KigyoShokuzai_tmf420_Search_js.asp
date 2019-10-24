<!-- KigyoShokuzai_tmf420_Search_js.asp -->

<%
'************************************************************************
'*  モジュール名    : KigyoShokuzai_tmf420_Search_js.asp
'*  機能概要        : 食材情報検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.1.28   新規作成 by 内田
'************************************************************************

Sub csIncludeKigyoShokuzai_tmf420_SearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKigyoShokuzai_tmf420_SearchHeader_Param()
'*  機能概要    : 食材情報検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond  : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_SourceId                 : 起動オブジェクトID
'*              : ・(ID名)_StartUpFlg               : 起動元判定ﾌﾗｸﾞ(0:明細の「登録状況を確認する」から起動、1:空番・重複確認コマンドボタンから起動)
'*              : ・(ID名)_Id_KigyoShokuzaiCode     : 企業食材CDを反映するオブジェクトのID
'*              : ・(ID名)_Id_KigyoShokuzaiName     : 企業食材名称を反映するオブジェクトのID
'*              : ・(ID名)_Id_Kikaku                : 規格を反映するオブジェクトのID
'*              : ・(ID名)_Id_DaiBunruiSelect       : 大分類を反映するセレクトボックスのID
'*              : ・(ID名)_DaiBunrui_Value_Type     : 大分類セレクトボックスの値の持ち方
'*              : ・(ID名)_Id_ChuBunruiSelect       : 中分類を反映するセレクトボックスのID
'*              : ・(ID名)_ChuBunrui_Value_Type     : 中分類セレクトボックスの値の持ち方
'*              : ・(ID名)_Id_KigyoShokuzaiCdPrefix : 企業食材名称の頭文字のオブジェクトのID
'*              : ・(ID名)_KigyoShokuzaiCdPrefixTxt : 企業食材名称の頭文字の表示内容
'*              : セレクトボックスの中身について、以下の通り
'*              : ・DaiBunrui_Value_Type＝0(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 大分類CD
'*              :   Text  : 大分類名称
'*              : ・DaiBunrui_Value_Type＝1(G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_KIGYO_DAI_BUNRUI)
'*              :   Value : 企業CD8桁+大分類CD4桁
'*              :   Text  : 大分類名称
'*              : ・ChuBunrui_Value_Type＝0(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 中分類CD
'*              :   Text  : 中分類名称
'*              : ・ChuBunrui_Value_Type＝1(G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_DAI_CHU_BUNRUI)
'*              :   Value : 大分類CD4桁+中分類CD4桁
'*              :   Text  : 業態名称
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
'■定数
Const X_CON_AJAX_TIMEOUT = 10000            'Ajaxタイムアウト(msec)
Const X_CON_MAX_MENU_CODE_MULTIPLE = 500    'コード検索複数指定可能件数

'■変数
Dim xSecond
	xSecond = cfIIf(vblnIsSecond, "Second", "")
Dim xNumberOnlyBlankText
    xNumberOnlyBlankText = FormatNumber(P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK, 0, -1, 0, -1)
Dim xNumberWithRegistText
    xNumberWithRegistText = FormatNumber(P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_WITH_REGIST, 0, -1, 0, -1)
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
<%'呼出元情報'%>
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_SourceId;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_StartUpFlg;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCode;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiName;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_Kikaku;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_DaiBunrui_Value_Type;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_ChuBunrui_Value_Type;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCdPrefix;
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCdPrefixTxt;
<%'検索用パラメータ'%>
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_DispMaxCnt;     //表示件数
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_SearchMethod;   //検索方法
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi;    //登録済み食材コードも表示する
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeShitei;     //企業食材コード指定
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeFrom;       //企業食材CDFrom
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeTo;         //企業食材CDTo
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeMulti;      //企業食材CD複数指定
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_DataType;       //企業食材CDデータ型
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Name;           //企業食材名称
var agKigyoShokuzai_tmf420_Search<% = xSecond %>_Kikaku;         //規格

$(function(){
	<%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
	cfInitialze_Select_Common();
	<%'食材情報検索レイヤ表示処理の定義'%>
	var xFuncShowLayer = function() {
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_SourceId = this.id;
		var xLayerTop  = undefined;	<%' 検索レイヤーのTOP位置 '%>
		var xLayerLeft = undefined;	<%' 検索レイヤーのLEFT位置 '%>
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_StartUpFlg = "0";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCode = "";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiName = "";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_Kikaku = "";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect = "";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_DaiBunrui_Value_Type = "G_CON_SHOKUZAI_DAI_BUNRUI_SELECT_VALUE_TYPE_CODE";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect = "";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_ChuBunrui_Value_Type = "G_CON_SHOKUZAI_CHU_BUNRUI_SELECT_VALUE_TYPE_CODE";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCdPrefix = "";
        agKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCdPrefixTxt = "";
		if ($("#" + this.id + "_LayerTop").size()  != 0) {xLayerTop  = $("#" + this.id + "_LayerTop").val();}
		if ($("#" + this.id + "_LayerLeft").size() != 0) {xLayerLeft = $("#" + this.id + "_LayerLeft").val();}
		if ($("#" + this.id + "_StartUpFlg").size() != 0) {agKigyoShokuzai_tmf420_Search<% = xSecond %>_StartUpFlg = $("#" + this.id + "_StartUpFlg").val();}
		if ($("#" + this.id + "_Id_KigyoShokuzaiCode").size() != 0) {
		    agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCode = $("#" + this.id + "_Id_KigyoShokuzaiCode").val();
		}
		if ($("#" + this.id + "_Id_KigyoShokuzaiName").size() != 0) {
		    agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiName = $("#" + this.id + "_Id_KigyoShokuzaiName").val();
		}
		if ($("#" + this.id + "_Id_Kikaku").size() != 0) {
		    agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_Kikaku = $("#" + this.id + "_Id_Kikaku").val();
		}
		if ($("#" + this.id + "_Id_DaiBunruiSelect").size() != 0) {
		    agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect = $("#" + this.id + "_Id_DaiBunruiSelect").val();
		}
		if ($("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect + "_ValueType").size() != 0) {
			agKigyoShokuzai_tmf420_Search<% = xSecond %>_DaiBunrui_Value_Type = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect + "_ValueType").val();
		}
		if ($("#" + this.id + "_Id_ChuBunruiSelect").size() != 0) {
		    agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect = $("#" + this.id + "_Id_ChuBunruiSelect").val();
		}
		if ($("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect + "_ValueType").size() != 0) {
			agKigyoShokuzai_tmf420_Search<% = xSecond %>_ChuBunrui_Value_Type = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect + "_ValueType").val();
		}
		if ($("#" + this.id + "_Id_KigyoShokuzaiCdPrefix").size() != 0) {
			agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCdPrefix = $("#" + this.id + "_Id_KigyoShokuzaiCdPrefix").val();
			agKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCdPrefixTxt = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCdPrefix).text();
		}
		if (xLayerTop == "")  { xLayerTop  = undefined }
		if (xLayerLeft == "") { xLayerLeft = undefined }
		cfInitializeKigyoShokuzai_tmf420_SearchArea<% = xSecond %>();
        $("#btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber").hide();
		cfGetCookieKigyoShokuzai_tmf420_Search<% = xSecond %>();
		xFuncOnChangeSearchMethod();
		cfOpenPopup<% = xSecond %>("idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>", xLayerTop, xLayerLeft);
	};
	<%'検索ボタン押下時処理の定義'%>
	var xFuncSearch = function() {
		if (cfValidateKigyoShokuzai_tmf420_Search<% = xSecond %>()) {
			cfSetCookieKigyoShokuzai_tmf420_Search<% = xSecond %>();
			cfExecuteKigyoShokuzai_tmf420_Search<% = xSecond %>(0, 0);
		}
	};
	<%'登録済み食材コードも表示するチェックボックス押下時処理の定義'%>
	var xFuncOnClickTourokuzumi = function() {
        if($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop('checked')){
            //チェックオン
            //企業食材CD-Toを活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", false);
            //件数固定のチェックボックスを非活性、チェックオフ
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop("disabled", true).prop("checked", false);
            //次の○○件ボタン非表示
            $("#btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber").hide();
        }else{
            //チェックオフ
            //件数固定のチェックボックスを活性
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop("disabled", false);
        }
	};
    <%'コード指定方法ラジオボタン押下時処理の定義'%>
    var xFuncOnChangeCodeShitei = function() {
        switch ($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]:checked").val()) {
        case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
        	//【複数指定】
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", true).addClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").val('');

            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").hide();
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").show();
            break;
        case "<%=G_CON_SHITEI_METHOD_RANGE%>":
    	    //【範囲指定】	
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", false).removeClass("txtDisabled");

            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").show();
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").hide();
            break;
        default :
            //【値指定】【前方一致】
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", true).addClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").val('');

            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").show();
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").hide();
            break;
        }
    };

    <%'検索方法ラジオボタン押下時処理の定義'%>
    var xFuncOnChangeSearchMethod = function() {
        switch ($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]:checked").val()) {
        case "<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE%>":
        	//【企業食材コード検索】
        	//登録済み食材コード表示のチェックボックスを非活性、チェックオフ
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop("disabled", true).prop("checked", false);
            //企業食材コードFromToを活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", false).removeClass("txtDisabled");
            //コード指定を活性
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]").prop("disabled", false);
            //食材コードの型選択を活性
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType]").prop("disabled", false);
            //企業食材名称・規格を空白にし非活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtName").prop("disabled", true).addClass("txtDisabled").val('');
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKikaku").prop("disabled", true).addClass("txtDisabled").val('');
            //件数固定のチェックボックスを非活性、チェックオフ
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop("disabled", true).prop("checked", false);
            //次の○○件のボタン非表示
            $("#btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber").hide();

            xFuncOnChangeCodeShitei();
            break;
        case "<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE%>":
        	//【最終コード検索】
        	//登録済み食材コード表示のチェックボックスを非活性、チェックオフ
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop("disabled", true).prop("checked", false);
            //企業食材コードFromToを活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", false).removeClass("txtDisabled");
            //コード指定を前方一致と範囲指定を活性
            $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_VALUE%>").prop("disabled", true);
            $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_MULTIPLE%>").prop("disabled", true);
            $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>").prop("disabled", false);
            $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_RANGE%>").prop("disabled", false);
            //前方一致が選ばれていなければ範囲指定を選択
            if($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]:checked").val() != '<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH %>'){
                $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_RANGE%>").prop("checked", true);
            }
            //食材コードの型選択を活性
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType]").prop("disabled", false);
            //企業食材名称・規格を空白を選択し非活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtName").prop("disabled", true).addClass("txtDisabled").val('');
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKikaku").prop("disabled", true).addClass("txtDisabled").val('');
            //件数固定のチェックボックスを非活性、チェックオフ
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop("disabled", true).prop("checked", false);
            //次の○○件のボタン非表示
            $("#btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber").hide();

            xFuncOnChangeCodeShitei();
            break;
        case "<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>":
        	//【空きコード検索】
        	//登録済み食材コード表示のチェックボックスを活性
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop("disabled", false);
            //企業食材コードFromToを活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", false).removeClass("txtDisabled");
            //コード指定を範囲指定を選択し非活性
            $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei_<%=G_CON_SHITEI_METHOD_RANGE%>").prop("checked", true);
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]").prop("disabled", true);
            //食材コードの型選択を数値として扱うを選択し非活性
            $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER%>").prop("checked", "checked");
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType]").prop("disabled", true);
            //企業食材名称・規格を空白にし非活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtName").prop("disabled", true).addClass("txtDisabled").val('');
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKikaku").prop("disabled", true).addClass("txtDisabled").val('');

            xFuncOnClickTourokuzumi();
            xFuncOnChangeCodeShitei();
            csOnclickNumberFixedKigyoShokuzai_tmf420_Search<% = xSecond %>();
            break;
        case "<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME%>":
        	//【企業食材名称検索】
        	//登録済み食材コード表示のチェックボックスを非活性、チェックオフ
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop("disabled", true).prop("checked", false);
            //企業食材コードFromToを非活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").prop("disabled", true).addClass("txtDisabled").val('');
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").prop("disabled", true).addClass("txtDisabled").val('');
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", true).addClass("txtDisabled").val('');
            //コード指定を非活性
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]").prop("disabled", true);
            //食材コードの型選択を非活性
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType]").prop("disabled", true);
            //企業食材名称・規格を活性
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtName").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKikaku").prop("disabled", false).removeClass("txtDisabled");
            //件数固定のチェックボックスを非活性、チェックオフ
            $("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop("disabled", true).prop("checked", false);
            //次の○○件のボタン非表示
            $("#btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber").hide();

            break;
        }
    };
	<%'クリアボタン押下時処理の定義'%>
	var xFuncClear = function() {
		$("#frmKigyoShokuzai_tmf420_Search<% = xSecond %>").get()[0].reset();
		cfGetCookieKigyoShokuzai_tmf420_Search<% = xSecond %>();
		xFuncOnChangeSearchMethod();
	};
	<%'アクションにバインド'%>
	if ($(document).on) {
		$(document).on("click", ".KigyoShokuzaiSearch<% = xSecond %>", xFuncShowLayer);
        $(document).on("click", "input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]", xFuncOnChangeCodeShitei);
        $(document).on("click", "input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]", xFuncOnChangeSearchMethod);
		$(document).on("click", "#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnSearch", xFuncSearch);
		$(document).on("click", "#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnClear", xFuncClear);
		$(document).on("click", "#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi", xFuncOnClickTourokuzumi);
	} else {
		if ($(".KigyoShokuzaiSearch<% = xSecond %>").live) {
			$(".KigyoShokuzaiSearch<% = xSecond %>").live("click", xFuncShowLayer);
		}
        if ($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]").live) {
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]").live("click", xFuncOnChangeCodeShitei);
        }
        if ($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]").live) {
            $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]").live("click", xFuncOnChangeSearchMethod);
        }
		if ($("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnSearch").live) {
			$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnSearch").live("click", xFuncSearch);
		}
		if ($("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnClear").live) {
			$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_btnClear").live("click", xFuncClear);
		}
		if ($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").live) {
			$("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").live("click", xFuncOnClickTourokuzumi);
		}
	}
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeKigyoShokuzai_tmf420_SearchArea
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function cfInitializeKigyoShokuzai_tmf420_SearchArea<% = xSecond %>() {
	$("#frmKigyoShokuzai_tmf420_Search<% = xSecond %>").get()[0].reset();
	$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
    csToggleDivKensaku_KigyoShokuzai_tmf420_Search(true);
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateKigyoShokuzai_tmf420_Search
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function cfValidateKigyoShokuzai_tmf420_Search<% = xSecond %>() {

    var xRdoMethodVal = $("input[name='rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method']:checked").val() - 0;
    var xRdoShiteiVal = $("input[name='rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei']:checked").val() - 0;
    var xRdoCodeTypeVal = $("input[name='rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType']:checked").val() - 0;
    
    var $xTxtCodeFrom = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From");
    var $xTxtCodeTo = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To");
    var $xTxtCodeMulti = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode");

    switch(xRdoMethodVal) {
    case <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE%>:
    case <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE%>:
    case <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>:
	    //◆企業食材コード検索、最終コード検索、空きコード検索
	    switch(xRdoShiteiVal) {
	    case <%=G_CON_SHITEI_METHOD_VALUE%>:
	    case <%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>:
	    case <%=G_CON_SHITEI_METHOD_RANGE%>:
		    //◆食材コードFrom/To：不正文字チェック・大小チェック
		    cfValidateSQL_jQueryObj($xTxtCodeFrom);
		    cfConvertToHankaku_jQueryObj($xTxtCodeFrom)
		    if (!cfValidateHankakuLength_jQueryObj($xTxtCodeFrom, 13)) {
			    return false;
		    }
		    if(xRdoCodeTypeVal == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER %>) {
	            //◆「食材コードを数値として扱う」場合、数値チェック(From)
	            if (!cfValidateIsCode_jQueryObj($xTxtCodeFrom, 1)) {
		            return false;
	            }
	        }else{
	            //◆「食材コードを文字列として扱う」場合、食材コードチェック(From)
	            
	            if (!cfValidateIsSyokuzaiCd_jQueryObj($xTxtCodeFrom, "企業食材コード", true)) {
		            return false;
	            }
	        }
		    if (xRdoShiteiVal == <%=G_CON_SHITEI_METHOD_RANGE%>) {
			    //◆範囲指定の場合Toの入力チェック
    		    cfValidateSQL_jQueryObj($xTxtCodeTo);
    		    cfConvertToHankaku_jQueryObj($xTxtCodeTo)
    		    if (!cfValidateHankakuLength_jQueryObj($xTxtCodeTo, 13)) {
				    return false;
			    }
		        //◆空きコード検索の場合、必須チェック
		        if(xRdoMethodVal == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>){
	                //From・Toどちらも入力必須
			        if ($xTxtCodeFrom.val() == "" || $xTxtCodeTo.val() == "") {
	                    if($xTxtCodeFrom.val() == ""){
	                        alert("企業食材コード(From)を入力してください");
					        asFocus($xTxtCodeFrom);
					    }else{
    	                    alert("企業食材コード(To)を入力してください");
					        asFocus($xTxtCodeTo);
					    }
    		            return false;
		            }
		        }
		        if(xRdoCodeTypeVal == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER %>) {
	                //◆「食材コードを数値として扱う」場合、数値チェック(To)
    	            if (!cfValidateIsCode_jQueryObj($xTxtCodeTo, 1)) {
		                return false;
	                }
	            }else{
	                //◆「食材コードを文字列として扱う」場合、食材コードチェック(To)
    	            if (!cfValidateIsSyokuzaiCd_jQueryObj($xTxtCodeTo, "企業食材コード", true)) {
		                return false;
	                }
	            }
			    if ($xTxtCodeFrom.val() != "" && $xTxtCodeTo.val() != "") {
                    //◆大小チェック
                    if (!(cfValidateNumCompare_jQueryObj($xTxtCodeFrom, $xTxtCodeTo))) {
                        return false;
                    }   
			        if(xRdoMethodVal == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>){
                        if($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop('checked')){
        			        //◆空きコード検索で登録済み食材コードも表示する場合は、From-Toが固定件数以内であること
			                if(($xTxtCodeTo.val() - 0) - ($xTxtCodeFrom.val() - 0) >= <%=P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_WITH_REGIST%>){
			                    alert("企業食材コードは<%= xNumberWithRegistText %>件以内で指定してください");
    					        asFocus($xTxtCodeFrom);
        		                return false;
			                }
    			        }else{
        			        //◆空きコード検索で登録済み食材コードも表示しない場合は、From-Toが固定件数以内であること
			                if(($xTxtCodeTo.val() - 0) - ($xTxtCodeFrom.val() - 0) >= <%=P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK%>){
			                    alert("企業食材コードは<%= xNumberOnlyBlankText %>件以内で指定してください");
    					        asFocus($xTxtCodeFrom);
        		                return false;
			                }
    			        }
			        }
			    }
		    } else {
			    $xTxtCodeTo.val("");
		    }
	        if(xRdoMethodVal == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_LAST_CODE%>){
                //◆最終コード検索の場合は、From・Toどちらか入力必須
			    if ($xTxtCodeFrom.val() == "" && $xTxtCodeTo.val() == "") {
	                alert("企業食材コード(From)、企業食材コード(To)\nどちらかを入力してください");
				    asFocus($xTxtCodeFrom);
		            return false;
			    }
            }
		    break;
	    case <%=G_CON_SHITEI_METHOD_MULTIPLE%>:
		    //食材コード：不正文字チェック・桁数チェック
		    cfValidateSQL_jQueryObj($xTxtCodeMulti);
		    cfConvertToHankaku_jQueryObj($xTxtCodeMulti)
		    var xArray = $xTxtCodeMulti.val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
            var $xHidCodeMulti = $("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeMulti");
		    for (var xIdx in xArray) {
			    if (xArray[xIdx] != "") {
				    $xHidCodeMulti.val(jQuery.trim(xArray[xIdx]));
        		    if (!cfValidateHankakuLength_jQueryObj($xHidCodeMulti, 13)) {
					    asFocus($xTxtCodeMulti);
					    return false;
				    }
		            if(xRdoCodeTypeVal == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER %>) {
	                    //◆「食材コードを数値として扱う」場合、数値チェック(From)
        	            if (!cfValidateIsCode_jQueryObj($xHidCodeMulti, 1)) {
    					    asFocus($xTxtCodeMulti);
		                    return false;
	                    }
	                }else{
	                    //◆「食材コードを文字列として扱う」場合、食材コードチェック(From)
        	            if (!cfValidateIsSyokuzaiCd_jQueryObj($xHidCodeMulti, "企業食材コード", true)) {
    					    asFocus($xTxtCodeMulti);
		                    return false;
	                    }
	                }
			    } else {
				    xArray.splice(xIdx, 1);
			    }
		    }
		    //件数チェック
		    if (xArray.length > <%=X_CON_MAX_MENU_CODE_MULTIPLE %>) {
			    alert(<%=X_CON_MAX_MENU_CODE_MULTIPLE %> + "件まで指定可能です");
			    asFocus($xTxtCodeMulti);
			    return false;
		    }
		    break;
	    }
	    break;
    case <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_NAME%>:
	    //企業食材名称検索
        var $xTxtName = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtName");
        var $xTxtKikaku = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKikaku");
	    
	    //食材名称：不正文字ﾁｪｯｸ
	    cfValidateSQL_jQueryObj($xTxtName);
	    if (!cfValidateZenkakuLength_jQueryObj($xTxtName, 50)) {
		    return false;
	    }
	    //規格：不正文字ﾁｪｯｸ
	    cfValidateSQL_jQueryObj($xTxtKikaku);
	    if (!cfValidateZenkakuLength_jQueryObj($xTxtKikaku, 20)) {
		    return false;
	    }
	    break;
    }

	return true;
}

<%
'************************************************************************
'*	JS関数名    : cfSetCookieKigyoShokuzai_tmf420_Search
'*	機能概要    :クッキー値の保存 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function cfSetCookieKigyoShokuzai_tmf420_Search<% = xSecond %>(){
    var xMaxCount = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_selDispMaxCnt").val();
    var xSearchMethod = $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]:checked").val();
    var xCodeShitei = $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]:checked").val();
    var xDataType = $("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType]:checked").val();
    var xTourokuzumi = 0;
    var xNumberFixed = 0;
    var xValue = "";
    
    //空きコード検索時のみチェックボックスのオン/オフ判定を行う(空きコード検索時以外はオフでCookie保存)
    if($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]:checked").val() == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE %>){
        if($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop('checked')){
            xTourokuzumi = 1;           //登録済み食材コードも表示する
        }
    }
    //件数固定チェックボックスのオン/オフ判定を行う(空きコード検索時以外はオフでCookie保存)
    if($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]:checked").val() == <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE %>){
        if($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop('checked')){
            xNumberFixed = 1;           //件数固定検索
        }
    }
    xValue += "{\"MaxCount\":" + xMaxCount;
    xValue += ",\"SearchMethod\":" + xSearchMethod;
    xValue += ",\"Tourokuzumi\":" + xTourokuzumi;
    xValue += ",\"CodeShitei\":" + xCodeShitei;
    xValue += ",\"DataType\":" + xDataType;
    xValue += ",\"NumberFixed\":" + xNumberFixed;
    xValue += "}";

    csSaveCookie(agKigyoShokuzai_tmf420_Search<% = xSecond %>_SourceId + "_Cookie", xValue);
}
<%
'************************************************************************
'*	JS関数名    : cfGetCookieKigyoShokuzai_tmf420_Search
'*	機能概要    :クッキー値の取得 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function cfGetCookieKigyoShokuzai_tmf420_Search<% = xSecond %>(){
    var xDefault = "";
    xDefault += "{\"MaxCount\":" + 10;
    xDefault += ",\"SearchMethod\":" + <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE%>;
    xDefault += ",\"Tourokuzumi\":" + 0;
    xDefault += ",\"CodeShitei\":" + <%=G_CON_SHITEI_METHOD_VALUE%>;
    xDefault += ",\"DataType\":" + <%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_KIGYOSHOKUZAI_CODE_AS_NUMBER%>;
    xDefault += ",\"NumberFixed\":" + 0;
    xDefault += "}";
    var xValue = csLoadCookie(agKigyoShokuzai_tmf420_Search<% = xSecond %>_SourceId + "_Cookie", xDefault);
	try {
		var xResult = $.parseJSON(xValue);
		$("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_selDispMaxCnt").val(xResult.MaxCount);
		$("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]").val([xResult.SearchMethod]);
		$("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop('checked', (xResult.Tourokuzumi == 1));
		$("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei]").val([xResult.CodeShitei]);
		$("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType]").val([xResult.DataType]);
		$("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop('checked', (xResult.NumberFixed == 1));
	} catch (e) {
		if (window.console) {
			window.console.log(e);
		}
	}
	if(agKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCdPrefixTxt != ""){
	    //食材登録ルールで頭文字設定ありの場合、空きコード検索非活性
        $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>").prop("disabled", true);
        if($("input[name=rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method]:checked").val() == '<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE %>'){
            $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_KIGYOSHOKUZAI_CODE%>").prop("checked", true);
        }
	}else{
	    //食材登録ルールで頭文字設定なしの場合、空きコード検索活性
        $("#rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method_<%=G_CON_KIGYOSHOKUZAI_TMF420_SEARCH_TYPE_BLANK_CODE%>").prop("disabled", false);
	}
}

<%
'************************************************************************
'*  JS関数名    : cfExecuteKigyoShokuzai_tmf420_Search
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function cfExecuteKigyoShokuzai_tmf420_Search<% = xSecond %>(vPageHoukou, vRcdNumber) {
	<%' コマンドボタンを使用不可にする '%>
	$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %> image").prop("disabled", true);
	<%' 検索用値を取得(初回検索時のみ) '%>
	if (vPageHoukou == 0) {
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_DispMaxCnt      = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_selDispMaxCnt").val();
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_SearchMethod    = $("input[name='rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Method']:checked").val();
		if($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi").prop('checked')){
    		agKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi = 1;
    	}else{
    		agKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi = 0;
    	}
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeShitei      = $("input[name='rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_Shitei']:checked").val();
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeFrom        = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From").val();
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeTo          = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").val();
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_DataType        = $("input[name='rdoKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCodeType']:checked").val();
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_Name            = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtName").val();
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_Kikaku          = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKikaku").val();

        var xTemp;
        var xTempArray;
		xTemp = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode").val();
		xTemp = xTemp.replace(/\r\n/g, ",");
		xTemp = xTemp.replace(/\r/g, ",");
		xTemp = xTemp.replace(/\n/g, ",");
		xTempArray = xTemp.split(",");
		for (var xIdx in xTempArray) {
			if (xTempArray[xIdx] != "") {
			} else {
				xTempArray.splice(xIdx, 1);
			}
		}
		agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeMulti = xTempArray.join(",");
	}
    //検索条件非表示
	csToggleDivKensaku_KigyoShokuzai_tmf420_Search(false);
	$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_MeisaiWrapper").html("");
	<%' 待ち画像表示 '%>
	cfInitialze_Select_Common_Func();
	agSelect_Common_Func_AjaxWaitShow();
	<%' Ajax処理実施 '%>
	$.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
	$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_MeisaiWrapper").load
		(  "../../common_t/selectbox_special/kigyo_Shokuzai_tmf420/KigyoShokuzai_tmf420_Search_ajax.asp"
		  , { strKigyoShokuzaiCodeId	: agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCode
			, strKigyoShokuzaiNameId	: agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiName
			, strKikakuId	            : agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_Kikaku
			, strDaiBunruiSelectId		: agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect
			, intDaiBunruiValueType		: agKigyoShokuzai_tmf420_Search<% = xSecond %>_DaiBunrui_Value_Type
			, strChuBunruiSelectId		: agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect
			, intChuBunruiValueType		: agKigyoShokuzai_tmf420_Search<% = xSecond %>_ChuBunrui_Value_Type
			, strKigyoShokuzaiCdPrefixTxt   : agKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCdPrefixTxt
			, intMode					: agSelect_Common_Mode
			, lngLogonKigyoCd			: agSelect_Common_LogonKigyoCd
			, strLogonUserId			: agSelect_Common_LogonUserId
			, intTenpoKubun				: agSelect_Common_TenpoKubun
			, strKitenDay				: agSelect_Common_KitenDay
			, intDispMaxCnt				: agKigyoShokuzai_tmf420_Search<% = xSecond %>_DispMaxCnt
			, intSearchMethod			: agKigyoShokuzai_tmf420_Search<% = xSecond %>_SearchMethod
			, intTourokuzumi			: agKigyoShokuzai_tmf420_Search<% = xSecond %>_Tourokuzumi
			, intCodeShite				: agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeShitei
			, strCodeFrom				: agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeFrom
			, strCodeTo					: agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeTo
			, strCodeMulti				: agKigyoShokuzai_tmf420_Search<% = xSecond %>_CodeMulti
			, intDataType				: agKigyoShokuzai_tmf420_Search<% = xSecond %>_DataType
			, strName					: agSelect_Common_Func_EscapeSJIS(agKigyoShokuzai_tmf420_Search<% = xSecond %>_Name)
			, strKikaku					: agSelect_Common_Func_EscapeSJIS(agKigyoShokuzai_tmf420_Search<% = xSecond %>_Kikaku)
			, intPageHoukou				: vPageHoukou
			, lngRcdNumber				: vRcdNumber
			, intStartUpFlg				: agKigyoShokuzai_tmf420_Search<% = xSecond %>_StartUpFlg
			, strSecond					: "<% = xSecond %>"
			, blnDebugMode				: "<% = vblnDebugMode %>"
			, intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
			}
		  , function(text, status) {cfExecuteKigyoShokuzai_tmf420_Search<% = xSecond %>_CallBack(text, status);}
		);
}
function cfExecuteKigyoShokuzai_tmf420_Search<% = xSecond %>_CallBack(text, status) {
	<%' Ajax用セッションチェック関数 '%>
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	<%' 待ち画像非表示 '%>
	agSelect_Common_Func_AjaxWaitHide();
	if (status == "success") {
		<%' コマンドボタンの使用不可解除 '%>
		$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %> image").prop("disabled", false);
		<%' 画面サイズを設定 '%>
		csSetPopupSize();
		if($("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_ReturnVal").size() != 0){
		    if($("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_ReturnVal").val() == <%=SQL_DATA_NONE %>){
	            //検索データなしの場合は検索条件を開く
	            csToggleDivKensaku_KigyoShokuzai_tmf420_Search(true);
		    }
		}
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("#idKigyoShokuzai_tmf420_SearchArea<% = xSecond %>_MeisaiWrapper").html(text);
		<% End If %>
	}
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickHanei_KigyoShokuzai_tmf420_Search
'*  機能概要    : 反映ボタン押下時処理
'*  引数        : vIdx    : 処理対象Index
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function cfOnClickHanei_KigyoShokuzai_tmf420_Search<% = xSecond %>(vIdx) {
	
	if(!confirm("食材情報を反映しますか？")){
	    return false;
	}
	
	if(agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCode != ""){
	    var $xIdKigyoShokuzaiCode = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiCode);     //起動元の食材名称オブジェクト
	    
	    if ($xIdKigyoShokuzaiCode.val() == ""){
	        //企業食材CDが入力の場合、反映
	        $xIdKigyoShokuzaiCode.val($("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiCd" + vIdx).val());
	    }
	}
	if(agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiName != ""){
	    var $xIdKigyoShokuzaiName = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_KigyoShokuzaiName);     //起動元の食材名称オブジェクト
	    var xKigyoShokuzaiNmVal = $("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_KigyoShokuzaiNm" + vIdx).val(); //レイヤの食材名称の値
	    
	    if ($xIdKigyoShokuzaiName.val() == "" && xKigyoShokuzaiNmVal != ""){
	        //企業食材名称が未入力の場合かつ明細の企業食材名称に設定がある場合、反映
	        $xIdKigyoShokuzaiName.val(xKigyoShokuzaiNmVal);
	        //業者食材名称への反映処理
	        $xIdKigyoShokuzaiName.blur();
	    }
	}
	if(agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_Kikaku != ""){
	    var $xIdKikaku = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_Kikaku);           //起動元の規格名称オブジェクト
	    var xKikakuVal = $("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_Kikaku" + vIdx).val()    //レイヤの規格名称の値
	    
	    if ($xIdKikaku.val() == "" && xKikakuVal != ""){
	        //規格が未入力の場合かつ明細の規格に設定がある場合、反映
	        $xIdKikaku.val(xKikakuVal);
	    }
	}
	if(agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect != ""){
	    var $xIdDaibunrui = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_DaiBunruiSelect);   //起動元の大分類セレクトオブジェクト
	    var xDaibunruiVal = $("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_Daibunrui" + vIdx).val(); //レイヤの大分類セレクトの値
	
	    if (xDaibunruiVal != 0){
	        //明細の大分類が反映可能の場合
	        if ($xIdDaibunrui.val() == 0 || $xIdDaibunrui.val() == xDaibunruiVal){
	            //大分類が選択無しの場合または明細の大分類と同じ場合、反映
	            $xIdDaibunrui.val(xDaibunruiVal);
	            if(agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect != ""){
	                var $xIdChubunrui = $("#" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect);   //起動元の中分類セレクトオブジェクト
	                var xChubunruiVal = $("#hidKigyoShokuzai_tmf420_Search<% = xSecond %>_Chubunrui" + vIdx).val(); //レイヤの中分類セレクトの値

	                if ($xIdChubunrui.val() == 0 && xChubunruiVal != 0){
	                    //中分類が選択無しの場合かつ明細の中分類が反映可能の場合、反映
	                    //※大分類からの連動になるので、中分類のSetValue変数にやむを得ずeval()を使って設定
	                    eval("ag_" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect + "_InitFlag = true;");
	                    eval("ag_" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect + "_SetValue = '" + xChubunruiVal + "';");
	                }else{
	                    eval("ag_" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect + "_InitFlag = true;");
	                    eval("ag_" + agKigyoShokuzai_tmf420_Search<% = xSecond %>_Id_ChuBunruiSelect + "_SetValue = '" + $xIdChubunrui.val() + "';");
	                }
	            }
        	    $xIdDaibunrui.trigger("change");
	        }
    	}
	}
	
	cfClosePopup<% = xSecond %>();
}
<%
'************************************************************************
'*	JS関数名    : csChangeKensakuDisplay_KigyoShokuzai_tmf420_Search
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function csChangeKensakuDisplay_KigyoShokuzai_tmf420_Search<% = xSecond %>() {
    csToggleDivKensaku_KigyoShokuzai_tmf420_Search($("#divKigyoShokuzai_tmf420_SearchKensakuDisplay<% = xSecond %>").css("display") !== "block");
}

<%
'************************************************************************
'*	JS関数名    : csToggleDivKensaku_KigyoShokuzai_tmf420_Search
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function csToggleDivKensaku_KigyoShokuzai_tmf420_Search<% = xSecond %>(vFlg) {

    $("#divKigyoShokuzai_tmf420_SearchKensakuDisplay<% = xSecond %>").toggle(vFlg);
    <%'画像を変更 '%>
    $("#idImgKigyoShokuzai_tmf420_SearchMiniMaxize<% = xSecond %>").attr("src",  (vFlg ? "<%= G_CON_IMG_BTN_MINIMIZE_BLACK %>" : "<%= G_CON_IMG_BTN_MAXIMIZE_BLACK %>"));

}

<%
'************************************************************************
'*	JS関数名    : csOpenHelpPdfKigyoShokuzai_tmf420_Search
'*	機能概要    : ヘルプPDFの表示
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function csOpenHelpPdfKigyoShokuzai_tmf420_Search<% = xSecond %>(){
    var xUrl = "../../common_t/selectbox_special/kigyo_shokuzai_tmf420/help/kigyo_syokuzai.pdf"
    window.open(xUrl,'winHelpPdf','Width=850,Height=800,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes');

}

<%
'************************************************************************
'*	JS関数名    : csOnclickNumberFixedKigyoShokuzai_tmf420_Search
'*	機能概要    : 件数固定のチェックボックスボタンの押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function csOnclickNumberFixedKigyoShokuzai_tmf420_Search<% = xSecond %>(){
    if($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop('checked')){
        //チェックオン
        //企業食材CD-Toを非活性
        $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", true);
        csOnBlurCodeToKigyoShokuzai_tmf420_Search<% = xSecond %>(false);
        //次の○○件ボタン表示
        $("#btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber").show();
    }else{
        //チェックオフ
        //企業食材CD-Toを活性
        $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To").prop("disabled", false);
        //次の○○件ボタン非表示
        $("#btnKigyoShokuzai_tmf420_Search<% = xSecond %>_NextNumber").hide();
    }
}

<%
'************************************************************************
'*	JS関数名    : csOnBlurCodeToKigyoShokuzai_tmf420_Search
'*	機能概要    : 企業食材CDフォーカスアウト時の処理
'*	引数        : vExeFlg(true:次の○○件ボタン押下、false:左記以外)
'*	備考        : 件数固定のチェックオンの場合のみ
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function csOnBlurCodeToKigyoShokuzai_tmf420_Search<% = xSecond %>(vExeFlg){

    var $xTxtCodeFrom = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_From");
    var $xTxtCodeTo = $("#idKigyoShokuzai_tmf420_Search<% = xSecond %>_txtKigyoShokuzaiCode_To");
    
    if($("#chkKigyoShokuzai_tmf420_Search<% = xSecond %>_NumberFixed").prop('checked')){
        //チェックオン
        if(cfValidateIsNumeric_jQueryObj_KigyoShokuzai_tmf420_Search<% = xSecond %>($xTxtCodeFrom)){
            //企業食材CD-Fromが数値の場合
            var xWkCodeFromVal = $xTxtCodeFrom.val() - 0;
            if(vExeFlg){
                //次の○○件ボタン押下時、業食材CD-Fromを+固定件数
                xWkCodeFromVal = xWkCodeFromVal + <%=P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK%>;
                if(xWkCodeFromVal >= 10000000000000 - <%=P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK%>){
                    $xTxtCodeFrom.val(9999999999999);
                }else{
                    $xTxtCodeFrom.val(xWkCodeFromVal);
                }
            }
            //業食材CD-Fromを+9999
            if(xWkCodeFromVal >= 10000000000000 - <%=P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK%>){
                $xTxtCodeTo.val(9999999999999);
            }else{
                $xTxtCodeTo.val(xWkCodeFromVal + (<%=P_CON_KIGYOSHOKUZAI_TMF420_SEARCH_NUMBER_FIXED_ONLY_BLANK%> - 1));
            }
        
        }else{
            //企業食材CD-Fromが数値ではの場合、企業食材CD-Toを空白に
            $xTxtCodeTo.val("");
        }
    }
}

<%
'************************************************************************
'*	JS関数名    : cfValidateIsNumeric_jQueryObj_KigyoShokuzai_tmf420_Search
'*	機能概要    : 数値チェック
'*	引数        : $Obj：検査対象のjQueryオブジェクト
'*	備考        : cfValidateIsNumeric_jQueryObj()参照
'*  更新履歴    : Rev 15.1.28   新規作成 by 内田
'************************************************************************
%>
function cfValidateIsNumeric_jQueryObj_KigyoShokuzai_tmf420_Search<% = xSecond %>($Obj) {
	var xValue=$Obj.val();
	
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		return false;
	}
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99);
	}
	$Obj.val(xValue);
	if (xValue==""){
		return false;
	}
	if (xValue.charAt(0)=="."){
		return false;
	}
	if (xValue.charAt(xValue.length - 1)=="."){
		return false;
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789".indexOf(xValue.charAt(i),0) < 0){
			return false;
		}
	}
	return true;
}

//-->
</script>
<%
End Sub
%>
