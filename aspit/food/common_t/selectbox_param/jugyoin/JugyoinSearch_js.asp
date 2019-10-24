<!-- JugyoinSearch_js.asp -->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  モジュール名    : JugyoinSearch_js.asp
'*  機能概要        : 従業員検索レイヤー共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*                  : Rev 14.10.9  No.14_003 勤怠シフト改修 旧レイヤーと処理をあわせる by 内田
'*                  : Rev 14.12.8  No.14_003 勤怠シフト改修 旧jQuery向け基準日月・日変更時処理の修正 by 吉村
'*			        : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************


Sub csIncludeJugyoinSearchHeader_Param(ByVal vblnIsSecond, ByVal vblnDebugMode, ByVal vblnCloneTenpoSelect, ByVal vblnCloneBushoSelect)
'************************************************************************
'*  関数名      : Sub csIncludeJugyoinSearchHeader_Param()
'*  機能概要    : 従業員検索レイヤー用のJavascript定義文を作成
'*  引数        : ByVal vblnIsSecond         : 二番名のレイヤになりうる場合True
'*              : ByVal vblnDebugMode        : デバッグモードフラグ
'*              : ByVal vblnCloneTenpoSelect : 親画面の店舗セレクトを複製する場合True
'*              : ByVal vblnCloneBushoSelect : 親画面の部署セレクトを複製する場合True（Rev 15.10.5より無効）
'*  備考        : vblnIsSecond＝Falseならclass"JugyoinSearchAreaOpener_Param"でレイヤ表示
'*              : vblnIsSecond＝Trueならclass"JugyoinSearchAreaOpenerSecond_Param"でレイヤ表示
'*              : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・class="Id_Label"      : ラベルのID
'*              : ・class="Id_Value"      : value値のID
'*              : ・class="LayerTop"      : レイヤのtopの値（例：100px）
'*              : ・class="LayerLeft"     : レイヤのleftの値（例：100px）
'*              : ・class="Id_Kigyo"      : 企業セレクトボックスのID
'*              : ・class="Id_Tenpo"      : 店舗セレクトボックスのID
'*              : ・class="Id_Busho"      : 部署セレクトボックスのID
'*              : ・class="Id_KijunDate"  : 基準日のID（注：年月日分かれている場合はhidden項目などにまとめること）
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 14.10.9  No.14_003 勤怠シフト改修 旧レイヤーと処理をあわせる by 内田
'*              : Rev 14.12.8  No.14_003 勤怠シフト改修 旧jQuery向け基準日月・日変更時処理の修正 by 吉村
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、部署セレクトが店舗連動するように修正・vblnCloneBushoSelectを無効とする by 吉村
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（HTMLのID）
Dim xSecond
    xSecond = cfIIf(vblnIsSecond, "Second", "")
    
    Call csIncludeCommon_Param()
    If Not(vblnCloneTenpoSelect) Then
        Call csIncludeTenpoSelectHeader_Param("idJugyoinSearch" & xSecond & "_Param_strTenpo", vblnDebugMode)
    End If
    Call csIncludeBushoSelectHeader_Param("idJugyoinSearch" & xSecond & "_Param_strBusho", vblnDebugMode)
%>
<script type="text/javascript">
<!--
var agJugyoinSearch<% = xSecond %>_Param = {
     idLabel    : "strJugyoinLabel"
    ,idValue    : "strJugyoinValue"
    ,initLabel  : ""
    ,initValue  : ""
    ,idKijunDate : ""
};

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 '%>
    cfInitialze_Select_Common();
    <%'企業検索レイヤ表示処理の定義'%>
    var xFuncShowLayer = function() {
        var xLayerTop  = undefined; <%' 検索レイヤーのTOP位置 '%>
        var xLayerLeft = undefined; <%' 検索レイヤーのLEFT位置 '%>
        if ($(this).children(".Id_Label").size()    != 0) {agJugyoinSearch<% = xSecond %>_Param.idLabel = $(this).children(".Id_Label").val();}
        if ($(this).children(".Id_Value").size()    != 0) {agJugyoinSearch<% = xSecond %>_Param.idValue = $(this).children(".Id_Value").val();}
        if ($(this).children(".Init_Label").size()  != 0) {agJugyoinSearch<% = xSecond %>_Param.initLabel = $(this).children(".Init_Label").val();}
        if ($(this).children(".Init_Value").size()  != 0) {agJugyoinSearch<% = xSecond %>_Param.initValue = $(this).children(".Init_Value").val();}
        if ($(this).children(".Id_KijunDate").size()  != 0) {agJugyoinSearch<% = xSecond %>_Param.idKijunDate = $(this).children(".Id_KijunDate").val();}
        if ($(this).children(".LayerTop").size()    != 0) {xLayerTop  = $(this).children(".LayerTop").val();}
        if ($(this).children(".LayerLeft").size()   != 0) {xLayerLeft = $(this).children(".LayerLeft").val();}
        if (agSelect_Common_Mode != <% = SYS_PORTAL_ID_LOGIN_KBN_SVR %>) {
            var $xKigyoSelect = $("#" + $(this).children(".Id_Kigyo").val());
            if ($xKigyoSelect.size() > 0) {
                if ($xKigyoSelect.val() == "0") {
                    alert(cfReplaceMessage(MSG_ERR001, "企業"));
                    return;
                }
            }
        }
        var getSelectInfo = function($xIdSelect) {
            var xValue = "0";
            var xValueType = 0;
            if ($xIdSelect.size() != 0) {
                var $xSelect = $("#" + $xIdSelect.val());
                if ($xSelect.size() == 1) {
                    xValue = $xSelect.val();
                    if (xValue != null) {
                        if ($xSelect.prop("multiple")) {
                            if (xValue.length == 1) {
                                xValue = xValue.join();
                            } else {
                                xValue = "0";
                            }
                        }
                    } else {
                        xValue = "0";
                    }
                }
                var $xValueType = $("#" + $xIdSelect.val() + "_ValueType");
                if ($xValueType.size() == 1) {
                    xValueType = $xValueType.val();
                }
            }
            return {value : xValue, valueType : xValueType};
        }
        var xTmpSelectInfo = getSelectInfo($(this).children(".Id_Kigyo"));
        agJugyoinSearch<% = xSecond %>_Param.lngKigyoCd = xTmpSelectInfo.value;
        xTmpSelectInfo = getSelectInfo($(this).children(".Id_Tenpo"));
        agJugyoinSearch<% = xSecond %>_Param.strTenpo = xTmpSelectInfo.value;
        agJugyoinSearch<% = xSecond %>_Param.intTenpoValueType = xTmpSelectInfo.valueType;
        xTmpSelectInfo = getSelectInfo($(this).children(".Id_Busho"));
        agJugyoinSearch<% = xSecond %>_Param.strBusho = xTmpSelectInfo.value;
        agJugyoinSearch<% = xSecond %>_Param.intBushoValueType = xTmpSelectInfo.valueType;
        if (agJugyoinSearch<% = xSecond %>_Param.strBusho != "0" && agJugyoinSearch<% = xSecond %>_Param.intBushoValueType == <% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>) {
            agJugyoinSearch<% = xSecond %>_Param.strBusho = agJugyoinSearch<% = xSecond %>_Param.strBusho.substring(8) - 0 + "";
        } else {
            agJugyoinSearch<% = xSecond %>_Param.strBusho = agJugyoinSearch<% = xSecond %>_Param.strBusho - 0 + "";
        }
        <% If CStr(Session("wk_ComType")) = CON_TENPO Then %>
        $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").html("<option value=0></option>");
        <% ElseIf vblnCloneTenpoSelect Then '店舗セレクトの複製' %>
        var $xTenpoSelect = $("#" + $(this).children(".Id_Tenpo").val());
        if ($xTenpoSelect.size() == 1) {
            $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").html($xTenpoSelect.html());
        }
        if ($("#idJugyoinSearch<% = xSecond %>_Param_strTenpo>option[value=0]").size() == 0) {
            $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").prepend("<option value=0>選択無し</option>");
        }
        $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").val(agJugyoinSearch<% = xSecond %>_Param.strTenpo);
        <% End If %>
        <% If vblnDebugMode Then %>
        if ($("#" + agJugyoinSearch<% = xSecond %>_Param.idLabel).size() == 0) {
            alert("デバッグモード警告：'" + agJugyoinSearch<% = xSecond %>_Param.idLabel + "'が存在しません");
            return;
        }
        if ($("#" + agJugyoinSearch<% = xSecond %>_Param.idValue).size() == 0) {
            alert("デバッグモード警告：'" + agJugyoinSearch<% = xSecond %>_Param.idValue + "'が存在しません");
            return;
        }
        <% End If %>
        agJugyoinSearch<% = xSecond %>_Param.dateKijunDate = cfCreateDateObj("idJugyoinSearch<% = xSecond %>_Param_dateKijunDate", "基準日");
        agJugyoinSearch<% = xSecond %>_Param.dateKijunDate.minYear = "<% = Year(Now) - 2 %>";
        agJugyoinSearch<% = xSecond %>_Param.dateKijunDate.maxYear = "<% = Year(Now) + 1 %>";
        
        if (xLayerTop == "")  { xLayerTop  = undefined }
        if (xLayerLeft == "") { xLayerLeft = undefined }
        cfInitializeJugyoinSearchArea<% = xSecond %>_Param();
        
        ag_idJugyoinSearch<% = xSecond %>_Param_strBusho_SetValue = agJugyoinSearch<% = xSecond %>_Param.strBusho;
        ag_idJugyoinSearch<% = xSecond %>_Param_strBusho_InitFlag = true;
        $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").trigger("change");
        cfOpenPopup<% = xSecond %>("idJugyoinSearchArea<% = xSecond %>_Param", xLayerTop, xLayerLeft);
        $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").val(agJugyoinSearch<% = xSecond %>_Param.strTenpo);
        $("#idJugyoinSearch<% = xSecond %>_Param_strBusho").val(agJugyoinSearch<% = xSecond %>_Param.strBusho);
        var xstrKijunDate = "";
        if (agJugyoinSearch<% = xSecond %>_Param.idKijunDate) {
            xstrKijunDate = $("#" + agJugyoinSearch<% = xSecond %>_Param.idKijunDate).val();
        } else {
            <%'旧互換'%>
            var xYearFieldId  = $("#idSearch_JyugyoinDefaultYearFieldId").val();
            var xMonthFieldId = $("#idSearch_JyugyoinDefaultMonthFieldId").val();
            var xDayFieldId   = $("#idSearch_JyugyoinDefaultDayFieldId").val();
            if (xYearFieldId && xMonthFieldId && xDayFieldId) {
                xstrKijunDate = $("#" + xYearFieldId).val() + "/" + $("#" + xMonthFieldId).val() + "/" + $("#" + xDayFieldId).val();
            } else {
                xYearFieldId  = $("#idSearch_Jyugyoin2DefaultYearFieldId").val();
                xMonthFieldId = $("#idSearch_Jyugyoin2DefaultMonthFieldId").val();
                xDayFieldId   = $("#idSearch_Jyugyoin2DefaultDayFieldId").val();
                if (xYearFieldId && xMonthFieldId && xDayFieldId) {
                    xstrKijunDate = $("#" + xYearFieldId).val() + "/" + $("#" + xMonthFieldId).val() + "/" + $("#" + xDayFieldId).val();
                }
            }
        }
        if (xstrKijunDate && xstrKijunDate.length == 10) {
            $("#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_Y").val(xstrKijunDate.substr(0, 4));
            $("#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_M").val(xstrKijunDate.substr(5, 2));
            $("#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_D").val(xstrKijunDate.substr(8, 2));
        }
        xFuncChangeTenpoSelect();
        xFuncCodeShiteiMethod();
        xFuncChangeKijunDate();
        xFuncReturn();
    };
    <%'店舗セレクト変更時処理の定義'%>
    var xFuncChangeTenpoSelect = function() {
        <% If CStr(Session("wk_ComType")) = CON_TENPO Then %>
        $("#idJugyoinSearch<% = xSecond %>_Param_DispTypeArea").show();
        <% Else %>
        $("#idJugyoinSearch<% = xSecond %>_Param_DispTypeArea").toggle($("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").val() !== "0");
        <% End If %>
    };
    <%'コード指定方法ラジオボタン押下時処理の定義'%>
    var xFuncCodeShiteiMethod = function() {
        switch ($("input[name=JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod]:checked").val()) {
        case "<%=G_CON_SHITEI_METHOD_VALUE%>":
            $("#idJugyoinSearch<% = xSecond %>_Param_strCodeTo").prop("disabled", true).addClass("txtDisabled");
            break;
        case "<%=G_CON_SHITEI_METHOD_RANGE%>":
            $("#idJugyoinSearch<% = xSecond %>_Param_strCodeTo").prop("disabled", false).removeClass("txtDisabled");
            break;
        }
    };
    <%'基準日変更時処理の定義'%>
    var xFuncChangeKijunDate = function() {
        agJugyoinSearch<% = xSecond %>_Param.dateKijunDate.setWeekName();
    };
    <%'検索ボタン押下時処理の定義'%>
    var xFuncSearch = function() {
        if (cfValidateJugyoinSearch<% = xSecond %>_Param()) {
            cfExecuteJugyoinSearch<% = xSecond %>_Param(0, 0);
        }
    };
    <%'クリアボタン押下時処理の定義'%>
    var xFuncClear = function() {
        $("#frmJugyoinSearch<% = xSecond %>_Param").get()[0].reset();
        $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").trigger("change");
        xFuncCodeShiteiMethod();
        xFuncChangeKijunDate();
    };
    <%'戻るボタン押下時処理の定義'%>
    var xFuncReturn = function() {
        $("#idJugyoinSearchArea<% = xSecond %>_Param_MeisaiWrapper").html("");
        $("#idJugyoinSearchArea<% = xSecond %>_Param tr.JugyoinSearch<% = xSecond %>_Param_Condition").show();
        $("#idJugyoinSearch<% = xSecond %>_Param_ReturnArea").hide();
    };
    <%'アクションにバインド'%>
    if ($(document).on) {
        $(document).on("change", "#idJugyoinSearch<% = xSecond %>_Param_strTenpo", xFuncChangeTenpoSelect);
        $(document).on("click", "input[name=JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod]", xFuncCodeShiteiMethod);
        $(document).on("click", ".JugyoinSearchAreaOpener<% = xSecond %>_Param", xFuncShowLayer);
        $(document).on("change", "#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_Y", xFuncChangeKijunDate);
        $(document).on("change", "#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_M", xFuncChangeKijunDate);
        $(document).on("change", "#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_D", xFuncChangeKijunDate);
        $(document).on("click", "#idJugyoinSearchArea<% = xSecond %>_Param_btnSearch", xFuncSearch);
        $(document).on("click", "#idJugyoinSearchArea<% = xSecond %>_Param_btnClear", xFuncClear);
        $(document).on("click", "#idJugyoinSearchArea<% = xSecond %>_Param_btnReturn", xFuncReturn);
    } else {
        $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").change(xFuncChangeTenpoSelect);
        $("#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_Y").change(xFuncChangeKijunDate);
        $("#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_M").change(xFuncChangeKijunDate);
        $("#idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_D").change(xFuncChangeKijunDate);
        if ($("input[name=JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod]").live) {
            $("input[name=JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod]").live("click", xFuncCodeShiteiMethod);
        }
        if ($(".JugyoinSearchAreaOpener<% = xSecond %>_Param").live) {
            $(".JugyoinSearchAreaOpener<% = xSecond %>_Param").live("click", xFuncShowLayer);
        }
        if ($("#idJugyoinSearchArea<% = xSecond %>_Param_btnSearch").live) {
            $("#idJugyoinSearchArea<% = xSecond %>_Param_btnSearch").live("click", xFuncSearch);
        }
        if ($("#idJugyoinSearchArea<% = xSecond %>_Param_btnClear").live) {
            $("#idJugyoinSearchArea<% = xSecond %>_Param_btnClear").live("click", xFuncClear);
        }
        if ($("#idJugyoinSearchArea<% = xSecond %>_Param_btnReturn").live) {
            $("#idJugyoinSearchArea<% = xSecond %>_Param_btnReturn").live("click", xFuncReturn);
        }
    }
})
<%'
'************************************************************************
'*  JS関数名    : cfInitializeJugyoinSearchArea_Param
'*  機能概要    : 検索レイヤー画面の初期化
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function cfInitializeJugyoinSearchArea<% = xSecond %>_Param() {
    $("#frmJugyoinSearch<% = xSecond %>_Param").get()[0].reset();
    $("#idJugyoinSearchArea<% = xSecond %>_Param_MeisaiWrapper").html("");
}
<%'
'************************************************************************
'*  JS関数名    : cfValidateJugyoinSearch_Param
'*  機能概要    : 入力チェック処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function cfValidateJugyoinSearch<% = xSecond %>_Param() {
    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idJugyoinSearch<% = xSecond %>_Param_strCodeFrom");
    <%'数値チェック(From) '%>
    if (!cfValidateIsCode_ById("idJugyoinSearch<% = xSecond %>_Param_strCodeFrom")) {
        return false;
    }
    if ($("input[name=JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod]:checked").val() === "<%=G_CON_SHITEI_METHOD_RANGE%>") {
        <%'全角から半角へ変更(To) '%>
        cfConvertToHankaku_ById("idJugyoinSearch<% = xSecond %>_Param_strCodeTo");
        <%'数値チェック(To) '%>
        if (!cfValidateIsCode_ById("idJugyoinSearch<% = xSecond %>_Param_strCodeTo")) {
            return false;
        }
        <%'大小比較チェック) '%>
        if (!cfValidateNumCompare_ById("idJugyoinSearch<% = xSecond %>_Param_strCodeFrom", "idJugyoinSearch<% = xSecond %>_Param_strCodeTo")) {
            return false;
        }
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idJugyoinSearch<% = xSecond %>_Param_strName");
    <%'文字数チェック(50byte) '%>
    if (!cfValidateZenkakuLength_ById("idJugyoinSearch<% = xSecond %>_Param_strName", 20)) {
        return false;
    }
    <%'年月日妥当性チェック '%>
    if (!cfValidateIsDate_ById("idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_Y", "idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_M", "idJugyoinSearch<% = xSecond %>_Param_dateKijunDate_D")) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : cfExecuteJugyoinSearch_Param
'*  機能概要    : 検索処理
'*  引数        : vPageHoukou : 初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)(IN)
'*              : vRcdNumber  : 検索開始レコード位置(IN/OUT)
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*			    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
%>
function cfExecuteJugyoinSearch<% = xSecond %>_Param(vPageHoukou, vRcdNumber) {
    <%' コマンドボタンを使用不可にする '%>
    $("#idJugyoinSearchArea<% = xSecond %>_Param image").attr("disabled", "disabled");
    <%' 検索用値を取得(初回検索時のみ) '%>
    if (vPageHoukou == 0) {
        agJugyoinSearch<% = xSecond %>_Param.intDispMaxCnt       = $("#idJugyoinSearch<% = xSecond %>_Param_intDispMaxCnt").val();
        agJugyoinSearch<% = xSecond %>_Param.strTenpo            = $("#idJugyoinSearch<% = xSecond %>_Param_strTenpo").val();
        agJugyoinSearch<% = xSecond %>_Param.strBusho            = $("#idJugyoinSearch<% = xSecond %>_Param_strBusho").val();
        if (agJugyoinSearch<% = xSecond %>_Param.strBusho != "0" && agJugyoinSearch<% = xSecond %>_Param.intBushoValueType == <% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>) {
            agJugyoinSearch<% = xSecond %>_Param.strBusho = agJugyoinSearch<% = xSecond %>_Param.strBusho.substring(8) - 0;
        }
        agJugyoinSearch<% = xSecond %>_Param.strCodeFrom         = $("#idJugyoinSearch<% = xSecond %>_Param_strCodeFrom").val();
        agJugyoinSearch<% = xSecond %>_Param.strCodeTo           = $("#idJugyoinSearch<% = xSecond %>_Param_strCodeTo").val();
        agJugyoinSearch<% = xSecond %>_Param.intCodeShiteiMethod = $("input[name=JugyoinSearch<% = xSecond %>_Param_intCodeShiteiMethod]:checked").val();
        agJugyoinSearch<% = xSecond %>_Param.strName             = $("#idJugyoinSearch<% = xSecond %>_Param_strName").val();
        agJugyoinSearch<% = xSecond %>_Param.intNameShiteiMethod = $("input[name=JugyoinSearch<% = xSecond %>_Param_intNameShiteiMethod]:checked").val();
        agJugyoinSearch<% = xSecond %>_Param.strKijunDate        = cfGetDateByKey("idJugyoinSearch<% = xSecond %>_Param_dateKijunDate")
        agJugyoinSearch<% = xSecond %>_Param.intDispType         = $("input[name=JugyoinSearch<% = xSecond %>_Param_intDispType]:checked").val();
    }
    <%' 待ち画像表示 '%>
    cfInitialze_Select_Common_Func();
    agSelect_Common_Func_AjaxWaitShow();
    <%' Ajax処理実施 '%>

    var xDataMap = {
         strLabelId                : agJugyoinSearch<% = xSecond %>_Param.idLabel
       , strValueId                : agJugyoinSearch<% = xSecond %>_Param.idValue
       , intMode                   : agSelect_Common_Mode
       , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
       , strLogonUserId            : agSelect_Common_LogonUserId
       , intTenpoKubun             : agSelect_Common_TenpoKubun
       , strKitenDay               : agSelect_Common_KitenDay
       , intDispMaxCnt             : agJugyoinSearch<% = xSecond %>_Param.intDispMaxCnt
       , lngKigyoCd                : agJugyoinSearch<% = xSecond %>_Param.lngKigyoCd
       , strTenpo                  : agJugyoinSearch<% = xSecond %>_Param.strTenpo
       , intTenpoValueType         : agJugyoinSearch<% = xSecond %>_Param.intTenpoValueType
       , strBusho                  : agJugyoinSearch<% = xSecond %>_Param.strBusho
       , intBushoValueType         : agJugyoinSearch<% = xSecond %>_Param.intBushoValueType
       , strCodeFrom               : agJugyoinSearch<% = xSecond %>_Param.strCodeFrom
       , strCodeTo                 : agJugyoinSearch<% = xSecond %>_Param.strCodeTo
       , intCodeShiteiMethod       : agJugyoinSearch<% = xSecond %>_Param.intCodeShiteiMethod
       , strName                   : agSelect_Common_Func_EscapeSJIS(agJugyoinSearch<% = xSecond %>_Param.strName)
       , intNameShiteiMethod       : agJugyoinSearch<% = xSecond %>_Param.intNameShiteiMethod
       , strKijunDate              : agJugyoinSearch<% = xSecond %>_Param.strKijunDate
       , intDispType               : agJugyoinSearch<% = xSecond %>_Param.intDispType
       , intPageHoukou             : vPageHoukou
       , lngRcdNumber              : vRcdNumber
       , strSecond                 : "<% = xSecond %>"
       , blnDebugMode              : "<% = vblnDebugMode %>"
       , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
    }

    csAspitLoad({
        selector   : "#idJugyoinSearchArea<% = xSecond %>_Param_MeisaiWrapper"
        ,name       : "cfExecuteJugyoinSearch<% = xSecond %>_Param"
        ,url        : "../../common_t/selectbox_param/jugyoin/JugyoinSearch_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            if (textStatus == "success") {
                <%' コマンドボタンの使用不可解除 '%>
                $("#idJugyoinSearchArea<% = xSecond %>_Param image").removeAttr("disabled");
                if ($(responseText).find(".forLinkText").size() > 0) {
                    $("#idJugyoinSearchArea<% = xSecond %>_Param tr.JugyoinSearch<% = xSecond %>_Param_Condition").hide();
                    $("#idJugyoinSearch<% = xSecond %>_Param_ReturnArea").show();
                }
                <%' 画面サイズを設定 '%>
                csSetPopupSize();
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            alert("非同期通信に失敗しました");
            <% If vblnDebugMode Then %>
            $("#idJugyoinSearchArea<% = xSecond %>_Param_MeisaiWrapper").html(text);
            <% End If %>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' 待ち画像非表示 '%>
            agSelect_Common_Func_AjaxWaitHide();
        }
    });
}
<%
'************************************************************************
'*  JS関数名    : cfOnClickLink_JugyoinSearch_Param
'*  機能概要    : 検索結果リンク選択時処理
'*  引数        : vLabelId : ラベルのID
'*              : vValueId : value値のID
'*              : vLabel  : ラベル値
'*              : vValue  : value値
'*  備考        : 
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 14.10.9  No.14_003 勤怠シフト改修 旧レイヤーと処理をあわせる by 内田
'************************************************************************
%>
function cfOnClickLink_JugyoinSearch<% = xSecond %>_Param(vLabelId, vValueId, vLabel, vValue) {
    $("#" + vValueId).val(vValue).trigger("change");
    $("#" + vLabelId).text(vLabel);
    cfClosePopup<% = xSecond %>();
}

//-->
</script>
<%
End Sub
%>
