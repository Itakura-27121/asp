<!-- TimeZoneSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : TimeZoneSelect_js.asp
'*  機能概要        : 時間帯セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
'************************************************************************

Sub csIncludeTimeZoneSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTimeZoneSelectHeader_Param()
'*  機能概要    : 時間帯セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 時間帯セレクトボックスのID（例："lngTimeZone"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(業態)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_NoSelectLabelType : 選択無し項目のラベル区分
'*              : ・(ID名)_ValueType         : 値の持ち方（0:時間帯出力順、1:企業CD8桁+時間帯出力順2桁、その他:エラー）
'*              : ・(ID名)_FlagKeepSelected  : 連動時値保持フラグ(0:保持しない、1:保持する)
'*              : ・(ID名)_IdKigyoSelect     : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdGyotaiSelect    : 連動させる業態セレクトボックスのID(例："lngGyotai"・省略時連動無し)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・「(ID名)_ValueType」＝0(G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 時間帯出力順
'*              :   Text  : 時間帯名称
'*              : ・「(ID名)_ValueType」＝1(G_CON_TIME_ZONE_SELECT_VALUE_TYPE_KIGYO_TIME_ZONE)
'*              :   Value : 企業CD8桁+時間帯出力順2桁
'*              :   Text  : 時間帯名称
'*              : ・「(ID名)_ValueType」＝2(G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE)
'*              :   Value : 企業CD8桁+"0000"+時間帯出力順2桁
'*              :   Text  : 時間帯名称
'*              :   ＋
'*              :   Value : 企業CD8桁+業態CD4桁+時間帯出力順2桁
'*              :   Text  : 時間帯名称+" ("+業態名称+")"
'*  更新履歴    : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 10000

'■変数（セレクトボックスID）
Dim xId_SelectBox
    xId_SelectBox = cfNullToDefault(vstrSelectBoxId, "")
    If xId_SelectBox = "" Then
        Exit Sub
    End If

'■変数（hiddenのID）
Dim xId_InitValue
Dim xId_FlagNoSelect
Dim xId_NoSelectLabelType
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdGyotaiSelect
Dim xId_FlagKeepSelected
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_NoSelectLabelType   = xId_SelectBox & "_NoSelectLabelType"
    xId_ValueType           = xId_SelectBox & "_ValueType"
    xId_IdKigyoSelect       = xId_SelectBox & "_IdKigyoSelect"
    xId_IdGyotaiSelect      = xId_SelectBox & "_IdGyotaiSelect"
    xId_FlagKeepSelected    = xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdGyotaiSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_NoSelectLabelType   = "ag_" & xId_SelectBox & "_NoSelectLabelType"
    xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdGyotaiSelect      = "ag_" & xId_SelectBox & "_IdGyotaiSelect"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_IsValueUnique       = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue          %> = "0";
var <% = xAg_FlagNoSelect       %> = "1";
var <% = xAg_NoSelectLabelType  %> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_ValueType          %> = "<% = G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect      %> = "";
var <% = xAg_IdGyotaiSelect     %> = "";
var <% = xAg_FlagKeepSelected   %> = "0";
var <% = xAg_SetValue           %> = "0";
var <% = xAg_IsValueUnique      %> = false;
var <% = xAg_InitFlag           %> = true;
var <% = xAg_DisabledFlag       %> = false;
var <% = xAg_LoadFlag           %> = false;

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        if ($("#<% = xId_InitValue          %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue         %>").val();}
        if ($("#<% = xId_FlagNoSelect       %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect      %>").val();}
        if ($("#<% = xId_NoSelectLabelType  %>").size() != 0) {<% = xAg_NoSelectLabelType   %> = $("#<% = xId_NoSelectLabelType %>").val();}
        if ($("#<% = xId_ValueType          %>").size() != 0) {<% = xAg_ValueType           %> = $("#<% = xId_ValueType         %>").val();}
        if ($("#<% = xId_IdKigyoSelect      %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect     %>").val();}
        if ($("#<% = xId_IdGyotaiSelect     %>").size() != 0) {<% = xAg_IdGyotaiSelect      %> = $("#<% = xId_IdGyotaiSelect    %>").val();}
        if ($("#<% = xId_FlagKeepSelected   %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected  %>").val();}
        switch (<% = xAg_ValueType %>) {
        case "<% = G_CON_TIME_ZONE_SELECT_VALUE_TYPE_CODE %>":
            <% = xAg_IsValueUnique %> = false;
            break;
        case "<% = G_CON_TIME_ZONE_SELECT_VALUE_TYPE_KIGYO_TIME_ZONE %>":
            <% = xAg_IsValueUnique %> = true;
            break;
        case "<% = G_CON_TIME_ZONE_SELECT_VALUE_TYPE_UNION_KIGYO_GYOTAI_TIME_ZONE %>":
            <% = xAg_IsValueUnique %> = true;
            break;
        default:
            <% If vblnDebugMode Then %>
            alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
            <% End If %>
            return;
        }
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
    }
    
    <%
    ' 親セレクトボックスとの連動を設定
    ' ・業態選択(シングルセレクト)が存在する場合 ⇒ 業態選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
    ' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
    ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
    %>
    if (<% = xAg_IdGyotaiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdGyotaiSelect %>)) {
        $("#" + <% = xAg_IdGyotaiSelect %>).change(function(){
            if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                var xTempVal = $("#<% = xId_SelectBox %>").val();
                
                if ($("#<% = xId_SelectBox %>").prop("multiple") && $.isArray(xTempVal)) {
                    xTempVal = xTempVal.join();
                }
                <% = xAg_SetValue %> = xTempVal;
                <% = xAg_InitFlag %> = true;
            }
            cfLoadSelect_<% = xId_SelectBox %>();
        });
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                <% = xAg_InitFlag %> = true;
            });
        }
    } else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
        $("#" + <% = xAg_IdKigyoSelect %>).change(function(){
            if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                var xTempVal = $("#<% = xId_SelectBox %>").val();
                
                if ($("#<% = xId_SelectBox %>").prop("multiple") && $.isArray(xTempVal)) {
                    xTempVal = xTempVal.join();
                }
                <% = xAg_SetValue %> = xTempVal;
                <% = xAg_InitFlag %> = true;
            }
            cfLoadSelect_<% = xId_SelectBox %>();
        });
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                <% = xAg_InitFlag %> = true;
            });
        }
    } else {
        cfLoadSelect_<% = xId_SelectBox %>();
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                <% = xAg_InitFlag %> = true;
                cfLoadSelect_<% = xId_SelectBox %>();
            });
        }
    }
})
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.3.1   時間帯セレクト追加対応 by 吉村
'************************************************************************
%>
function cfLoadSelect_<% = xId_SelectBox %>() {
    <%' セレクトボックスではない場合は処理を抜ける %>
    if (!cfIsSelectBox("<% = xId_SelectBox %>")) {
        <% If vblnDebugMode Then %>
        alert("デバッグモード警告：'<% = xId_SelectBox %>'がセレクトボックスでありません");
        <% End If %>
        return;
    }
    
    <%' ロード中の場合処理を抜ける %>
    if (<% = xAg_LoadFlag %>) { return; }
    <% = xAg_LoadFlag %> = true;
    
    <%' セレクトボックス無効化 %>
    <% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").prop("disabled");
    $("#<% = xId_SelectBox %>").prop("disabled", true);
    
    <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） %>
    var xSelKigyoCd = "0";
    if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
        xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
    }
    
    <%' 選択業態CD取得（業態選択(シングルセレクト)が存在する場合） '%>
    var xSelGyotaiCd = "0";
    var xExistsGyotai = false;
    if (<% = xAg_IdGyotaiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdGyotaiSelect %>)) {
        xExistsGyotai = true;
        var xGyotaiSelValue = $("#" + <% = xAg_IdGyotaiSelect %>).val();
        var xGyotaiValueType =  "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>";
        if ($("#" + <% = xAg_IdGyotaiSelect %> + "_ValueType").size() != 0) {
            xGyotaiValueType = $("#" + <% = xAg_IdGyotaiSelect %> + "_ValueType").val();
        }
        if (xGyotaiSelValue != "0") {
            switch (xGyotaiValueType) {
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_CODE %>":
                xSelGyotaiCd = xGyotaiSelValue - 0;
                break;
            case "<% = G_CON_GYOTAI_SELECT_VALUE_TYPE_KIGYO_GYOTAI %>":
                xSelKigyoCd  = xGyotaiSelValue.substr(0, 8) - 0;
                xSelGyotaiCd = xGyotaiSelValue.substr(8, 4) - 0;
                break;
            }
        }
    }
    
    <%' Ajax処理実施 %>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_param/time_zone/TimeZoneSelect_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , lngMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , lngTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngSelKigyoCd             : xSelKigyoCd
            , lngSelGyotaiCd            : xSelGyotaiCd
            , blnExistsGyotai           : (xExistsGyotai ? 1 : 0)
            , lngFlgNoSelect            : <% = xAg_FlagNoSelect %>
            , lngNoSelectLabelType      : <% = xAg_NoSelectLabelType %>
            , lngValueType              : <% = xAg_ValueType %>
            , blnDebugMode              : <% = cfIIf(vblnDebugMode, 1, 0) %>
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            }
          , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
        );
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
    <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
    Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
    %>
}
//-->
</script>
<%
End Sub
%>
