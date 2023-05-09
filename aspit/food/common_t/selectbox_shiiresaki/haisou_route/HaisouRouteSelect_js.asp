<!-- HaisouRouteSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : HaisouRouteSelect_js.asp
'*  機能概要        : 配送ルートセレクト(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*                 : Rev 23.5.9  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************

Sub csIncludeHaisouRouteSelectHeader_Shiiresaki(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHaisouRouteSelectHeader_Shiiresaki()
'*  機能概要    : 配送ルートセレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 配送ルートセレクトボックスのID（例："idHaisouRouteSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : "全ての配送ルート"表示フラグ(0:表示しない 1:表示する 2:連動の親(営業所または、配送ルートグループ)が"全て"の場合"全ての配送ルート"のみ)
'*              : ・(ID名)_IdRouteGroupSelect: 連動させる連動元セレクトボックスのID(例："idHaisouRouteGroupSelector"・省略時連動無し・"TJR350"の場合無効)
'*              : ・(ID名)_IdEigyoshoSelect  : 連動させる連動元セレクトボックスのID(例："idEigyoshoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected  : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : ・(ID名)_DataType          : "TJR080"(デフォルト) or "TJR350"
'*              : セレクトボックスの中身について、以下の通り
'*              :   Value : 配送ルートCD
'*              :   Text  : 配送ルート名称
'*              : ※他と違いValueType指定は無くす
'*              : ※他と違いNoSelectLabelType指定は無くす
'************************************************************************
'■定数（Ajaxタイムアウト(msec)）
Const X_CON_AJAX_TIMEOUT = 0

'■変数（セレクトボックスID）
Dim xId_SelectBox
    xId_SelectBox = cfNullToDefault(vstrSelectBoxId, "")
    If xId_SelectBox = "" Then
        Exit Sub
    End If

'■変数（hiddenのID）
Dim xId_InitValue
Dim xId_FlagNoSelect
Dim xId_IdRouteGroupSelect
Dim xId_IdEigyoshoSelect
Dim xId_FlagKeepSelected
Dim xId_DataType
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_IdRouteGroupSelect  = xId_SelectBox & "_IdRouteGroupSelect"
    xId_IdEigyoshoSelect    = xId_SelectBox & "_IdEigyoshoSelect"
    xId_FlagKeepSelected    = xId_SelectBox & "_FlagKeepSelected"
    xId_DataType            = xId_SelectBox & "_DataType"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_IdRouteGroupSelect
Dim xAg_IdEigyoshoSelect
Dim xAg_FlagKeepSelected
Dim xAg_DataType
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_IdRouteGroupSelect  = "ag_" & xId_SelectBox & "_IdRouteGroupSelect"
    xAg_IdEigyoshoSelect    = "ag_" & xId_SelectBox & "_IdEigyoshoSelect"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_DataType            = "ag_" & xId_SelectBox & "_DataType"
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
var <% = xAg_IdRouteGroupSelect %> = "";
var <% = xAg_IdEigyoshoSelect   %> = "";
var <% = xAg_FlagKeepSelected   %> = "0";
var <% = xAg_DataType           %> = "TJR080";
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
        if ($("#<% = xId_IdRouteGroupSelect %>").size() != 0) {<% = xAg_IdRouteGroupSelect  %> = $("#<% = xId_IdRouteGroupSelect%>").val();}
        if ($("#<% = xId_IdEigyoshoSelect   %>").size() != 0) {<% = xAg_IdEigyoshoSelect    %> = $("#<% = xId_IdEigyoshoSelect  %>").val();}
        if ($("#<% = xId_FlagKeepSelected   %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected  %>").val();}
        if ($("#<% = xId_DataType           %>").size() != 0) {<% = xAg_DataType            %> = $("#<% = xId_DataType          %>").val();}
        if (<% = xAg_DataType %> == "TJR350") {
            <% = xAg_IdRouteGroupSelect %> = "";
        }
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
    }
    
    <%
    ' 配送ルートセレクトでのキーダウン時処理
    ' ・シングルセレクトで『↑』または『↓』キー押下時、キー押下後の配送ルートCDが今と異なる場合、変更イベントを発生させる
    %>
    if (cfIsSingleSelectBox("<% = xId_SelectBox %>")) {
        $("#<% = xId_SelectBox %>").keydown(function(e) {
            var xValue = $("#<% = xId_SelectBox %>").val();
            var xSelIndex = $("#<% = xId_SelectBox %>")[0].selectedIndex - 0;
            switch (e.keyCode) {
            case 38: <% '『↑』押下時 %>
                if (xSelIndex != 0) {
                    xValue = $("#<% = xId_SelectBox %> option")[xSelIndex - 1].value;
                }
                break;
            case 40: <% '『↓』押下時 %>
                if ((xSelIndex + 1) < $("#<% = xId_SelectBox %> option").size()) {
                    xValue = $("#<% = xId_SelectBox %> option")[xSelIndex + 1].value;
                }
                break;
            }
            if (xValue != $("#<% = xId_SelectBox %>").val()) {
                $("#<% = xId_SelectBox %>").val(xValue);
                $("#<% = xId_SelectBox %>").trigger("change");
            }
            <% '以降の処理はキャンセル %>
            return false;
        });
    }
    if (<% = xAg_IdRouteGroupSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdRouteGroupSelect %>)) {
        //配送ルートグループ連動あり
        $("#" + <% = xAg_IdRouteGroupSelect %>).change(function(){
            if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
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
    } else if (<% = xAg_IdEigyoshoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>)) {
        //営業所連動あり
        $("#" + <% = xAg_IdEigyoshoSelect %>).change(function(){
            if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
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
        //連動無し
        <%
        ' 所属フォームリセット時処理
        ' ・内容初期化処理呼出
        %>
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_InitFlag %> = true;
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                cfLoadSelect_<% = xId_SelectBox %>();
            });
        }
        <% '初回の内容初期化処理呼出 %>
        cfLoadSelect_<% = xId_SelectBox %>();
    }
})
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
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
    
    <%' 選択営業所CD取得 %>
    var xEigyoshoCode = agSelect_Common_LogonEigyoshoCd;
    if (cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>)) {
        xEigyoshoCode = $("#" + <% = xAg_IdEigyoshoSelect %>).val();
    }
    
    <%' 選択配送ルートグループCD取得 %>
    var xHaisouRouteGroupCode = 0;
    if (cfIsSingleSelectBox(<% = xAg_IdRouteGroupSelect %>)) {
        xHaisouRouteGroupCode = $("#" + <% = xAg_IdRouteGroupSelect %>).val();
    }
    
    <%' Ajax処理実施 %>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_shiiresaki/haisou_route/HaisouRouteSelect_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , intMstReferType           : agSelect_Common_MstReferType
            , intFlagMaintenanceOnly    : agSelect_Common_FlagMaintenanceOnly
            , lngLogonShiiresakiCd      : agSelect_Common_LogonShiiresakiCd
            , intEigyoshoCd             : xEigyoshoCode
            , intHaisouRouteGroupCode   : xHaisouRouteGroupCode
            , strDataType               : <% = xAg_DataType %>
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , intFlgNoSelect            : <% = xAg_FlagNoSelect %>
            , blnDebugMode              : "<% = vblnDebugMode %>"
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
