<!-- BushoSelect_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  モジュール名    : BushoSelect_js.asp
'*  機能概要        : 部署セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/bushoより) by 藤本
'*                  : Rev 15.11.17  エラー検知対応 by 力久
'************************************************************************

Sub asIncludeBushoSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub asIncludeBushoSelectHeader_Param()
'*  機能概要    : 部署セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 部署セレクトボックスのID（例："intBusho"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue        : 初期選択値
'*              : ・(ID名)_FlagNoSelect     : 選択無し表示フラグ(0:表示しない、1:表示する)
'*              : ・(ID名)_ValueType        : 値の持ち方（0:部署CD、1:企業CD8桁+部署CD4桁、その他:エラー）
'*              : ・(ID名)_FlagKeepSelected : 連動時値保持フラグ(0:保持しない、1:保持する)
'*              : ・(ID名)_IdKigyoSelect    : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect    : 連動させる店舗セレクトボックスのID(例："lngTenpo"・省略時連動無し)
'*              : ・(ID名)_FlagManageBusho  : M_勤怠基本.部署管理単位
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_BUSHO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 部署CD
'*              :   Text  : 部署名称
'*              : ・vintValueType＝1(G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO)
'*              :   Value : 企業CD8桁+部署CD4桁
'*              :   Text  : 部署名称
'*              : *注意！！* 店舗検索ウインドウのIDを"idTenpoSearchArea"固定としているため、独自で店舗セレクトを作成している場合は気をつけること
'*  更新履歴    : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/bushoより) by 藤本
'*              : Rev 15.11.17  エラー検知対応 by 力久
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
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_FlagKeepSelected
Dim xId_FlagManageBusho
Dim xId_SearchInitValue
Dim xId_SearchInitFlg
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_ValueType           = xId_SelectBox & "_ValueType"
    xId_IdKigyoSelect       = xId_SelectBox & "_IdKigyoSelect"
    xId_IdTenpoSelect       = xId_SelectBox & "_IdTenpoSelect"
    xId_FlagKeepSelected    = xId_SelectBox & "_FlagKeepSelected"
    xId_FlagManageBusho     = xId_SelectBox & "_FlagManageBusho"
    xId_SearchInitValue     = xId_SelectBox & "_SearchInitValue"
    xId_SearchInitFlg       = xId_SelectBox & "_SearchInitFlg"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_FlagKeepSelected
Dim xAg_FlagManageBusho
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
Dim xAg_SearchInitValue     '検索条件保持変数
Dim xAg_SearchInitFlg       '検索条件保持ﾌﾗｸﾞ
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdTenpoSelect       = "ag_" & xId_SelectBox & "_IdTenpoSelect"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_FlagManageBusho     = "ag_" & xId_SelectBox & "_FlagManageBusho"
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_IsValueUnique       = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    xAg_SearchInitValue     = "ag_" & xId_SelectBox & "_SearchInitValue"
    xAg_SearchInitFlg       = "ag_" & xId_SelectBox & "_SearchInitFlg"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue          %> = "0";
var <% = xAg_FlagNoSelect       %> = "1";
var <% = xAg_ValueType          %> = "<% = G_CON_BUSHO_SELECT_VALUE_TYPE_CODE %>";
var <% = xAg_IdKigyoSelect      %> = "";
var <% = xAg_IdTenpoSelect      %> = "";
var <% = xAg_FlagKeepSelected   %> = "0";
var <% = xAg_FlagManageBusho    %> = "0";
var <% = xAg_SetValue           %> = "0";
var <% = xAg_IsValueUnique      %> = false;
var <% = xAg_InitFlag           %> = true;
var <% = xAg_DisabledFlag       %> = false;
var <% = xAg_LoadFlag           %> = false;
var <% = xAg_SearchInitValue    %> = "0";
var <% = xAg_SearchInitFlg      %> = "0";

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        if ($("#<% = xId_InitValue          %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue         %>").val();}
        if ($("#<% = xId_FlagNoSelect       %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect      %>").val();}
        if ($("#<% = xId_ValueType          %>").size() != 0) {<% = xAg_ValueType           %> = $("#<% = xId_ValueType         %>").val();}
        if ($("#<% = xId_IdKigyoSelect      %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect     %>").val();}
        if ($("#<% = xId_IdTenpoSelect      %>").size() != 0) {<% = xAg_IdTenpoSelect       %> = $("#<% = xId_IdTenpoSelect     %>").val();}
        if ($("#<% = xId_FlagKeepSelected   %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected  %>").val();}
        if ($("#<% = xId_FlagManageBusho    %>").size() != 0) {<% = xAg_FlagManageBusho     %> = $("#<% = xId_FlagManageBusho   %>").val();}
        if ($("#<% = xId_SearchInitValue    %>").size() != 0) {<% = xAg_SearchInitValue     %> = $("#<% = xId_SearchInitValue   %>").val();}
        if ($("#<% = xId_SearchInitFlg      %>").size() != 0) {<% = xAg_SearchInitFlg       %> = $("#<% = xId_SearchInitFlg     %>").val();}
        switch (<% = xAg_ValueType %>) {
        case "<% = G_CON_BUSHO_SELECT_VALUE_TYPE_CODE %>":
            <% = xAg_IsValueUnique %> = false;
            break;
        case "<% = G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO %>":
            <% = xAg_IsValueUnique %> = false;
            break;
        default:
            <% If vblnDebugMode Then %>
            alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
            <% End If %>
            return;
        }
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
    }

    if( $("#<% = xId_SelectBox %>_SearchInitFlg").val() == "1" ){
        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>_SearchInitValue").val();
        $("#<% = xId_SelectBox %>_SearchInitFlg").val() == "0"
    }
    
    <%
    ' 親セレクトボックスとの連動を設定
    ' ・店舗選択(シングルセレクト)が存在する場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
    ' ・店舗選択(マルチセレクト)が存在する場合 　⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
    ' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
    ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
    %>
    afLoadSelect_<% = xId_SelectBox %>();
    if (<% = xAg_IdTenpoSelect %> != "") {
        if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
            $("#" + <% = xAg_IdTenpoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                if ($("#<% = xId_SelectBox %>").prop("multiple")) {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
                    } else {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                    }
                    <% = xAg_InitFlag %> = true;
                }
                afLoadSelect_<% = xId_SelectBox %>();
            });
        }
        if (<% = xAg_IdTenpoSelect %> != "" && cfIsMultchSelectBox(<% = xAg_IdTenpoSelect %>)) {
            $("#" + <% = xAg_IdTenpoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    if ($("#<% = xId_SelectBox %>").prop("multiple")) {
                    <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
                } else {
                    <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                }
                <% = xAg_InitFlag %> = true;
            }
            $("#imgAllDisp").hide();
            $("#imgNarrow").hide();
            $("#idBushoSelector_ShiborikomiKbn").val(0);
            <% = xAg_InitFlag %> = true;
                afLoadSelect_<% = xId_SelectBox %>();
            });
        }
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                <% = xAg_InitFlag %> = true;
                afLoadSelect_<% = xId_SelectBox %>();
            });
        }
    } else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
        $("#" + <% = xAg_IdKigyoSelect %>).change(function(){
            if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                <% = xAg_InitFlag %> = true;
            }
            afLoadSelect_<% = xId_SelectBox %>();
        });
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                <% = xAg_InitFlag %> = true;
                afLoadSelect_<% = xId_SelectBox %>();
            });
        }
    } else {
        afLoadSelect_<% = xId_SelectBox %>();
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                <% = xAg_InitFlag %> = true;
                afLoadSelect_<% = xId_SelectBox %>();
            });
        }
    }

    <%' 部署絞込みボタン押下時処理 %>
    $(".BushoNarrowArea").click(function(){
        if ($("#imgNarrow").is(":visible") == true) {
            $("#<% = xId_SelectBox %>_ShiborikomiKbn").val(1);
            afLoadSelect_<% = xId_SelectBox %>('on');
        } else {
            $("#<% = xId_SelectBox %>_ShiborikomiKbn").val(0);
            afLoadSelect_<% = xId_SelectBox %>();
        }
    })

    <%'レイヤ閉じる際に、セレクトチェンジイベントを発生させる'%>
 	<%' cfClosePopupに割り込み %>
    var funcOriginal = cfClosePopup;
    cfClosePopup = function() {
        if ($("#idTenpoSearchArea").is(":visible")) {
            $("#<% = xId_SelectBox %>_ShiborikomiKbn").val(0);
            afLoadSelect_<% = xId_SelectBox %>();
        }
        funcOriginal();

    }
})
<%
'************************************************************************
'*  JS関数名    : afLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : vReset:店舗がマルチセレクトの際、選択された内容で表示するかのフラグ(undefined/それ以外)
'*  備考        : 
'*  更新履歴    : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 新規作成(common_t/bushoより) by 藤本
'************************************************************************
%>
function afLoadSelect_<% = xId_SelectBox %>(vReset) {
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
    
    <%' 選択店舗CD取得（店舗選択(シングルセレクト)が存在する場合） %>
    var xSelTenpoCd = "0";
    if (<% = xAg_IdTenpoSelect %> != "" ) {
        xSelTenpoCd = $("#" + <% = xAg_IdTenpoSelect %>).val();
    }
    
    <%' （絞込み）ボタン押下時のみ %>
    //if (vReset != undefined) {
        <%' 選択店舗CD取得（店舗選択(マルチセレクト)が存在する場合） %>
        if (<% = xAg_IdTenpoSelect %> != "" && cfIsMultchSelectBox(<% = xAg_IdTenpoSelect %>)) {
            xSelTenpoCd = $("#" + <% = xAg_IdTenpoSelect %>).val().join();
        }
    //}
    var xDataMap = {
          strSelectId               : "<% = xId_SelectBox %>"
        , intMode                   : agSelect_Common_Mode
        , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
        , strLogonUserId            : agSelect_Common_LogonUserId
        , intTenpoKubun             : agSelect_Common_TenpoKubun
        , strKitenDay               : agSelect_Common_KitenDay
        , lngSelKigyoCd             : xSelKigyoCd
        , lngSelTenpoCd             : xSelTenpoCd
        , intShiborikomiKbn         : $("#<% = xId_SelectBox %>_ShiborikomiKbn").val()
        , intFlgNoSelect            : <% = xAg_FlagNoSelect %>
        , intValueType              : <% = xAg_ValueType %>
        , blnDebugMode              : "<% = vblnDebugMode %>"
        , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
    }

    <%' Ajax処理実施 %>
    csAspitLoad({
        selector   : "#<% = xId_SelectBox %>"
        ,name       : "afLoadSelect_<% = xId_SelectBox %>"
        ,url        : "../tmf610/busho/BushoSelect_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        }
        ,complete   : function(responseText, status, jqXHR) { // 共通後処理
            <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
            Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
            %>
                $(".BushoNarrowArea").hide();
            if ($("#idBushoSelector_FlagManageBusho").val() == 1) {
                $("#imgNarrow").show();
                $("#imgAllDisp").hide();
                if ($("#idBushoSelector_ShiborikomiKbn").val() == 1) {
                    $("#imgNarrow").hide();
                    $("#imgAllDisp").show();
                } else {
                    $("#imgAllDisp").hide();
                    $("#imgNarrow").show();
                }
            } else {
                $("#imgNarrow").hide();
                $("#imgAllDisp").hide();
            }
            $(".BushoNarrowArea").show();
        }
    });
}
//-->
</script>
<%
End Sub
%>
