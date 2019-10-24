<!-- HacchuBunrui_tg_Select_js.asp -->
<%
'************************************************************************
'*  モジュール名    : HacchuBunrui_tg_Select_js.asp
'*  機能概要        : 発注分類セレクト(tg用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 15.1.30  新規作成 by 吉村
'*                  : Rev 15.2.10  「FlagNoSelect」＝2に関するバグ修正 by 吉村
'*                  : Rev 15.3.13  「DisableAutoLinkage」オプションを追加 by 吉村
'*                  : Rev 15.3.18  「FlagKeepSelected」のマルチセレクト時バグを修正 by 吉村
'*                  : Rev 18.5.17  「NoSelectLabelType」オプションを追加(No.18_026 理論在庫確認機能開発の件(s-849)) by 藤本
'************************************************************************

Sub csIncludeHacchuBunrui_tg_SelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuBunrui_tg_SelectHeader_Param()
'*  機能概要    : 発注分類セレクトボックス(tg用)用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 発注分類セレクトボックスのID（例："lngHacchuBunrui_tg"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue            : 初期選択値
'*              : ・(ID名)_DisableAutoLinkage   : 自動連動無効化フラグ(0:自動連動を無効化しない(自動連動設定する)、1:自動連動を無効化する)
'*              : ・(ID名)_NoSelectLabelType    : 選択なし項目のラベル区分(0:"選択無し"、23:"全ての発注分類")
'*              : ・(ID名)_FlagNoSelect         : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の親(店舗)が選択無しの場合選択無しのみ)
'*              : ・(ID名)_EnableNotIncluded    : 1:"いずれの発注分類にも含まれない食材"(値=888888888)を追加する、0:追加しない
'*              : ・(ID名)_EnableIncludedAny    : 1:"いずれかの発注分類に含まれる食材"(値=999999999)を追加する、0:追加しない
'*              : ・(ID名)_IdKigyoSelect        : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect        : 連動させる店舗セレクトボックスのID(例："intTenpo"・省略時連動無し)
'*              : ・(ID名)_IdBumonSelect        : 連動させる部門セレクトボックスのID(例："intBumon"・省略時連動無し)
'*              : ・(ID名)_UseDateFrom          : 使用期間(From)
'*              : ・(ID名)_UseDateTo            : 使用期間(To)
'*              : ・(ID名)_FlagKeepSelected     : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・店舗発注分類の場合
'*              :   Value : 発注分類CD       ※Valueの範囲:    1～ 9999
'*              :   Text  : 発注分類名称
'*              : ・業態発注分類の場合
'*              :   Value : 発注分類CD+10000 ※Valueの範囲:10001～19999
'*              :   Text  : 発注分類名称
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
'*              : Rev 18.5.17   WHERE句の[使用区分]の条件判断対応(No.18_026  理論在庫確認機能開発の件(s-849)) by 藤本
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
Dim xId_DisableAutoLinkage
Dim xId_FlagNoSelect
Dim xId_NoSelectLabelType
Dim xId_EnableNotIncluded
Dim xId_EnableIncludedAny
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_IdBumonSelect
Dim xId_UseDateFrom
Dim xId_UseDateTo
Dim xId_FlagKeepSelected
Dim xId_ProcId
    xId_InitValue           = xId_SelectBox & "_InitValue"
    xId_DisableAutoLinkage  = xId_SelectBox & "_DisableAutoLinkage"
    xId_FlagNoSelect        = xId_SelectBox & "_FlagNoSelect"
    xId_NoSelectLabelType   = xId_SelectBox & "_NoSelectLabelType"
    xId_EnableNotIncluded   = xId_SelectBox & "_EnableNotIncluded"
    xId_EnableIncludedAny   = xId_SelectBox & "_EnableIncludedAny"
    xId_IdKigyoSelect       = xId_SelectBox & "_IdKigyoSelect"
    xId_IdTenpoSelect       = xId_SelectBox & "_IdTenpoSelect"
    xId_IdBumonSelect       = xId_SelectBox & "_IdBumonSelect"
    xId_UseDateFrom         = xId_SelectBox & "_UseDateFrom"
    xId_UseDateTo           = xId_SelectBox & "_UseDateTo"
    xId_FlagKeepSelected    = xId_SelectBox & "_FlagKeepSelected"
    xId_ProcId              = xId_SelectBox & "_ProcId"


'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_DisableAutoLinkage
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_EnableNotIncluded
Dim xAg_EnableIncludedAny
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_IdBumonSelect
Dim xAg_UseDateFrom
Dim xAg_UseDateTo
Dim xAg_FlagKeepSelected
Dim xAg_EnableBumonFilter
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
Dim xAg_ProcId
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_DisableAutoLinkage  = "ag_" & xId_SelectBox & "_DisableAutoLinkage"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_NoSelectLabelType   = "ag_" & xId_SelectBox & "_NoSelectLabelType"
    xAg_EnableNotIncluded   = "ag_" & xId_SelectBox & "_EnableNotIncluded"
    xAg_EnableIncludedAny   = "ag_" & xId_SelectBox & "_EnableIncludedAny"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdTenpoSelect       = "ag_" & xId_SelectBox & "_IdTenpoSelect"
    xAg_IdBumonSelect       = "ag_" & xId_SelectBox & "_IdBumonSelect"
    xAg_UseDateFrom         = "ag_" & xId_SelectBox & "_UseDateFrom"
    xAg_UseDateTo           = "ag_" & xId_SelectBox & "_UseDateTo"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_EnableBumonFilter   = "ag_" & xId_SelectBox & "_EnableBumonFilter"
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_IsValueUnique       = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    xAg_ProcId              = "ag_" & xId_SelectBox & "_ProcId"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue          %> = "0";
var <% = xAg_DisableAutoLinkage %> = "0";
var <% = xAg_FlagNoSelect       %> = "1";
var <% = xAg_NoSelectLabelType  %> = "<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>";
var <% = xAg_EnableNotIncluded  %> = "0";
var <% = xAg_EnableIncludedAny  %> = "0";
var <% = xAg_IdKigyoSelect      %> = "";
var <% = xAg_IdTenpoSelect      %> = "";
var <% = xAg_IdBumonSelect      %> = "";
var <% = xAg_UseDateFrom        %> = "";
var <% = xAg_UseDateTo          %> = "";
var <% = xAg_FlagKeepSelected   %> = "0";
var <% = xAg_EnableBumonFilter  %> = "0";
var <% = xAg_SetValue           %> = "0";
var <% = xAg_IsValueUnique      %> = false;
var <% = xAg_InitFlag           %> = true;
var <% = xAg_DisabledFlag       %> = false;
var <% = xAg_LoadFlag           %> = false;
var <% = xAg_ProcId             %> = "";

$(function(){
    <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        cfInitialze_Select_<% = xId_SelectBox %>();
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
        
        if (<% = xAg_DisableAutoLinkage %> !== "1") {
            cfBindAutoLinkage_<% = xId_SelectBox %>();
        }
    }
})
<%
'************************************************************************
'*  JS関数名    : cfInitialze_Select_(ID名)
'*  機能概要    : 変数の初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.13  新規作成 by 吉村
'************************************************************************
%>
function cfInitialze_Select_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        if ($("#<% = xId_InitValue          %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue         %>").val();}
        if ($("#<% = xId_FlagNoSelect       %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect      %>").val();}
        if ($("#<% = xId_NoSelectLabelType  %>").size() != 0) {<% = xAg_NoSelectLabelType   %> = $("#<% = xId_NoSelectLabelType %>").val();}
        if ($("#<% = xId_DisableAutoLinkage %>").size() != 0) {<% = xAg_DisableAutoLinkage  %> = $("#<% = xId_DisableAutoLinkage%>").val();}
        if ($("#<% = xId_EnableNotIncluded  %>").size() != 0) {<% = xAg_EnableNotIncluded   %> = $("#<% = xId_EnableNotIncluded %>").val();}
        if ($("#<% = xId_EnableIncludedAny  %>").size() != 0) {<% = xAg_EnableIncludedAny   %> = $("#<% = xId_EnableIncludedAny %>").val();}
        if ($("#<% = xId_IdKigyoSelect      %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect     %>").val();}
        if ($("#<% = xId_IdTenpoSelect      %>").size() != 0) {<% = xAg_IdTenpoSelect       %> = $("#<% = xId_IdTenpoSelect     %>").val();}
        if ($("#<% = xId_IdBumonSelect      %>").size() != 0) {<% = xAg_IdBumonSelect       %> = $("#<% = xId_IdBumonSelect     %>").val();}
        if ($("#<% = xId_FlagKeepSelected   %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected  %>").val();}
        if ($("#<% = xId_ProcId             %>").size() != 0) {<% = xAg_ProcId              %> = $("#<% = xId_ProcId            %>").val();}
        
        if (<% = xAg_FlagNoSelect %> == "2") {
            if (!(<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>))) {
                <% = xAg_FlagNoSelect %> = "1";
            }
        }
        <% = xAg_EnableBumonFilter   %> = "0";
        if (<% = xAg_IdBumonSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdBumonSelect %>)) {
            <% = xAg_EnableBumonFilter   %> = "1";
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfBindAutoLinkage_(ID名)
'*  機能概要    : 自動連動設定処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.13  新規作成 by 吉村
'************************************************************************
%>
function cfBindAutoLinkage_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・部門(シングルセレクト)が存在する場合     ⇒ 部門選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・店舗(シングルセレクト)が存在する場合     ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% = xAg_IdBumonSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdBumonSelect %>)) {
            $("#" + <% = xAg_IdBumonSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    if ($("#<% = xId_SelectBox %>").prop("multiple")) {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
                    } else {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                    }
                    <% = xAg_InitFlag %> = true;
                }
                cfLoadSelect_<% = xId_SelectBox %>();
            });
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    cfOnReset_<% = xId_SelectBox %>(false);
                });
            }
        } else if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
            $("#" + <% = xAg_IdTenpoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    if ($("#<% = xId_SelectBox %>").prop("multiple")) {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
                    } else {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                    }
                    <% = xAg_InitFlag %> = true;
                }
                cfLoadSelect_<% = xId_SelectBox %>();
            });
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    cfOnReset_<% = xId_SelectBox %>(false);
                });
            }
        } else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
            $("#" + <% = xAg_IdKigyoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    if ($("#<% = xId_SelectBox %>").prop("multiple")) {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val().join();
                    } else {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                    }
                    <% = xAg_InitFlag %> = true;
                }
                cfLoadSelect_<% = xId_SelectBox %>();
            });
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    cfOnReset_<% = xId_SelectBox %>(false);
                });
            }
        } else {
            cfLoadSelect_<% = xId_SelectBox %>();
            if (agSelect_Common_FormId != "") {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    cfOnReset_<% = xId_SelectBox %>(true);
                });
            }
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfOnReset_(ID名)
'*  機能概要    : リセット時処理
'*  引数        : vRequireLoad : 連動の親ならばtrue、連動の子ならばfalse
'*  備考        : 
'*  更新履歴    : Rev 15.3.13  新規作成 by 吉村
'************************************************************************
%>
function cfOnReset_<% = xId_SelectBox %>(vRequireLoad) {
    <% = xAg_SetValue %> = <% = xAg_InitValue %>;
    <% = xAg_InitFlag %> = true;
    if (vRequireLoad) {
        cfLoadSelect_<% = xId_SelectBox %>();
    }
}
<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.30  新規作成 by 吉村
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
    
    if (<% = xAg_DisableAutoLinkage %> == "1") {
        <%' 変数の再初期化 %>
        cfInitialze_Select_<% = xId_SelectBox %>();
    }
    
    <%' 選択企業CD取得（企業選択(シングルセレクト)が存在する場合） %>
    var xSelKigyoCd = "0";
    if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
        xSelKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
    }
    <%' 選択店舗の値取得（店舗選択(シングルセレクト)が存在する場合） %>
    var xSelTenpo = 0;
    if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
        xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
    }
    <%' 選択部門の値取得（部門選択(シングルセレクト)が存在する場合） %>
    var xSelBumon = "0";
    if (<% = xAg_EnableBumonFilter %> == "1") {
        xSelBumon = $("#" + <% = xAg_IdBumonSelect %>).val();
        if (cfIsSingleSelectBox(<% = xAg_IdBumonSelect %>)) {
            switch ($("#" + <% = xAg_IdBumonSelect %> + "_ValueType").val()) {
            case "<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>":
                break;
            case "<% = G_CON_BUMON_SELECT_VALUE_TYPE_NAME %>":
                xSelBumon = xSelBumon.substr(0, 4) - 0;
                break;
            }
        }
        if (xSelBumon == "") {
            xSelBumon = "0";
        }
        if (xSelBumon == "0") {
            <% = xAg_SetValue %> = <% = xAg_InitValue %>;
        }
    }
    <%' 使用期間(From・To)の値取得 %>
    if ($("#<% = xId_UseDateFrom    %>").size() != 0) {<% = xAg_UseDateFrom %> = $("#<% = xId_UseDateFrom   %>").val();}
    if ($("#<% = xId_UseDateTo      %>").size() != 0) {<% = xAg_UseDateTo   %> = $("#<% = xId_UseDateTo     %>").val();}
    
    var xConsoleLog = function (vObj) {
        if (window.console) {if (window.console.log) {window.console.log(vObj);}}
    };
    var xDataMap = {
         strSelectId            : "<% = xId_SelectBox %>"
        ,intMode                : agSelect_Common_Mode
        ,lngLogonKigyoCd        : agSelect_Common_LogonKigyoCd
        ,strLogonUserId         : agSelect_Common_LogonUserId
        ,intTenpoKubun          : agSelect_Common_TenpoKubun
        ,strKitenDay            : agSelect_Common_KitenDay
        ,lngSelKigyoCd          : xSelKigyoCd
        ,strSelTenpo            : xSelTenpo
        ,strSelBumon            : xSelBumon
        ,strUseDateFrom         : <% = xAg_UseDateFrom %>
        ,strUseDateTo           : <% = xAg_UseDateTo %>
        ,intFlgNoSelect         : <% = xAg_FlagNoSelect %>
        ,intNoSelectLabelType   : <% = xAg_NoSelectLabelType %>
        ,intEnableNotIncluded   : <% = xAg_EnableNotIncluded %>
        ,intEnableIncludedAny   : <% = xAg_EnableIncludedAny %>
        ,blnDebugMode           : "<% = vblnDebugMode %>"
        ,strProcId              : <% = xAg_ProcId %>
        ,intDefaultDBConnection : "<% = agintDefaultDBConnection %>"
    }
    <%' Ajax処理実施(通常とは異なり、ajaxメソッドを使う必要がある。) %>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST", cache: false});
    $.ajax({
        url: "../../common_t/selectbox_special/hacchu_bunrui_tg/HacchuBunrui_tg_Select_ajax.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            try {
                var xResult = $.parseJSON(text);
                $("#<% = xId_SelectBox %>").html(xResult.strInnerHtml);
                if (<% = xAg_EnableBumonFilter %> == "1") {
                    <% = xAg_SetValue %> = xResult.strInitValue;
                    <% = xAg_InitFlag %> = true;
                }
                cfLoadSelect_<% = xId_SelectBox %>_CallBack(xResult.strInnerHtml, textStatus);
            } catch (e) {
                <%If vblnDebugMode Then%>
                alert(MSG_ERR010);
                xConsoleLog(e);
                xConsoleLog(text);
                <%End If%>
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%If vblnDebugMode Then%>
            alert(MSG_ERR010);
            xConsoleLog(xhr);
            xConsoleLog(errorThrown);
            <%End If%>
        },
        complete: function(xhr, textStatus) {
        }
    });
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
