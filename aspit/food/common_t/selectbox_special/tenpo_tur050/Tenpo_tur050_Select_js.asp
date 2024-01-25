<!-- Tenpo_tur050_Select_js.asp -->
<%
'************************************************************************
'*  モジュール名    : Tenpo_tur050_Select_js.asp
'*  機能概要        : 店舗セレクト(仕入先ログイン用)共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 16.8.31  No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*                  : Rev 16.12.7  絞込みボタンをなくすなど、全面修正 by 吉村
'*                  : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************

Sub csIncludeTenpo_tur050_SelectHeader_Shiiresaki(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeTenpo_tur050_SelectHeader_Shiiresaki()
'*  機能概要    : 店舗セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 店舗セレクトボックスのID（例："lngTenpo"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_IdKigyoSelect     : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdEigyoshoSelect  : 連動させる営業所セレクトボックスのID(例："lngEigyosho"・省略時連動無し)
'*              : ・(ID名)_IsChoai           : 帳合先フラグ(帳合先モジュールの場合1)
'*              : 廃止されたパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 当面指定無効・初期値は「0：全ての店舗」固定とする。
'*              : ・(ID名)_FlagNoSelect      : 指定無効・選択無しの表示については後述
'*              : ・(ID名)_NoSelectLabelType : 指定無効・選択無しの表示については後述
'*              : ・(ID名)_FlagTenpoTanka    : 当面指定無効
'*              : ・(ID名)_FlagHacchuBunrui  : 当面指定無効
'*              : ・(ID名)_FlagKeepSelected  : 当面指定無効
'*              : ・(ID名)_ThisTenpoKubun    : 当面指定無効
'*              : 選択無しの表示について、以下の通り
'*              : ・ラベル「全ての店舗」（G_CON_NOSELECT_LABEL_TYPE_EVERY_TENPO）を表示する。
'*              : ・企業セレクトボックスで「0：全ての企業」が選択されている場合、「全ての店舗」だけを表示する。
'*              : ・企業セレクトボックスで「0：全ての企業」以外が１つ選択されている場合、「全ての店舗」と条件を満たす店舗を表示する。
'*              : ・企業セレクトボックスで複数選択されている場合、「全ての店舗」だけを表示する。
'*              : セレクトボックスの中身について、以下の通り(G_CON_S_TENPO_SELECT_VALUE_TYPE_KIGYO_TENPO)
'*              :   Value : 企業CD8桁+店舗CD4桁
'*              :   Text  : 店舗名称
'*              : 待ち合わせ用の仕掛けについて、以下の通り。
'*              : ・csPreLoadSelect_(vstrSelectBoxId)()        : セレクトボックスの内容初期化処理開始時に呼び出される関数。上書き用。
'*              : ・csPostLoadSelect_(vstrSelectBoxId)(status) : セレクトボックスの内容初期化処理終了時に呼び出される関数。上書き用。
'*              : 上記２つの関数は画面側JSで上書きしない限り、何もしない。
'*              : 
'*  更新履歴    : Rev 16.8.31  No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*              : Rev 16.12.7  絞込みボタンをなくすなど、全面修正 by 吉村
'*              : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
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
Dim xId_IdKigyoSelect
Dim xId_IdEigyoshoSelect
Dim xId_IsChoai
    xId_IdKigyoSelect       = xId_SelectBox & "_IdKigyoSelect"
    xId_IdEigyoshoSelect    = xId_SelectBox & "_IdEigyoshoSelect"
    xId_IsChoai             = xId_SelectBox & "_IsChoai"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_DisableAutoLinkage
Dim xAg_IdKigyoSelect
Dim xAg_IdEigyoshoSelect
Dim xAg_IsChoai
Dim xAg_SetValue            '設定値
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
    
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_DisableAutoLinkage  = "ag_" & xId_SelectBox & "_DisableAutoLinkage"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdEigyoshoSelect    = "ag_" & xId_SelectBox & "_IdEigyoshoSelect"
    xAg_IsChoai             = "ag_" & xId_SelectBox & "_IsChoai"
    
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue          %> = "0";
var <% = xAg_DisableAutoLinkage %> = "0";
var <% = xAg_IdKigyoSelect      %> = "";
var <% = xAg_IdEigyoshoSelect   %> = "";
var <% = xAg_IsChoai            %> = "0";

var <% = xAg_SetValue           %> = "0";
var <% = xAg_InitFlag           %> = true;
var <% = xAg_DisabledFlag       %> = false;
var <% = xAg_LoadFlag           %> = false;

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
});

<%
'************************************************************************
'*  JS関数名    : cfInitialze_Select_(ID名)
'*  機能概要    : 変数の初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31  No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*              : Rev 16.12.7  オプションを削減 by 吉村
'************************************************************************
%>
function cfInitialze_Select_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        if ($("#<% = xId_IdKigyoSelect      %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect     %>").val();}
        if ($("#<% = xId_IdEigyoshoSelect   %>").size() != 0) {<% = xAg_IdEigyoshoSelect    %> = $("#<% = xId_IdEigyoshoSelect  %>").val();}
        if ($("#<% = xId_IsChoai            %>").size() != 0) {<% = xAg_IsChoai             %> = $("#<% = xId_IsChoai           %>").val();}
    }
}
<%
'************************************************************************
'*  JS関数名    : cfBindAutoLinkage_(ID名)
'*  機能概要    : 自動連動設定処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31  No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*              : Rev 16.12.7  連動処理を見直し by 吉村
'************************************************************************
%>
function cfBindAutoLinkage_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        var xExistsEigyoshoSelect = (<% = xAg_IdEigyoshoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>));
        var xExistsKigyoSelect    = (<% = xAg_IdKigyoSelect %> != "" && cfIsSelectBox(<% = xAg_IdKigyoSelect %>));
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・営業所(シングルセレクト) or 企業(セレクト)が存在する場合 ⇒ 営業所選択または企業選択に連動してセレクトボックス初期化
        ' ・親セレクトが存在しない場合                               ⇒ 初期ロード時にセレクトボックス初期化
        %>
        
        if (xExistsEigyoshoSelect || xExistsKigyoSelect) {
            if (xExistsEigyoshoSelect) {
                $("#" + <% = xAg_IdEigyoshoSelect %>).change(function(){
                    cfLoadSelect_<% = xId_SelectBox %>();
                });
            }
            if (xExistsKigyoSelect) {
                $("#" + <% = xAg_IdKigyoSelect %>).change(function(){
                    cfLoadSelect_<% = xId_SelectBox %>();
                });
            }
        } else {
            cfLoadSelect_<% = xId_SelectBox %>();
        }
        
        <%
        ' リセット時の連動を設定
        ' ・営業所(シングルセレクト) or 企業(セレクト)が存在する場合 ⇒ リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合                               ⇒ リセット時に初期表示フラグを立ててセレクトボックス初期化
        %>
        if (agSelect_Common_FormId != "") {
            if (xExistsEigyoshoSelect || xExistsKigyoSelect) {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    <% = xAg_InitFlag %> = true;
                    <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                });
            } else {
                $("#" + agSelect_Common_FormId).bind("reset", function() {
                    <% = xAg_InitFlag %> = true;
                    <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                    cfLoadSelect_<% = xId_SelectBox %>();
                });
            }
        }
    }
}
<%'
'************************************************************************
'*  JS関数名    : csPreLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理開始時に呼び出される関数。
'*  引数        : 無し
'*  備考        : 上書き用
'*  更新履歴    : Rev 16.12.7  新規作成 by 吉村
'************************************************************************
%>
function csPreLoadSelect_<% = xId_SelectBox %>() {
}
<%'
'************************************************************************
'*  JS関数名    : csPostLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理終了時に呼び出される関数。
'*  引数        : status : 正常時は"success"
'*  備考        : 上書き用
'*  更新履歴    : Rev 16.12.7  新規作成 by 吉村
'************************************************************************
%>
function csPostLoadSelect_<% = xId_SelectBox %>(status) {
}

<%'
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 No.16_036 売掛元帳機能追加 新規作成 by 佐藤
'*              : Rev 16.12.7  絞込みボタンをなくすなど、全面修正 by 吉村
'*              : Rev 23.1.23  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 廣瀬
'************************************************************************
%>
function cfLoadSelect_<% = xId_SelectBox %>() {
    <%' セレクトボックスではない場合は処理を抜ける '%>
    if (!cfIsSelectBox("<% = xId_SelectBox %>")) {
        <% If vblnDebugMode Then %>
        alert("デバッグモード警告：'<% = xId_SelectBox %>'がセレクトボックスでありません");
        <% End If %>
        return;
    }
    
    <%' ロード中の場合処理を抜ける '%>
    if (<% = xAg_LoadFlag %>) { return; }
    <% = xAg_LoadFlag %> = true;
    
    <%' 初期化処理開始時用関数呼び出し '%>
    csPreLoadSelect_<% = xId_SelectBox %>();
    
    <%' セレクトボックス無効化 '%>
    <% = xAg_DisabledFlag %> = $("#<% = xId_SelectBox %>").prop("disabled");
    $("#<% = xId_SelectBox %>").prop("disabled", true);
    
    
    var xWaitFunction = function() {
        <%' 選択営業所CD取得（営業所(シングルセレクト)が存在する場合） '%>
        var xEigyoshoCd = "0";
        if (<% = xAg_IdEigyoshoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdEigyoshoSelect %>)) {
            xEigyoshoCd = $("#" + <% = xAg_IdEigyoshoSelect %>).val();
        }
        <%' 選択企業CD取得（企業(セレクト)が存在する場合） '%>
        var xKigyoCd = "0";
        if (<% = xAg_IdKigyoSelect %> != "" && cfIsSelectBox(<% = xAg_IdKigyoSelect %>)) {
            xKigyoCd = $("#" + <% = xAg_IdKigyoSelect %>).val();
            if (xKigyoCd == null) {
                if ($("#" + <% = xAg_IdKigyoSelect %> + " option").length > 0) {
                    xKigyoCd = "0"
                }
            } else {
                if ($.isArray(xKigyoCd)) {
                    <%'企業CD複数に対応するならば「xKigyoCd.join(",");」だが、当面封印'%>
                    if (xKigyoCd.length == 1) {
                        xKigyoCd = xKigyoCd[0];
                    } else {
                        xKigyoCd = "0";
                    }
                }
            }
        }
        if (xEigyoshoCd && xKigyoCd) {
            cfLoadSelectMain_<% = xId_SelectBox %>(xEigyoshoCd, xKigyoCd);
        } else {
            setTimeout(xWaitFunction,100);
        }
    }
    xWaitFunction();
}
function cfLoadSelectMain_<% = xId_SelectBox %>(vEigyoshoCd, vKigyoCd) {
    <%' Ajax処理実施 '%>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_special/tenpo_tur050/Tenpo_tur050_Select_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , intMstReferType           : agSelect_Common_MstReferType
            , intFlagMaintenanceOnly    : agSelect_Common_FlagMaintenanceOnly
            , lngLogonShiiresakiCd      : agSelect_Common_LogonShiiresakiCd
            , intLogonEigyoshoCd        : agSelect_Common_LogonEigyoshoCd
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , lngEigyoshoCd             : vEigyoshoCd
            , strKigyoCd                : vKigyoCd
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            , blnInitFlag               : <% = xAg_InitFlag %>
            , strSetValue               : <% = xAg_SetValue %>
            , intIsChoai                : <% = xAg_IsChoai %>
            }
          , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
        );
}
function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
    if (status == "success") {
        <%' 通常は『初期ロードorリセット時の初期値取得』をやるところだが、このセレクト部品ではajax側で終了している '%>
        
        <%' セレクトボックス無効化解除 '%>
        if (!<% = xAg_DisabledFlag %>) {
            $("#<% = xId_SelectBox %>").prop("disabled", false);
        }
        
        <%' セレクトボックス変更イベントの起動 '%>
        $("#<% = xId_SelectBox %>").trigger("change");
        
        <%' 初期表示フラグを解除 '%>
        <% = xAg_InitFlag %> = false;
        <%' SetValueを初期化 '%>
        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
    } else {
        <%' ajaxエラー '%>
        <% If vblnDebugMode Then %>
        $("div.divMain").html(text);
        <% Else %>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        if (window.console) {
            window.console.log(text);
        }
        <% End If %>
    }
    
    <%' 初期化処理開始時用関数呼び出し '%>
    csPostLoadSelect_<% = xId_SelectBox %>(status);
    
    <% = xAg_LoadFlag %> = false;
}
//-->
</script>
<%
End Sub
%>
