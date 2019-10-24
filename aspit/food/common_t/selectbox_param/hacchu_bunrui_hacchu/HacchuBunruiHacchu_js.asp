<!-- HacchuBunruiHacchu_js.asp -->
<%
'************************************************************************
'*  モジュール名: HacchuBunruiHacchu_js.asp
'*  機能概要    : 発注分類セレクト(発注関係)共通Javascript処理
'*  備考        : ★★★★★★★★★★★★★★★★★★★★★★★★
'*              : ★  この発注分類はselectbox_param/shiiresaki  ★
'*              : ★  とは連動出来ないので注意！！              ★
'*              : ★★★★★★★★★★★★★★★★★★★★★★★★
'*              : 
'*              : ☆☆☆ Rev 16.11.25現在このセレクト部品を使用している画面は以下の通り ☆☆☆
'*              : ・thf010 : 発注条件設定 …………………………………… 部門→発注分類
'*              : ・thf020 : 発注入力 ………………………………………… 部門＆仕入先→発注分類
'*              : ・thf020 : 発注入力(オーダーブック追加レイヤ) ……… 連動無し
'*              : ・thf110 : 週間発注入力 …………………………………… 部門＆仕入先→発注分類
'*              : ・thf110 : 週間発注入力(オーダーブック追加レイヤ) … 連動無し
'*              : ・thf170 : マルチ発注入力 ………………………………… 店舗→部門＆仕入先→発注分類（※発注分類規定値優先フラグ＝1:部門優先）
'*              : ・thf410 : 週間発注必要数量算出 ………………………… 店舗→部門＆仕入先→発注分類（※発注分類規定値優先フラグ＝1:部門優先）
'*              : ・thf430 : 発注入力(ソフメリ対応) ……………………… 店舗→仕入先→発注分類
'*              : 
'*              : ☆☆☆ Rev 16.11.25現在「(ID名)_OutputType」の設定状況について ☆☆☆
'*              : ・0：全て …………………………………… thf010、thf020、thf110、thf170、thf430
'*              : ・1：オーダーブック追加用 ……………… thf020＆thf110(オーダーブック追加レイヤ)
'*              : ・2：オーダーブック関連項目出力なし … thf410
'*              : 
'*              : ★★★  "selected"について  ★★★
'*              : このセレクトボックスのselectedの優先順位は以下の通りとなる。
'*              : １．「(ID名)_InitValue」（※未定義・空文字は無効、"0"でも有効）
'*              : ２．[M_発注分類選択]の規定値（※[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_仕入先]=1 かつ仕入先CD＞０の場合のみ有効）
'*              : ３．[M_部門発注分類選択]の規定値（※[M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門]=1 かつ部門CD＞０の場合のみ有効）
'*              : ４．セレクトボックス変更前の値（※「(ID名)_FlagKeepSelected」=1 の場合のみ有効）
'*              : ５．「(ID名)_InitValue_Second」（※未定義・空文字は無効、"0"でも有効）
'*              : ６．セレクトボックスの先頭項目
'*              : 
'*  更新履歴    : Rev 13.11.11 新規作成 by 安田
'*              : Rev 13.12.1  OB制御区分を出力するモードを追加 by 田坂
'*              : Rev 14.1.30  全体的に改修 by 田坂
'*              : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*              : Rev 14.10.20 発注分類セレクト要素なし対応 by 安田
'*              : Rev 15.2.16  オーダーブック関連項目出力なし対応・連動させる仕入先セレクトボックスの種類追加 by 安田
'*              : Rev 16.11.9  「(ID名)_DisableAutoLinkage」オプションの追加 by 吉村
'*              : Rev 16.11.25 [H_発注方法管理F]の参照を除去（必要な場合画面側で「(ID名)_InitValue」に指定） by 吉村
'*              : Rev 16.12.2  発注分類規定値優先フラグを廃止 by 吉村
'*              : Rev 16.12.14 「(ID名)_InitValue_Second」を追加 by 吉村
'************************************************************************

Sub csIncludeHacchuBunruiHacchuSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeHacchuBunruiHacchuSelectHeader_Param()
'*  機能概要    : 発注分類セレクトボックス(発注関係)用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 発注分類セレクトボックス(発注関係)のID（例："idHacchuBunruiSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue                : 初期選択値
'*              : ・(ID名)_InitValue_Second         : 第二初期選択値（※この値よりもマスタ既定値が優先される）
'*              : ・(ID名)_DisableAutoLinkage       : 自動連動無効化フラグ(0:自動連動を無効化しない(自動連動設定する)、1:自動連動を無効化する)
'*              : ・(ID名)_ValueType                : 値の持ち方（0:業態判断1桁+発注分類CD5桁、その他:エラー）
'*              : ・(ID名)_IdTenpoSelect            : 連動させる店舗セレクトボックスのID(例："idTenpoSelector"・省略時連動無し)
'*              : ・(ID名)_IdBumonSelect            : 連動させる部門セレクトボックスのID(例："idBumonSelector"・省略時連動無し)
'*              : ・(ID名)_IdShiiresakiSelect       : 連動させる仕入先セレクトボックスのID(例："idShiiresakiSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected         : 連動時値保持フラグ(0:保持しない 1:保持する ※ただし、マスタ既定値の方が優先)
'*              : ・(ID名)_TenpoCD                  : 店舗CD(店舗selectboxが無い画面の場合に使用する。)
'*              : ・(ID名)_BumonCD                  : 部門CD(部門selectboxが無い画面の場合に使用する。)
'*              : ・(ID名)_ShiiresakiCD             : 仕入先CD(仕入先selectboxが無い画面の場合に使用する。)
'*              : ・(ID名)_OutputType               : 出力区分 0：全て(選択無し、店舗発注分類、業態発注分類、オーダーブック未登録食材、オーダーブック登録済み食材)
'*              :                                   :          1：オーダーブック追加用
'*              :                                   :          2：オーダーブック関連項目出力なし(選択無し、店舗発注分類、業態発注分類)
'*              : ・(ID名)_IdShiiresakiSelectMode   : 連動させる仕入先セレクトボックスの種類(0:仕入先&配送部門セレクト、1:仕入先セレクト、省略時仕入先配送部門セレクト)
'*              : セレクトボックスの中身について、以下の通り
'*              :   Value : 店舗業態区分1桁(0:店舗発注分類、1:業態発注分類) + OB制御区分1桁(0:追加・削除可、1:削除のみ可、9：全て不可) + 発注分類CD5桁
'*              :   Text  : 発注分類名称（業態発注分類は先頭に'(業態)'付加）
'*  更新履歴    : Rev 13.11.11 新規作成 by 安田
'*              : Rev 14.6.10  発注分類規定値優先フラグ追加 by 安田
'*              : Rev 15.2.16  オーダーブック関連項目出力なし対応・連動させる仕入先セレクトボックスの種類追加 by 安田
'*              : Rev 16.11.9  「(ID名)_DisableAutoLinkage」オプションの追加 by 吉村
'*              : Rev 16.12.2  発注分類規定値優先フラグを廃止 by 吉村
'*              : Rev 16.12.14 「(ID名)_InitValue_Second」を追加 by 吉村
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
Dim xId_InitValue_Second
Dim xId_DisableAutoLinkage
Dim xId_ValueType
Dim xId_IdTenpoSelect
Dim xId_IdBumonSelect
Dim xId_IdShiiresakiSelect
Dim xId_FlagKeepSelected
Dim xId_TenpoCD
Dim xId_BumonCD
Dim xId_ShiiresakiCD
Dim xId_OutputType
Dim xId_IdShiiresakiSelectMode

    xId_InitValue               = xId_SelectBox & "_InitValue"
    xId_InitValue_Second        = xId_SelectBox & "_InitValue_Second"
    xId_DisableAutoLinkage      = xId_SelectBox & "_DisableAutoLinkage"
    xId_ValueType               = xId_SelectBox & "_ValueType"
    xId_IdTenpoSelect           = xId_SelectBox & "_IdTenpoSelect"
    xId_IdBumonSelect           = xId_SelectBox & "_IdBumonSelect"
    xId_IdShiiresakiSelect      = xId_SelectBox & "_IdShiiresakiSelect"
    xId_FlagKeepSelected        = xId_SelectBox & "_FlagKeepSelected"
    xId_TenpoCD                 = xId_SelectBox & "_TenpoCD"
    xId_BumonCD                 = xId_SelectBox & "_BumonCD"
    xId_ShiiresakiCD            = xId_SelectBox & "_ShiiresakiCD"
    xId_OutputType              = xId_SelectBox & "_OutputType"
    xId_IdShiiresakiSelectMode  = xId_SelectBox & "_IdShiiresakiSelectMode"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_InitValue_Second
Dim xAg_DisableAutoLinkage
Dim xAg_ValueType
Dim xAg_IdTenpoSelect
Dim xAg_IdBumonSelect
Dim xAg_IdShiiresakiSelect
Dim xAg_FlagKeepSelected
Dim xAg_TenpoCD
Dim xAg_BumonCD
Dim xAg_ShiiresakiCD
Dim xAg_OutputType
Dim xAg_IdShiiresakiSelectMode

Dim xAg_SetValue                '設定値
Dim xAg_IsValueUnique           'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag                '初期表示フラグ
Dim xAg_DisabledFlag            '不活性フラグ
Dim xAg_LoadFlag                'ロード中フラグ

    xAg_InitValue               = "ag_" & xId_SelectBox & "_InitValue"
    xAg_InitValue_Second        = "ag_" & xId_SelectBox & "_InitValue_Second"
    xAg_DisableAutoLinkage      = "ag_" & xId_SelectBox & "_DisableAutoLinkage"
    xAg_ValueType               = "ag_" & xId_SelectBox & "_ValueType"
    xAg_IdTenpoSelect           = "ag_" & xId_SelectBox & "_IdTenpoSelect"
    xAg_IdBumonSelect           = "ag_" & xId_SelectBox & "_IdBumonSelect"
    xAg_IdShiiresakiSelect      = "ag_" & xId_SelectBox & "_IdShiiresakiSelect"
    xAg_FlagKeepSelected        = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_TenpoCD                 = "ag_" & xId_SelectBox & "_TenpoCD"
    xAg_BumonCD                 = "ag_" & xId_SelectBox & "_BumonCD"
    xAg_ShiiresakiCD            = "ag_" & xId_SelectBox & "_ShiiresakiCD"
    xAg_OutputType              = "ag_" & xId_SelectBox & "_OutputType"
    xAg_IdShiiresakiSelectMode  = "ag_" & xId_SelectBox & "_IdShiiresakiSelectMode"

    xAg_SetValue                = "ag_" & xId_SelectBox & "_SetValue"
    xAg_IsValueUnique           = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_InitFlag                = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag            = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag                = "ag_" & xId_SelectBox & "_LoadFlag"
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
var <% = xAg_InitValue              %> = "";
var <% = xAg_InitValue_Second       %> = "";
var <% = xAg_DisableAutoLinkage     %> = "0";
var <% = xAg_ValueType              %> = "<% = G_CON_HACCHU_BUNRUI_HACCHU_SELECT_VALUE_TYPE_TENPOGYOTAIKUBUN_OBSEIGYOKUBUN_CODE %>";
var <% = xAg_IdTenpoSelect          %> = "";
var <% = xAg_IdBumonSelect          %> = "";
var <% = xAg_IdShiiresakiSelect     %> = "";
var <% = xAg_FlagKeepSelected       %> = "0";
var <% = xAg_TenpoCD                %> = "";
var <% = xAg_BumonCD                %> = "";
var <% = xAg_ShiiresakiCD           %> = "";
var <% = xAg_OutputType             %> = "0";
var <% = xAg_IdShiiresakiSelectMode %> = "0";

var <% = xAg_SetValue               %> = "0";
var <% = xAg_IsValueUnique          %> = false;
var <% = xAg_InitFlag               %> = true;
var <% = xAg_DisabledFlag           %> = false;
var <% = xAg_LoadFlag               %> = false;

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
'*  更新履歴    : Rev 16.11.9  新規作成 by 吉村
'************************************************************************
%>
function cfInitialze_Select_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        cfInitialze_Select_Common();
        if ($("#<% = xId_InitValue              %>").size() != 0) {<% = xAg_InitValue               %> = $("#<% = xId_InitValue             %>").val();}
        if ($("#<% = xId_InitValue_Second       %>").size() != 0) {<% = xAg_InitValue_Second        %> = $("#<% = xId_InitValue_Second      %>").val();}
        if ($("#<% = xId_DisableAutoLinkage     %>").size() != 0) {<% = xAg_DisableAutoLinkage      %> = $("#<% = xId_DisableAutoLinkage    %>").val();}
        if ($("#<% = xId_ValueType              %>").size() != 0) {<% = xAg_ValueType               %> = $("#<% = xId_ValueType             %>").val();}
        if ($("#<% = xId_IdTenpoSelect          %>").size() != 0) {<% = xAg_IdTenpoSelect           %> = $("#<% = xId_IdTenpoSelect         %>").val();}
        if ($("#<% = xId_IdBumonSelect          %>").size() != 0) {<% = xAg_IdBumonSelect           %> = $("#<% = xId_IdBumonSelect         %>").val();}
        if ($("#<% = xId_IdShiiresakiSelect     %>").size() != 0) {<% = xAg_IdShiiresakiSelect      %> = $("#<% = xId_IdShiiresakiSelect    %>").val();}
        if ($("#<% = xId_FlagKeepSelected       %>").size() != 0) {<% = xAg_FlagKeepSelected        %> = $("#<% = xId_FlagKeepSelected      %>").val();}
        if ($("#<% = xId_TenpoCD                %>").size() != 0) {<% = xAg_TenpoCD                 %> = $("#<% = xId_TenpoCD               %>").val();}
        if ($("#<% = xId_BumonCD                %>").size() != 0) {<% = xAg_BumonCD                 %> = $("#<% = xId_BumonCD               %>").val();}
        if ($("#<% = xId_ShiiresakiCD           %>").size() != 0) {<% = xAg_ShiiresakiCD            %> = $("#<% = xId_ShiiresakiCD          %>").val();}
        if ($("#<% = xId_OutputType             %>").size() != 0) {<% = xAg_OutputType              %> = $("#<% = xId_OutputType            %>").val();}
        if ($("#<% = xId_IdShiiresakiSelectMode %>").size() != 0) {<% = xAg_IdShiiresakiSelectMode  %> = $("#<% = xId_IdShiiresakiSelectMode%>").val();}
        
        switch (<% = xAg_ValueType %>) {
        case "<% = G_CON_HACCHU_BUNRUI_HACCHU_SELECT_VALUE_TYPE_TENPOGYOTAIKUBUN_OBSEIGYOKUBUN_CODE %>":
            <% = xAg_IsValueUnique %> = false;
            break;
        default:
            <% If vblnDebugMode Then %>
            alert("デバッグモード警告：<% = xId_ValueType %>が不正です＝[" + <% = xAg_ValueType %> + "]");
            <% End If %>
            return;
        }
    }
}
<%
'************************************************************************
'*  JS関数名    : cfBindAutoLinkage_(ID名)
'*  機能概要    : 自動連動設定処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.9  新規作成 by 吉村
'************************************************************************
%>
function cfBindAutoLinkage_<% = xId_SelectBox %>() {
    if ($("#<% = xId_SelectBox %>").size() != 0) {
        var xExistsTenpoSelect = (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>));
        var xExistsBumonSelect = (<% = xAg_IdBumonSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdBumonSelect %>));
        var xExistsShiiresakiSelect = (<% = xAg_IdShiiresakiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdShiiresakiSelect %>));
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・部門(シングルセレクト) or 仕入先(シングルセレクト)が存在する場合   ⇒ 部門選択または仕入先選択に連動してセレクトボックス初期化
        ' ・店舗(シングルセレクト)が存在する場合                               ⇒ 店舗選択に連動してセレクトボックス初期化
        ' ・親セレクトが存在しない場合                                         ⇒ 初期ロード時にセレクトボックス初期化
        ' ※店舗(シングルセレクト)が最上位、部門(シングルセレクト)と仕入先(シングルセレクト)には上下関係なし
        %>
        
        if (xExistsBumonSelect || xExistsShiiresakiSelect) {
            if (xExistsBumonSelect) {
                $("#" + <% = xAg_IdBumonSelect %>).change(function(){
                    if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                    }
                    cfLoadSelect_<% = xId_SelectBox %>();
                });
            }
            if (xExistsShiiresakiSelect) {
                $("#" + <% = xAg_IdShiiresakiSelect %>).change(function(){
                    if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                        <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                    }
                    cfLoadSelect_<% = xId_SelectBox %>();
                });
            }
        } else if (xExistsTenpoSelect) {
            $("#" + <% = xAg_IdTenpoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                }
                cfLoadSelect_<% = xId_SelectBox %>();
            });
        } else {
            cfLoadSelect_<% = xId_SelectBox %>();
        }
        
        <%
        ' リセット時の連動を設定
        ' ・店舗(シングルセレクト) or 
        '   部門(シングルセレクト) or 
        '   仕入先(シングルセレクト)が存在する場合  ⇒ リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合              ⇒ リセット時に初期表示フラグを立ててセレクトボックス初期化
        %>
        if (agSelect_Common_FormId != "") {
            if (xExistsTenpoSelect || xExistsBumonSelect || xExistsShiiresakiSelect) {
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

<%
'************************************************************************
'*  JS関数名    : cfLoadSelect_(ID名)
'*  機能概要    : セレクトボックスの内容初期化処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.11.11 新規作成 by 安田
'*              : Rev 14. 1.30 全体的に改修 by 田坂
'*              : Rev 14.10.20 発注分類セレクト要素なし対応 by 安田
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
    
    <%' 選択店舗CD取得（店舗選択(シングルセレクト)が存在する場合） %>
    var xSelTenpo = 0;
    if (<% = xAg_IdTenpoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdTenpoSelect %>)) {
        xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();
    }

    <%' 選択部門CD取得（部門選択(シングルセレクト)が存在する場合） %>
    if (<% = xAg_IdBumonSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdBumonSelect %>)) {
        <% = xAg_BumonCD %> = $("#" + <% = xAg_IdBumonSelect %>).val();
    }
    
    <%' 選択仕入先CD取得（仕入先選択(シングルセレクト)が存在する場合） %>
    var xSelShiiresakiKubun = "";
    var xSelShiiresakiCd    = "0";
    if (<% = xAg_IdShiiresakiSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdShiiresakiSelect %>) && $("#" + <% = xAg_IdShiiresakiSelect%>).val() != null) {
        <% = xAg_ShiiresakiCD %> = $("#" + <% = xAg_IdShiiresakiSelect %>).val();
        if(<% = xAg_IdShiiresakiSelectMode %> == "1"){
            xSelShiiresakiKubun = 1;
            xSelShiiresakiCd    = <% = xAg_ShiiresakiCD %>.substring(0);
        }else{
            xSelShiiresakiKubun = <% = xAg_ShiiresakiCD %>.substring(0,1);
            xSelShiiresakiCd    = <% = xAg_ShiiresakiCD %>.substring(1);
        }
    } else if (<%=xAg_ShiiresakiCD%> != "") {
        xSelShiiresakiKubun = <% = xAg_ShiiresakiCD %>.substring(0,1);
        xSelShiiresakiCd    = <% = xAg_ShiiresakiCD %>.substring(1);
    }
    
    <%' Ajax処理実施 %>
    $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
    $("#<% = xId_SelectBox %>").load
        (  "../../common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu_ajax.asp"
          , { strSelectId               : "<% = xId_SelectBox %>"
            , intMode                   : agSelect_Common_Mode
            , lngLogonKigyoCd           : agSelect_Common_LogonKigyoCd
            , strLogonUserId            : agSelect_Common_LogonUserId
            , intTenpoKubun             : agSelect_Common_TenpoKubun
            , strKitenDay               : agSelect_Common_KitenDay
            , strSelTenpo               : xSelTenpo
            , intTenpoCD                : <% = xAg_TenpoCD %>
            , intBumonCD                : <% = xAg_BumonCD %>
            , intShiiresakiKubun        : xSelShiiresakiKubun
            , intShiiresakiCD           : xSelShiiresakiCd
            , intValueType              : <% = xAg_ValueType %>
            , intOutputType             : <% = xAg_OutputType %>
            , blnDebugMode              : "<% = vblnDebugMode %>"
            , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
            , blnInitFlag               : <% = xAg_InitFlag %>
            , strSetValue               : <% = xAg_SetValue %>
            , strInitValue_Second       : <% = xAg_InitValue_Second %>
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
        <% = xAg_SetValue %> = "";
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
    <% = xAg_LoadFlag %> = false;
}
//-->
</script>
<%
End Sub
%>
