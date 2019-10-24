<!-- BushoSelect_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  モジュール名    : BushoSelect_js.asp
'*  機能概要        : 部署セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*  　　　　        : Rev 15.8.11  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*                  : Rev 15.12.28 No.15_053 勤怠強制更新 入力リセット時、絞り込み状態のまま表示される不具合を修正 by 末永
'*                  : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************

Sub csIncludeBushoSelectHeader_Param(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeBushoSelectHeader_Param()
'*  機能概要    : 部署セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 部署セレクトボックスのID（例："intBusho"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue                 : 初期選択値
'*              : ・(ID名)_FlagNoSelect              : 選択無し表示フラグ(0:表示しない、1:表示する)
'*              : ・(ID名)_ValueType                 : 値の持ち方（0:部署CD、1:企業CD8桁+部署CD4桁、その他:エラー）
'*              : ・(ID名)_FlagKeepSelected          : 連動時値保持フラグ(0:保持しない、1:保持する)
'*              : ・(ID名)_IdKigyoSelect             : 連動させる企業セレクトボックスのID(例："lngKigyo"・省略時連動無し)
'*              : ・(ID名)_IdTenpoSelect             : 連動させる店舗セレクトボックスのID(例："lngTenpo"・省略時連動無し)
'*              : ・(ID名)_FlagManageBusho           : 部署管理単位(0:企業単位、1:店舗単位・BushoSelect.ajaxにて取得した値を設定)
'*              : ・(ID名)_ShiborikomiKbn            : 絞込み区分(0:全表示、1:絞込み)のID・絞込み(1)または全表示(0)の値が設定される
'*              : ・(ID名)_IdBushoNarrowArea         : 絞込み/全表示ボタン表示エリアのID
'*              : ・(ID名)_ImgNarrow                 : 絞込みボタン(img)のID
'*              : ・(ID名)_ImgAllDisp                : 全表示ボタン(img)のID
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝0(G_CON_BUSHO_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 部署CD
'*              :   Text  : 部署名称
'*              : ・vintValueType＝1(G_CON_BUSHO_SELECT_VALUE_TYPE_KIGYO_BUSHO)
'*              :   Value : 企業CD8桁+部署CD4桁
'*              :   Text  : 部署名称
'*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*  　　　　    : Rev 15.8.11  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*              : Rev 15.12.28 No.15_053 勤怠強制更新 入力リセット時、絞り込み状態のまま表示される不具合を修正 by 末永
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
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
Dim xId_ValueType
Dim xId_IdKigyoSelect
Dim xId_IdTenpoSelect
Dim xId_FlagKeepSelected
Dim xId_FlagManageBusho
Dim xId_ShiborikomiKbn
Dim xId_BushoNarrowArea
Dim xId_ImgNarrow
Dim xId_ImgAllDisp
Dim xId_OnlyKigyoBusho
    xId_InitValue                  = xId_SelectBox & "_InitValue"
    xId_FlagNoSelect               = xId_SelectBox & "_FlagNoSelect"
    xId_ValueType                  = xId_SelectBox & "_ValueType"
    xId_IdKigyoSelect              = xId_SelectBox & "_IdKigyoSelect"
    xId_IdTenpoSelect              = xId_SelectBox & "_IdTenpoSelect"
    xId_FlagKeepSelected           = xId_SelectBox & "_FlagKeepSelected"
    xId_FlagManageBusho            = xId_SelectBox & "_FlagManageBusho"
    xId_ShiborikomiKbn             = xId_SelectBox & "_ShiborikomiKbn"
    xId_BushoNarrowArea            = xId_SelectBox & "_IdBushoNarrowArea"
    xId_ImgNarrow                  = xId_SelectBox & "_ImgNarrow"
    xId_ImgAllDisp                 = xId_SelectBox & "_ImgAllDisp"
    xId_OnlyKigyoBusho             = xId_SelectBox & "_OnlyKigyoBusho"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_ValueType
Dim xAg_IdKigyoSelect
Dim xAg_IdTenpoSelect
Dim xAg_FlagKeepSelected
Dim xAg_FlagManageBusho
Dim xAg_BushoNarrowArea
Dim xAg_ImgNarrow
Dim xAg_ImgAllDisp
Dim xAg_SetValue            '設定値
Dim xAg_IsValueUnique       'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag            '初期表示フラグ
Dim xAg_DisabledFlag        '不活性フラグ
Dim xAg_LoadFlag            'ロード中フラグ
Dim xAg_OnlyKigyoBusho
    xAg_InitValue           = "ag_" & xId_SelectBox & "_InitValue"
    xAg_FlagNoSelect        = "ag_" & xId_SelectBox & "_FlagNoSelect"
    xAg_ValueType           = "ag_" & xId_SelectBox & "_ValueType"
    xAg_IdKigyoSelect       = "ag_" & xId_SelectBox & "_IdKigyoSelect"
    xAg_IdTenpoSelect       = "ag_" & xId_SelectBox & "_IdTenpoSelect"
    xAg_FlagKeepSelected    = "ag_" & xId_SelectBox & "_FlagKeepSelected"
    xAg_FlagManageBusho     = "ag_" & xId_SelectBox & "_FlagManageBusho"
    xAg_BushoNarrowArea     = "ag_" & xId_SelectBox & "_BushoNarrowArea"
    xAg_ImgNarrow           = "ag_" & xId_SelectBox & "_ImgNarrow"
    xAg_ImgAllDisp          = "ag_" & xId_SelectBox & "_ImgAllDisp"
    xAg_SetValue            = "ag_" & xId_SelectBox & "_SetValue"
    xAg_IsValueUnique       = "ag_" & xId_SelectBox & "_IsValueUnique"
    xAg_InitFlag            = "ag_" & xId_SelectBox & "_InitFlag"
    xAg_DisabledFlag        = "ag_" & xId_SelectBox & "_DisabledFlag"
    xAg_LoadFlag            = "ag_" & xId_SelectBox & "_LoadFlag"
    xAg_OnlyKigyoBusho      = "ag_" & xId_SelectBox & "_OnlyKigyoBusho"
   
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
    var <% = xAg_BushoNarrowArea    %> = "";
    var <% = xAg_ImgNarrow          %> = "imgNarrow";
    var <% = xAg_ImgAllDisp         %> = "imgAllDisp";
    var <% = xAg_SetValue           %> = "0";
    var <% = xAg_IsValueUnique      %> = false;
    var <% = xAg_InitFlag           %> = true;
    var <% = xAg_DisabledFlag       %> = false;
    var <% = xAg_LoadFlag           %> = false;
    var <% = xAg_OnlyKigyoBusho     %> = "";
   
    $(function(){
        <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
        if ($("#<% = xId_SelectBox %>").size() != 0) {
            cfInitialze_Select_Common();
            if ($("#<% = xId_InitValue               %>").size() != 0) {<% = xAg_InitValue           %> = $("#<% = xId_InitValue               %>").val();}
            if ($("#<% = xId_FlagNoSelect            %>").size() != 0) {<% = xAg_FlagNoSelect        %> = $("#<% = xId_FlagNoSelect            %>").val();}
            if ($("#<% = xId_ValueType               %>").size() != 0) {<% = xAg_ValueType           %> = $("#<% = xId_ValueType               %>").val();}
            if ($("#<% = xId_IdKigyoSelect           %>").size() != 0) {<% = xAg_IdKigyoSelect       %> = $("#<% = xId_IdKigyoSelect           %>").val();}
            if ($("#<% = xId_IdTenpoSelect           %>").size() != 0) {<% = xAg_IdTenpoSelect       %> = $("#<% = xId_IdTenpoSelect           %>").val();}
            if ($("#<% = xId_FlagKeepSelected        %>").size() != 0) {<% = xAg_FlagKeepSelected    %> = $("#<% = xId_FlagKeepSelected        %>").val();}
            if ($("#<% = xId_BushoNarrowArea         %>").size() != 0) {<% = xAg_BushoNarrowArea     %> = $("#<% = xId_BushoNarrowArea         %>").val();}
            if ($("#<% = xId_ImgNarrow               %>").size() != 0) {<% = xAg_ImgNarrow           %> = $("#<% = xId_ImgNarrow               %>").val();}
            if ($("#<% = xId_ImgAllDisp              %>").size() != 0) {<% = xAg_ImgAllDisp          %> = $("#<% = xId_ImgAllDisp              %>").val();}
            if ($("#<% = xId_OnlyKigyoBusho          %>").size() != 0) {<% = xAg_OnlyKigyoBusho      %> = $("#<% = xId_OnlyKigyoBusho          %>").val();}
 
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
    
        <%
        ' 親セレクトボックスとの連動を設定
        ' ・店舗選択(シングルセレクト/マルチセレクト)が存在する場合 ⇒ 店舗選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>

        if (<% = xAg_IdTenpoSelect %> != "") {

            if ('<%=Trim(Session("wk_ComType"))%>' == "<%=CON_TENPO%>") {
                $("#" + <% = xAg_ImgNarrow %>).hide();
                $("#" + <% = xAg_ImgAllDisp %>).hide();
                cfLoadSelect_<% = xId_SelectBox %>();
                return;
            }

            if (cfIsMultchSelectBox(<% = xAg_IdTenpoSelect %>)) {
                if (<% = xAg_OnlyKigyoBusho %> == "False") {
                    $("#" + <% = xAg_ImgNarrow %>).show();
                    $("#" + <% = xAg_ImgAllDisp %>).show();
                }else{
                    $("#" + <% = xAg_ImgNarrow %>).hide();
                    $("#" + <% = xAg_ImgAllDisp %>).hide();
                    $("#<% = xId_ShiborikomiKbn %>").val(0);
                }
                if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
                    $("#" + <% = xAg_IdKigyoSelect %>).change(function(){
                        if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                            <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                        <% = xAg_InitFlag %> = true;
                    }
                        $("#" + <% = xAg_IdTenpoSelect %>).val(0);
                    //勤怠一覧表のみHiddenから値を取得
                    if ('<%=Left(Trim(Session("PROCID")),5)%>' == "TBR02") {
                        if ($("#" + <% = xAg_IdTenpoSelect %>).val()==null) {
                            cfLoadSelect_<% = xId_SelectBox %>($("#idSelect_Tenpo_InitValue").val());
                        }else{
                            cfLoadSelect_<% = xId_SelectBox %>();
                        }
                    }else{
                        cfLoadSelect_<% = xId_SelectBox %>();
                    }
                   
                });
                if (agSelect_Common_FormId != "") {
                    $("#" + agSelect_Common_FormId).bind("reset", function() {
                        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                        <% = xAg_InitFlag %> = true;
                        $("#<% = xId_ShiborikomiKbn %>").val(0);
                    });
                }
            }else{
                //勤怠一覧表のみHiddenから値を取得
                if ('<%=Left(Trim(Session("PROCID")),5)%>' == "TBR02") {
                    if ($("#" + <% = xAg_IdTenpoSelect %>).val()==null) {
                        cfLoadSelect_<% = xId_SelectBox %>($("#idSelect_Tenpo_InitValue").val());
                    }else{
                        cfLoadSelect_<% = xId_SelectBox %>();
                    }
                }else{
                    cfLoadSelect_<% = xId_SelectBox %>();
                }
                if (agSelect_Common_FormId != "") {
                    $("#" + agSelect_Common_FormId).bind("reset", function() {
                        <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                        <% = xAg_InitFlag %> = true;
                        $("#" + <% = xAg_ImgAllDisp %>).click();
                    });
                }
            }
        }else{
            $("#" + <% = xAg_IdTenpoSelect %>).change(function(){
                if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                    <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
                <% = xAg_InitFlag %> = true;
            }

                    $("#<% = xId_ShiborikomiKbn %>").val(0);
        cfLoadSelect_<% = xId_SelectBox %>();
    });
    }
    if (agSelect_Common_FormId != "") {
        $("#" + agSelect_Common_FormId).bind("reset", function() {
            <% = xAg_SetValue %> = <% = xAg_InitValue %>;
            $("#<% = xId_ShiborikomiKbn %>").val(0);
            <% = xAg_InitFlag %> = true;
        });
    }
    } else if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
        $("#" + <% = xAg_IdKigyoSelect %>).change(function(){
            if (<% = xAg_FlagKeepSelected %> == "1" && !<% = xAg_InitFlag %>) {
                <% = xAg_SetValue %> = $("#<% = xId_SelectBox %>").val();
            <% = xAg_InitFlag %> = true;
        }
            cfLoadSelect_<% = xId_SelectBox %>();
    });
    if (agSelect_Common_FormId != "") {
        $("#" + agSelect_Common_FormId).bind("reset", function() {
            <% = xAg_SetValue %> = <% = xAg_InitValue %>;
            $("#<% = xId_ShiborikomiKbn %>").val(0);
            <% = xAg_InitFlag %> = true;
        });
    }
    } else {
        cfLoadSelect_<% = xId_SelectBox %>();
        if (agSelect_Common_FormId != "") {
            $("#" + agSelect_Common_FormId).bind("reset", function() {
                <% = xAg_SetValue %> = <% = xAg_InitValue %>;
                <% = xAg_InitFlag %> = true;
                $("#" + <% = xAg_ImgAllDisp %>).click();
            });
        }
    }


    <%' 部署絞込みボタン押下時処理 %>
    $("#" + <% = xAg_ImgNarrow %>).click(function(){ 
        $("#<% = xId_ShiborikomiKbn %>").val(1);
        cfLoadSelect_<% = xId_SelectBox %>();

    })

    <%' 部署全表示ボタン押下時処理 %>
    $("#" + <% = xAg_ImgAllDisp %>).click(function(){
        $("#<% = xId_ShiborikomiKbn %>").val(0);
        cfLoadSelect_<% = xId_SelectBox %>();

    })



<%'レイヤ閉じる際に、セレクトチェンジイベントを発生させる'%>
<%' cfClosePopupに割り込み %>
    var funcOriginal = cfClosePopup;
    cfClosePopup = function() {
        if (<% = xAg_IdTenpoSelect %> != "" && cfIsSelectBox(<% = xAg_IdTenpoSelect %>)) {
            if ($("#idTenpoSearchArea").is(":visible") || $("#idTenpoSearchAreaSecond").is(":visible")) {
                $("#" + <% = xAg_IdTenpoSelect %>).change();
            }
        }
        funcOriginal();

    }
    })
<%
    '************************************************************************
    '*  JS関数名    : cfLoadSelect_(ID名)
    '*  機能概要    : セレクトボックスの内容初期化処理
    '*  引数        : vTenpo:店舗CD(勤怠一覧表でのみ使用)
    '*  備考        : 
    '*  更新履歴    : Rev 14.9.11  No.14_003 勤怠シフト改修 新規作成 by 吉村
    '*  　　　　    : Rev 15.8.11  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
    '************************************************************************
    %>
    function cfLoadSelect_<% = xId_SelectBox %>(vTenpo) {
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
    
        if (<% = xAg_IdTenpoSelect %> != ""){
            <%' 選択店舗取得（店舗選択が存在する場合） %>
            var xSelTenpo = "0";
            if (<% = xAg_IdTenpoSelect %> != "" && cfIsSelectBox(<% =xAg_IdTenpoSelect %>)) {
                xSelTenpo = $("#" + <% = xAg_IdTenpoSelect %>).val();

                if (xSelTenpo != null) {
                    if (cfIsMultchSelectBox(<% = xAg_IdTenpoSelect %>)) {
                        xSelTenpo = xSelTenpo.join();
                    }
                } else {
                    if (vTenpo != "") {
                        xSelTenpo = vTenpo;      
                    }else{
                        xSelTenpo = '0';      
                    }
                }
            }

            var xIsMultiTenpo = "False";
            if (cfIsMultchSelectBox(<% = xAg_IdTenpoSelect %>)) {
                xIsMultiTenpo = "True";
            }
            
        }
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
        ,strShiborikomiKbn      : $("#<% = xId_ShiborikomiKbn %>").val()
        ,intFlgNoSelect         : <% = xAg_FlagNoSelect %>
        ,intValueType           : <% = xAg_ValueType %>
        ,blnDebugMode           : "<% = vblnDebugMode %>"
        ,intDefaultDBConnection : "<% = agintDefaultDBConnection %>"
        ,blnIsMultiTenpo        : xIsMultiTenpo
        }
        <%' Ajax処理実施(通常とは異なり、ajaxメソッドを使う必要がある。) %>
        $.ajax({
            url        : "../../common_t/selectbox_param/busho/BushoSelect_ajax.asp"
            ,data       : xDataMap
            ,timeout    : <% = X_CON_AJAX_TIMEOUT %>
            ,type       : "POST"
            ,cache      : false
            ,success    : function(text, textStatus) {
                try {
                    var xResult = $.parseJSON(text);
                    $("#<% = xId_SelectBox %>").html(xResult.strOptionsHtml);
                    $("#<% = xId_FlagManageBusho %>").val(xResult.strManageBushoValue);
                    cfLoadSelect_<% = xId_SelectBox %>_CallBack(xResult.strOptionsHtml, textStatus, xSelTenpo);
                } catch (e) {
                    <%If vblnDebugMode Then%>
                    alert(MSG_ERR010);
                    <%End If%>
                    xConsoleLog(e);
                    xConsoleLog(text);
                }
            }
            ,error      : function(xhr, textStatus, errorThrown) {
                <%If vblnDebugMode Then%>
                alert(MSG_ERR010);
                <%End If%>
                xConsoleLog(xhr);
                xConsoleLog(errorThrown);
            }
            ,complete   : function(xhr, textStatus) {
            }
        });
    }
    function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status, SelTenpo) {
        <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
        Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
        %>

        <% ' 店舗起動の場合は絞込みボタン表示を行わない %>
        if ('<%=Trim(Session("wk_ComType"))%>' == "<%=CON_TENPO%>") {return;}

        <% ' 選択無しまたは複数選択の場合は絞込みボタン表示を行わない %>
        if ((SelTenpo == '0') || (SelTenpo.indexOf(",") != -1)) {return;}

        <% ' 以降の処理は絞り込みボタン表示時のみ %>
        if (<% = xAg_BushoNarrowArea %> == "") {return;}

    }
    //-->
</script>
<%
End Sub
%>
