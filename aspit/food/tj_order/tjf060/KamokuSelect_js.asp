<!-- KamokuSelect_js.asp -->
<%
'************************************************************************
'*  モジュール名    : KamokuSelect_js.asp
'*  機能概要        : 科目(仕入先ログイン用)セレクト共通Javascript処理
'*  備考            : 
'*  更新履歴        : Rev 14.2.17  新規作成 by 吉村
'*                  : Rev 14.3.20  「(ID名)_CostKubun」を複数指定可能に変更 by 吉村
'*                  : Rev 14.4.15  新しいjQueryライブラリに対応 by 吉村
'*                  : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) common_tより移植　by 酒匂
'*                  : Rev 17.12.25 【保守対応】科目セレクトボックスが読み込まれるまでは確定できないよう制御を追加、スマホ・タブレット表示制御修正 by 末永
'************************************************************************

Sub csIncludeKamokuSelectHeader_Shiiresaki(ByVal vstrSelectBoxId, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csIncludeKamokuSelectHeader_Shiiresaki()
'*  機能概要    : 科目セレクトボックス用のHTMLヘッダ内インクルード文を作成
'*  引数        : ByVal vstrSelectBoxId : 科目セレクトボックスのID（例："idKamokuSelector"。Nullまたは""の場合はJavaScriptを生成せずに終了）
'*              : ByVal vblnDebugMode   : デバッグモードフラグ
'*  備考        : hiddenで受け渡すパラメータについて、以下の通り
'*              : ・(ID名)_InitValue         : 初期選択値
'*              : ・(ID名)_FlagNoSelect      : 選択無し表示フラグ(0:表示しない 1:表示する 2:連動の直近の親(企業)が"選択無し"の場合選択無しのみ)
'*              : ・(ID名)_NoSelectLabelType : 選択なし項目のラベル区分(0:"選択無し"、1:"指定無し")
'*              : ・(ID名)_ValueType         : 値の持ち方（0:科目CD、1:企業CD8桁+科目CD4桁、その他:エラー）
'*              : ・(ID名)_SummaryKubun      : 集計区分（0:集計科目以外、1:集計科目、9:全て）
'*              : ・(ID名)_CostKubun         : 経費区分（0:仕入、1:経費科目、2:原価科目） ※カンマ区切りで複数指定可）
'*              : ・(ID名)_DisplayGyomuKubun : 表示業務区分（0:全てで使用、1:発注・仕入・在庫管理のみで使用) ※カンマ区切りで複数指定可）
'*              : ・(ID名)_IdKigyoSelect     : 連動させる企業セレクトボックスのID(例："idKigyoSelector"・省略時連動無し)
'*              : ・(ID名)_FlagKeepSelected  : 連動時値保持フラグ(0:保持しない 1:保持する)
'*              : セレクトボックスの中身について、以下の通り
'*              : ・vintValueType＝100(G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 科目CD
'*              :   Text  : 科目名称
'*              : ・vintValueType＝101(G_CON_S_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU)
'*              :   Value : 企業CD8桁+科目CD4桁
'*              :   Text  : 科目名称
'*  更新履歴    : Rev 14.2.17  新規作成 by 吉村
'*              : Rev 17.12.25 【保守対応】科目セレクトボックスが読み込まれるまでは確定できないよう制御を追加、スマホ・タブレット表示制御修正 by 末永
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
Dim xId_NoSelectLabelType
Dim xId_ValueType
Dim xId_SummaryKubun
Dim xId_CostKubun
Dim xId_DisplayGyomuKubun
Dim xId_IdKigyoSelect
Dim xId_FlagKeepSelected
	xId_InitValue			= xId_SelectBox & "_InitValue"
	xId_FlagNoSelect		= xId_SelectBox & "_FlagNoSelect"
	xId_NoSelectLabelType	= xId_SelectBox & "_NoSelectLabelType"
	xId_ValueType			= xId_SelectBox & "_ValueType"
	xId_SummaryKubun		= xId_SelectBox & "_SummaryKubun"
	xId_CostKubun			= xId_SelectBox & "_CostKubun"
	xId_DisplayGyomuKubun	= xId_SelectBox & "_DisplayGyomuKubun"
	xId_IdKigyoSelect		= xId_SelectBox & "_IdKigyoSelect"
	xId_FlagKeepSelected	= xId_SelectBox & "_FlagKeepSelected"

'■変数（javaScript変数）
Dim xAg_InitValue
Dim xAg_FlagNoSelect
Dim xAg_NoSelectLabelType
Dim xAg_ValueType
Dim xAg_SummaryKubun
Dim xAg_CostKubun
Dim xAg_DisplayGyomuKubun
Dim xAg_IdKigyoSelect
Dim xAg_FlagKeepSelected
Dim xAg_SetValue			'設定値
Dim xAg_IsValueUnique		'ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
Dim xAg_InitFlag			'初期表示フラグ
Dim xAg_DisabledFlag		'不活性フラグ
Dim xAg_LoadFlag			'ロード中フラグ
	xAg_InitValue			= "ag_" & xId_SelectBox & "_InitValue"
	xAg_FlagNoSelect		= "ag_" & xId_SelectBox & "_FlagNoSelect"
	xAg_NoSelectLabelType	= "ag_" & xId_SelectBox & "_NoSelectLabelType"
	xAg_ValueType			= "ag_" & xId_SelectBox & "_ValueType"
	xAg_SummaryKubun		= "ag_" & xId_SelectBox & "_SummaryKubun"
	xAg_CostKubun			= "ag_" & xId_SelectBox & "_CostKubun"
	xAg_DisplayGyomuKubun	= "ag_" & xId_SelectBox & "_DisplayGyomuKubun"
	xAg_IdKigyoSelect		= "ag_" & xId_SelectBox & "_IdKigyoSelect"
	xAg_FlagKeepSelected	= "ag_" & xId_SelectBox & "_FlagKeepSelected"
	xAg_SetValue			= "ag_" & xId_SelectBox & "_SetValue"
	xAg_IsValueUnique		= "ag_" & xId_SelectBox & "_IsValueUnique"
	xAg_InitFlag			= "ag_" & xId_SelectBox & "_InitFlag"
	xAg_DisabledFlag		= "ag_" & xId_SelectBox & "_DisabledFlag"
	xAg_LoadFlag			= "ag_" & xId_SelectBox & "_LoadFlag"
	
	Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--
    var <% = xAg_InitValue			%> = "0";
    var <% = xAg_FlagNoSelect		%> = "1";
    var <% = xAg_NoSelectLabelType	%> = "0";
    var <% = xAg_ValueType			%> = "<% = G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE %>";
    var <% = xAg_SummaryKubun		%> = "<% = G_CON_S_KAMOKU_SELECT_SUMMARY_KUBUN_ALL %>";
    var <% = xAg_CostKubun			%> = "<% = G_CON_S_KAMOKU_SELECT_COST_KUBUN_ALL %>";
    var <% = xAg_DisplayGyomuKubun	%> = "";
    var <% = xAg_IdKigyoSelect		%> = "";
    var <% = xAg_FlagKeepSelected	%> = "0";
    var <% = xAg_SetValue			%> = "0";
    var <% = xAg_IsValueUnique		%> = false;
    var <% = xAg_InitFlag			%> = true;
    var <% = xAg_DisabledFlag		%> = false;
    var <% = xAg_LoadFlag			%> = false;

    $(function(){
        <%' HTMLの指定値を取得し、JavaScript変数初期化 %>
        if ($("#<% = xId_SelectBox %>").size() != 0) {
            cfInitialze_Select_Common();
            if ($("#<% = xId_InitValue			%>").size() != 0) {<% = xAg_InitValue			%> = $("#<% = xId_InitValue			%>").val();}
            if ($("#<% = xId_FlagNoSelect		%>").size() != 0) {<% = xAg_FlagNoSelect		%> = $("#<% = xId_FlagNoSelect		%>").val();}
            if ($("#<% = xId_NoSelectLabelType	%>").size() != 0) {<% = xAg_NoSelectLabelType	%> = $("#<% = xId_NoSelectLabelType	%>").val();}
            if ($("#<% = xId_ValueType			%>").size() != 0) {<% = xAg_ValueType			%> = $("#<% = xId_ValueType			%>").val();}
            if ($("#<% = xId_SummaryKubun		%>").size() != 0) {<% = xAg_SummaryKubun		%> = $("#<% = xId_SummaryKubun		%>").val();}
            if ($("#<% = xId_CostKubun			%>").size() != 0) {<% = xAg_CostKubun			%> = $("#<% = xId_CostKubun			%>").val();}
            if ($("#<% = xId_DisplayGyomuKubun	%>").size() != 0) {<% = xAg_DisplayGyomuKubun	%> = $("#<% = xId_DisplayGyomuKubun	%>").val();}
            if ($("#<% = xId_IdKigyoSelect		%>").size() != 0) {<% = xAg_IdKigyoSelect		%> = $("#<% = xId_IdKigyoSelect		%>").val();}
            if ($("#<% = xId_FlagKeepSelected	%>").size() != 0) {<% = xAg_FlagKeepSelected	%> = $("#<% = xId_FlagKeepSelected	%>").val();}
            switch (<% = xAg_ValueType %>) {
                case "<% = G_CON_S_KAMOKU_SELECT_VALUE_TYPE_CODE %>":
                    <% = xAg_IsValueUnique %> = false;
                    break;
                case "<% = G_CON_S_KAMOKU_SELECT_VALUE_TYPE_KIGYO_KAMOKU %>":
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
        ' ・企業選択(シングルセレクト)が存在する場合 ⇒ 企業選択に連動してセレクトボックス初期化・リセット時に初期表示フラグを立てる
        ' ・親セレクトが存在しない場合               ⇒ 初期ロード時とリセット時にセレクトボックス初期化・初期表示フラグを立てる
        %>
        if (<% = xAg_IdKigyoSelect %> != "" && cfIsSingleSelectBox(<% = xAg_IdKigyoSelect %>)) {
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
    '*  更新履歴    : Rev 13.8.6   新規作成 by 吉村
    '*              : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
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
	
        <%' Ajax処理実施 %>
        $.ajaxSetup({timeout:<% = X_CON_AJAX_TIMEOUT %>, type:"POST"});
        $("#<% = xId_SelectBox %>").load
            (  "../../common_t/selectbox_shiiresaki/kamoku/KamokuSelect_ajax.asp"
              , { strSelectId				: "<% = xId_SelectBox %>"
                , intMstReferType			: agSelect_Common_MstReferType
                , intFlagMaintenanceOnly	: agSelect_Common_FlagMaintenanceOnly
                , lngLogonShiiresakiCd		: agSelect_Common_LogonShiiresakiCd
                , intLogonEigyoshoCd		: agSelect_Common_LogonEigyoshoCd
                , intTenpoKubun				: agSelect_Common_TenpoKubun
                , strKitenDay				: agSelect_Common_KitenDay
                , lngSelKigyoCd				: xSelKigyoCd
                , intFlgNoSelect			: <% = xAg_FlagNoSelect %>
                , intNoSelectLabelType		: <% = xAg_NoSelectLabelType %>
                , intValueType				: <% = xAg_ValueType %>
                , intSummaryKubun			: <% = xAg_SummaryKubun %>
                , strCostKubun				: <% = xAg_CostKubun %>
                , strDisplayGyomuKubun		: <% = xAg_DisplayGyomuKubun %>
                , blnDebugMode				: "<% = vblnDebugMode %>"
                , intDefaultDBConnection	: "<% = agintDefaultDBConnection %>"
              }
              , function(text, status) {cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status);}
            );
    }
    function cfLoadSelect_<% = xId_SelectBox %>_CallBack(text, status) {
        <%' common_js.aspの関数で中身を作成：初期ロードorリセット時の値設定、セレクトボックス無効化解除、セレクトボックス変更イベントの起動、初期表示フラグを解除、ロード中フラグ解除を行う
        Call csFunctionLoadSelectCallBack_Param(xId_SelectBox, xAg_SetValue, xAg_IsValueUnique, xAg_InitFlag, xAg_DisabledFlag, xAg_LoadFlag, vblnDebugMode)
        %>
        //科目Disabled判定
		afKamokuDisabledCheck();
    }
    <%
    '************************************************************************
    '*	JS関数名    : afKamokuDisabledCheck
    '*	機能概要    : 科目Disabled判定
    '*	引数        : 
    '*	備考        : 
    '*  更新履歴    : Rev 16.9.16  No.16_043 科目チェック機能強化(#623) by 酒匂
    '************************************************************************
    %>
    function afKamokuDisabledCheck() {
        // 明細Divをクリア
        $("#divDummyMeisai").html("");
        $("#divDummyMeisai").hide();
        // ajaxWait画像を表示
        afAjaxWaitShow()

        // Ajax実行
        $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
        var xDataMap = {
            strLogName      		 : "<% = apstrLogName %>"
            , intModeFlag	  		 : <% cwStr(P_CON_SHORI_KUBUN_KAMOKUHININKUBUN_CHECK) %>
            , lngKigyoCD		 	 : $("input[name=hidKigyoCD]").val()
            , lngShiiresakiCD        : $("input[name=hidShiiresakiCD]").val()
        }
        asDebugShowMap(xDataMap)
        $("#divDummyMeisai").load
            (  "../tjf060/meisai_ajax_search.asp"
              , xDataMap
              , function(text, status) {afKamokuDisabledCheck_CallBack(text, status);}
            );
    }
    function afKamokuDisabledCheck_CallBack(text, status) {
        // セッション切れチェック
        if (!csSessionCheck_Ajax(text)) {return;}
        // 処理結果確認
        if (status == "success") {
            switch (text) {
                case 'err':	// エラー
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                default:	       // 科目Disabled判定
                    if($("input[name=hidKamokuHininKubun_Ajax]").val() == "1"){
                        $("#idKamokuSelector").prop("disabled",true);
                    }else{
                        $("#idKamokuSelector").prop("disabled",false);
                    }
                    $("input[name=hidKamokuHininKubun]").val($("input[name=hidKamokuHininKubun_Ajax]").val())
                    break;
            }
        } else {
            // ajaxエラー
            afShowMessage("<%= MSG_ERR001%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            };
        // ajaxWait画面非表示化
        afAjaxWaitHide();
    }
    //-->
</script>
<%
End Sub
%>
