<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 20.2.7   No.96 【保守】食材使用可否・取扱終了設定から食材承認一覧へ遷移時に旧画面(asp)が表示される対応 by tamura
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------

	Select Case apstrWkComType
	Case CON_HONBU
		'店舗基準用
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("lngGyotaiCd", agblnDebugMode)
		Call csIncludeGyotaiSelectHeader_Param("lngGyotaiCdGyotai", agblnDebugMode)
		Call csIncludeGyotaiSearchHeader_Param(false, agblnDebugMode)
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("lngTenpoCd", agblnDebugMode)
        Call csIncludeTenpoSelectHeader_Param("lngTenpoCdTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(false, agblnDebugMode)
		'地区セレクトボックスを利用
		Call csIncludeChikuSelectHeader_Param("lngChikuCd", agblnDebugMode)
		Call csIncludeChikuSearchHeader_Param(false, agblnDebugMode)
		'大分類セレクトボックスを利用
        Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("lngDaiBunruiCdGyotai", agblnDebugMode)
        Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("lngDaiBunruiCdTenpo", agblnDebugMode)
        Call csIncludeShokuzaiDaiBunruiSearchHeader_Param(false, agblnDebugMode)
		'中分類セレクトボックスを利用
        Call csIncludeShokuzaiChuBunruiSelectHeader_Param("lngChuBunruiCdGyotai", agblnDebugMode)
        Call csIncludeShokuzaiChuBunruiSelectHeader_Param("lngChuBunruiCdTenpo", agblnDebugMode)
        Call csIncludeShokuzaiChuBunruiSearchHeader_Param(false, agblnDebugMode)
    	'仕入先セレクトボックスを利用
        Call csIncludeShiiresakiSelectHeader_Param("lngShiiresakiCd", agblnDebugMode)
        Call csIncludeShiiresakiSelectHeader_Param("lngShiiresakiCdGyotai", agblnDebugMode)
        Call csIncludeShiiresakiSelectHeader_Param("lngShiiresakiCdTenpo", agblnDebugMode)
        Call csIncludeShiiresakiSearchHeader_Param(false, agblnDebugMode)
		'発注分類セレクトボックスを利用
        Call csIncludeHacchuBunruiGyotai_tmfk20_SelectHeader_Param("lngHacchuBunruiCdGyotai", agblnDebugMode)
        Call csIncludeHacchuBunruiGyotai_tmfk20_SearchHeader_Param(false, agblnDebugMode)
        Call csIncludeHacchuBunruiTenpo_tmfk20_SelectHeader_Param("lngHacchuBunruiCdTenpo", agblnDebugMode)
        Call csIncludeHacchuBunruiTenpo_tmfk20_SearchHeader_Param(false, agblnDebugMode)
		'食材検索レイヤーを利用
		Call csIncludeKigyoShokuzaiSearchHeader_Param(False, agblnDebugMode)
	
	Case CON_SIIRE
        '企業セレクト・検索レイヤを使用
        Call csIncludeKigyoSelectHeader_Shiiresaki("lngKigyoCd", agblnDebugMode)
        Call csIncludeKigyoSelectHeader_Shiiresaki("lngKigyoCdGyotai", agblnDebugMode)
        Call csIncludeKigyoSelectHeader_Shiiresaki("lngKigyoCdTenpo", agblnDebugMode)
        Call csIncludeKigyoSearchHeader_Shiiresaki(false, agblnDebugMode)
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Shiiresaki("lngTenpoCd", agblnDebugMode)
        Call csIncludeTenpoSelectHeader_Shiiresaki("lngTenpoCdTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Shiiresaki(false, agblnDebugMode)
		'業態セレクトボックスを利用
        Call csIncludeGyotaiSelectHeader_Shiiresaki("lngGyotaiCd", agblnDebugMode)
        Call csIncludeGyotaiSelectHeader_Shiiresaki("lngGyotaiCdGyotai", agblnDebugMode)
        Call csIncludeGyotaiSearchHeader_Shiiresaki(false, agblnDebugMode)
		'地区セレクトボックスを利用
        Call csIncludeChikuSelectHeader_Shiiresaki("lngChikuCd", agblnDebugMode)
        Call csIncludeChikuSearchHeader_Shiiresaki(false, agblnDebugMode)
    	'営業所セレクトボックスを利用
        Call csIncludeEigyoshoSelectHeader_Shiiresaki("lngEigyoshoCd", agblnDebugMode)
        Call csIncludeEigyoshoSearchHeader_Shiiresaki(false, agblnDebugMode)
		'発注分類セレクトボックスを利用
        Call csIncludeHacchuBunruiGyotai_tmfk20_SelectHeader_Shiiresaki("lngHacchuBunruiCdGyotai", agblnDebugMode)
        Call csIncludeHacchuBunruiGyotai_tmfk20_SearchHeader_Shiiresaki(false, agblnDebugMode)
        Call csIncludeHacchuBunruiTenpo_tmfk20_SelectHeader_Shiiresaki("lngHacchuBunruiCdTenpo", agblnDebugMode)
        Call csIncludeHacchuBunruiTenpo_tmfk20_SearchHeader_Shiiresaki(false, agblnDebugMode)
        '食材検索レイヤーを利用
        Call csIncludeKigyoShokuzaiSearchHeader_Shiiresaki(false, agblnDebugMode)
	End Select
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;
var apKijunDate;
var apKijunDateGyotai;
var apKijunDateTenpo;
var apSetEndDate;

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    //チャットBOT
    (function (c, n, s) {
        if (c[n] === void 0) {c['ULObject'] = n;
            c[n] = c[n] || function () {(c[n].q = c[n].q || []).push(arguments)};
            c[n].l = 1 * new Date();var e = document.createElement('script');
            e.async = 1;e.src = s + "/chatbot.js";
            var t = document.getElementsByTagName('script')[0];t.parentNode.insertBefore(e, t);}
    })(window, 'ul_widget', 'https://support-widget.userlocal.jp');
    ul_widget('init', { 'id': '8b8f9609164a451eb206', 'lg_id': '' });

    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter = cfCreateParameterObj();

    <%'DateObj取得'%>
    apKijunDate = cfCreateDateObj("dateKijunDate", "基準日");
    apKijunDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apKijunDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apKijunDateGyotai = cfCreateDateObj("dateKijunDateGyotai", "基準日");
    apKijunDateGyotai.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apKijunDateGyotai.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apKijunDateTenpo = cfCreateDateObj("dateKijunDateTenpo", "基準日");
    apKijunDateTenpo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apKijunDateTenpo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apSetEndDate = cfCreateDateObj("dateMeisaiDate", "終了日");
    apSetEndDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apSetEndDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
        case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            asSaveCookies();
            
            <%'検索実行 '%>
            asMeisaiSearch(<% cwStr(P_CON_SEARCH_MODE_NORMAL) %>);
            break;
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力値を検証する '%>
            if (!afValidateInput_MeisaiSearch()) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            
            <%'明細更新実行 '%>
            asUpdate_Meisai();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgKijunDate_Calender":	<%' 『取扱基準日（食材）』（カレンダー） '%>
            asPopupCalender(this, apKijunDate);
            break;
        case "imgKijunDate_CalenderGyotai":	<%' 『取扱基準日（業態）』（カレンダー） '%>
            asPopupCalender(this, apKijunDateGyotai);
            break;
        case "imgKijunDate_CalenderTenpo":	<%' 『取扱基準日（店舗）』（カレンダー） '%>
            asPopupCalender(this, apKijunDateTenpo);
            break;
        case "imgMeisaiDate_Calender":	<%' 『終了日設定』（カレンダー） '%>
            asPopupCalender(this, apSetEndDate);
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
        case "imgResetGyotai": 
        case "imgResetTenpo":  
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgSearchOption":    <%' 検索オプション '%>
        case "imgSearchOptionGyotai": 
        case "imgSearchOptionTenpo":  
            asChangeSearchOptionDisplay();
            break;
        case "imgCmdTenpoShiiresaki":
            asLocationHrefCommand("tmf350");
            break;
        case "imgCmdShokuzaiShonin":
            asLocationHrefCommandPHP("tmf420");
            break;
        case "imgCmdGyoshaShokuzai":
            asLocationHrefCommandPHP("tmf490");
            break;
        case "imgCmdKigyoShokuzai":
            asLocationHrefCommandPHP("tmf480");
            break;
        case "imgCmdConfirm":
            asLocationHrefCommandTMFK20();
            break;
        case "imgInsert_Insert":    <%'『登録』（新規登録レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            
            <%'登録実行 '%>
            asInsert_Insert();
            break;
        case "imgReset_Insert":       <%' 『入力リセット』（新規登録レイヤ・ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize_Insert(true);
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'カレンダーの設定 '%>
    apKijunDate.setWeekName();
    apKijunDateGyotai.setWeekName();
    apKijunDateTenpo.setWeekName();
    $("#dateKijunDate_Y, #dateKijunDate_M, #dateKijunDate_D").change(apKijunDate.setWeekName);
    $("#dateKijunDateGyotai_Y, #dateKijunDateGyotai_M, #dateKijunDateGyotai_D").change(apKijunDateGyotai.setWeekName);
    $("#dateKijunDateTenpo_Y, #dateKijunDateTenpo_M, #dateKijunDateTenpo_D").change(apKijunDateTenpo.setWeekName);
    <% '明細検索後のカレンダーのバインドは、検索後のCallbackでやること' %>

    <% 'その他処理のバインド' %>
    $("#lngKigyoCd").change(asGetShokuzaiSetteiShokuzai);
    $("#lngKigyoCdGyotai").change(asGetShokuzaiSetteiGyotai);
    $("#lngKigyoCdTenpo").change(asGetShokuzaiSetteiTenpo);
    $("#intSetteiTani_0, #intSetteiTani_1").change(asRefreshDisplay_SetteiTaniChange);
    $("#intOBHacchuGyotai_0, #intOBHacchuGyotai_1, #intOBHacchuGyotai_2").change(asChangeDisabled_OBSelectBox_Suffix);
    $("#intOBZaikoGyotai_0, #intOBZaikoGyotai_1, #intOBZaikoGyotai_2").change(asChangeDisabled_OBSelectBox_Suffix);
    $("#intOBHacchuTenpo_0, #intOBHacchuTenpo_1, #intOBHacchuTenpo_2").change(asChangeDisabled_OBSelectBox_Suffix);
    $("#intOBZaikoTenpo_0, #intOBZaikoTenpo_1, #intOBZaikoTenpo_2").change(asChangeDisabled_OBSelectBox_Suffix);

    <%'表示初期化処理 '%>
    asInitialize(false);
    
    <%'即時起動処理'%>
    asExecuteImmediate();
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asInitialize(vResetFlg) {
    <%'ウィンドウ位置戻し'%>
    $(window).scrollTop(0);
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    asLoadCookies(vResetFlg);

    <%'タブの切替'%>
    switch ($("#hidKensakuKijunKubun").val() - 0){
        case <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>:
            $("#idTabShokuzai").click();
            break;
        case <% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %>:
            $("#idTabGyotai").click();
            break;
        case <% cwStr(P_CON_DISPLAY_TENPO_BASE) %>:
            $("#idTabTenpo").click();
            break;
    }

    <%'表示制御 '%>
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        <% If aplngRequest_StartMode = P_CON_START_MODE_NORMAL Then %>
            $("img[name=imgCmdConfirm]").show();
            <% If apstrWkComType = CON_HONBU Then %>
                $("img[name=imgCmdKigyoShokuzai]").show();
                $("img[name=imgCmdGyoshaShokuzai]").hide();
                $("img[name=imgCmdShokuzaiShonin]").show();
                $("img[name=imgCmdTenpoShiiresaki]").show();
            <% Else %>
                $("img[name=imgCmdKigyoShokuzai]").hide();
                $("img[name=imgCmdGyoshaShokuzai]").show();
                $("img[name=imgCmdShokuzaiShonin]").hide();
                $("img[name=imgCmdTenpoShiiresaki]").hide();
            <% End If %>
        <% Else %>
            $("img[name=imgCmdConfirm]").hide();
            $("img[name=imgCmdKigyoShokuzai]").hide();
            $("img[name=imgCmdGyoshaShokuzai]").hide();
            $("img[name=imgCmdShokuzaiShonin]").hide();
            $("img[name=imgCmdTenpoShiiresaki]").hide();
        <% End If %>
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }

    <% '設定単位が「業態」のみか否かで表示変更' %>
    asRefreshDisplay_SetteiTaniChange();

    <% 'OBセレクトボックスの非活性制御' %>
    asChangeDisabled_OBSelectBox_Init();
}

<%
'************************************************************************
'*  JS関数名    : asExecuteImmediate
'*  機能概要    : 起動後すぐの検索実施
'*  引数        : 無し
'*  戻り値      : true:検索して終了、false：検索無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asExecuteImmediate(){

    <%
    If aplngRequest_SearchExecuteFlg = 0 Then
    %>
        return false;
    <%
    End If
    %>

    <%'入力検索条件を検証する '%>
    if (!afValidateInput()) {
        return false;
    }
            
    <%'クッキー値保存 '%>
    asSaveCookies();
            
    <%'検索実行 '%>
    asMeisaiSearch(<% cwStr(P_CON_SEARCH_MODE_EXECUTE) %>);
    return true;

}

<%
'************************************************************************
'*  JS関数名    : asLocationHrefCommand
'*  機能概要    : コマンド部からの画面遷移
'*  引数        : vstrTargetPG：PG名（拡張子なし）
'*  戻り値      : 無し
'*  備考        : フォルダが「tm_order」にないPGの場合は追加処理が必要
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asLocationHrefCommand(vstrTargetPG){
    var xstrTargetFolder = "tm_order";
    var xstrFixURL = "../../../food/";
    var xstrDefault = "default.asp";
    var xstrStartKubun = "hidStartKubun=2";     <% '次画面で「コマンド部表示」のために使う区分' %>

    location.href = xstrFixURL + xstrTargetFolder + "/" + vstrTargetPG + "/" + xstrDefault + "?" + xstrStartKubun;
}

<%
'************************************************************************
'*  JS関数名    : asLocationHrefCommandPHP
'*  機能概要    : コマンド部からの画面遷移（PHP画面への遷移専用）
'*  引数        : vstrTargetPG：PG名（拡張子なし）
'*  戻り値      : 無し
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asLocationHrefCommandPHP(vstrTargetPG){
    location.href = "<%= LOAD_MAPPATH_2 %>/food/master/" + vstrTargetPG;
}

<%
'************************************************************************
'*  JS関数名    : asLocationHrefCommandTMFK20
'*  機能概要    : コマンド部からの画面遷移（tmfk20専用）
'*  引数        : 無し
'*  戻り値      : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asLocationHrefCommandTMFK20(){
    var xstrSuffix = asGetSuffix();

    var xstrFixURL = "../tmfk20/default.asp?";

    var xstrKensakuKijunKubun = "";
    var xstrKigyoCd = "";
    var xstrKigyoShokuzaiCd = "";
    var xstrGyotaiCd = "";
    var xstrTenpoCd = "";
    var xstrSearchTenpoShiiresakiCd = "";
    var xstrSearchExecuteFlg = "";
    var xstrOrderByKubun = "";
    var xstrStartMode = "";

    xstrKensakuKijunKubun = "hidKensakuKijunKubun=" + $("#hidKensakuKijunKubun").val();

    <% If apstrWkComType = CON_HONBU Then %>
        xstrKigyoCd = "&hidKigyoCd=" + <% cwStr(aplngLogonKigyoCd) %> ;
    <% Else %>
        xstrKigyoCd = "&hidKigyoCd=" + $("#lngKigyoCd" + xstrSuffix).val() ;
    <% End If %>

    <% '検索基準区分により使うパラメタを変更' %>
    switch ($("#hidKensakuKijunKubun").val() - 0){
        case <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>:
            xstrKigyoShokuzaiCd = "&hidKigyoShokuzaiCd=" + $("#strKigyoShokuzaiCd").val();
            break;
        case <% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %>:
            xstrGyotaiCd = "&hidGyotaiCd=" + $("#lngGyotaiCd" + xstrSuffix).val();
            break;
        case <% cwStr(P_CON_DISPLAY_TENPO_BASE) %>:
            xstrTenpoCd = "&hidTenpoCd=" + $("#lngTenpoCd" + xstrSuffix).val();
            break;
    }

    <% '検索基準区分によりパラメタの内容変更' %>
    var xarr ;
    var xstrtmp ;
    switch ($("#hidKensakuKijunKubun").val() - 0){
        case <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>:
            xarr = $("#lngTenpoCd").val();
            xstrtmp = "";
            for (var xIdx = 0; xIdx < xarr.length; xIdx++){
                if (xIdx > 0){
                    xstrtmp = xstrtmp + ",";
                }
                xstrtmp = xstrtmp + xarr[xIdx] + "";
            }
            break;
        default:
            xstrtmp = $("#lngShiiresakiCd" + xstrSuffix).val();
            break;
    }
    xstrSearchTenpoShiiresakiCd = "&hidSearchTenpoSiiresakiCd=" + xstrtmp ;

    xstrSearchExecuteFlg  = "&hidSearchExecuteFlg=0";
    xstrStartMode         = "&hidStartMode=<% cwStr(P_CON_START_MODE_NORMAL) %>";
    xstrOrderByKubun      = "&hidOrderByKubun=" + $("input:radio[name='intSortOrder" + xstrSuffix + "']:checked").val();

    location.href = xstrFixURL + xstrKensakuKijunKubun + xstrKigyoCd + xstrKigyoShokuzaiCd + xstrGyotaiCd + xstrTenpoCd + xstrSearchTenpoShiiresakiCd + xstrSearchExecuteFlg + xstrOrderByKubun + xstrStartMode;
}


<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowKigyo
'*  機能概要    : 企業食材マスタ（tmf430）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowKigyo(vIdx){

    if ($("#hidPopupMotoMotoId").val().toUpperCase() == "TMF430"){
        alert("企業食材マスタは既に開かれています。起動済みの画面をご利用ください。");
        return false;
    }

    if (apWindowTMF430 != null && !apWindowTMF430.closed) {
        apWindowTMF430.close();
    }

    frmOpenTMF430.hidKigyoCd.value          = $("#lngKigyoCode_" + vIdx ).val();
    frmOpenTMF430.hidKigyoShokuzaiCd.value  = $("#strKigyoShokuzaiCode_" + vIdx ).val();

    <% '半製品分岐' %>
    if ($("#lngShokuzaiID_" + vIdx ).val() - 0 == 0) {
        <% '半製品の場合' %>
        frmOpenTMF430.hidShoriMode.value    = 3;
    }
    else{
        <% '半製品ではない場合' %>
        frmOpenTMF430.hidShoriMode.value         = 2;
        frmOpenTMF430.hidShiiresakiCd.value      = $("#lngShiiresakiCode_" + vIdx ).val();
        frmOpenTMF430.hidGyoshaShokuzaiCd.value  = $("#strGyoshaShokuzaiCode_" + vIdx ).val();
        frmOpenTMF430.hidShokuzaiId.value        = $("#lngShokuzaiID_" + vIdx ).val();
        frmOpenTMF430.hidShokuzaiStatus.value    = 5;
    }


    apWindowTMF430
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowTMF430"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTMF430.submit();
}

<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowGyosha
'*  機能概要    : 業者食材マスタ（tmf210）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowGyosha(vIdx){

    if ($("#hidPopupMotoMotoId").val().toUpperCase() == "TMF210"){
        alert("業者食材マスタは既に開かれています。起動済みの画面をご利用ください。");
        return false;
    }

    if (apWindowTMF210 != null && !apWindowTMF210.closed) {
        apWindowTMF210.close();
    }

    frmOpenTMF210.shokuzaiId.value = $("#lngShokuzaiID_" + vIdx).val();
    frmOpenTMF210.shoriMode.value = 2;

    apWindowTMF210
    = window.open("../../../food/common_t/vbs_null.asp"
                , "WindowRegistTMF210"
                , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTMF210.submit();
}


<%
'************************************************************************
'*  JS関数名    : asGetSuffix
'*  機能概要    : Suffix文字列の取得
'*  引数        : 無し
'*  戻り値      : Suffix文字列（""、"Gyotai"、"Tenpo"のいずれか）
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asGetSuffix(){
    var xstrSuffix;
    switch ($("#hidKensakuKijunKubun").val() - 0){
        case <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>:
            xstrSuffix = "";
            break;
        case <% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %>:
            xstrSuffix = "Gyotai";
            break;
        case <% cwStr(P_CON_DISPLAY_TENPO_BASE) %>:
            xstrSuffix = "Tenpo";
            break;
    }
    return xstrSuffix;
}

<%
'************************************************************************
'*  JS関数名    : asGetMessageTarget
'*  機能概要    : 処理対象を表す文字列を返す（確認メッセージ用）
'*  引数        : vObj         : 押下ボタンオブジェクト
'*  戻り値      : ret.targetType   : "全業態、全店舗 / 全業態 / 全店舗" or "表示中の業態、店舗 / 表示中の業態 / 表示中の店舗"
'*              : ret.targetName   : "業態、店舗 / 業態 / 店舗"
'*              : ret.thisColName   : "取扱終了日（発注・仕入）" or ”取扱終了日（在庫・棚卸）”
'*              : ret.anotherColName : "取扱終了日（発注・仕入）" or ”取扱終了日（在庫・棚卸）”
'*  備考        : 無し
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asGetMessageTarget(vObj){
    var xstrSuffix = asGetSuffix();
    var xIsAll;
    var xType;
    var xReturn = {targetType:"", targetName:"", thisColName:"", anotherColName:""};

    switch (vObj.name) {
        case "imgAllEnable":
        case "imgAllDisable":
        case "imgAllSetting_HacchuZaiko":
        case "imgAllClear_HacchuZaiko":
        case "imgAllSetting_Hacchu":
        case "imgAllClear_Hacchu":
        case "imgAllSetting_Zaiko":
        case "imgAllClear_Zaiko":
            xIsAll = true;
            break;
        default:
            xIsAll = false;
            break;
    }

    switch (vObj.name) {
        case "imgAllSetting_Hacchu":
        case "imgPageSetting_Hacchu":
        case "imgAllClear_Hacchu":
        case "imgPageClear_Hacchu":
        case "imgSettingEndDate_Hacchu_Set":
        case "imgSettingEndDate_Hacchu_Clear":
            xType = "hacchu";
            break;
        case "imgAllSetting_Zaiko":
        case "imgPageSetting_Zaiko":
        case "imgAllClear_Zaiko":
        case "imgPageClear_Zaiko":
        case "imgSettingEndDate_Zaiko_Set":
        case "imgSettingEndDate_Zaiko_Clear":
            xType = "zaiko";
            break;
        default:
            xType = "both";
            break;
    }

    switch (xstrSuffix){
        case "":
            xReturn["targetName"] = "業態、店舗";
            if (xIsAll) {
                xReturn["targetType"] = "全業態、全店舗";
            } else {
                xReturn["targetType"] = "表示中の業態、店舗";
            }
            break;
        case "Gyotai":
            xReturn["targetName"] = "業態";
            if (xIsAll) {
                xReturn["targetType"] = "全業態";
            } else {
                xReturn["targetType"] = "表示中の業態";
            }
            break;
        case "Tenpo":
            xReturn["targetName"] = "店舗";
            if (xIsAll) {
                xReturn["targetType"] = "全店舗";
            } else {
                xReturn["targetType"] = "表示中の店舗";
            }
            break;
    }

    switch (xType) {
        case "hacchu":
            xReturn["thisColName"]   = "取扱終了日（発注・仕入）";
            xReturn["anotherColName"] = "取扱終了日（在庫・棚卸）";
            break;
        case "zaiko":
            xReturn["thisColName"]   = "取扱終了日（在庫・棚卸）";
            xReturn["anotherColName"] = "取扱終了日（発注・仕入）";
            break;
        default:
            xReturn["thisColName"]   = "取扱終了日（発注・仕入／在庫・棚卸）";
            xReturn["anotherColName"] = "";     //未使用
    }

    return xReturn;
}

<%
'************************************************************************
'*  JS関数名    : asSaveCookies
'*  機能概要    : Cookie値の保存
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asSaveCookies(){
    var xstrSuffix = asGetSuffix();

    <%'共通のCookie'%>
    csSaveCookie("lngDisplayCount", $("#lngDisplayCount" + xstrSuffix).val());
    csSaveCookie("hidKensakuKijunKubun", $("#hidKensakuKijunKubun").val());
    csSaveCookie("hidSearchOptionDisplay", $("#tblSearchOption").css("display"));

    <%'各機能別のCookie'%>
    <%'食材ベース'%>
    if (xstrSuffix == ""){
        csSaveCookie("intSetteiTani_0", $("#intSetteiTani_0").prop("checked"));
        csSaveCookie("intSetteiTani_1", $("#intSetteiTani_1").prop("checked"));

        csSaveCookie("intSortOrder", $("input:radio[name='intSortOrder']:checked").val());
        csSaveCookie("intHacchuShiire", $("input:radio[name='intHacchuShiire']:checked").val());
        csSaveCookie("intZaikoTanaoroshi", $("input:radio[name='intZaikoTanaoroshi']:checked").val());
        csSaveCookie("intOBHacchu", $("input:radio[name='intOBHacchu']:checked").val());
        csSaveCookie("intOBZaiko", $("input:radio[name='intOBZaiko']:checked").val());

        csSaveCookie("chkNoTrade", $("#chkNoTrade").prop("checked"));
        csSaveCookie("chkZaikoTanaoroshiZero", $("#chkZaikoTanaoroshiZero").prop("checked"));
        csSaveCookie("chkTradeOnTenpo", $("#chkTradeOnTenpo").prop("checked"));
    }

    <%'業態ベース'%>
    if (xstrSuffix == "Gyotai"){
        csSaveCookie("intSortOrderGyotai", $("input:radio[name='intSortOrderGyotai']:checked").val());
        csSaveCookie("intHacchuShiireGyotai", $("input:radio[name='intHacchuShiireGyotai']:checked").val());
        csSaveCookie("intZaikoTanaoroshiGyotai", $("input:radio[name='intZaikoTanaoroshiGyotai']:checked").val());
        csSaveCookie("intOBHacchuGyotai", $("input:radio[name='intOBHacchuGyotai']:checked").val());
        csSaveCookie("intOBZaikoGyotai", $("input:radio[name='intOBZaikoGyotai']:checked").val());
        csSaveCookie("lngOutputConditionGyotai", $("input:radio[name='lngOutputConditionGyotai']:checked").val());

        csSaveCookie("chkZaikoTanaoroshiZeroGyotai", $("#chkZaikoTanaoroshiZeroGyotai").prop("checked"));
    }

    <%'店舗ベース'%>
    if (xstrSuffix == "Tenpo"){
        csSaveCookie("intSortOrderTenpo", $("input:radio[name='intSortOrderTenpo']:checked").val());
        csSaveCookie("intHacchuShiireTenpo", $("input:radio[name='intHacchuShiireTenpo']:checked").val());
        csSaveCookie("intZaikoTanaoroshiTenpo", $("input:radio[name='intZaikoTanaoroshiTenpo']:checked").val());
        csSaveCookie("intOBHacchuTenpo", $("input:radio[name='intOBHacchuTenpo']:checked").val());
        csSaveCookie("intOBZaikoTenpo", $("input:radio[name='intOBZaikoTenpo']:checked").val());
        csSaveCookie("lngOutputConditionTenpo", $("input:radio[name='lngOutputConditionTenpo']:checked").val());

        csSaveCookie("chkZaikoTanaoroshiZeroTenpo", $("#chkZaikoTanaoroshiZeroTenpo").prop("checked"));
    }
}

<%
'************************************************************************
'*  JS関数名    : asLoadCookies
'*  機能概要    : Cookie値の読込
'*  引数        : vResetFlg：リセットフラグ（TRUEでリセット）
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asLoadCookies(vResetFlg){

    <% 'リクエストパラメタ有り時は、ロードしないものあり' %>
    <% If Request.QueryString.Count <> 0 Or aplngRequest_KensakuKijunKubun <> P_CON_DISPLAY_NOSELECT Then %>
    <% Else %>
        <%'共通'%>
        if (!vResetFlg) {
            <% '検索基準区分（多分の選択）のリセットは、初回起動のみでリセットボタン時はやらない' %>
            $("#hidKensakuKijunKubun").val(csLoadCookie("hidKensakuKijunKubun", <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>));
            if ($("#hidKensakuKijunKubun").val() - 0 == <% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %>) {
                <% If aplngSiyoShokuzaiKubunValue = P_CON_SIYO_SHOKUZAI_KUBUN_TENPO And aplngGyotaiEndSiyoKubunValue = P_CON_GYOTAIBASE_SEARCH_CANNOT_USE Then %>
                $("#hidKensakuKijunKubun").val(<% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>);
               <% End If %>
            }
        }
        <%'食材基準'%>
        $("input[name='intSortOrder'][value='" + csLoadCookie("intSortOrder", <% cwStr(P_CON_SORT_TENPO_CD) %>) +"']").prop("checked", true);
        
        <%'業態基準'%>
        $("input[name='intSortOrderGyotai'][value='" + csLoadCookie("intSortOrderGyotai", <% cwStr(P_CON_SORT_SHOKUZAI_CD) %>) +"']").prop("checked", true);

        <%'店舗基準'%>
        $("input[name='intSortOrderTenpo'][value='" + csLoadCookie("intSortOrderTenpo", <% cwStr(P_CON_SORT_SHOKUZAI_CD) %>) +"']").prop("checked", true);

    <% End If %>

    <%'常にロードするCookie値'%>

    <%'共通'%>
    if (csLoadCookie("hidSearchOptionDisplay", "none") == "none"){
        asToggleSearchOptionRun(false);
    }else{
        asToggleSearchOptionRun(true);
    }

    <%'食材基準'%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", "15"));
    <% If aplngSearchFlag_ShokuzaiForce <> 1 Then %> 
        if ($("#intSetteiTani_0").prop("disabled") == true) {
            $("#intSetteiTani_0").prop("checked", false);
        } else {
            $("#intSetteiTani_0").prop("checked", (csLoadCookie("intSetteiTani_0", true) + "").toLowerCase() == "true");
        }
        $("#intSetteiTani_1").prop("checked", (csLoadCookie("intSetteiTani_1", true) + "").toLowerCase() == "true");
    <% End If %>

    $("#intHacchuShiire_" + csLoadCookie("intHacchuShiire", <% cwStr(P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intZaikoTanaoroshi_" + csLoadCookie("intZaikoTanaoroshi", <% cwStr(P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intOBHacchu_" + csLoadCookie("intOBHacchu", <% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intOBZaiko_" + csLoadCookie("intOBZaiko", <% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);

    $("#chkNoTrade").prop("checked", (csLoadCookie("chkNoTrade", false) + "").toLowerCase() == "true");
    $("#chkZaikoTanaoroshiZero").prop("checked", (csLoadCookie("chkZaikoTanaoroshiZero", false) + "").toLowerCase() == "true");
    $("#chkTradeOnTenpo").prop("checked", (csLoadCookie("chkTradeOnTenpo", true) + "").toLowerCase() == "true");

    <%'業態基準'%>
    $("#lngDisplayCountGyotai").val(csLoadCookie("lngDisplayCount", "15"));

    $("#intHacchuShiireGyotai_" + csLoadCookie("intHacchuShiireGyotai", <% cwStr(P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intZaikoTanaoroshiGyotai_" + csLoadCookie("intZaikoTanaoroshiGyotai", <% cwStr(P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intOBHacchuGyotai_" + csLoadCookie("intOBHacchuGyotai", <% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intOBZaikoGyotai_" + csLoadCookie("intOBZaikoGyotai", <% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#lngOutputConditionGyotai_" + csLoadCookie("lngOutputConditionGyotai", "0")).prop("checked", true);

    $("#chkZaikoTanaoroshiZeroGyotai").prop("checked", (csLoadCookie("chkZaikoTanaoroshiZeroGyotai", false) + "").toLowerCase() == "true");

    <%'店舗基準'%>
    $("#lngDisplayCountTenpo").val(csLoadCookie("lngDisplayCount", "15"));

    $("#intHacchuShiireTenpo_" + csLoadCookie("intHacchuShiireTenpo", <% cwStr(P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intZaikoTanaoroshiTenpo_" + csLoadCookie("intZaikoTanaoroshiTenpo", <% cwStr(P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intOBHacchuTenpo_" + csLoadCookie("intOBHacchuTenpo", <% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#intOBZaikoTenpo_" + csLoadCookie("intOBZaikoTenpo", <% cwStr(P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL) %>)).prop("checked", true);
    $("#lngOutputConditionTenpo_" + csLoadCookie("lngOutputConditionTenpo", "0")).prop("checked", true);

    $("#chkZaikoTanaoroshiZeroTenpo").prop("checked", (csLoadCookie("chkZaikoTanaoroshiZeroTenpo", false) + "").toLowerCase() == "true");
}

<%
'************************************************************************
'*  JS関数名    : asRefreshDisplay_SetteiTaniChange
'*  機能概要    : 設定単位選択時処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>

function asRefreshDisplay_SetteiTaniChange(){

    if ($("#intSetteiTani_0").prop("checked") == true && $("#intSetteiTani_1").prop("checked") == false){
        <% '業態のみチェック状態の時の表示' %>
        asSetDisabled_TrueFalse(true);
    }
    else{
        <% '業態のみチェック状態、ではない場合の表示' %>
        asSetDisabled_TrueFalse(false);
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeDisabled_OBSelectBox_Init
'*  機能概要    : OBセレクトボックスの活性非活性制御（初期処理用）
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asChangeDisabled_OBSelectBox_Init(){
    asChangeDisabled_OBSelectBox("Gyotai");
    asChangeDisabled_OBSelectBox("Tenpo");
}

<%
'************************************************************************
'*  JS関数名    : asChangeDisabled_OBSelectBox_Suffix
'*  機能概要    : OBセレクトボックスの活性非活性制御（Suffix文字生成）
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asChangeDisabled_OBSelectBox_Suffix(){
    var xstrSuffix = asGetSuffix();
    asChangeDisabled_OBSelectBox(xstrSuffix);
}

<%
'************************************************************************
'*  JS関数名    : asChangeDisabled_OBSelectBox
'*  機能概要    : OBセレクトボックスの活性非活性制御
'*  引数        : byVal：vstrSuffix：Suffix文字
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asChangeDisabled_OBSelectBox(vstrSuffix){
    var xblnHacchuFlag = false;
    var xblnZaikoFlag  = false;

    if ($("#intOBHacchu" + vstrSuffix + "_2").prop("checked") ) {
        xblnHacchuFlag = true;
    }
    if ($("#intOBZaiko" + vstrSuffix + "_2").prop("checked") || $("#blnEnabledZaiko").val() - 0 == 0) {
        xblnZaikoFlag = true;
    }

    if (xblnHacchuFlag && xblnZaikoFlag) {
        $("#lngHacchuBunruiCd" + vstrSuffix).prop("disabled", true);
        $("#tdHacchuBunruiCd" + vstrSuffix).prop("disabled", true);
    }
    else{
        $("#lngHacchuBunruiCd" + vstrSuffix).prop("disabled", false);
        $("#tdHacchuBunruiCd" + vstrSuffix).prop("disabled", false);
    }
    
}


<%
'************************************************************************
'*  JS関数名    : asSetDisabled_TrueFalse
'*  機能概要    : 対象オブジェクトのdisabledを指定値へ変更
'*  引数        : true:disabledにセット／false：disabledを解除
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asSetDisabled_TrueFalse(vblnSetValue){

    var xstrSuffixShiire;
    <% If apstrWkComType = CON_SIIRE Then %>
        xstrSuffixShiire = "_Shiiresaki";
    <% Else %>
        xstrSuffixShiire = "";
    <% End If %>

    if (vblnSetValue == true) {
        $("#tdTenpoTitle").removeClass("TenpoSearchAreaOpener" + xstrSuffixShiire);
        $("#tdEigyoshoTitle").removeClass("EigyoshoSearchAreaOpener" + xstrSuffixShiire);
        $("#tdChikuTitle").removeClass("ChikuSearchAreaOpener" + xstrSuffixShiire);
        $("#lblSortOrder_10, #lblSortOrder_1, #lblSortOrder_2, #lblSortOrder_3, #lblSortOrder_4").css("display", "none");
        $("#intSortOrder_10, #intSortOrder_1, #intSortOrder_2, #intSortOrder_3, #intSortOrder_4").css("display", "none");
        $("#lblSortOrder_0").text("業態CD順");
        $("#intSortOrder_0").prop("checked", true);
    }
    else {
        $("#tdTenpoTitle").addClass("TenpoSearchAreaOpener" + xstrSuffixShiire);
        $("#tdEigyoshoTitle").addClass("EigyoshoSearchAreaOpener" + xstrSuffixShiire);
        $("#tdChikuTitle").addClass("ChikuSearchAreaOpener" + xstrSuffixShiire);
        $("#lblSortOrder_10, #lblSortOrder_1, #lblSortOrder_2, #lblSortOrder_3, #lblSortOrder_4").css("display", "inline");
        $("#intSortOrder_10, #intSortOrder_1, #intSortOrder_2, #intSortOrder_3, #intSortOrder_4").css("display", "inline");
        $("#lblSortOrder_0").text("業態CD、店舗CD順");
    }

    $("#intFcKubun_9, #intFcKubun_0, #intFcKubun_1").prop("disabled", vblnSetValue);
    $("#chkNoTrade").prop("disabled", vblnSetValue);
    $("#chkTradeOnTenpo").prop("disabled", vblnSetValue);
    $("#lngTenpoCd").prop("disabled", vblnSetValue);
    $("#lngEigyoshoCd").prop("disabled", vblnSetValue);
    $("#lngChikuCd").prop("disabled", vblnSetValue);
    }

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function afValidateInput(){
    
    switch ($("#hidKensakuKijunKubun").val() - 0){
        case <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %> - 0 :
            if (!afValidateInput_BaseShokuzai()) {
                return false ;
            }
            break;
        case <% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %> - 0 :
            if (!afValidateInput_BaseGyotai()) {
                return false ;
            }
            break;
        case <% cwStr(P_CON_DISPLAY_TENPO_BASE) %> - 0 :
            if (!afValidateInput_BaseTenpo()) {
                return false ;
            }
            break;
    }

	return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_BaseShokuzai
'*  機能概要    : 入力検索条件を検証する（食材基準の検索）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function afValidateInput_BaseShokuzai(){
    
    var xstrSuffix = asGetSuffix();

    <% '設定単位必須チェック' %>
    if ($("#intSetteiTani_0").prop("checked") == false && $("#intSetteiTani_1").prop("checked") == false){
        alert("設定単位を選択してください");
        return false ;
    }

    <% '業態選択整合性チェック' %>
    <% If apstrWkComType = CON_SIIRE Then %>
    if($("#hidSiyoShokuzaiKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_SIYO_SHOKUZAI_KUBUN_TENPO) %> && $("#hidGyotaiEndSiyoKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_GYOTAIBASE_SEARCH_CANNOT_USE) %> && $("#intSetteiTani_0").prop("checked")) {
        alert("指定した企業では業態基準の設定はできません");
        return false ;
    }
    <% End If %>

    <%'食材指定：必須チェック'%>
	if ($("#strKigyoShokuzaiCd").val() == "" || $("#strKigyoShokuzaiLabel").text() == "") {
	    alert("食材を選択してください");
	    return false;
    }

    <% '初回起動時の場合は実施しない（項目は使わない＆セレクトボックスの作成が間に合わない）' %> 
	<% If aplngSearchFlag_ShokuzaiForce <> 1 Then %>
	    <%'店舗名：必須チェック'%>
	    if ($("#lngTenpoCd").val() == null) {
	        alert("店舗名を選択してください");
	        return false;
	    }

	    <%'業態名：必須チェック'%>
	    if ($("#lngGyotaiCd").val() == null) {
	        alert("業態名を選択してください");
	        return false;
	    }

	    <%'地区名：必須チェック'%>
	    if ($("#lngChikuCd").val() == null) {
	        alert("地区名を選択してください");
	        return false;
	    }
	<% End If%>

    <%'基準日：日付妥当性チェック '%>
	var $xDateY = $("#dateKijunDate_Y");
    var $xDateM = $("#dateKijunDate_M");
    var $xDateD = $("#dateKijunDate_D");
    if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
        return false;
    }

    return true ;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_BaseGyotai
'*  機能概要    : 入力検索条件を検証する（業態基準の検索）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function afValidateInput_BaseGyotai(){
    
    var xstrSuffix = asGetSuffix();

    <% '業態選択整合性チェック' %>
    <% If apstrWkComType = CON_SIIRE Then %>
    if($("#hidSiyoShokuzaiKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_SIYO_SHOKUZAI_KUBUN_TENPO) %> && $("#hidGyotaiEndSiyoKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_GYOTAIBASE_SEARCH_CANNOT_USE) %> ) {
        alert("指定した企業では業態基準の設定はできません");
        return false ;
    }
    <% End If %>
        
    <%'基準日：日付妥当性チェック '%>
	var $xDateY = $("#dateKijunDateGyotai_Y");
    var $xDateM = $("#dateKijunDateGyotai_M");
    var $xDateD = $("#dateKijunDateGyotai_D");
    if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
        return false;
    }

    <%'仕入先名：必須チェック'%>
    <% If apstrWkComType = CON_HONBU Then %>
	if ($("#lngShiiresakiCdGyotai").val() == null) {
        alert("仕入先名を選択してください");
        return false;
    }
	<% End If %>

    <%'OB：必須チェック'%>
    if ($("#lngHacchuBunruiCdGyotai").prop("disabled") == false){
        if ($("#lngHacchuBunruiCdGyotai").val() == null) {
            alert("オーダーブックを選択してください");
            return false;
        }
    }

    <%'食材CDFROM,TO,大小'%>
    var $xObjShokuzaiFrom = $("#strKigyoShokuzaiCdFromGyotai");
    var $xObjShokuzaiTo   = $("#strKigyoShokuzaiCdToGyotai");
    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObjShokuzaiFrom,"食材CD（FROM）",true)) {
        csFocus($xObjShokuzaiFrom);
        return false;
    }
    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObjShokuzaiTo,"食材CD（TO）",true)) {
        csFocus($xObjShokuzaiTo);
        return false;
    }
    if ($xObjShokuzaiFrom.val() != "" && $xObjShokuzaiTo.val() != "" && $xObjShokuzaiFrom.val() > $xObjShokuzaiTo.val()){
        alert("食材コードの範囲指定が誤っています");
        $xObjShokuzaiFrom.focus();
        return false;
    }

    <%'食材名称50ケタ、インジェクション対策'%>
    var $xObjShokuzaiName = $("#strKigyoShokuzaiNameGyotai");
    if (!cfValidateZenkakuLength_jQueryObj($xObjShokuzaiName, 50)) {
        return false;
    }
    cfValidateSQL_jQueryObj($xObjShokuzaiName); 

    <%'整合性チェック'%>
    var xbolErrorFlag = false ;
    if ($("#lngOutputConditionGyotai_1").prop("checked") || $("#intSortOrderGyotai_8").prop("checked") == true){

        var xvalOBSelectBox = $("#lngHacchuBunruiCdGyotai").val();
        var xIdx = -1;

        <%'「0（全て）」が選択されている場合はエラー'%>
        for (xIdx in xvalOBSelectBox){
            if (xvalOBSelectBox[xIdx]  == "0"){
                xbolErrorFlag = true;
            }
        }
        
        <%'要素数が１つでない場合、エラー'%>
        if (xIdx != 0){
            xbolErrorFlag = true ;
        }
        
    }
    if (xbolErrorFlag && $("#lngHacchuBunruiCdGyotai").prop("disabled") == false){
        alert("オーダーブックを１つ指定してください");
        $("#lngHacchuBunruiCdGyotai").focus();
        return false;
    }

    return true ;

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_BaseTenpo
'*  機能概要    : 入力検索条件を検証する（店舗基準の検索）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function afValidateInput_BaseTenpo(){
    
    <%'基準日：日付妥当性チェック '%>
	var $xDateY = $("#dateKijunDateTenpo_Y");
    var $xDateM = $("#dateKijunDateTenpo_M");
    var $xDateD = $("#dateKijunDateTenpo_D");
    if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
        return false;
    }

    <%'仕入先名：必須チェック'%>
    <% If apstrWkComType = CON_HONBU Then %>
	if ($("#lngShiiresakiCdTenpo").val() == null) {
        alert("仕入先名を選択してください");
        return false;
    }
	<% End If %>

    <%'OB：必須チェック'%>
    if ($("#lngHacchuBunruiCdTenpo").prop("disabled") == false){
        if ($("#lngHacchuBunruiCdTenpo").val() == null) {
            alert("オーダーブックを選択してください");
            return false;
        }
    }

    <%'食材CDFROM,TO,大小'%>
    var $xObjShokuzaiFrom = $("#strKigyoShokuzaiCdFromTenpo");
    var $xObjShokuzaiTo   = $("#strKigyoShokuzaiCdToTenpo");
    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObjShokuzaiFrom,"食材CD（FROM）",true)) {
        csFocus($xObjShokuzaiFrom);
        return false;
    }
    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObjShokuzaiTo,"食材CD（TO）",true)) {
        csFocus($xObjShokuzaiTo);
        return false;
    }
    if ($xObjShokuzaiFrom.val() != "" && $xObjShokuzaiTo.val() != "" && $xObjShokuzaiFrom.val() > $xObjShokuzaiTo.val()){
        alert("食材コードの範囲指定が誤っています");
        $xObjShokuzaiFrom.focus();
        return false;
    }

    <%'食材名称50ケタ、インジェクション対策'%>
    var $xObjShokuzaiName = $("#strKigyoShokuzaiNameTenpo");
    if (!cfValidateZenkakuLength_jQueryObj($xObjShokuzaiName, 50)) {
        return false;
    }
    cfValidateSQL_jQueryObj($xObjShokuzaiName); 

    <%'整合性チェック'%>
    var xbolErrorFlag = false ;
    if ($("#lngOutputConditionTenpo_1").prop("checked") || $("#intSortOrderTenpo_8").prop("checked") == true){

        var xvalOBSelectBox = $("#lngHacchuBunruiCdTenpo").val();
        var xIdx = -1;

        <%'「0（全て）」が選択されている場合はエラー'%>
        for (xIdx in xvalOBSelectBox){
            if (xvalOBSelectBox[xIdx]  == "0"){
                xbolErrorFlag = true;
            }
        }
        
        <%'要素数が１つでない場合、エラー'%>
        if (xIdx != 0){
            xbolErrorFlag = true ;
        }
        
    }
    if (xbolErrorFlag && $("#lngHacchuBunruiCdTenpo").prop("disabled") == false){
        alert("オーダーブックを１つ指定してください");
        $("#lngHacchuBunruiCdTenpo").focus();
        return false;
    }

    return true ;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}

<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}

<%'
'************************************************************************
'*  JS関数名    : asChangeSearchOptionDisplay
'*  機能概要    : 検索オプション入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asChangeSearchOptionDisplay() {
    var xstrSuffix = asGetSuffix();
    asToggleSearchOptionRun($("#tblSearchOption" + xstrSuffix).css("display") !== "block");
}

<%'
'************************************************************************
'*  JS関数名    : asToggleSearchOptionRun
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asToggleSearchOptionRun(vFlg) {
    var xarrSuffix = new Array(3);
    var xIdx;
    xarrSuffix[0] = "";
    xarrSuffix[1] = "Gyotai";
    xarrSuffix[2] = "Tenpo";

    <% '各検索画面の検索オプションを同時に制御' %>
    for (xIdx = 0; xIdx < xarrSuffix.length; xIdx++){
        $("#tblSearchOption" + xarrSuffix[xIdx]).toggle(vFlg);
        <%'画像を変更 '%>
        $("#imgSearchOption" + xarrSuffix[xIdx]).attr("alt",  (vFlg ? "検索オプションを閉じる" : "検索オプションを開く"))
                                                .attr("src",  (vFlg ? "<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_CLOSE) %>" : "<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_OPEN) %>"));
    }
    
}

<%'
'************************************************************************
'*  JS関数名    : asSetDateHighlight
'*  機能概要    : 日付の強調表示親処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asSetDateHighlight(){
    var xIdx;
    var xMaxRow = $("#lngRecordCnt").val() - 0;
    for (xIdx = 0; xIdx < xMaxRow; xIdx++){
        asSetDateHighlightOneLine(xIdx);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asSetDateHighlightOneLine
'*  機能概要    : 日付の強調表示子処理（対１行処理）
'*  引数        : vIdx：行番号（0～）
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asSetDateHighlightOneLine(vIdx){
    var xstrMinDate ;
    var xIdx ;
    var xIdxj ;
    var xMax = 4;

    <% '各日付に使うラベルを取得（在庫棚卸は対象外）' %>
    var xarrLabelString = new Array(xMax);
    xarrLabelString[0] = "lblEndDate_Hacchu_";
    <% If apstrWkComType = CON_HONBU Then %>
        xarrLabelString[1] = "lblEndDate_Shokuzai_";
    <% Else %>
        xarrLabelString[1] = "lblEndDate_Kigyo_Shokuzai_";
    <% End If %>
    xarrLabelString[2] = "lblEndDate_Shiire_";
    xarrLabelString[3] = "lblEndDate_Hacchu_Gyotai_";

    <% '日付を取得、強調表示いったんクリア' %>
    var xarrEndDate = new Array(xMax);
    for (xIdx = 0; xIdx < xMax; xIdx++){
        xarrEndDate[xIdx] = $.trim($("#" + xarrLabelString[xIdx] + vIdx).text());
        if (xarrEndDate[xIdx] == "") {
            <% '比較用に未設定は「9999/99/99」で置換' %>
            xarrEndDate[xIdx] = "9999/99/99";
        }
        $("#" + xarrLabelString[xIdx] + vIdx).removeClass("lbl_highlight_red");
    }

    <% '最小日付取得' %>
    xstrMinDate = xarrEndDate[0];
    for (xIdx = 0; xIdx < xMax; xIdx++){
        if (xstrMinDate > xarrEndDate[xIdx]) {
            xstrMinDate = xarrEndDate[xIdx];
        }
    }

    <% '強調設定' %>
    if (xstrMinDate != "9999/99/99"){
        for (xIdx = 0; xIdx < xMax; xIdx++){
            if (xstrMinDate == xarrEndDate[xIdx]){
                $("#" + xarrLabelString[xIdx] + vIdx).addClass("lbl_highlight_red");
            }
        }
    }

}

<%'
'************************************************************************
'*  JS関数名    : asPopupCalender
'*  機能概要    : 座標を調整してのカレンダーの表示
'*  引数        : vObj：カレンダーイメージのオブジェクト
'*              : vDate：対象の日付オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asPopupCalender(vObj, vDate){
    var xPos = $(vObj).offset();
    vDate.top  = xPos.top - 100 ;
    vDate.left = xPos.left - 200 ;
    vDate.showCalendar();
}


<%
'************************************************************************
'*  JS関数名    : afChangeTab
'*  機能概要    : タブ切り替え
'*  引数        : vToTabKey : 遷移先タブのキー（"Shokuzai" or "Gyotai" or "Tenpo"）
'*  備考        : tmf430から流用
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function afChangeTab(vToTabKey) {
    <%' タブ切替処理 %>
    switch (vToTabKey) {
        case "Shokuzai":
            $("#hidKensakuKijunKubun").val("<% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>");
            $("#imgTabShokuzai").attr("src", "<% cwStr(P_CON_IMG_TAB_SHOKUZAI_USED) %>");
            $("#imgTabGyotai").attr("src", "<% cwStr(P_CON_IMG_TAB_GYOTAI_NOUSE) %>");
            $("#imgTabTenpo").attr("src", "<% cwStr(P_CON_IMG_TAB_TENPO_NOUSE) %>");
            $("#idTabShokuzai").css("z-index", 4);
            $("#idTabGyotai").css("z-index", 2);
            $("#idTabTenpo").css("z-index", 1);
            break;
        case "Gyotai":
            $("#hidKensakuKijunKubun").val("<% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %>");
            $("#imgTabShokuzai").attr("src", "<% cwStr(P_CON_IMG_TAB_SHOKUZAI_NOUSE) %>");
            $("#imgTabGyotai").attr("src", "<% cwStr(P_CON_IMG_TAB_GYOTAI_USED) %>");
            $("#imgTabTenpo").attr("src", "<% cwStr(P_CON_IMG_TAB_TENPO_NOUSE) %>");
            $("#idTabShokuzai").css("z-index", 2);
            $("#idTabGyotai").css("z-index", 4);
            $("#idTabTenpo").css("z-index", 1);
            break;
        case "Tenpo":
            $("#hidKensakuKijunKubun").val("<% cwStr(P_CON_DISPLAY_TENPO_BASE) %>");
            $("#imgTabShokuzai").attr("src", "<% cwStr(P_CON_IMG_TAB_SHOKUZAI_NOUSE) %>");
            $("#imgTabGyotai").attr("src", "<% cwStr(P_CON_IMG_TAB_GYOTAI_NOUSE) %>");
            $("#imgTabTenpo").attr("src", "<% cwStr(P_CON_IMG_TAB_TENPO_USED) %>");
            $("#idTabShokuzai").css("z-index", 2);
            $("#idTabGyotai").css("z-index", 1);
            $("#idTabTenpo").css("z-index", 4);
            break;
    }

    $("div.divTabMeisai").hide();
    $("td.cell_tab").removeClass("cell_tab_on, cell_tab_off");
    $("td.cell_tab").addClass("cell_tab_off");
    $("#divTab" + vToTabKey).show();
    $("#idTab" + vToTabKey).removeClass("cell_tab_off");
    $("#idTab" + vToTabKey).addClass("cell_tab_on");
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vlngMode : 0…手動、1…自動（初期表示の自動起動）
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asMeisaiSearch(vlngMode) {
    isModified = false;
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得（初回起動時検索はafAjaxSearch_EscapeSJISのロードが間に合わないため「getDataMap」は使用不可） '%>
    var xDataMap ;
    if (vlngMode == <% cwStr(P_CON_SEARCH_MODE_NORMAL) %>) {
        xDataMap = apKensakuParameter.getDataMap();
        xDataMap["lngGyotaiOptionCount"] = $("#lngGyotaiCdGyotai").children().length;
    }
    else{
        <% If aplngInitTenpoCd_Shokuzai = 0 Then %>
        <% '指定店舗CDが無い場合は食材CD以外の検索条件を規定値として検索する' %>
        xDataMap = {
        strLogName                 : $("#strLogName").val() 
        , hidKensakuKijunKubun     : $("#hidKensakuKijunKubun").val()
        , lngDisplayCount          : $("#lngDisplayCount").val()
        , lngKigyoCd               : "<% cwStr(aplngInitKigyoCd_Shokuzai) %>" 
        , lngGyotaiCd              : "0"
        , lngTenpoCd               : "0"
        , lngKigyoCdGyotai         : "0"
        , lngGyotaiCdGyotai        : "0"
        , lngTenpoCdGyotai         : "0"
        , lngKigyoCdTenpo          : "0"
        , lngGyotaiCdTenpo         : "0"
        , lngTenpoCdTenpo          : "0"
        , strKigyoShokuzaiCd       : $("#strKigyoShokuzaiCd").val()  
        , intSortOrder             : "0"
        , dateKijunDate            : "<% cwStr(Left(apstrKijunDay, 10)) %>"
        , hidSetteiTani_0          : "1"
        , hidSetteiTani_1          : "1"
        , blnEnabledZaiko          : $("#blnEnabledZaiko").val()
        , intHacchuShiire          : "0"
        , chkNoTrade               : "0"
        , intZaikoTanaoroshi       : "0"
        , chkZaikoTanaoroshiZero   : "0"
        , intOBHacchu              : "0"
        , intOBZaiko               : "0"
        , chkTradeOnTenpo          : "0"
        , intFCKubun               : "9"
        }
        <% Else %>
        <% '指定店舗CDがあれば通常通り検索' %>
        xDataMap = {
        strLogName              : $("#strLogName").val() 
        , hidKensakuKijunKubun  : $("#hidKensakuKijunKubun").val()
        , lngDisplayCount       : $("#lngDisplayCount").val()
        , lngKigyoCd            : "<% cwStr(aplngInitKigyoCd_Shokuzai) %>" 
        , lngGyotaiCd           : "<% cwStr(aplngInitGyotaiCd_Shokuzai) %>"
        , lngTenpoCd            : "<% cwStr(aplngInitTenpoCd_Shokuzai) %>"
        , lngKigyoCdGyotai      : "<% cwStr(aplngInitKigyoCd_Gyotai) %>" 
        , lngGyotaiCdGyotai     : "<% cwStr(aplngInitGyotaiCd_Gyotai) %>"
        , lngTenpoCdGyotai      : "<% cwStr(aplngInitTenpoCd_Gyotai) %>"
        , lngKigyoCdTenpo       : "<% cwStr(aplngInitKigyoCd_Tenpo) %>" 
        , lngGyotaiCdTenpo      : "<% cwStr(aplngInitGyotaiCd_Tenpo) %>"
        , lngTenpoCdTenpo       : "<% cwStr(aplngInitTenpoCd_Tenpo) %>"
        , strKigyoShokuzaiCd    : $("#strKigyoShokuzaiCd").val()  
        , intSortOrder          : $("input[name=intSortOrder]:checked").val() 
        , dateKijunDate         : "<% cwStr(Left(apstrKijunDay, 10)) %>"
        , hidSetteiTani_0       : ($("#intSetteiTani_0").prop("checked")) ? 1 : 0
        , hidSetteiTani_1       : ($("#intSetteiTani_1").prop("checked")) ? 1 : 0
        , blnEnabledZaiko       : $("#blnEnabledZaiko").val()
        , intHacchuShiire       : $("input[name=intHacchuShiire]:checked").val() 
        , chkNoTrade            : ($("#chkNoTrade").prop("checked")) ? 1 : 0
        , intZaikoTanaoroshi    : $("input[name=intZaikoTanaoroshi]:checked").val() 
        , chkZaikoTanaoroshiZero: ($("#chkZaikoTanaoroshiZero").prop("checked")) ? 1 : 0
        , intOBHacchu           : $("input[name=intOBHacchu]:checked").val() 
        , intOBZaiko            : $("input[name=intOBZaiko]:checked").val() 
        , chkTradeOnTenpo       : ($("#chkTradeOnTenpo").prop("checked")) ? 1 : 0
        , intFCKubun            : $("input[name=intFCKubun]:checked").val() 
        }
        <% End If %>
        xDataMap["lngGyotaiOptionCount"] = <% cwStr(aplngRequest_GyotaiOptionCount) %>;
    }

    asDebugShowMap(xDataMap, "asMeisaiSearch");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfk00/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        <%'明細Div・コマンドボタンを表示 '%>
        $("#divMeisai").show();
        $("img[name=imgCmdUpdate]").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("lngCurrentPage");
        apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("hidDataCount");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("hidKensakuKijunKubun");
        apMeisaiParameter.addFormDefById("hidKijunDate");
        apMeisaiParameter.addFormDefById("hidEnabledZaiko");
        apMeisaiParameter.addFormDefById("hidKigyoShokuzaiCd");
        apMeisaiParameter.addFormDefById("hidSortOrder");
        apMeisaiParameter.addFormDefById("hidKigyoCd");
        apMeisaiParameter.addFormDefById("hidReuseGyotaiCd");
        apMeisaiParameter.addFormDefById("hidReuseTenpoCd");
        apMeisaiParameter.addFormDefById("hidSetteiTani_0");
        apMeisaiParameter.addFormDefById("hidSetteiTani_1");
        apMeisaiParameter.addFormDefById("hidOutputCondition");
        apMeisaiParameter.addFormDefById("hidSiyoShokuzaiKubun");
        apMeisaiParameter.addFormDefById("hidGyotaiEndSiyoKubun");
        apMeisaiParameter.addFormDefById("hidSiyoShokuzaiKubunTenpo");
        apMeisaiParameter.addFormDefById("hidGyotaiEndSiyoKubunTenpo");
        apMeisaiParameter.addFormDefById("hidKigyoShiiresakiCd");

        apMeisaiParameter.addFormDefById("hidSiyoShokuzaiKubunGyotai");
        apMeisaiParameter.addFormDefById("hidGyotaiEndSiyoKubunGyotai");

        apMeisaiParameter.addFormDefById("hidSiyoShokuzaiKubunShiiresaki");
        apMeisaiParameter.addFormDefById("hidSiyoShokuzaiKubunShiiresakiGyotai");
        apMeisaiParameter.addFormDefById("hidSiyoShokuzaiKubunShiiresakiTenpo");

        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
            apMeisaiParameter.addFormDefById("lngKigyoCode_" + xIdx);
            apMeisaiParameter.addFormDefById("lngGyotaiCode_" + xIdx);
            apMeisaiParameter.addFormDefById("lngTenpoCode_" + xIdx);
            apMeisaiParameter.addFormDefById("strKigyoShokuzaiCode_" + xIdx);
            apMeisaiParameter.addFormDefById("rdoUseOnOff_" + xIdx + "_On");
            apMeisaiParameter.addFormDefById("blnUseOnOffFlag_" + xIdx);
            apMeisaiParameter.addFormDefById("blnUseOnOffFlag_JustBefore_" + xIdx);
            apMeisaiParameter.addFormDefById("dateEndDate_Shokuzai_" + xIdx);
            apMeisaiParameter.addFormDefById("dateEndDate_TenpoShiire_" + xIdx);
            apMeisaiParameter.addFormDefById("dateEndDate_Hacchu_Edit_" + xIdx);
            apMeisaiParameter.addFormDefById("dateEndDate_Hacchu_JustBefore_" + xIdx);
            apMeisaiParameter.addFormDefById("dateEndDate_Hacchu_" + xIdx);
            <% If apblnEnabledZaiko Then %>
            apMeisaiParameter.addFormDefById("dateEndDate_Zaiko_Edit_" + xIdx);
            apMeisaiParameter.addFormDefById("dateEndDate_Zaiko_JustBefore_" + xIdx);
            apMeisaiParameter.addFormDefById("dateEndDate_Zaiko_" + xIdx);
            <% End If %>
        }
        asConsoleLog("明細ParameterObjの初期化完了");
        <% '曜日設定' %>
        apSetEndDate.setWeekName();
        <% '処理割り付け' %>
        $("#dateMeisaiDate_Y, #dateMeisaiDate_M, #dateMeisaiDate_D").change(apSetEndDate.setWeekName);
        <% 'hidden値コピー' %>
        var xstrSuffix = asGetSuffix();
        $("#hidSiyoShokuzaiKubun" + xstrSuffix).val($("#hidSiyoShokuzaiKubun_work").val())
        $("#hidGyotaiEndSiyoKubun" + xstrSuffix).val($("#hidGyotaiEndSiyoKubun_work").val())
        $("#hidSiyoShokuzaiKubunShiiresaki" + xstrSuffix).val($("#hidSiyoShokuzaiKubunShiiresaki_work").val())
        
        <% '食材名補完' %>
        if ($("#strKigyoShokuzaiLabel").text() == "" && $("#hidKensakuKijunKubun").val() - 0 == <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>) {
            $("#strKigyoShokuzaiLabel").text($("#hidShokuzaiNameHokan").val());
        }
        <% '最小日付ハイライト' %>
        asSetDateHighlight();
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write MSG_ERR057 %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    var $xDateY = $("#dateMeisaiDate_Y");
    var $xDateM = $("#dateMeisaiDate_M");
    var $xDateD = $("#dateMeisaiDate_D");
    var xstrDate = $xDateY.val() + "/" + $xDateM.val() + "/" + $xDateD.val();

    <%'入力値を検証する '%>
    if (!afValidateInput_MeisaiSearch()) {
        if (vObj.tagName.toLowerCase() == "select") {
            vObj.value = vObj.prevValue;
        }
        return;
    }
    
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgAllSetting_Hacchu":        <%'取扱終了日（発注・仕入）全終了ボタン'%>
            $("#strSettingAllShoriMode").val("All_Set_Hacchu")
            break;
        case "imgAllClear_Hacchu":          <%'取扱終了日（発注・仕入）全クリアボタン'%>
            $("#strSettingAllShoriMode").val("All_Clear_Hacchu")
            break;
        case "imgAllSetting_Zaiko":         <%'取扱終了日（在庫・棚卸）全終了ボタン'%>
            $("#strSettingAllShoriMode").val("All_Set_Zaiko")
            break;
        case "imgAllClear_Zaiko":           <%'取扱終了日（在庫・棚卸）全クリアボタン'%>
            $("#strSettingAllShoriMode").val("All_Clear_Zaiko")
            break;
        case "imgAllSetting_HacchuZaiko":   <%'取扱終了日（発注仕入・在庫棚卸 両設定）全クリアボタン'%>
            $("#strSettingAllShoriMode").val("All_Set_HacchuZaiko")
            break;
        case "imgAllClear_HacchuZaiko":     <%'取扱終了日（発注仕入・在庫棚卸 両設定）全クリアボタン'%>
            $("#strSettingAllShoriMode").val("All_Clear_HacchuZaiko")
            break;
        case "imgAllSetting_Shokuzai":      <%'取扱終了日（食材）全終了ボタン'%>
            $("#strSettingAllShoriMode").val("All_Set_Shokuzai")
            break;
        case "imgAllClear_Shokuzai":        <%'取扱終了日（食材）全クリアボタン'%>
            $("#strSettingAllShoriMode").val("All_Clear_Shokuzai")
            break;
        case "imgAllEnable":         <%'使用可否全使用可ボタン'%>
            $("#strSettingAllShoriMode").val("All_Enable")
            break;
        case "imgAllDisable":           <%'使用可否全使用不可ボタン'%>
            $("#strSettingAllShoriMode").val("All_Disable")
            break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    <% '検索後にタブ切り替えられてる場合に備え、検索基準区分を前回検索時値へ更新' %>
    $("#hidKensakuKijunKubun").val($("#hidKensakuKijunKubun_work").val())

    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"]        = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"]         = xDataMap["hidCurrentPage"];
    xDataMap["dateKijunDate"]          = xDataMap["hidKijunDate"];
    xDataMap["blnEnabledZaiko"]        = xDataMap["hidEnabledZaiko"];
    xDataMap["strKigyoShokuzaiCd"]     = xDataMap["hidKigyoShokuzaiCd"];
    xDataMap["intSortOrder"]           = xDataMap["hidSortOrder"];
    xDataMap["lngKigyoCd"]             = xDataMap["hidKigyoCd"];
    xDataMap["lngOutputCondition"]     = xDataMap["hidOutputCondition"];
    xDataMap["strSettingAllShoriMode"] = $("#strSettingAllShoriMode").val();
    xDataMap["dateMeisaiDate"] = xstrDate;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divReDisplayArea").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divReDisplayArea"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tmfk00/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（更新前ＤＢチェック付き）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.8 新規作成(No.17_020 発注締不正データ防止完全対応（s-14）) by 藤本
'************************************************************************
%>
function asUpdate_Meisai() {

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["blnEnabledZaiko"]     = xDataMap["hidEnabledZaiko"];

    asDebugShowMap(xDataMap, "asUpdate_Meisai");

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "kensakuAjax_meisaiCheck"
        ,url        : "../tmfk00/kensakuAjax_meisaiCheck.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <% '直前値(_JustBefore_)をCallbackで更新しておく' %>
            asUpdateMeisai_JustBeforeValue();

        	switch(json.lngResultCode){
        	case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:        	
        		asUpdate_Meisai_Main();
        		break;
        	case <% cwStr(P_CON_RESULT_CODE_USED_GYOTAITENPO) %>:
        	case <% cwStr(P_CON_RESULT_CODE_USED_SHOKUZAI) %>:                    
        	    if(confirm(json.strResultMessage)){ 	
        	        asUpdate_Meisai_Main();
        	    }else{
        	        afAjaxWaitHide();
        	    }
        	    break;
        	case <% cwStr(P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO) %>:
        	case <% cwStr(P_CON_RESULT_CODE_ENDDATE_SHOKUZAI) %>:         
        	case <% cwStr(P_CON_RESULT_CODE_EXISTS_HACCHU_MISHIME_DATA) %>:         
        	    alert(json.strResultMessage);
        	    afAjaxWaitHide();
        	    break;
        	default:
	            <%' エラー '%>
	            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
	            <%' 検索条件入力部非表示化 '%>
	            asToggleDivKensaku(false);
                afAjaxWaitHide();
        		break;
        	}
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            <%' 検索条件入力部非表示化 '%>
            asToggleDivKensaku(false);
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
        }
    });
    
}

<%'
'************************************************************************
'*  JS関数名    : asUpdateMeisai_JustBeforeValue
'*  機能概要    : 直前値(_JustBefore_)の更新
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(新規作成) by 藤本
'************************************************************************
%>
function asUpdateMeisai_JustBeforeValue(){
    for (var xIdx = 0; xIdx < $("#lngRecordCnt").val() - 0; xIdx++) {
        if ($("#rdoUseOnOff_" + xIdx + "_On").prop("checked") == true){
            $("#blnUseOnOffFlag_JustBefore_" + xIdx).val(false);
        }
        else{
            $("#blnUseOnOffFlag_JustBefore_" + xIdx).val(true);
        }
        $("#dateEndDate_Hacchu_JustBefore_" + xIdx).val($("#dateEndDate_Hacchu_Edit_" + xIdx).val() + "");
        <% If apblnEnabledZaiko Then %>
            $("#dateEndDate_Zaiko_JustBefore_" + xIdx).val($("#dateEndDate_Zaiko_Edit_" + xIdx).val() + "");
        <% End If %>
    }
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai_Main
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*  更新履歴    : Rev 17.9.8 No.17_020 発注締不正データ防止完全対応（s-14）(関数名をasUpdate_Meisai_Mainへ変更) by 藤本
'************************************************************************
%>
function asUpdate_Meisai_Main() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strKigyoShokuzaiCd"]  = xDataMap["hidKigyoShokuzaiCd"];
    xDataMap["lngGyotaiCd"]         = xDataMap["hidReuseGyotaiCd"];
    xDataMap["lngTenpoCd"]          = xDataMap["hidReuseTenpoCd"];
    xDataMap["blnEnabledZaiko"]     = xDataMap["hidEnabledZaiko"];
    asDebugShowMap(xDataMap, "asUpdate_Meisai_Main");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asUpdate_Meisai_Main"
        ,url        : "../tmfk00/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidUpdateResult").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' 更新完了 '%>
                    asShowMessage("<% Response.Write MSG_INF003 %>");
                    break;
                case <% cwStr(G_CON_RESULT_CODE_UPDATED_OTHER) %>:
                    <%' 他ユーザ更新あり '%>
                    asShowMessage("<% Response.Write MSG_ERR052 %>");
                    break;
                case <% cwStr(P_CON_RESULT_CODE_USED_GYOTAITENPO)%>:
                    <%' 使用実績あり（業態、店舗） '%>
                    asShowMessage("<% Response.Write P_CON_RESULT_MESSAGE_BASE & P_CON_RESULT_MESSAGE_USED_GYOTAITENPO %>");
                    $("#divMeisai").show();
                    break;
                case <% cwStr(P_CON_RESULT_CODE_USED_SHOKUZAI)%>:
                    <%' 使用実績あり（食材） '%>
                    asShowMessage("<% Response.Write P_CON_RESULT_MESSAGE_BASE & P_CON_RESULT_MESSAGE_USED_SHOKUZAI %>");
                    $("#divMeisai").show();
                    break;
                case <% cwStr(P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO) %>:
                    <%' 最終発注仕入あり（業態、店舗） '%>
                    asShowMessage("<% Response.Write P_CON_RESULT_MESSAGE_BASE & P_CON_RESULT_MESSAGE_ENDDATE_GYOTAITENPO %>");
                    $("#divMeisai").show();
                    break;
                case <% cwStr(P_CON_RESULT_CODE_ENDDATE_SHOKUZAI) %>:
                    <%' 最終発注仕入あり（食材） '%>
                    asShowMessage("<% Response.Write P_CON_RESULT_MESSAGE_BASE & P_CON_RESULT_MESSAGE_ENDDATE_SHOKUZAI %>");
                    $("#divMeisai").show();
                    break;
                case <% cwStr(P_CON_RESULT_CODE_SHONIN_ERROR) %>:
                    <% '食材取扱終了日設定における未承認エラー' %>
                    asShowMessage("<% Response.Write MSG_INF003 & P_CON_RESULT_MESSAGE_SHONIN_ERROR %>");
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    asShowMessage("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage("<% Response.Write MSG_ERR057 %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}


<%
'************************************************************************
'*  JS関数名    : asSetEndDate
'*  機能概要    : 取扱終了日の設定
'*  引数        : vObj         : 押下ボタンオブジェクト
'*              : vIdx         : INDEX
'*              : vNoAlertFlag : 確認メッセージ非表示フラグ（規定値:False）
'*              : vMessage     : 両設定ボタン処理時のメッセージ（規定値:""）※この引数に値が渡されているとき、セット処理は飛ばす
'*  備考        : TMFG40の同名処理をコピーして新規作成
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asSetEndDate(vObj, vIdx, vNoAlertFlag, vMessage) {
    isModified = true;
    var xstrDate = "9999/99/99";
    var $xDateY = $("#dateMeisaiDate_Y");
    var $xDateM = $("#dateMeisaiDate_M");
    var $xDateD = $("#dateMeisaiDate_D");
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var xType;
    var xMulti;
    var xAll;
    var xArrayIdx = [];
    var xIdx;
    var xTarget = asGetMessageTarget(vObj);
    var xNoAlertFlag = vNoAlertFlag == undefined ? false : vNoAlertFlag;
    var xMessage = vMessage == undefined ? "" : vMessage;
    var xIsBothSetting = xMessage !== "";

    switch (vObj.name) {
        case "imgAllSetting_Hacchu":
            xType = "Hacchu"
            xMulti = true;
            xAll = true;
            for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
                if ($("#imgSettingEndDate_Hacchu_Set_" + xIdx).css("display") == "inline"){
                    xArrayIdx.push(xIdx);
                }
            }
            break;
        case "imgPageSetting_Hacchu":
            xType = "Hacchu"
            xMulti = true;
            xAll = false;
            for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
                if ($("#imgSettingEndDate_Hacchu_Set_" + xIdx).css("display") == "inline"){
                    xArrayIdx.push(xIdx);
                }
            }
            break;
        case "imgSettingEndDate_Hacchu_Set":
            xType = "Hacchu"
            xMulti = false;
            xAll = false;
            xArrayIdx.push(vIdx);
            break;
        case "imgAllSetting_Zaiko":
            xType = "Zaiko"
            xMulti = true;
            xAll = true;
            for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
                if ($("#imgSettingEndDate_Zaiko_Set_" + xIdx).css("display") == "inline"){
                    xArrayIdx.push(xIdx);
                }
            }
            break;
        case "imgPageSetting_Zaiko":
            xType = "Zaiko"
            xMulti = true;
            xAll = false;
            for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
                if ($("#imgSettingEndDate_Zaiko_Set_" + xIdx).css("display") == "inline"){
                    xArrayIdx.push(xIdx);
                }
            }
            break;
        case "imgSettingEndDate_Zaiko_Set":
            xType = "Zaiko"
            xMulti = false;
            xAll = false;
            xArrayIdx.push(vIdx);
            break;
    }

    <%'取扱終了日：日付妥当性チェック・大小比較チェック'%>
	if (cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
	    xstrDate = $xDateY.val() + "/" + $xDateM.val() + "/" + $xDateD.val();
	} else {
		return false;
    }
    var xRequireConfirm = false;
    for (var i in xArrayIdx) {
        xIdx = xArrayIdx[i];
        if (xMulti && xType === "Hacchu" && $("#dateEndDate_Hacchu_Edit_" + xIdx).val() !== "") {
            continue;
        }
        if (xMulti && xType === "Zaiko" && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() !== "") {
            continue;
        }
        switch (xType) {
            case "Hacchu":
                break;
            case "Zaiko":
                <% If apstrWkComType = CON_TENPO Then %>
	            if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === "" && $("#dateEndDate_Shokuzai_" + xIdx).val() === "9999/99/99" && $("#dateEndDate_TenpoShiire_" + xIdx).val() === "9999/99/99"){
	                alert("取扱終了日（発注・仕入）、取扱終了日（食材ﾏｽﾀ）、取引終了日（店舗仕入先ﾏｽﾀ）が設定されていないため、在庫の取扱終了日は設定できません");
	                return false;
	            } else {
		            var xMinDate
                    if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() != ""){
                        xMinDate = $("#dateEndDate_Hacchu_Edit_" + xIdx).val();
                    } else {
                        if ($("#dateEndDate_Shokuzai_" + xIdx).val() < $("#dateEndDate_TenpoShiire_" + xIdx).val()){
                            xMinDate = $("#dateEndDate_Shokuzai_" + xIdx).val();
                        } else {
                            xMinDate = $("#dateEndDate_TenpoShiire_" + xIdx).val();
                        }
                    }
                    if (xstrDate < xMinDate) {
                        alert("取扱終了日（発注・仕入）、取扱終了日（食材ﾏｽﾀ）、取引終了日（店舗仕入先ﾏｽﾀ）のいずれかより未来の日付を指定してください")
                        return false;
                    }
                }
                <% End If %>
            }
        }

    if (($("#hidKensakuKijunKubun").val() - 0 == <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %> || (!xAll && xMulti)) && xstrDate > $("#strMaxShokuzaiEndDate").val()) {
        alert("「取扱終了日(食材ﾏｽﾀ)」より未来の日付です");
        return;
    }

    for (var i in xArrayIdx) {
        xIdx = xArrayIdx[i];
        if (xMulti && xType === "Hacchu" && $("#dateEndDate_Hacchu_Edit_" + xIdx).val() !== "") {
            continue;
        }
        if (xMulti && xType === "Zaiko" && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() !== "") {
            continue;
        }

        var xTempDate1 = $.trim($("#lblEndDate_Shokuzai_" + xIdx).text());
        var xTempDate2 = $.trim($("#lblEndDate_Kigyo_Shokuzai_" + xIdx).text());
        xTempDate1 = xTempDate1 === "" ? "9999/99/99" : xTempDate1;
        xTempDate2 = xTempDate2 === "" ? "9999/99/99" : xTempDate2;
        var xMinDate = xTempDate1 < xTempDate2 ? xTempDate1 : xTempDate2;
        if (!xAll && !xMulti) {
            if (xstrDate > xMinDate) {
                alert("「取扱終了日(食材ﾏｽﾀ)」より未来の日付です");
                return;
            }
        }

        <% If apblnEnabledZaiko Then '発注＞在庫はNG' %>
        <% 'xNoAlertFlag = True の場合はメッセージ生成処理をスキップ' %>
        if (!xNoAlertFlag) {
            switch (xType) {
                case "Hacchu":
                    <% '★ 以下条件を満たして確認メッセージがセットされるパターンは運用上発生し得ないが、念のため残しておく ★' %>
                    if ((xstrDate > $("#dateEndDate_Zaiko_Edit_" + xIdx).val() && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() != "") ||
                        (xAll && xstrDate > $("#dateMinEndDate_Zaiko").val() && $("#dateMinEndDate_Zaiko").val() != "")) {
                            switch (vObj.name) {
                                case "imgAllSetting_Hacchu":
                                case "imgPageSetting_Hacchu":
                                    xMessage = xTarget.targetType + "の" + xTarget.thisColName + "を設定します。\n";
                                    xMessage = xMessage + xTarget.thisColName + "が" + xTarget.anotherColName + "より未来の日付となる行がありますが、";
                                    xMessage = xMessage + xTarget.anotherColName + "を" + xTarget.thisColName + "と同じ日に変更しますか？\n";
                                    if ($("#hidKensakuKijunKubun").val() - 0 != <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>) {
                                        xMessage = xMessage + "※設定する終了日付が、食材自体の終了日より未来の日付の場合は、設定対象外となります。";
                                    }
                                    break;
                                case "imgSettingEndDate_Hacchu_Set":
                                    xMessage = xTarget.thisColName + "が" + xTarget.anotherColName + "より未来の日付です。";
                                    xMessage = xMessage + xTarget.anotherColName + "を" + xTarget.thisColName + "と同じ日に変更しますか？";
                                    break;
                            }
                        }
                    break;
                case "Zaiko":
                    if (($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === "" && !xIsBothSetting) ||
                        ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() != "" && xstrDate < $("#dateEndDate_Hacchu_Edit_" + xIdx).val())){
                        switch (vObj.name) {
                            case "imgPageSetting_Zaiko":
                            case "imgAllSetting_Zaiko":
                                if (!xIsBothSetting) {
                                    xMessage = xTarget.targetType + "の" + xTarget.thisColName + "を設定します。\n";
                                    xMessage = xMessage + xTarget.anotherColName + "が未設定、または"
                                } else {
                                    xMessage = xTarget.targetType + "の取扱終了日（発注・仕入／在庫・棚卸）を設定します。\n";
                                }
                                xMessage = xMessage + xTarget.thisColName + "が" + xTarget.anotherColName + "より過去の日付となる行がありますが、";
                                xMessage = xMessage + xTarget.anotherColName + "を" + xTarget.thisColName + "と同じ日に変更しますか？\n";
                                if ($("#hidKensakuKijunKubun").val() - 0 != <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>) {
                                    xMessage = xMessage + "※設定する終了日付が、食材自体の終了日より未来の日付の場合は、設定対象外となります。";
                                }
                                break;
                            case "imgSettingEndDate_Zaiko_Set":
                                if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === ""){
                                    xMessage = xTarget.anotherColName + "が未設定です。"
                                    xMessage = xMessage + xTarget.anotherColName + "も" + xTarget.thisColName + "と同じ日に変更しますか？";
                                } else {
                                    xMessage = xTarget.thisColName + "が、" + xTarget.anotherColName + "より過去の日付です。"
                                    xMessage = xMessage + xTarget.anotherColName + "も" + xTarget.thisColName + "と同じ日に変更しますか？";
                                }
                                break;
                        }
                    }
                break;
            }
        }
        <% End If %>
    }
	if (xMessage === ""){
	    <% '全終了の場合は表示外ページの情報も考慮する' %>
	    if (xAll && xType === "Zaiko" && (($("#blnExistsEmptyEndDate_Hacchu").val() === "true" && !xIsBothSetting) ||
            ($("#dateMaxEndDate_Hacchu").val() != "" && xstrDate < $("#dateMaxEndDate_Hacchu").val()))) {
            if (!xIsBothSetting) {
                xMessage = xTarget.targetType + "の" + xTarget.thisColName + "を設定します。\n";
                xMessage = xMessage + xTarget.anotherColName + "が未設定、または"
            } else {
                xMessage = xTarget.targetType + "の取扱終了日（発注・仕入／在庫・棚卸）を設定します。\n";
            }
            xMessage = xMessage + xTarget.thisColName + "が" + xTarget.anotherColName + "より過去の日付となる行がありますが、";
            xMessage = xMessage + xTarget.anotherColName + "を" + xTarget.thisColName + "と同じ日に変更しますか？\n";
            if ($("#hidKensakuKijunKubun").val() - 0 != <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>) {
                xMessage = xMessage + "※設定する終了日付が、食材自体の終了日より未来の日付の場合は、設定対象外となります。";
            }
	    }
        <% '全終了/ページ内の場合は、必ずメッセージ表示' %>
        if ((xAll || xMulti) && xMessage === "" && !xNoAlertFlag) {
            xMessage = xTarget.targetType + "の" + xTarget.thisColName + "を設定します。よろしいですか？\n";
            if ($("#hidKensakuKijunKubun").val() - 0 != <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>) {
                xMessage = xMessage + "※設定する終了日付が、食材自体の終了日より未来の日付の場合は、設定対象外となります。";
            }
        }
    }

	<%'確認メッセージ'%>
	if (xMessage != "" && (!xNoAlertFlag || xMessage !== vMessage)){
	    if (!confirm(xMessage)) return false;
	}
	
    <% '両設定のときは一旦メッセージ表示のみで終了' %>
	if (xIsBothSetting) return true;

    <%'設定処理'%>
    if (xAll) {
        <% '更新・再描画' %>
        asReDisplay_MeisaiSearch(vObj);
    } else {
        for (var i in xArrayIdx) {
            xIdx = xArrayIdx[i];
            var xSet_Hacchu = false;
            var xSet_Zaiko = false;
            var xTempDate1 = $.trim($("#lblEndDate_Shokuzai_" + xIdx).text());
            var xTempDate2 = $.trim($("#lblEndDate_Kigyo_Shokuzai_" + xIdx).text());
            xTempDate1 = xTempDate1 === "" ? "9999/99/99" : xTempDate1;
            xTempDate2 = xTempDate2 === "" ? "9999/99/99" : xTempDate2;
            var xMinDate = xTempDate1 < xTempDate2 ? xTempDate1 : xTempDate2;
            if (!xMulti || (xstrDate <= xMinDate)) {
                switch (xType) {
                    case "Hacchu":
                        if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === "" && $("#imgSettingEndDate_Hacchu_Set_" + xIdx).css("display") == "inline") {
                            xSet_Hacchu = true;
                            <% If apblnEnabledZaiko Then %>
				            if (xstrDate > $("#dateEndDate_Zaiko_Edit_" + xIdx).val() && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() != "") {
				                xSet_Zaiko = true;
				            }
                            <% End If %>
                            }
                        break;
                    case "Zaiko":
                        if ($("#dateEndDate_Zaiko_Edit_" + xIdx).val() === "") {
                            xSet_Zaiko = true;
                            if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() === ""){
                                xSet_Hacchu = true;
                            }
                            if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() != "" && xstrDate < $("#dateEndDate_Hacchu_Edit_" + xIdx).val()){
                                xSet_Hacchu = true;
                            }				
                        }
                        break;
                }
                if (xSet_Hacchu) {
                    $("#dateEndDate_Hacchu_Edit_" + xIdx).val(xstrDate);
                    $("#lblEndDate_Hacchu_" + xIdx).text(xstrDate);
                    $("#imgSettingEndDate_Hacchu_Set_" + xIdx).hide();
                    $("#imgSettingEndDate_Hacchu_Clear_" + xIdx).show();
                    $("#tdEndDate_Hacchu_" + xIdx).toggleClass("cell_field_orange", (xstrDate != $("#dateEndDate_Hacchu_" + xIdx).val()));
                    asUpdateEndDateGyotai(xIdx, "Hacchu");
                }
                if (xSet_Zaiko) {
                    $("#dateEndDate_Zaiko_Edit_" + xIdx).val(xstrDate);
                    $("#lblEndDate_Zaiko_" + xIdx).text(xstrDate);
                    $("#imgSettingEndDate_Zaiko_Set_" + xIdx).hide();
                    $("#imgSettingEndDate_Zaiko_Clear_" + xIdx).show();
                    $("#tdEndDate_Zaiko_" + xIdx).toggleClass("cell_field_orange", (xstrDate != $("#dateEndDate_Zaiko_" + xIdx).val()));
                    asUpdateEndDateGyotai(xIdx, "Zaiko");
                }
                <% '両設定のボタン表示制御' %>
                asVisibleSettingEndDateHacchuZaiko(xIdx)
                <% '日付チェックによる背景色制御' %>
                asCheckEndDateOneLine(xIdx);
                <% '１行おわったら日付強調処理' %>
                asSetDateHighlightOneLine(xIdx) ;
            }
        }
    }
        return true;
}

<%
'************************************************************************
'*  JS関数名    : asClearEndDate
'*  機能概要    : 取扱終了日のクリア
'*  引数        : vObj         : 押下ボタンオブジェクト
'*              : vIdx         : INDEX
'*              : vNoAlertFlag : 確認メッセージ非表示フラグ（規定値:False）
'*  備考        : TMFG40の同名処理をコピーして新規作成
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asClearEndDate(vObj, vIdx, vNoAlertFlag) {
    isModified = true;
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var xType;
    var xMulti;
    var xAll;
    var xArrayIdx = [];
    var xIdx;
    var xTarget = asGetMessageTarget(vObj);
    var xNoAlertFlag = vNoAlertFlag == undefined ? false : vNoAlertFlag;

    <% '対象の取得' %>
    switch (vObj.name) {
        <% '全クリア（発注・仕入）' %>
        case "imgAllClear_Hacchu":
        xType = "Hacchu";
        xMulti = true;
        xAll  = true;
        for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
            if ($("#imgSettingEndDate_Hacchu_Clear_" + xIdx).css("display") == "inline"){
                xArrayIdx.push(xIdx);
            }
        }
        break;
        <% 'ページ内クリア（発注・仕入）' %>
        case "imgPageClear_Hacchu":
        xType = "Hacchu";
        xMulti = true;
        xAll  = false;
        for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
            if ($("#imgSettingEndDate_Hacchu_Clear_" + xIdx).css("display") == "inline"){
                xArrayIdx.push(xIdx);
            }
        }
        break;
        <% 'クリア（発注・仕入）' %>
        case "imgSettingEndDate_Hacchu_Clear":
        xType = "Hacchu";
        xMulti = false;
        xAll  = false;
        xArrayIdx.push(vIdx);
        break;
        <% '全クリア（在庫・棚卸）' %>
        case "imgAllClear_Zaiko":
        xType = "Zaiko";
        xMulti = true;
        xAll  = true;
        for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
            if ($("#imgSettingEndDate_Zaiko_Clear_" + xIdx).css("display") == "inline"){
                xArrayIdx.push(xIdx);
            }
        }
        break;
        <% 'ページ内クリア（在庫・棚卸）' %>
        case "imgPageClear_Zaiko":
        xType = "Zaiko";
        xMulti = true;
        xAll  = false;
        for (xIdx = 0; xIdx < xlngRecordCnt; xIdx++) {
            if ($("#imgSettingEndDate_Zaiko_Clear_" + xIdx).css("display") == "inline"){
                xArrayIdx.push(xIdx);
            }
        }
        break;
        <% 'クリア（在庫・棚卸）' %>
        case "imgSettingEndDate_Zaiko_Clear":
        xType = "Zaiko";
        xMulti = false;
        xAll  = false;
        xArrayIdx.push(vIdx);
        break;
    }

    var xFallThrough = false;

    <% 'メッセージの設定' %>
    var xMessage = ""
    for (var i in xArrayIdx) {
        xIdx = xArrayIdx[i];
        <% '日付無し行はスキップ' %>
        if (xMulti && xType === "Hacchu" && $("#dateEndDate_Hacchu_Edit_" + xIdx).val() == "") {
            continue;
        }
        if (xMulti && xType === "Zaiko" && $("#dateEndDate_Zaiko_Edit_" + xIdx).val() == "") {
            continue;
        }

        <% 'ここまで来た時点でクリア対象有りは確定' %>
        switch (vObj.name) {
            case "imgAllClear_Hacchu":
            case "imgPageClear_Hacchu":
            case "imgAllClear_Zaiko":
            case "imgPageClear_Zaiko":
                xMessage = xTarget.targetType + "の" + xTarget.thisColName + "をクリアします。よろしいですか？";
                break;
            default:
                xMessage = "設定された日付をクリアしてよろしいですか？";
                break;
        }
	    
        <% '特殊メッセージの設定（発注の場合、同行の在庫に日付がセットされていればクリアするか確認）' %>
        <% If apblnEnabledZaiko Then %>
        if (xType == "Hacchu") {
            if ($("#dateEndDate_Zaiko_Edit_" + xIdx).val() !== "" || (xAll && $("#blnExistsSettingEndDate_Zaiko").val() === "true")){
                if (vObj.name == "imgAllClear_Hacchu" || vObj.name == "imgPageClear_Hacchu") {
                    xMessage = xTarget.targetType + "の" + xTarget.thisColName + "をクリアします。\n"
                    xMessage = xMessage + xTarget.anotherColName + "が設定されている行がありますが、" + xTarget.anotherColName + "もクリアしますか？";
                    break;
                }
                else if (vObj.name == "imgSettingEndDate_Hacchu_Clear") {
                    xMessage = xTarget.anotherColName + "が設定されています。" + xTarget.anotherColName + "もクリアしますか？";
                    break;
                }
            }
        }
        <% Else %>
        <% '在庫対象でない場合は、対象がみつかった時点でメッセージ設定のループを抜ける' %>
        break;

        <% End If %>
    }

    <%'確認メッセージ'%>
	if (xMessage === ""){
	    <% '全クリアの場合は表示外ページの情報も考慮する' %>
        if (xAll && xType === "Hacchu") {
            if ($("#blnExistsSettingEndDate_Zaiko").val() === "true") {
                xMessage = xTarget.targetType + "の" + xTarget.thisColName + "をクリアします。\n"
                xMessage = xMessage + xTarget.anotherColName + "が設定されている行がありますが、" + xTarget.anotherColName + "もクリアしますか？";
            }
        }
        <% '全クリアの場合は必ずメッセージ表示' %>
        if (xMessage === "") {
            xMessage = xTarget.targetType + "の" + xTarget.thisColName + "をクリアします。よろしいですか？";
        }
    }

    if (!xNoAlertFlag) {
        if (!confirm(xMessage)) return false;
    }

    <%'クリア処理'%>
    if (xAll) {
        <% '更新・再描画' %>
        asReDisplay_MeisaiSearch(vObj);
    } else {
        for (var i in xArrayIdx) {
	        xIdx = xArrayIdx[i];
	        var xSet_Hacchu = false;
	        var xSet_Zaiko = false;
	        switch (xType) {
	            case "Hacchu":
	                if ($("#dateEndDate_Hacchu_Edit_" + xIdx).val() !== "" && $("#imgSettingEndDate_Hacchu_Clear_" + xIdx).css("display") == "inline") {
	                    xSet_Hacchu = true;
	                    <% If apblnEnabledZaiko Then %>
				        if ($("#dateEndDate_Zaiko_Edit_" + xIdx).val() !== "" && $("#imgSettingEndDate_Zaiko_Clear_" + xIdx).css("display") == "inline") {
				            xSet_Zaiko = true;
				        }
	                    <% End If %>
	                }
	                break;
	            case "Zaiko":
	                if ($("#dateEndDate_Zaiko_Edit_" + xIdx).val() !== "" && $("#imgSettingEndDate_Zaiko_Clear_" + xIdx).css("display") == "inline") {
	                    xSet_Zaiko = true;
	                }
	                break;
	        }
	        if (xSet_Hacchu) {
	            $("#dateEndDate_Hacchu_Edit_" + xIdx).val("");
	            $("#lblEndDate_Hacchu_" + xIdx).text("");
	            $("#imgSettingEndDate_Hacchu_Set_" + xIdx).show();
	            $("#imgSettingEndDate_Hacchu_Clear_" + xIdx).hide();
	            $("#tdEndDate_Hacchu_" + xIdx).toggleClass("cell_field_orange", ("" != $("#dateEndDate_Hacchu_" + xIdx).val()));
	            asUpdateEndDateGyotai(xIdx, "Hacchu");
	        }
	        if (xSet_Zaiko) {
	            $("#dateEndDate_Zaiko_Edit_" + xIdx).val("");
	            $("#lblEndDate_Zaiko_" + xIdx).text("");
	            $("#imgSettingEndDate_Zaiko_Set_" + xIdx).show();
	            $("#imgSettingEndDate_Zaiko_Clear_" + xIdx).hide();
	            $("#tdEndDate_Zaiko_" + xIdx).toggleClass("cell_field_orange", ("" != $("#dateEndDate_Zaiko_" + xIdx).val()));
	            asUpdateEndDateGyotai(xIdx, "Zaiko");
	        }            
            <% '両設定のボタン表示制御' %>
            asVisibleSettingEndDateHacchuZaiko(xIdx)
            <% '日付チェックによる背景色制御' %>
            asCheckEndDateOneLine(xIdx);
	        <% '１行おわったら日付強調処理' %>
            asSetDateHighlightOneLine(xIdx) ;
        }
    }
        return true;
}

<%
'************************************************************************
'*  JS関数名    : asSettingBothEndDate
'*  機能概要    : 発注仕入・在庫棚卸 両設定ボタン押下時処理
'*  引数        : vObj         : 押下ボタンオブジェクト
'*              : vIdx         : INDEX
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asSettingBothEndDate(vObj, vIdx) {
    var xTarget = asGetMessageTarget(vObj);
    var xMessage

    <% '確認メッセージ' %>
    switch (vObj.name) {
        case "imgSettingEndDate_HacchuZaiko_Set":
            xMessage = "";
            break;
        case "imgSettingEndDate_HacchuZaiko_Clear":
            xMessage = xTarget.thisColName + "をクリアします。よろしいですか？";
            break;
        case "imgAllSetting_HacchuZaiko":
        case "imgPageSetting_HacchuZaiko":
            xMessage = xTarget.targetType + "の" + xTarget.thisColName + "を設定します。よろしいですか？\n";
            if ($("#hidKensakuKijunKubun").val() - 0 != <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>) {
                xMessage = xMessage + "※設定する終了日付が、食材自体の終了日より未来の日付の場合は、設定対象外となります。";
            }
            break;
        case "imgAllClear_HacchuZaiko":
        case "imgPageClear_HacchuZaiko":
            xMessage = xTarget.targetType + "の" + xTarget.thisColName + "をクリアします。よろしいですか？";
            break;
    }

    switch(vObj.name) {
        case "imgAllSetting_HacchuZaiko":
            <% '全終了ボタンは確認メッセージ表示→ワーク更新→再描画' %>
            if (!asSetEndDate($("#imgAllSetting_Hacchu").get(0), undefined, true, xMessage)) return;
            if (!asSetEndDate($("#imgAllSetting_Zaiko").get(0), undefined, false, xMessage)) return;
            <% 'エラーが無ければセット処理' %>
            asReDisplay_MeisaiSearch(vObj);
            break;
        case "imgAllClear_HacchuZaiko":
            <% '全クリアボタンはワーク更新→再描画' %>
            if (xMessage != "") {
                if (!confirm(xMessage)) return;
            }
            asReDisplay_MeisaiSearch(vObj);
            break;

        case "imgPageSetting_HacchuZaiko":
            <% '発注仕入→在庫棚卸の順にページ内設定' %>
            if (!asSetEndDate($("#imgPageSetting_Hacchu").get(0), undefined, true, xMessage)) return;
            if (!asSetEndDate($("#imgPageSetting_Zaiko").get(0), undefined, false, xMessage)) return;
            <% 'エラーが無ければセット処理' %>
            asSetEndDate($("#imgPageSetting_Hacchu").get(0), undefined, true);
            asSetEndDate($("#imgPageSetting_Zaiko").get(0), undefined, true);
            break;

        case "imgPageClear_HacchuZaiko":
            <% '在庫棚卸→発注仕入の順にページ内クリア' %>
            if (xMessage != "") {
                if (!confirm(xMessage)) return;
            }
            if (!asClearEndDate($("#imgPageClear_Zaiko").get(0), undefined, true)) return;
            if (!asClearEndDate($("#imgPageClear_Hacchu").get(0), undefined, true)) return;
            break;

        case "imgSettingEndDate_HacchuZaiko_Set":
            <% '発注仕入→在庫棚卸の順に設定' %>
            if (!asSetEndDate($("#imgSettingEndDate_Hacchu_Set_" + vIdx).get(0), vIdx, true, xMessage)) return;
            if (!asSetEndDate($("#imgSettingEndDate_Zaiko_Set_" + vIdx).get(0), vIdx, false, xMessage)) return;
            <% 'エラーが無ければセット処理' %>
            asSetEndDate($("#imgSettingEndDate_Hacchu_Set_").get(0), undefined, true);
            asSetEndDate($("#imgSettingEndDate_Zaiko_Set_").get(0), undefined, true);
            break;

        case "imgSettingEndDate_HacchuZaiko_Clear":
            <% '在庫棚卸→発注仕入の順にクリア' %>
            if (xMessage != "") {
                if (!confirm(xMessage)) return;
            }
            if (!asClearEndDate($("#imgSettingEndDate_Zaiko_Clear_" + vIdx).get(0), vIdx, true)) return;
            if (!asClearEndDate($("#imgSettingEndDate_Hacchu_Clear_" + vIdx).get(0), vIdx, true)) return;
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : asUpdateEndDateGyotai
'*  機能概要    : 業態配下の店舗レコードについて、取扱終了日（業態）の値を更新する
'*  引数        : vIdx  : INDEX
'*              : vtype : "Hacchu" または "Zaiko"
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asUpdateEndDateGyotai(vIdx, vType){
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var xdateEndDateGyotai = vType == "Hacchu" ? $("#dateEndDate_Hacchu_Edit_" + vIdx).val() : $("#dateEndDate_Zaiko_Edit_" + vIdx).val();

    <% '業態レコードでなければ' %>
    if ( $("#lngTenpoCode_" + vIdx).val() - 0 != 0 ){
        return;
    }

    for (var xIdx = vIdx + 1; xIdx < xlngRecordCnt; xIdx++) {
        <% '次の業態レコードに行き着いたら、その時点で終了' %>
        if ( $("#lngTenpoCode_" + xIdx).val() - 0 == 0 ){
            break;
        }

        <% '取扱終了日（業態）の更新' %>
        switch(vType) {
            case "Hacchu":
                $("#dateEndDate_Hacchu_Gyotai_" + xIdx).val(xdateEndDateGyotai);
                break;
            case "Zaiko":
                $("#dateEndDate_Zaiko_Gyotai_" + xIdx).val(xdateEndDateGyotai);
                break;
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeNoUseOrUse_All
'*  機能概要    : 使用選択設定の一括設定
'*  引数        : vObj : 押下ボタンオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asChangeNoUseOrUse_All(vObj) {
    isModified = true;
    var $xTarget;
    var xTarget = asGetMessageTarget(vObj);

    switch(vObj.name) {
        case "imgPageEnable":
            if (!confirm(xTarget.targetType + "で食材を使用可にします。よろしいですか？")) return;
            $xTarget = $(".rdoUseOnOff_On:enabled");
            break;
        case "imgPageDisable":
            if (!confirm(xTarget.targetType + "のうち食材の使用実績がない" + xTarget.targetName + "で食材を使用不可にします。よろしいですか？")) return;
            $xTarget = $(".rdoUseOnOff_Off:enabled");
            break;
        default:
            if (vObj.name === "imgAllEnable") {
                if (!confirm(xTarget.targetType + "で食材を使用可にします。よろしいですか？")) return;
            } else {
                if (!confirm("食材の使用実績がない" + xTarget.targetType + "で食材を使用不可にします。よろしいですか？")) return;
            }
            <% '更新・再描画' %>
            asReDisplay_MeisaiSearch(vObj);
            return;
    }
    $xTarget.each(function(){
        $(this).trigger("click");
    })
}

<%
'************************************************************************
'*  JS関数名    : asSettingEndDate_Shokuzai
'*  機能概要    : 食材の取扱終了日一括設定
'*  引数        : vObj : 押下ボタンオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asSettingEndDate_Shokuzai(vObj) {
    isModified = true;
    var xMode;
    var $xDateY = $("#dateMeisaiDate_Y");
    var $xDateM = $("#dateMeisaiDate_M");
    var $xDateD = $("#dateMeisaiDate_D");

    <%'取扱終了日：日付妥当性チェック・大小比較チェック（クリアの場合は不要）'%>
	if (vObj.name === "imgAllSetting_Shokuzai") {
	    if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
	        return;
	    }
    }

    switch(vObj.name) {
        case "imgAllSetting_Shokuzai":
            if (!confirm("食材の取扱終了日を設定します。よろしいですか？")) return;
            xMode = "set";
            break;
        case "imgAllClear_Shokuzai":
            if (!confirm("食材の取扱終了日をクリアします。よろしいですか？")) return;
            xMode = "clear";
            break;
    }

    <% '更新・再描画' %>
    asReDisplay_MeisaiSearch(vObj);
}

<%
'************************************************************************
'*  JS関数名    : asChangeNoUseOrUse_Gyotai
'*  機能概要    : 業態の使用不可切替
'*  引数        : vIdx      : INDEX
'*              : vblnNoUse : TRUE:使用不可（へ切替）、FALSE：使用可（へ切替）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asChangeNoUseOrUse_Gyotai(vObj, vIdx, vblnNoUse){
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var xlngGyotaiCd  = $("#lngGyotaiCode_" + vIdx).val();
    var xlngTenpoCd   = $("#lngTenpoCode_" + vIdx).val();
    var xIdx ;
    for (xIdx = vIdx; xIdx < xlngRecordCnt; xIdx++) {
        <% '２レコード目以降で店舗CDが「０」の場合、その時点で終了' %>
        if ( $("#lngTenpoCode_" + xIdx).val() - 0 == 0 && xIdx > vIdx ){
            break;
        }

        <% '各「店舗レコード」にもっている「業態」のONOFF情報を更新' %>
        $("#blnUseOnOffFlag_Gyotai_" + xIdx).val(vblnNoUse);

        <% '当該項目が「使用不可」であればスキップ' %>
        if ($("#rdoUseOnOff_" + xIdx + "_Off").prop("checked") && vblnNoUse == false){
            continue;
        }

        <% '日付のところのボタン表示有無' %>
        if (vblnNoUse == false){
            if ($("#lblEndDate_Hacchu_" + xIdx).text() != "") {
                $("#imgSettingEndDate_Hacchu_Clear_" + xIdx).show();
            }
            else {
                $("#imgSettingEndDate_Hacchu_Set_" + xIdx).show();
            }
            if ($("#lblEndDate_Zaiko_" + xIdx).text() != "") {
                $("#imgSettingEndDate_Zaiko_Clear_" + xIdx).show();
            }
            else {
                $("#imgSettingEndDate_Zaiko_Set_" + xIdx).show();
            }
        }
        else{
            $("#imgSettingEndDate_Hacchu_Set_" + xIdx).hide();
            $("#imgSettingEndDate_Hacchu_Clear_" + xIdx).hide();
            $("#imgSettingEndDate_Zaiko_Set_" + xIdx).hide();
            $("#imgSettingEndDate_Zaiko_Clear_" + xIdx).hide();
        }

        <% '両設定のボタン表示制御' %>
        asVisibleSettingEndDateHacchuZaiko(xIdx)
        
        <% 'グレー彩色' %>
        asToggleOneLineCellGray(xIdx, vblnNoUse);

    }
}


<%
'************************************************************************
'*  JS関数名    : asChangeNoUseOrUse_Tenpo
'*  機能概要    : 店舗の使用不可切替
'*  引数        : vIdx      : INDEX
'*              : vblnNoUse : TRUE:使用不可（へ切替）、FALSE：使用可（へ切替）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asChangeNoUseOrUse_Tenpo(vObj, vIdx, vblnNoUse){
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var xlngGyotaiCd = $("#lngGyotaiCode_" + vIdx).val();
    var xIdx ;
    var xblnGyotaiNoUse

    <% '「業態」のデータを探す' %>
    xblnGyotaiNoUse = false;
    for (xIdx = vIdx; xIdx >= 0; xIdx--) {
        if ($("#lngTenpoCode_" + xIdx).val() - 0 == 0){
            xblnGyotaiNoUse = $("#rdoUseOnOff_" + xIdx + "_Off").prop("checked");
            xblnGyotaiNoUse = xblnGyotaiNoUse === undefined ? false : xblnGyotaiNoUse;
            break;
        }
    }
    <% '「業態」のデータ（同一行内の「非表示」ラベル(trueのときだけ上書き)' %>
    if ($("#blnUseOnOffFlag_Gyotai_" + vIdx).val() + "" == "True"){
        xblnGyotaiNoUse = true; 
    }

    <% '日付のところのボタン表示有無' %>
    if (vblnNoUse == false){
        <% '表示するのは、業態が「使用可」のときのみ' %>
        if (xblnGyotaiNoUse == false){
            if ($("#lblEndDate_Hacchu_" + vIdx).text() != "") {
                $("#imgSettingEndDate_Hacchu_Clear_" + vIdx).show();
            }
            else {
                $("#imgSettingEndDate_Hacchu_Set_" + vIdx).show();
            }
            if ($("#lblEndDate_Zaiko_" + vIdx).text() != "") {
                $("#imgSettingEndDate_Zaiko_Clear_" + vIdx).show();
            }
            else {
                $("#imgSettingEndDate_Zaiko_Set_" + vIdx).show();
            }
        }
    }
    else{
        $("#imgSettingEndDate_Hacchu_Set_" + vIdx).hide();
        $("#imgSettingEndDate_Hacchu_Clear_" + vIdx).hide();
        $("#imgSettingEndDate_Zaiko_Set_" + vIdx).hide();
        $("#imgSettingEndDate_Zaiko_Clear_" + vIdx).hide();
    }

    if ($("#imgSettingEndDate_Hacchu_Set_" + vIdx).is(":visible") || $("#imgSettingEndDate_Zaiko_Set_" + vIdx).is(":visible")) {
        $("#imgSettingEndDate_HacchuZaiko_Set_" + vIdx).show();
    } else {
        $("#imgSettingEndDate_HacchuZaiko_Set_" + vIdx).hide();
    }
    if ($("#imgSettingEndDate_Hacchu_Clear_" + vIdx).is(":visible") || $("#imgSettingEndDate_Zaiko_Clear_" + vIdx).is(":visible")) {
        $("#imgSettingEndDate_HacchuZaiko_Clear_" + vIdx).show();
    } else {
        $("#imgSettingEndDate_HacchuZaiko_Clear_" + vIdx).hide();
    }

    <% '両設定のボタン表示制御' %>
    asVisibleSettingEndDateHacchuZaiko(vIdx)

    <% 'グレー彩色（業態が「使用不可」のときにはグレー解除はしない）' %>
    if (xblnGyotaiNoUse && vblnNoUse == false){

    }
    else {
        asToggleOneLineCellGray(vIdx, vblnNoUse);
    }

}

<%'
'************************************************************************
'*  JS関数名    : asToggleVisibleSettingEndDateHacchuZaiko
'*  機能概要    : 発注仕入・在庫棚卸 両設定 明細行ごとのボタン表示のトグル
'*  引数        : vIdx      : 指定行Idx
'*  備考        : 
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asVisibleSettingEndDateHacchuZaiko(vIdx){
    if ($("#imgSettingEndDate_Hacchu_Set_" + vIdx).is(":visible") || $("#imgSettingEndDate_Zaiko_Set_" + vIdx).is(":visible")) {
        $("#imgSettingEndDate_HacchuZaiko_Set_" + vIdx).show();
    } else {
        $("#imgSettingEndDate_HacchuZaiko_Set_" + vIdx).hide();
    }
    if ($("#imgSettingEndDate_Hacchu_Clear_" + vIdx).is(":visible") || $("#imgSettingEndDate_Zaiko_Clear_" + vIdx).is(":visible")) {
        $("#imgSettingEndDate_HacchuZaiko_Clear_" + vIdx).show();
    } else {
        $("#imgSettingEndDate_HacchuZaiko_Clear_" + vIdx).hide();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asCheckEndDateOneLine
'*  機能概要    : 1行に対して取扱終了日付のチェックを行い、結果によって背景色の制御を行う
'*  引数        : vIdx      : 指定行Idx
'*  備考        : 
'*  更新履歴    : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asCheckEndDateOneLine(vIdx){
    <% '値が存在しなければ空文字をセットする' %>
    var xdateHacchu_Edit
    var xdateHacchu_Gyotai
    var xdateZaiko_Edit
    var xdateZaiko_Gyotai
    var xdateShokuzai
    var xCheck
    var xstrSystemDate = $("#dateSystemDate").val();
    var xlngRecordCnt  = $("#lngRecordCnt").val() - 0;

    <% '業態レコードでなければループ不要' %>
    if ( $("#lngTenpoCode_" + vIdx).val() - 0 != 0 ){
        xlngRecordCnt = vIdx + 1;
    }

    for (var xIdx = vIdx; xIdx < xlngRecordCnt; xIdx++) {
        xCheck = true;
        xdateHacchu_Edit   = $("#dateEndDate_Hacchu_Edit_" + xIdx).val() || "";
        xdateHacchu_Gyotai = $("#dateEndDate_Hacchu_Gyotai_" + xIdx).val() || "";
        xdateZaiko_Edit    = $("#dateEndDate_Zaiko_Edit_" + xIdx).val() || "";
        xdateZaiko_Gyotai  = $("#dateEndDate_Zaiko_Gyotai_" + xIdx).val() || "";
        xdateShokuzai      = $("#dateEndDate_Shokuzai_" + xIdx).val() || "";

        <% '次の業態レコードに行き着いたらループ終了' %>
        if ( $("#lngTenpoCode_" + xIdx).val() - 0 == 0 && xIdx > vIdx ){
            break;
        }

        <% '発注終了日、在庫終了日が設定されている かつ ともに昨日以前の日付であれば ＮＧ' %>
        if ((xdateHacchu_Edit != "" && xdateZaiko_Edit != "" && xdateHacchu_Edit < xstrSystemDate && xdateZaiko_Edit < xstrSystemDate) ||
            (xdateHacchu_Gyotai != "" && xdateZaiko_Gyotai != "" && xdateHacchu_Gyotai < xstrSystemDate && xdateZaiko_Gyotai < xstrSystemDate)) {
                xCheck = false;
            }

        <% '在庫終了日、食材終了日が設定されている かつ ともに昨日以前の日付であればＮＧ' %>
        if ((xdateZaiko_Edit != "" && xdateShokuzai != "" && xdateZaiko_Edit < xstrSystemDate && xdateShokuzai < xstrSystemDate) ||
            (xdateZaiko_Gyotai != "" && xdateShokuzai != "" && xdateZaiko_Gyotai < xstrSystemDate && xdateShokuzai < xstrSystemDate)) {
                xCheck = false;
            }

        <% '日付チェックフラグの更新' %>
        $("#blnCanUseFlag_DateCheck_" + xIdx).val(xCheck ? "true" : "false");

        if (xCheck) {
        <% 'チェックＯＫの場合、使用可否設定が「使用可」であれば背景色を元に戻す' %>
            var xUsable = !$("#rdoUseOnOff_" + xIdx + "_Off").prop("checked");
            xUsable = xUsable === undefined ? true : xUsable;
            if (xUsable) {
                asToggleOneLineCellGray(xIdx, false);
            }
        } else {
        <% 'チェックＮＧの場合、設定によらず背景色をグレーにする' %>
            asToggleOneLineCellGray(xIdx, true);
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asToggleOneLineCellGray
'*  機能概要    : 1行に対する「cell_field_gray」のトグル
'*  引数        : vIdx      : 指定行Idx
'*              : vblnNoUse : TRUE:使用不可（へ切替）、FALSE：使用可（へ切替）
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asToggleOneLineCellGray(vIdx, vblnNoUse){
    <% '日付チェックによって使用不可となっている行は背景色をグレーから元に戻さない' %>
    if (vblnNoUse || $("#blnCanUseFlag_DateCheck_" + vIdx).val() == "true") {
        $("#tdGyotaiCdName_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdKigyoShokuzaiCd_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdKigyoShokuzaiName_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdGyotaiUseOnOff_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdUseOnOff_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_HacchuZaiko_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_Hacchu_Gyotai_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_Hacchu_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_Zaiko_Gyotai_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_Zaiko_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_Shokuzai_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_Kigyo_Shokuzai_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdEndDate_Shiiresaki_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdDetail_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdShiiresaki_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdTenpoCd_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdTenpoName_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdGyotaiCd_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
        $("#tdGyotaiName_" + vIdx).toggleClass("cell_field_gray", vblnNoUse);
    }
}

<%
'******
'*----- 企業SELECT選択のJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asGetShokuzaiSetteiShokuzai
'*  機能概要    : 対象企業の食材設定を取得する（食材版）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 初期ロード時にタブ選択でSuffixが決まらないため、入口関数を分岐
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asGetShokuzaiSetteiShokuzai(){
    $("#strKigyoShokuzaiLabel").text("");
    asGetShokuzaiSettei("");
}
<%'
'************************************************************************
'*  JS関数名    : asGetShokuzaiSetteiGyotai
'*  機能概要    : 対象企業の食材設定を取得する（業態版）
'*  引数        : なし
'*  備考        : 初期ロード時にタブ選択でSuffixが決まらないため、入口関数を分岐
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asGetShokuzaiSetteiGyotai(){
    asGetShokuzaiSettei("Gyotai");
}
<%'
'************************************************************************
'*  JS関数名    : asGetShokuzaiSetteiTenpo
'*  機能概要    : 対象企業の食材設定を取得する（店舗版）
'*  引数        : なし
'*  備考        : 初期ロード時にタブ選択でSuffixが決まらないため、入口関数を分岐
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asGetShokuzaiSetteiTenpo(){
    asGetShokuzaiSettei("Tenpo");
}
<%'
'************************************************************************
'*  JS関数名    : asGetShokuzaiSettei
'*  機能概要    : 対象企業の食材設定を取得する
'*  引数        : vstrSuffix：Suffix文字
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asGetShokuzaiSettei(vstrSuffix){

    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , lngKigyoCd            : $("#lngKigyoCd" + vstrSuffix).val()
    }
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asGetShokuzaiSettei");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asGetShokuzaiSettei"
        ,url        : "../tmfk00/getShokuzaiSettei_ajax.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <% 'hiddenに値をもたせておく（エラーチェック時に使用する）' %>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                $("#hidSiyoShokuzaiKubun" + vstrSuffix).val(json.lngSiyoShokuzaiKubun);
                $("#hidGyotaiEndSiyoKubun" + vstrSuffix).val(json.lngGyotaiEndSiyoKubun);
            }
            else {
                asShowMessage(json.strResultMessage);
                $("#hidSiyoShokuzaiKubun" + vstrSuffix).val(-1);
                $("#hidGyotaiEndSiyoKubun" + vstrSuffix).val(-1);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupConfirmLayer
'*  機能概要    : 変更前後確認レイヤ表示(ajax)
'*  引数        : vKigyoCd         ：対象の企業CD
'*              : vGyotaiCd        ：対象の業態CD
'*              : vKigyoShokuzaiCd ：対象の企業食材CD
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'************************************************************************
%>
function asOpenPopupConfirmLayer(vKigyoCd, vGyotaiCd, vKigyoShokuzaiCd){
    cfOpenPopup("divConfirmLayer", 0 , 0);
    <% 'レイヤの中身をいったん非表示' %>
    $("#divMain_Confirm").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' メッセージクリア '%>
    $("#spanMessage_Confirm").html("");
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["argKigyoCd"]  = vKigyoCd;
    xDataMap["argGyotaiCd"]  = vGyotaiCd;
    xDataMap["argKigyoShokuzaiCd"]  = vKigyoShokuzaiCd;
    xDataMap["blnEnabledZaiko"]     = xDataMap["hidEnabledZaiko"];
    asDebugShowMap(xDataMap, "asOpenPopupConfirmLayer")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divVariableField"
        ,name       : "asOpenPopupConfirmLayer"
        ,url        : "../tmfk00/openPopupConfirmLayer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asOpenPopupConfirmLayer_success
        ,error      : asOpenPopupConfirmLayer_error
        ,complete   : asOpenPopupConfirmLayer_complete
});
}

function asOpenPopupConfirmLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidOpenPopupResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <% '詳細レイヤ表示時は直前値が更新されないため、Callbackで更新しておく' %>
            asUpdateMeisai_JustBeforeValue();
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMain_Confirm").show();

            asConsoleLog("明細ParameterObjの初期化：なし");
            break;
        case <% cwStr(0) %>:
            <% '完了' %>
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_Confirm("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Confirm("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Confirm("<% Response.Write MSG_ERR057 %>");
            break;
    }
}

function asOpenPopupConfirmLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Confirm("<% Response.Write MSG_ERR057 %>");
    }
function asOpenPopupConfirmLayer_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Confirm
'*  機能概要    : 指定メッセージを表示する（複写レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asShowMessage_Confirm(vMessage) {
    $("#spanMessage_Confirm").html(vMessage);
    $("#idMessageBlock_Confirm").show();
    afAjaxWaitHide();
}
// -->
</script>
<%
End Sub

%>

