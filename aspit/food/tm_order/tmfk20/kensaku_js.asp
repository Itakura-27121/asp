<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 22.6.8   V2A9-488 トーホー様買掛システム（1次フェーズ）店舗毎単価対応 by 廣瀬
'*              : Rev 24.5.24  V2A9-984 店舗価格マスタの機能追加（s-1291） 新規作成 by 川上
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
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
		Call csIncludeKigyoShokuzaiSearchHeader_tmfk20_Param(False, agblnDebugMode)
	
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
        Call csIncludeKigyoShokuzaiSearchHeader_tmfk20_Shiiresaki(false, agblnDebugMode)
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
var apLayerParameter;
var apKijunDate;
var apKijunDateGyotai;
var apKijunDateTenpo;

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter  = cfCreateParameterObj();
    apLayerParameter   = cfCreateParameterObj("frmKensaku");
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
            asMeisaiSearch(<% cwStr(P_CON_SEARCH_MODE_SEARCH) %>);
            break;
        case "imgCmdDownload":    <%'『ダウンロード』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            asSaveCookies();

            <%'検索実行 '%>
            asMeisaiSearch(<% cwStr(P_CON_SEARCH_MODE_DONWLOAD) %>);
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgSearchOption":    <%' 検索オプション '%>
        case "imgSearchOptionGyotai": 
        case "imgSearchOptionTenpo":  
            asChangeSearchOptionDisplay();
            break;
        case "imgCmdOBMaster":
            asLocationHrefCommand("tmf260");
            break;
        case "imgCmdShokuzaiShonin":
            asLocationHrefCommandForPhp("tmf420");
            break;
        case "imgCmdGyoshaShokuzai":
            asLocationHrefCommandForPhp("TMF490");
            break;
        case "imgCmdKigyoShokuzai":
            asLocationHrefCommandForPhp("tmf480");
            break;
        case "imgCmdEndDaySettei":
            asLocationHrefCommandTMFK00();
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
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
        case "imgResetGyotai": 
        case "imgResetTenpo":  
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgRefresh_DetailLayer":          <%'『詳細表示レイヤの再表示』ボタン'%>
            asRefresh_DetailLayer() ;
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

    <% 'その他処理のバインド' %>
    $("#lngKigyoCd").change(asGetShokuzaiSetteiShokuzai);
    $("#lngKigyoCdGyotai").change(asGetShokuzaiSetteiGyotai);
    $("#lngKigyoCdTenpo").change(asGetShokuzaiSetteiTenpo);

    $("#intOBHacchuGyotai_0, #intOBHacchuGyotai_1, #intOBHacchuGyotai_2").change(asChangeDisabled_OBSelectBox_Suffix);
    $("#intOBZaikoGyotai_0, #intOBZaikoGyotai_1, #intOBZaikoGyotai_2").change(asChangeDisabled_OBSelectBox_Suffix);
    $("#intOBHacchuTenpo_0, #intOBHacchuTenpo_1, #intOBHacchuTenpo_2").change(asChangeDisabled_OBSelectBox_Suffix);
    $("#intOBZaikoTenpo_0, #intOBZaikoTenpo_1, #intOBZaikoTenpo_2").change(asChangeDisabled_OBSelectBox_Suffix);

    <%'表示初期化処理 '%>
    asInitialize(false);
    <%'自動表示処理 '%>
    asExecuteImmediate(<% cwStr(P_CON_SEARCH_MODE_SEARCH) %>);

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
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
%>
function asInitialize(vResetFlg) {

    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
        <%'ウィンドウ位置戻し'%>
        $(window).scrollTop(0);
    }

    <%'クッキー値の適用 '%>
    asLoadCookies(vResetFlg);
    
    <%'タブの切替'%>
    if (!vResetFlg) {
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
    }

    <%'表示制御 '%>
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdDownload]").show();
        <% If aplngRequest_StartMode = P_CON_START_MODE_NORMAL Then %>
            $("img[name=imgCmdOBMaster]").show();
            $("img[name=imgCmdEndDaySettei]").show();
            <% If apstrWkComType = CON_HONBU Then %>
                $("img[name=imgCmdKigyoShokuzai]").show();
                $("img[name=imgCmdGyoshaShokuzai]").hide();
                $("img[name=imgCmdShokuzaiShonin]").show();
            <% Else %>
                $("img[name=imgCmdKigyoShokuzai]").hide();
                $("img[name=imgCmdGyoshaShokuzai]").show();
                $("img[name=imgCmdShokuzaiShonin]").hide();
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

    <% 'OBセレクトボックスの非活性制御' %>
    asChangeDisabled_OBSelectBox_Init();
}

<%
'************************************************************************
'*  JS関数名    : asSaveCookies
'*  機能概要    : Cookie値の保存
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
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
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asLoadCookies(vResetFlg){

    <% 'リクエストパラメタ有り時は、ロードしないものあり' %>
    <% If Request.QueryString.Count = 0 Then %>
    
        <% '検索基準区分（タブの選択）のリセットは、初回起動のみでリセットボタン時はやらない' %>
        if (!vResetFlg) {
            <% '検索基準区分のクッキー値読み込みは企業食材コードが渡ってきていない場合にのみ行う(企業食材コードが渡ってきていれば既定値である"食材基準"での検索となる)' %>
            <% If apstrRequest_KigyoShokuzaiCd = "" Then %>
                $("#hidKensakuKijunKubun").val(csLoadCookie("hidKensakuKijunKubun", <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>));
            <% End If %>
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

    <%'共通'%>
    if (csLoadCookie("hidSearchOptionDisplay", "none") == "none"){
        asToggleSearchOptionRun(false);
    }else{
        asToggleSearchOptionRun(true);
    }

    <%'食材基準'%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", "15"));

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
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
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
            if (!afValidateInput_BaseGyotaiOrTenpo()) {
                return false ;
            }
            break;
        case <% cwStr(P_CON_DISPLAY_TENPO_BASE) %> - 0 :
            if (!afValidateInput_BaseGyotaiOrTenpo()) {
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
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function afValidateInput_BaseShokuzai(){

    <%'食材指定：必須チェック'%>
	if ($("#strKigyoShokuzaiCd").val() == "") {
	    if ($("#strSiiresakiCd").val() == "" && $("#strGyoshaShokuzaiCd").val() == ""){
	        alert("食材を選択してください");
	        return false;
	    }
	}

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
'*  JS関数名    : afValidateInput_BaseGyotaiOrTenpo
'*  機能概要    : 入力検索条件を検証する（業態基準か店舗基準の検索）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function afValidateInput_BaseGyotaiOrTenpo(){
    
    var xstrSuffix = asGetSuffix();

    <% '業態選択整合性チェック' %>
    <% If apstrWkComType = CON_SIIRE Then %>
    if (xstrSuffix == "Gyotai") {
        if($("#hidSiyoShokuzaiKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_SIYO_SHOKUZAI_KUBUN_TENPO) %> && $("#hidGyotaiEndSiyoKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_GYOTAIBASE_SEARCH_CANNOT_USE) %> ) {
            alert("指定した企業では業態基準の設定はできません");
            return false ;
        }
    }
    <% End If %>
    <%'基準日：日付妥当性チェック '%>
	var $xDateY = $("#dateKijunDate" + xstrSuffix + "_Y");
    var $xDateM = $("#dateKijunDate" + xstrSuffix + "_M");
    var $xDateD = $("#dateKijunDate" + xstrSuffix + "_D");
    if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
        return false;
    }

    <%'仕入先名：必須チェック'%>
    <% If apstrWkComType = CON_HONBU Then %>
	if ($("#lngShiiresakiCd" + xstrSuffix).val() == null) {
        alert("仕入先名を選択してください");
        return false;
    }
	<% End If %>

    <%'OB：必須チェック'%>
    if ($("#lngHacchuBunruiCd" + xstrSuffix).prop("disabled") == false){
        if ($("#lngHacchuBunruiCd" + xstrSuffix).val() == null) {
            alert("オーダーブックを選択してください");
            return false;
        }
    }

    <%'食材CDFROM,TO,大小'%>
    var $xObjShokuzaiFrom = $("#strKigyoShokuzaiCdFrom" + xstrSuffix);
    var $xObjShokuzaiTo   = $("#strKigyoShokuzaiCdTo" + xstrSuffix);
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
    var $xObjShokuzaiName = $("#strKigyoShokuzaiName" + xstrSuffix);
    if (!cfValidateZenkakuLength_jQueryObj($xObjShokuzaiName, 50)) {
        return false;
    }
    cfValidateSQL_jQueryObj($xObjShokuzaiName); 

    return true ;
}


<%
'************************************************************************
'*  JS関数名    : asLocationHrefCommand
'*  機能概要    : コマンド部からの画面遷移（汎用）
'*  引数        : vstrTargetPG：PG名（拡張子なし）
'*  戻り値      : 無し
'*  備考        : フォルダが「tm_order」にないPGの場合は追加処理が必要
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asLocationHrefCommand(vstrTargetPG){
    var xstrTargetFolder = "tm_order";
    var xstrFixURL = "../../../food/";
    var xstrDefault = "default.asp";
    var xstrStartKubun = "hidStartKubun=3";     <% '次画面で「コマンド部表示」のために使う区分' %>

    location.href = xstrFixURL + xstrTargetFolder + "/" + vstrTargetPG + "/" + xstrDefault + "?" + xstrStartKubun;
}

<%
'************************************************************************
'*  JS関数名    : asLocationHrefCommandForPhp
'*  機能概要    : コマンド部からの画面遷移（PHP画面への遷移専用）
'*  引数        : vstrTargetPG：PG名（拡張子なし）
'*  戻り値      : 無し
'*  備考        : 機能区分が「master」でないPGの場合は追加処理が必要
'*  更新履歴    : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asLocationHrefCommandForPhp(vstrTargetPG){
    location.href = "<%= LOAD_MAPPATH_2 %>/food/master/" + vstrTargetPG;
}

<%
'************************************************************************
'*  JS関数名    : asLocationHrefCommandTMFK00
'*  機能概要    : コマンド部からの画面遷移（tmfk00専用）
'*  引数        : vstrTargetPG：PG名（拡張子なし）
'*  戻り値      : 無し
'*  備考        : フォルダが「tm_order」にないPGの場合は追加処理が必要
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asLocationHrefCommandTMFK00(){
    var xstrSuffix = asGetSuffix();

    var xstrFixURL = "../tmfk00/default.asp?";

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

    if ($("#hidKensakuKijunKubun").val() - 0 == <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>){
        if ($("#strKigyoShokuzaiCd").val() + "" == "" && $("#strKigyoShokuzaiLabel").text() + "" != "" ){
           <% '企業食材CDが空の食材は、確認表示' %>
            if (!confirm("<% cwStr(P_CON_MSG_NOTEXIST_KIGYO_MASTER) %>")) {
                return true;
            }
        }
    }

    if ($("#hidKensakuKijunKubun").val() - 0 == <% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %>){
        if ($("#hidSiyoShokuzaiKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_SIYO_SHOKUZAI_KUBUN_TENPO) %> && $("#hidGyotaiEndSiyoKubun" + xstrSuffix).val() - 0 == <% cwStr(P_CON_GYOTAIBASE_SEARCH_CANNOT_USE) %>){
            if (confirm("<% cwStr(P_CON_MSG_GYOTAI_CANNOT_USE) %>")) {
                xstrKensakuKijunKubun = "hidKensakuKijunKubun=" + <% cwStr(P_CON_DISPLAY_TENPO_BASE) %>;
            }
            else {
                return false;
            }
        }
    }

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
'*  JS関数名    : asOpenNewWindowTMFK00
'*  機能概要    : 食材終了設定（tmfk00）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowTMFK00(vIdx){

    if ($("#strKigyoShokuzaiCode_" + vIdx ).val() + "" == ""){
        <% '企業食材CDが空の食材は、確認表示' %>
        if (!confirm("<% cwStr(P_CON_MSG_NOTEXIST_KIGYO_MASTER) %>")) {
            return true;
        }
    }

    if (apWindowTMFK00 != null && !apWindowTMFK00.closed) {

        apWindowTMFK00.close();
    }

    frmOpenTMFK00.hidKensakuKijunKubun.value    = 1;    <% '食材基準' %>
    frmOpenTMFK00.hidKigyoCd.value              = $("#lngKigyoCode_" + vIdx).val() - 0;
    frmOpenTMFK00.hidKigyoShokuzaiCd.value      = $("#strKigyoShokuzaiCode_" + vIdx ).val();
    frmOpenTMFK00.hidGyotaiCd.value             = $("#lngGyotaiCode_" + vIdx ).val() - 0;
    frmOpenTMFK00.hidTenpoCd.value              = $("#lngTenpoCode_Hyojijun_" + vIdx ).val() - 0;
    frmOpenTMFK00.hidGyotaiOptionCount.value    = $("#lngGyotaiCdGyotai").children().length;
    frmOpenTMFK00.hidSearchExecuteFlg.value     = 1;    <% '検索あり' %>

    <% 'TMFK00の前画面のIDを渡す（TMFK20側での二重起動防止のため）' %>
    frmOpenTMFK00.hidPopupMotoMotoId.value  = $("#hidPopupMotoId").val().toUpperCase();

    apWindowTMFK00
    = window.open("../../../food/common_t/vbs_null.asp"
				    , "WindowTMFK00"
				    , apPopUpStyle);
    frmOpenTMFK00.hidStartMode.value = 2;
    frmOpenTMFK00.submit();
}

<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMF430
'*  機能概要    : 企業食材マスタ（tmf430）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>

function asOpenNewWindowTMF430(vIdx){

    if ($("#hidPopupMotoId").val().toUpperCase() == "TMF430"){
        alert("企業食材マスタは既に開かれています。起動済みの画面をご利用ください。");
        return false;
    }

    if (apWindowTMF430 != null && !apWindowTMF430.closed) {
        apWindowTMF430.close();
    }

    frmOpenTMF430.hidKigyoCd.value          = $("#lngKigyoCode_" + vIdx).val() - 0;
    frmOpenTMF430.hidKigyoShokuzaiCd.value  = $("#strKigyoShokuzaiCode_" + vIdx ).val();
    frmOpenTMF430.hidPopupMotoId.value      = "TMFK20";
    if ($("#lngShokuzaiID_" + vIdx).val() - 0 == 0) {
        <% '半製品の場合' %>
        frmOpenTMF430.hidShoriMode.value        = 3;        <% '半製品' %>
        frmOpenTMF430.hidReadOnly.value         = 0;        <% '通常' %>
    }
    else{
        <% '半製品でない場合' %>
        frmOpenTMF430.hidShiiresakiCd.value     = $("#lngShiiresakiCode_" + vIdx ).val();
        frmOpenTMF430.hidGyoshaShokuzaiCd.value = $("#strGyoshaShokuzaiCode_" + vIdx ).val();
        frmOpenTMF430.hidShokuzaiId.value       = $("#lngShokuzaiID_" + vIdx).val();

        if ($("#lngApprovalStatus_" + vIdx).val() - 0 == <% cwStr(P_CON_APPROVAL_STATUS_APPROVE) %>) {
            <% '承認済み食材' %>
            frmOpenTMF430.hidShokuzaiStatus.value   = 5;
            frmOpenTMF430.hidShoriMode.value        = 2;        <% '食材' %>
            frmOpenTMF430.hidReadOnly.value         = 0;        <% '通常' %>
        }
else if ( ($("#lngApprovalStatus_" + vIdx).val() - 0 == <% cwStr(P_CON_APPROVAL_STATUS_NEW) %>) || ($("#lngApprovalStatus_" + vIdx).val() - 0 == <% cwStr(P_CON_APPROVAL_STATUS_UPDATE) %>) ||
          ($("#lngApprovalStatus_" + vIdx).val() - 0 == <% cwStr(P_CON_APPROVAL_STATUS_1ST_APPROVE_NEW) %>) || ($("#lngApprovalStatus_" + vIdx).val() - 0 == <% cwStr(P_CON_APPROVAL_STATUS_1ST_APPROVE_UPD) %>) ||
          ($("#lngApprovalStatus_" + vIdx).val() - 0 == <% cwStr(P_CON_APPROVAL_STATUS_REJECT_1ST_APPROVE_NEW) %>) || ($("#lngApprovalStatus_" + vIdx).val() - 0 == <% cwStr(P_CON_APPROVAL_STATUS_REJECT_1ST_APPROVE_UPD) %>) ) {
            <% '未承認食材' %>
            frmOpenTMF430.hidTankaFlg.value         = 0;        <% '未使用項目' %>
            frmOpenTMF430.hidReadOnly.value         = 0;        <% '通常' %>
            frmOpenTMF430.hidShoriMode.value        = 1;        <% '食材承認' %>
        }
    }

    apWindowTMF430
	= window.open("../../../food/common_t/vbs_null.asp"
				    , "WindowTMF430"
				    , apPopUpStyle);
    frmOpenTMF430.hidStartMode.value = 2;
    frmOpenTMF430.submit();
}

<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMF210
'*  機能概要    : 業者食材マスタ（TMF210）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowTMF210(vIdx){

    if ($("#hidPopupMotoId").val().toUpperCase() == "TMF210"){
        alert("業者食材マスタは既に開かれています。起動済みの画面をご利用ください。");
        return false;
    }

    if (apWindowTMF210 != null && !apWindowTMF210.closed) {
        apWindowTMF210.close();
    }

    frmOpenTMF210.shokuzaiId.value       = $("#lngShokuzaiID_" + vIdx).val();
    frmOpenTMF210.shoriMode.value           = 2;

    apWindowTMF210
    = window.open("../../../food/common_t/vbs_null.asp"
                , "WindowRegistTMF210"
                , apPopUpStyle);
    frmOpenTMF210.hidStartMode.value = 2;
    frmOpenTMF210.submit();
}

<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMFA20
'*  機能概要    : OBマスタ（tmfa20）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowTMFA20(vIdx){
    if (apWindowTMFA20 != null && !apWindowTMFA20.closed) {
        apWindowTMFA20.close();
    }

    frmOpenTMFA20.hidOB_KigyoCd.value       = $("#lngKigyoCode_" + vIdx).val();
    frmOpenTMFA20.hidOB_KsyokuzaiCd.value   = $("#strKigyoShokuzaiCode_" + vIdx).val();

    apWindowTMFA20
    = window.open("../../../food/common_t/vbs_null.asp"
                , "WindowTMFA20"
                , apPopUpStyle);
    frmOpenTMFA20.hidStartMode.value = 2;
    frmOpenTMFA20.submit();
}

<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMF400
'*  機能概要    : 企業仕入先マスタ（tmf400）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowTMF400(vIdx){
    if (apWindowTMF400 != null && !apWindowTMF400.closed) {
        apWindowTMF400.close();
    }

    apWindowTMF400
    = window.open("../../../food/common_t/vbs_null.asp"
                , "WindowTMF400"
                , apPopUpStyle);
    frmOpenTMF400.hidStartMode.value = 2;
    frmOpenTMF400.submit();
}

<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMF350
'*  機能概要    : 店舗仕入先選択（tmf350）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowTMF350(vIdx){
    if (apWindowTMF350 != null && !apWindowTMF350.closed) {
        apWindowTMF350.close();
    }

    apWindowTMF350
    = window.open("../../../food/common_t/vbs_null.asp"
                , "WindowTMF350"
                , apPopUpStyle);
    frmOpenTMF350.hidStartMode.value = 2;
    frmOpenTMF350.submit();
}


<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMFG20
'*  機能概要    : 店舗価格マスタ（tmfG20）の新規画面での起動
'*  引数        : vIdx：画面表示のIndex
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asOpenNewWindowTMFG20(vIdx){
    if (apWindowTMFG20 != null && !apWindowTMFG20.closed) {
        apWindowTMFG20.close();
    }

    apWindowTMFG20
    = window.open("../../../food/common_t/vbs_null.asp"
                , "WindowTMFG20"
                , apPopUpStyle);
    frmOpenTMFG20.popup.value = 1;
    frmOpenTMFG20.submit();
}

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
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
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

<%
'************************************************************************
'*  JS関数名    : asGetSuffix
'*  機能概要    : Suffix文字列の取得
'*  引数        : 無し
'*  戻り値      : Suffix文字列（""、"Gyotai"、"Tenpo"のいずれか）
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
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

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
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
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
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
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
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
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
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


<%'
'************************************************************************
'*  JS関数名    : asPopupCalender
'*  機能概要    : 座標を調整してのカレンダーの表示
'*  引数        : vObj：カレンダーイメージのオブジェクト
'*              : vDate：対象の日付オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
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
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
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
'*  引数        : vSearchMode:検索モード（0：検索、1：ダウンロード）
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch(vSearchMode) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngSearchMode"]  = vSearchMode; 
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア(検索時のみで、CSVDL時はやらない) '%>
    if (vSearchMode - 0 == 0) {
        $("#divMeisai").html("");
    }

    <%' mf210から遷移してきた かつ 企業食材CDが空のときは検索を行わない '%>
    if ($("#hidPopupMotoId").val() === "tmf210" && $("#strKigyoShokuzaiCd").val() === "") { 
        afAjaxWaitHide();
        return;
    }

    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfk20/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<%'
'************************************************************************
'*  JS関数名    : asExecuteImmediate
'*  機能概要    : 起動後すぐの検索実施(ajax)
'*  引数        : vSearchMode:検索モード（0：検索、1：ダウンロード）
'*  備考        : 無し
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by ishikawa
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>  
function asExecuteImmediate(vSearchMode) {

    <% If aplngRequest_SearchExecuteFlg <> 1 Then %>
        return false;
    <% End If %>
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    //画面生成のチェック
    var xblChkDisp = true;
    <%' TAB切り替え '%>
    switch ("<%= aplngRequest_KensakuKijunKubun %>"){
    case "<% cwStr(P_CON_DISPLAY_GYOTAI_BASE) %>":
        $("#idTabGyotai").click();
        break;
    case "<% cwStr(P_CON_DISPLAY_TENPO_BASE) %>":
        $("#idTabTenpo").click();
        break;
    }

    var xstrSuffix = asGetSuffix();
    if ("<%= aplngRequest_KensakuKijunKubun %>" != "<% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>"){
        if ($("#lngShiiresakiCd" + xstrSuffix).val() == null) {
            xblChkDisp = false;
        } 
        if ($("#lngHacchuBunruiCd" + xstrSuffix).prop("disabled") == false){
            if ($("#lngHacchuBunruiCd" + xstrSuffix).val() == null) {
                xblChkDisp = false;
            }
        }
        if ($("#lngDaiBunruiCd" + xstrSuffix).val() == null) {
            xblChkDisp = false;
        }    
        if ($("#lngChuBunruiCd" + xstrSuffix).val() == null) {
            xblChkDisp = false;
        }
    }else{
        if ($("#lngGyotaiCd").val() == null) {
            xblChkDisp = false;
        }
        if ($("#lngChikuCd").val() == null) {
            xblChkDisp = false;
        }
    }
    if (!xblChkDisp) {
        //再帰呼出
        setTimeout(
            function(){
                asExecuteImmediate(vSearchMode);
            }, 200);
    } else {
        //検索処理実行
        asMeisaiSearch(vSearchMode);
    }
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
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("hidKensakuKijunKubun");
        apMeisaiParameter.addFormDefById("hidKijunDate");
        apMeisaiParameter.addFormDefById("hidEnabledZaiko");
        apMeisaiParameter.addFormDefById("hidKigyoShokuzaiCd");
        apMeisaiParameter.addFormDefById("hidSortOrder");
        apMeisaiParameter.addFormDefById("hidKigyoCd");
        apMeisaiParameter.addFormDefById("hidReuseGyotaiCd");
        apMeisaiParameter.addFormDefById("hidReuseTenpoCd");
        apMeisaiParameter.addFormDefById("hidSiyoShokuzaiKubun");
        apMeisaiParameter.addFormDefById("hidGyotaiEndSiyoKubun");
        apMeisaiParameter.addFormDefById("hidOutputCondition");

        <% '検索条件表示の補完（M_企業食材を持たない食材に対して、業者食材の情報を補完）' %>
        <% '実質、「検索分の業者食材名」にはM_企業食材の有無が判定済みなので、そのまま出力する' %>
        <% '仕入先ログイン時は食材表示が業者食材のため、補完自体が不要' %>
        <% If apstrWkComType = CON_HONBU Then %>
        if ($("#hidKensakuKijunKubun").val() - 0 == <% cwStr(P_CON_DISPLAY_SHOKUZAI_BASE) %>) {
            $("#idGyoshaShokuzaiLabel_Jyoken").text($("#strGyoshaShokuzaiLabel").text());
        }
        <% End If %>

        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(P_CON_RESULT_CODE_CSV_DOWNLOAD_OK) %>:
        <%' CSVダウンロードOK(出力文言なし) '%>
        $("#divMeisai").show();
        afCsvDownload();
        break;
        
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
        break;

    case <% cwStr(P_CON_RESULT_CODE_MAXCOUNT_OVER_SEARCH) %>:
        <%' 件数オーバー（検索時） '%>
        asShowMessage('<% Response.Write Replace(MSG_INF024,"{0}", P_CON_MAX_VALUE_SEARCH) %>');
        break;
    case <% cwStr(P_CON_RESULT_CODE_MAXCOUNT_OVER_DOWNLOAD) %>:
        <%' 件数オーバー（CSVDL時） '%>
        asShowMessage('<% Response.Write Replace(MSG_INF024,"{0}", P_CON_MAX_VALUE_DOWNLOAD) %>');
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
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


<%'
'************************************************************************
'*  JS関数名    : afCsvDownload
'*  機能概要    : CSVダウンロード処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
%>
function afCsvDownload(){
    $("#strWorkCreateDate_CSV").val($("#strWorkCreateDate").val());
    $("#hidKensakuKijunKubun_CSV").val($("#hidKensakuKijunKubun").val());
    $("#hidEnabledZaiko_CSV").val($("#hidEnabledZaiko").val());
    $("#hidSortOrder_CSV").val($("#hidSortOrder").val());
    $("#hidOutputCondition_CSV").val($("#hidOutputCondition").val());
    frmCsvDownload.submit();
    return  true ;
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    <% '明細部分に入力値はないため、チェック無し' %>

    <% 'ページネーション' %>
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
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"]     = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"]      = xDataMap["hidCurrentPage"];
    xDataMap["dateKijunDate"]       = xDataMap["hidKijunDate"];
    xDataMap["blnEnabledZaiko"]     = xDataMap["hidEnabledZaiko"];
    xDataMap["strKigyoShokuzaiCd"]  = xDataMap["hidKigyoShokuzaiCd"];
    xDataMap["intSortOrder"]        = xDataMap["hidSortOrder"];
    xDataMap["lngKigyoCd"]          = xDataMap["hidKigyoCd"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tmfk20/kensakuLoad_meisai.asp"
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
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'************************************************************************
%>
function asUpdate_Meisai() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asUpdate_Meisai"
        ,url        : "../tmfk20/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}



<%
'******
'*----- 詳細表示レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asRefresh_DetailLayer
'*  機能概要    : 設定内容詳細レイヤ再表示(ajax)
'*  引数        : 無し
'*  備考        : 初回表示時に「表示対象のRowNumber（引数）」を保持しておき、それを使って再表示
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asRefresh_DetailLayer(){
    asOpenPopupDetailLayer($("#idRefreshRowNumber").val() - 0);
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDetailLayer
'*  機能概要    : 設定内容詳細レイヤ表示(ajax)
'*  引数        : vlngRow ：対象データの表示行（0～）
'*  備考        : 無し
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asOpenPopupDetailLayer(vlngRow){

    <% '起動引数（行番号）を保持（再表示用）' %>
    $("#idRefreshRowNumber").val(vlngRow - 0);
    var xstrSuffix = asGetSuffix();

    cfOpenPopup("divDetailLayer", 0 , 0);
    <% 'レイヤの中身をいったん非表示' %>
    $("#divMain_Detail").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' メッセージクリア '%>
    $("#spanMessage_Detail").html("");
    var xDataMap = apLayerParameter.getDataMap();
    xDataMap["lngRowIndex"]           = $("#lngRowIndex_" + vlngRow).val();
    xDataMap["lngKigyoCd"]            = $("#lngKigyoCode_" + vlngRow).val();
    xDataMap["strKigyoShokuzaiCd"]    = $("#strKigyoShokuzaiCode_" + vlngRow).val();
    xDataMap["lngShokuzaiID"]         = $("#lngShokuzaiID_" + vlngRow).val();
    xDataMap["lngGyotaiCd"]           = $("#lngGyotaiCode_" + vlngRow).val();
    xDataMap["lngTenpoCd"]            = $("#lngTenpoCode_" + vlngRow).val();
    xDataMap["lngApprovalStatus"]     = $("#lngApprovalStatus_" + vlngRow).val();
    xDataMap["blnIsPerTenpoTanka"] = $("#blnIsPerTenpoTanka_" + vlngRow).val();
    xDataMap["dateKijunDate"]         = $("#hidKijunDate").val();
    xDataMap["lngEnabledZaiko"]       = $("#hidEnabledZaiko").val();
    xDataMap["lngKensakuKijunKubun"]  = $("#hidKensakuKijunKubun_work").val();
    asDebugShowMap(xDataMap, "asOpenPopupDetailLayer")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divVariableField"
        ,name       : "asOpenPopupDetailLayer"
        ,url        : "../tmfk20/openPopupDetailLayer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asOpenPopupDetailLayer_success
        ,error      : asOpenPopupDetailLayer_error
        ,complete   : asOpenPopupDetailLayer_complete
    });
}

function asOpenPopupDetailLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidOpenPopupResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMain_Detail").show();

            <%'明細ParameterObjの初期化 '%>

            <%'changeの連結もここで定義 '%>
            
            asConsoleLog("明細ParameterObjの初期化：なし");
            break;
        case <% cwStr(0) %>:
            <% '完了' %>
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_Detail("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Detail("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Detail("<% Response.Write MSG_ERR057 %>");
            break;
    }
}

function asOpenPopupDetailLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMain_Detail").html(responseText);
    $("#divMain_Detail").show();
    <%End If%>
    }
function asOpenPopupDetailLayer_complete(responseText, textStatus, jqXHR) {
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Detail
'*  機能概要    : 指定メッセージを表示する（設定内容詳細レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.2.8 新規作成 by　八太
'************************************************************************
%>
function asShowMessage_Detail(vMessage) {
    $("#spanMessage_Detail").html(vMessage);
    $("#idMessageBlock_Detail").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>

