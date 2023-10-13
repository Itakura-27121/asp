<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default() 
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by H.Ishikawa
'*              : Rev 23.10.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
	
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	Call csIncludeCommonJavascriptHtmlHeader()
	Call csSetCookie()
	Call csGetCookie()
	
	
	'--------------------------------------------------
	' プログラム共通JS
	'--------------------------------------------------
%>
<script type="text/javascript">
<!--

history.forward();



$(function(){
	var script_tag     = document.createElement("script");
	script_tag.type    = "text/javascript";
	script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	$("body").append(script_tag);
});

<%'
'************************************************************************
'*  JS関数名    : asClosePopup
'*  機能概要    : ポップアップのクローズ処理
'*  備考        : 
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by H.Ishikawa
'************************************************************************
%>
var subTMF310LayerWin;
function asClosePopup() {
    if (subTMF310LayerWin != null && !subTMF310LayerWin.closed) {
        subTMF310LayerWin.close();
    }
}

// -->
</script>
<%

	'--------------------------------------------------
	' 画面別JS
	'--------------------------------------------------
	If apintDefault_ErrCd = 0 Then
		'共通で使用するjavascript
		call asCreateJavascriptHtml_Common()
		'ガイダンス
		Call asCreateJavascriptHtml_IncludeGuidance()
		
		'画面表示前処理でエラーが発生していない場合のみ読み込み実行
		Select Case apintRecipePhase
			Case P_CON_SHORI_MODE_MENU
				Call asCreateJavascriptHtml_Meisai()
			Case P_CON_SHORI_MODE_HANSEIHIN
				Call asCreateJavascriptHtml_Meisai()
		End Select
		
		'食材設定画面共通javascript
		call asCreateJavascriptHtml_SyokuzaiSearchCommon()
		
	End If
	
	
End Sub


Sub asCreateJavascriptHtml_IncludeCommonSelect()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_IncludeCommonSelect()
'*  機能概要    : セレクトボックス・検索レイヤのJavaScript読込制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	
On Error Resume Next
	
	if apintRecipePhase = P_CON_SHORI_MODE_MENU then
	'■■■メニューレシピ■■■
		'業態セレクトボックスを利用（Value：企業CD8桁+業態CD4桁）
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)	
		'店舗セレクトボックスを利用（Value：店舗INDEX）
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		'店舗検索レイヤーを利用
		Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)		
		'メニューグループセレクトボックスを利用（Value：ﾒﾆｭｰｸﾞﾙｰﾌﾟCD4桁+ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称）★★★★★★★★★★★★★★★★★
		Call csIncludeMenuGroupSelectHeader_Param("idMenuGroupSelector", apblnConst_DebugMode)
		'メニュー部門セレクトボックスを利用（Value:ﾒﾆｭｰ部門CD4桁+ﾒﾆｭｰ部門名称）★★★★★★★★★★★★★★★★★
		Call csIncludeMenuBumonSelectHeader_Param("idMenuBumonSelector", apblnConst_DebugMode)
		'メニュー分類セレクトボックスを利用（Value:ﾒﾆｭｰ分類CD）
		Call csIncludeMenuBunrui1SelectHeader_Param("idMenuBunrui1Selector", apblnConst_DebugMode)
		Call csIncludeMenuBunrui2SelectHeader_Param("idMenuBunrui2Selector", apblnConst_DebugMode)
	
	else
	'■■■半製品レシピ■■■
		'大分類セレクトボックスを利用（Value：企業CD8桁+大分類CD4桁）
		Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
		'中分類セレクトボックスを利用（Value：大分類CD4桁+中分類CD4桁）
		Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)

		if cint(apintHanseihinKanriKbn) = P_CON_HANSEIHIN_RECIPE_SETTEI_TANI_TENPO then
		'半製品ﾚｼﾋﾟ で 店舗管理区分=1のもの
			'店舗検索レイヤーを利用
			Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)

			'店舗セレクトボックスを利用（Value：店舗INDEX）
			Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		end if
	end if

	If apstrGyotaiInit  = "" Then apstrGyotaiInit  = "0" End If
	If apstrTenpoInit   = "" Then apstrTenpoInit   = "0" End If



End Sub

Sub asCreateJavascriptHtml_AutoSearch()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_AutoSearch() 
'*  機能概要    : 自動検索に必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 23.10.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************
	
%>
<script type="text/javascript">
<!--

    //自動検索処理
    $(function(){       
        if ($("#hidSeniSyokuzaiCodeMulti").val() != ""){
            asAutoSearch();
        }
    });

    // -->
    <%
    '************************************************************************
    '*	JS関数名    : asAutoSearch
    '*	機能概要    : 自動検索処理
    '*	引数        : 無し
    '*	備考        : 
    '*  更新履歴    : Rev 23.10.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
    '***************************************************f*********************
    %>
    function asAutoSearch() {
        // 一番上にScrollTopさせる
        $(window).scrollTop(0);
        $("#divGenkaUpdate").html('');
        $("#divGenkaUpdate").hide();

        // 検索条件（初期値）
        $("#selKensu").val("10");
        $("input[name=rdoMeisaiTani]").val(["1"]);
        asChangeSetteiTani(1);
        $("input[name=rdoMenuCode]").val(["1"]);
        asRdoChangeSearch(0);
        $("input[name=rdoSyokuzaiCode]").val(["2"]);
        asRdoChangeSearch(1);

        // 遷移パラメータを食材コードに設定
        $("#txtSyokuzaiCode").val($("#hidSeniSyokuzaiCodeMulti").val());

        // 入力検索条件をチェック
        if (asCheckInput() == false) {return;};
        // 検索実行
        asMeisaiSearch();
    }


</script>
<%	
	
End Sub

%>




