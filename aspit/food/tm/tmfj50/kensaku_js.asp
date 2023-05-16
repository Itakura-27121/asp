<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'*              : Rev 18.11.12 使用不可文字が取得できない不具合を修正 by 末永
'*              : Rev 19.2.20  店舗セレクトがグレーアウトのまま選択できない不具合を修正(help-3612) by 末永
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.5.21  新規作成 by 末永
'*              : Rev 17.2.8   No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 19.2.20  店舗セレクトがグレーアウトのまま選択できない不具合を修正(help-3612) by 末永
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If apstrWkComType = CON_SIIRE Then
    '仕入先ログイン
		'企業セレクト・検索レイヤを使用
		Call asIncludeKigyoSelectHeader_Shiiresaki("lngKigyo", apblnConst_DebugMode)
		Call asIncludeKigyoSelectHeader_Shiiresaki("lngKigyo_Config", apblnConst_DebugMode)
		Call asIncludeKigyoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
		'店舗セレクト・検索レイヤを使用
		Call csIncludeTenpoSelectHeader_Shiiresaki("intTenpo", apblnConst_DebugMode)
		Call csIncludeTenpoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
		Call csIncludeTenpoSelectHeader_Shiiresaki("intTenpo_Config", apblnConst_DebugMode)
		'営業所セレクト・検索レイヤを使用
		Call asIncludeEigyoshoSelectHeader_Shiiresaki("intEigyosho", apblnConst_DebugMode)
		Call asIncludeEigyoshoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
		Call asIncludeEigyoshoSelectHeader_Shiiresaki("intEigyosho_Config", apblnConst_DebugMode)
	Else
	'仕入先ログイン以外
	    '仕入先セレクトを使用
	    Call csIncludeShiiresakiSelectHeader_Param("lngShiiresaki", apblnConst_DebugMode)
		Call csIncludeShiiresakiSearchHeader_Param(True, apblnConst_DebugMode)
		Call csIncludeShiiresakiSelectHeader_Param("lngShiiresaki_Config", apblnConst_DebugMode)
		'営業所セレクト・検索レイヤを使用
		Call asIncludeEigyoshoSelectHeader_Param("intEigyosho", apblnConst_DebugMode)
		Call asIncludeEigyoshoSearchHeader_Param(True, apblnConst_DebugMode)
		Call asIncludeEigyoshoSelectHeader_Param("intEigyosho_Config", apblnConst_DebugMode)
		Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
		Call csIncludeTenpoSelectHeader_Param("intTenpo_Config", apblnConst_DebugMode)
	End If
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
var apUriageMailParameter;
var apUriageMailTenpoParameter;
var apUpdateDateFrom;
var apUpdateDateTo;
var apRangeDateFrom;

<%'編集フラグ'%>
var apblnUriageMailTenpoLayerModified;
var apblnUriageMailItemLayerModified;
var apblnSecondLayerModified = false;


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
    apKensakuParameter.addCookieDef("intDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();

    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("img.img_button").live("click", function() {
        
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
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch(1);
            break;
        case "imgCmdInsert":    <%'『メールアドレス新規・追加登録』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'レイヤ表示 '%>
            asOpenPopupInsertLayer(0);
            break;

        case "imgCmdSettei":    <%'『売上報告送信設定』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'レイヤ表示 '%>
            asOpenPopupUriageMailSetteiLayer();
            break;

        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgInsert_Insert":    <%'『登録』（メールアドレス設定レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm("<% cwStr(MSG_COMF002) %>")) {
                break;
            }
            
            <%'登録実行 '%>
            if ($("#hidCopyMode").val() == 0) {
	            asInsert_Insert("<% cwStr(P_CON_KBN_MASTER_INSERT) %>");
			} else { 
			    asInsert_Insert("<% cwStr(P_CON_KBN_MASTER_COPY) %>");
			}
            break;
		case "imgUpdate_Insert":    <%'『更新』（メールアドレス設定レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm("<% cwStr(MSG_COMF003) %>")) {
                break;
            }
            
            <%'登録実行 '%>
            asInsert_Insert("<% cwStr(P_CON_KBN_MASTER_UPDATE) %>");
            break;
		case "imgDelete_Insert": <%'『削除』 （メールアドレス設定レイヤ・ボタン）'%>
            if (!confirm("設定を削除すると、このメールアドレスには\nメールが送信されなくなりますがよろしいですか？\n（メールアドレスに対するメール受信設定も削除されます。）")) {
                break;
            }		
			<%'削除の実行'%>
			asInsert_Insert("<% cwStr(P_CON_KBN_MASTER_DELETE) %>");
			break;	
		case "imgInsert_Config": <%'『登録』 （メール受信設定レイヤ・ボタン）'%>
	            <%'入力値を検証する '%>
            if (!afValidateInput_ConfigInsert() && $("#intGyomuNaiyo").val() == "<% cwStr(P_CON_KBN_GYOMU_SHOKUZAI_SHONIN) %>") {
            	alert("通知時刻を一つ以上チェックしてください");
            	break;
            }		
            if (!confirm("<% cwStr(MSG_COMF002) %>")) {
                break;
            }
            			
			asInsert_Config("<% cwStr(P_CON_KBN_MASTER_INSERT) %>");
			break;
		case "imgUpdate_Config": <%'『更新』 （メール受信設定レイヤ・ボタン）'%>
            if (!afValidateInput_ConfigInsert() && $("#intGyomuNaiyo").val() == "<% cwStr(P_CON_KBN_GYOMU_SHOKUZAI_SHONIN) %>") {
            	alert("通知時刻を一つ以上チェックしてください");
            	break;
            }		
            if (!confirm("<% cwStr(MSG_COMF003) %>")) {
                break;
            }
            
			asInsert_Config("<% cwStr(P_CON_KBN_MASTER_UPDATE) %>");
			break;
		case "imgDelete_Config": <%'『削除』 （メール受信設定レイヤ・ボタン）'%>
            if (!confirm("設定を削除すると、このメールアドレスには\nメールが送信されなくなりますがよろしいですか？")) {
                break;
            }
            
			asInsert_Config("<% cwStr(P_CON_KBN_MASTER_DELETE) %>");
			break;
		case "imgCopy_Insert": <%'『複写』 （メール受信設定レイヤ・ボタン）'%>
			asCopy_Config();
			break;
		case "imgBack_Copy": <%'『戻る』 （メールアドレス設定レイヤ・ボタン）'%>
			asCopy_Back();
		    break;


        <%'売上報告メール送信設定レイヤ画面'%>
		case "imgUriageMailSetteiLayer_Insert": <%'『登録』'%>
		    <%'入力値を検証する '%>
            if (!afValidateInput_UriageMail()) {
                break;
		    }

            if (!confirm("売上報告メール送信設定を登録します。\nよろしいですか？")) {
		        break;
		    }
            
		    <%'登録実行 '%>
            asUriageMailSettei_Update("<% cwStr(P_CON_KBN_MASTER_INSERT) %>");

		    break;

		case "imgUriageMailSetteiLayer_Update": <%'『更新』'%>

            <%'入力値を検証する '%>
            if (!afValidateInput_UriageMail()) {
		        break;
		    }

            if (!confirm("売上報告メール送信設定を変更します。\n設定済みのメールアドレスに反映されます。\nよろしいですか？")) {
                break;
		    }
            
		    <%'更新実行 '%>
            asUriageMailSettei_Update("<% cwStr(P_CON_KBN_MASTER_UPDATE) %>");

		    break;

		case "imgUriageMailSetteiLayer_Delete": <%'『削除』'%>
		    if (!confirm("売上報告メール送信設定を削除します。\n報告メールが送信されなくなりますがよろしいですか？")) {
		        break;
		    }
            
		    <%'削除実行 '%>
            asUriageMailSettei_Update("<% cwStr(P_CON_KBN_MASTER_DELETE) %>");
		    break;

		case "imgUriageMailSetteiLayer_Setting_Tenpo": <%'『設定（店舗設定）』'%>

            <%' レイヤDivをクリア '%>
            $("#divMain_UriageMailSetteiTenpoLayer_Meisai").html("");
    		$("#idMessage_UriageMailSetteiTenpoLayer").html("");
            
    		cfOpenPopupSecond("divUriageMailSetteiTenpoLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
            
    		asInitialize_UriageMail_Tenpo();
		    break;

	    case "imgUriageMailSetteiTenpoLayer_Save": <%'『一時保存（店舗設定）』'%>
	        asSetSetteiTenpo();
		    break;

		case "imgUriageMailSetteiLayer_Setting_Item": <%'『設定（出力項目）』'%>
            <%'レイヤ表示 '%>
            asOpenPopupUriageMailSetteiItemLayer();
		    break;

	    case "imgUriageMailSetteiItemLayer_Save": <%'『一時保存（出力項目）』'%>
	        asSetOutputItem();
	        break;

        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });

    $("input[name=rdoSelectKbn]").live("change", function() {
        asChangeSelectKbn();
    });

    $("#lngKigyo_Config,#intTenpo_Config").live("change", function() {
		asChangeKigyoSelect();
	});

    if(!$("#selSendingSokuji").length){
        //送信時刻セレクトボックスに「即時」がない場合、追加する
        $("#selSendingTime > option").eq(0).after("<option id='selSendingSokuji'value='99:99'>即時</option>");
    }

    //選択された企業のデータ属性ftpnew（FTP管理パターン 0:使用しない 1:使用する）を取得
    $("#lngKigyo_Config").live("change", function() {
        var xDataFtpNew = $("option:selected",this).data("ftpnew");

        //新規登録の場合のみ処理を行う
        if ($(".clsInsert_Config").css('display') != 'none') {
            //選択された企業のFTP管理パターンが「トーホー（発注）」の場合
            if(xDataFtpNew == 1){
                //即時、即時用メッセージを表示
                $("#selSendingSokuji").removeClass("nodisp");
                $("#divSendTimeMessage_Juchu").hide();
                $("#divSendTimeMessage_TohoHacchu").show();
            }else{
                //即時、即時用メッセージを非表示
                $("#selSendingSokuji").addClass("nodisp");
                $("#divSendTimeMessage_Juchu").show();
                $("#divSendTimeMessage_TohoHacchu").hide();
            }
        }
    });

	<%'店舗名 '%>
    $("#idUriageMail_TenpoKubun input[name=lngUriageMail_TenpoKubun]").live("click", asChangeTenpoKubun);
	
    <%'並び順 '%>
    $("#idUriageMail_SortKubun input[name=lngUriageMail_SortKubun]").live("click", asChangeSortKubun);

    $("#idUriageMail_TenpoSearchArea_btnClear").live("click", asClear_UriageMailTenpoLayer);
    $("#idUriageMail_TenpoSearchArea_btnSearch").live("click", asSearch_UriageMail_TenpoData);
    $("#imgUriageMailSetteiTenpoLayer_PagePrev").live("click", asReDisplay_UriageMailSetteiTenpoLayer);
    $("#imgUriageMailSetteiTenpoLayer_PageNext").live("click", asReDisplay_UriageMailSetteiTenpoLayer);
    $("#lngUriageMailSetteiTenpoLayer_CurrentPage").live("change", asReDisplay_UriageMailSetteiTenpoLayer);
	
    <%'表示初期化処理 '%>
    asInitialize(false);

	apblnUriageMailTenpoLayerModified = false;
	apblnUriageMailItemLayerModified = false;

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
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }

    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% cwStr(apintDisplayCount) %>));
    <%'表示制御 '%>
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        <% If apstrWkComType <> CON_SIIRE Then %>
            $("img[name=imgCmdSettei]").show();
        <% End If%>
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
function afValidateInput(){
	<%'受信内容チェックボックスの必須チェック'%>
    $("#hidstrJushinNaiyo").val("");
	for(var xIdx = 0; xIdx < $("#hidintJushinNaiyoCnt").val(); xIdx++) {
		if ($("#strJushinNaiyo_" + xIdx + ":checked").val() == "on") {
			if ($("#hidstrJushinNaiyo").val() == "") {
				$("#hidstrJushinNaiyo").val($("#intJushinNaiyoValue_" + xIdx).val());
			} else {
				$("#hidstrJushinNaiyo").val($("#hidstrJushinNaiyo").val() + "," + $("#intJushinNaiyoValue_" + xIdx).val());				
			}
		}
		

	}
	if ($("#hidstrJushinNaiyo").val() == "") {
		alert("受信内容を一つ以上選択してください");
		return false;
	}	

	<%'企業セレクタチェック'%>
	<% If apstrWkComType = CON_SIIRE Then %>
		if ($("#lngKigyo").val() == null) {
			alert("企業を一つ以上選択してください");
			return false;
		}	
	<% End If%>
	<%'メールアドレス禁則チェック'%>
	$xObj = $("#strMailAddress");
	cfValidateSQL_jQueryObj($xObj);
	<%'半角文字チェック'%>
	if (!cfValidateIsHankaku_jQueryObj($xObj)) {
		return false;
	}
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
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
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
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
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vMode:検索実行ﾓｰﾄﾞ 1:通常検索実行 2:再検索実行
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
function asMeisaiSearch(vMode) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
	<% If apstrWkComType = CON_SIIRE Then %>
	asSetSelectNameList();
	<% Else %>
	$("#strSelShiiresakiName").val($("*[name=lngShiiresaki] [value='" + $("#lngShiiresaki").val() + "']").text());
	<% End If%>
	$("#strSelEigyoshoName").val($("*[name=intEigyosho] [value='" + $("#intEigyosho").val() + "']").text());
   
	var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strJushinNaiyo"] = $("#hidstrJushinNaiyo").val();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divMeisai").load
        (  "../tmfj50/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}
function asMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("intCurrentPage");
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("strMailAddress");
            <% If apstrWkComType = CON_SIIRE Then %>
            apMeisaiParameter.addFormDefById("lngKigyo");
            apMeisaiParameter.addFormDefById("strSelKigyoName");
        	<% Else %>
			apMeisaiParameter.addFormDefById("lngShiiresaki");
        	apMeisaiParameter.addFormDefById("strSelShiiresakiName");
			<% End If %>
            apMeisaiParameter.addFormDefById("strSelEigyoshoName");
            var xlngRecordCnt = $("#lngRecordCnt").val() - 0;

            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("intCurrentPage");
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("strMailAddress");
            apMeisaiParameter.addFormDefById("intEigyosho");
            <% If apstrWkComType = CON_SIIRE Then %>
            apMeisaiParameter.addFormDefById("lngKigyo");
            apMeisaiParameter.addFormDefById("strSelKigyoName");
            <% Else %>
			apMeisaiParameter.addFormDefById("lngShiiresaki");
            apMeisaiParameter.addFormDefById("strSelShiiresakiName");
            <% End If %>
            apMeisaiParameter.addFormDefById("strSelEigyoshoName");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
            break;
        case "intCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "intMeisaiDisplayCount":       <%'表示件数変更'%>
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
		xDataMap["strJushinNaiyo"] = $("#hidstrJushinNaiyo").val();
		xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
		xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
		xDataMap["intEigyosho"] = $("#intEigyosho").val();
		asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");

		<%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divResult_MeisaiSearch").load
        (  "../tmfj50/kensakuLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}

<%'
'************************************************************************
'*  JS関数名    : asSetSelectNameList
'*  機能概要    : 企業セレクトボックス内テキスト取得処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asSetSelectNameList() {

	var xSelectIdList;
	var xCount;
	xSelectIdList = $("*[name=lngKigyo]").val();
	if (xSelectIdList[0] == "-1") {
		$("#strSelKigyoName").val("全ての企業");
	} else {
		$("#strSelKigyoName").val($("*[name=lngKigyo] [value='" + xSelectIdList[0] + "']").text());
		if (xSelectIdList.length > 1) {
			xCount = xSelectIdList.length - 1;
			$("#strSelKigyoName").val($("*[name=lngKigyo] [value='" + xSelectIdList[0] + "']").text() + "　他" + xCount + "企業");
        }
	}	
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : メールアドレス登録レイヤ表示(ajax)
'*  引数        : vMode: 登録モード 0:登録 1:更新
'*		        : vIdx: 明細Index
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupInsertLayer(vMode,vIdx) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_Insert").hide();
    $("#idMessageBlock_Insert").hide();
    $("#idDupliMessageBlock_Insert").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["intInsertMode"] = vMode;
    if (vMode == 1) {
        xDataMap["strMailAddress_Insert"] = $("#strMailAddress_" + vIdx).val();
        xDataMap["strJushinConfigName_Insert"] = afAjaxSearch_EscapeSJIS($("#strJushinConfigName_" + vIdx).val());
        xDataMap["lngMailAddressID_Insert"] = $("#strMailAddressId_" + vIdx).val();
    }
    asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMeisai_Insert").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj50/kensakuAjax_registAddressLayer.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asOpenPopupInsertLayer");
            try {
                <%'メールアドレス登録レイヤの表示初期化処理・レイヤを表示 '%>
                apResultInsertLayer = $.parseJSON(text);
                if (apResultInsertLayer.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    asInitialize_Insert(false);
            } else {
                    asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
        }
                asShowLayer("divInsertLayer");
            if (vMode == 0) {
                <%'新規登録時'%>
                $("#divDelete").hide();
                $("#divCopy").hide();
                $("#divUpdate").hide();
                $("#divInsert").show();
                $("#divTitle").html("メールアドレス新規・追加登録");
            } else {
                <%'修正時'%>
                $("#divInsert").hide();
                $("#divDelete").show();				
                $("#divCopy").show();
                $("#divUpdate").show();
                $("#divTitle").html("メールアドレス設定修正");
            }
        } catch (e) {
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            asConsoleLog(e, "asOpenPopupInsertLayer");
        }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr.responseText);
            $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr, "asOpenPopupInsertLayer");
            asConsoleLog(errorThrown, "asOpenPopupInsertLayer");
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
        });
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUriageMailSetteiLayer
'*  機能概要    : 売上報告メール送信設定レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asOpenPopupUriageMailSetteiLayer() {

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName          : $("#strLogName").val()
    };

    asDebugShowMap(xDataMap, "asOpenPopupUriageMailSetteiLayer")

    <%' レイヤDivをクリア '%>
    $("#divMain_UriageMailSetteiLayer").html("");
    $("#idMessage_UriageMailSetteiLayer").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_UriageMailSetteiLayer"
        ,name       : "asOpenPopupUriageMailSetteiLayer"
        ,url        : "../tmfj50/kensakuAjax_uriageMailSetteiLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidUriageMailSetteiLayer_Result").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    break;

                case <% cwStr(P_CON_RESULT_CODE_KANKYO_MASTER_NONE) %>:
                    <%' 環境設定マスタにデータなし '%>
                    $("#idMessage_UriageMailSetteiLayer").html("<% Response.Write afGetMessage(P_CON_RESULT_CODE_KANKYO_MASTER_NONE) %>");
                    $("#idMessageBlock_UriageMailSetteiLayer").show();
                    break;

                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    $("#idMessage_UriageMailSetteiLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    $("#idMessageBlock_UriageMailSetteiLayer").show();
                    break;
                default:
                    <%' エラー '%>
                    $("#idMessage_UriageMailSetteiLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    $("#idMessageBlock_UriageMailSetteiLayer").show();
                    break;
            }
            asShowLayer("divUriageMailSetteiLayer");
            apUriageMailParameter = cfCreateParameterObj("frmUriageMailSettei");

            asInitialize_UriageMail();

        }

        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>        
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });

}

<%
'******
'*----- メールアドレス登録レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : メールアドレス登録レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#hidCopyMode").val(0);
    $("#strMailAddress_Insert").val(apResultInsertLayer.strMailAddress);
    $("#strJushinConfigName_Insert").val(apResultInsertLayer.strJushinConfigName);
    $("#lngMailAddressId_Insert").val(apResultInsertLayer.lngMailAddressID);
    $("#chkSendMail").prop("checked",true);
    if (!vResetFlg) {
        <%'ParameterObj取得'%>
        apInsertParameter = cfCreateParameterObj("frmInsert");
        
        <%'閉じる前の確認要求(共通関数を上書き) '%>
        cfConfirmClosePopup = function() {
            var xFlgModify = false;
            if ($("#strMailAddress_Insert").val() !== cfConfirmClosePopup.strMailAddress_Insert) {
                xFlgModify = true;
            }
            if ($("#strJushinConfigName_Insert").val() !== cfConfirmClosePopup.strJushinConfigName_Insert) {
                xFlgModify = true;
            }

            if (xFlgModify) {
                if (!confirm(MSG_COMF010)) {
                    return false;
                }
            }
            cfConfirmClosePopup = function() {return true};
            return true;
        };
        cfConfirmClosePopup.strMailAddress_Insert =$("#strMailAddress_Insert").val();
        cfConfirmClosePopup.strJushinConfigName_Insert = $("#strJushinConfigName_Insert").val();

    }
    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#divInsertLayer").css("width",600);
    $("#divSendMail").show();
    $("#divMain_Insert").show();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(メールアドレス登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function afValidateInput_Insert() {
    var $xObj;
    <%'メールアドレス：禁則チェック・必須チェック・メールアドレスチェック '%>
    $xObj = $("#strMailAddress_Insert");
    if (!cfValidateIsBlank_jQueryObj($xObj,"メールアドレス")) {
    	return false;
    }

    if (!cfValidateIsMailAddress_jQueryObj($xObj,"メールアドレス")) {
    	csFocus($xObj);
    	return false;
    }
    if (!afValidateIsMailAddress($xObj,"メールアドレス")) {
        csFocus($xObj);
        return false;
    }
    if ($("#hidCopyMode").val() == 1 && $("#strMailAddress_Insert").val() == apResultInsertLayer.strMailAddress) {
    	alert("メールアドレスが変更されていません");
    	csFocus($xObj);
    	return false;
    }
    <%'受信設定名称：禁則チェック・必須チェック '%>
    $xObj = $("#strJushinConfigName_Insert");
    if (!cfValidateIsBlank_jQueryObj($xObj,"受信設定名称")) {
    	return false;
    }

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_Insert
'*  機能概要    : 登録処理（メールアドレス登録レイヤ）
'*  引数        : vMode:登録モード 0:新規登録 1:更新 2:削除
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function asInsert_Insert(vMode) {
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apInsertParameter.getDataMap();
	xDataMap["intMailAddressUpdateKbn"] = vMode;
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asInsert_Insert");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
	$.ajax({
		url: "../tmfj50/kensakuAjax_insertAddress.asp",
		data: xDataMap,
		success: function(text, textStatus) {
			asConsoleLog(text, "asUpdate_Meisai");
			try {
				<%'結果メッセージ表示'%>
				var xResult = $.parseJSON(text);
				if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
					<%'レイヤ内Divをクリア'%>
					$("#divMain_Insert").hide();
					cfConfirmClosePopup = function() {return true};
				asShowMessage_Insert(xResult.strResultMessage);
			    }else if(xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_DUPLICATE) %>){
			        asShowDupliMessage_Insert(xResult.strResultMessage);
			    }else{
			        asShowMessage_Insert(xResult.strResultMessage);
			    }
				asReDisplay_MeisaiSearch();
			} catch (e) {
				asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
				<%If apblnConst_DebugMode Then%>
				<%'エラー内容を明細部に表示 '%>
				$("#divMeisai_Insert").html(text);
				<%End If%>
				asConsoleLog(e, "asInsert_Insert");
			}
		},
		error: function(xhr, textStatus, errorThrown) {
			<%' ajaxエラー '%>
			asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
			<%If apblnConst_DebugMode Then%>
			<%'エラー内容を明細部に表示 '%>
			$("#divMeisai_Insert").html(xhr.responseText);
			<%End If%>
			<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
			asConsoleLog(xhr);
			asConsoleLog(errorThrown);
		},
		complete: function(xhr, textStatus) {
			csSessionCheck_Ajax(xhr.responseText);
			<%' ajaxWait画面非表示化 '%>
			afAjaxWaitHide();
		}
	});
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asShowDupliMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function asShowDupliMessage_Insert(vMessage) {
    $("#spanDupliMessage_Insert").html(vMessage);
    $("#idDupliMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupMailConfigLayer
'*  機能概要    : メール受信設定レイヤ表示(ajax)
'*  引数        : vMode	: 登録モード 0:登録 1:更新
'*		        : vIdx	: 明細Index
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
%>
var apResultMailConfigLayer;
function asOpenPopupMailConfigLayer(vMode,vIdx) {
    var xConfigMode;
	
    <%'登録モード && 対象が「売上報告メール」 && 売上基本設定がある && 売上報告ﾒｰﾙを設定していない'%>
	if(vMode == 0 && $("#selGyomuNaiyo_" + vIdx).val() == "<% cwStr(P_CON_KBN_GYOMU_URIAGE_MAIL) %>" 
        &&  $("#hidblnExist_UriageKihon").val() == 'True' && $("#hidblnUriageMailDisp").val() == 'False'){

            alert("売上報告送信設定がありません。\n画面左上の「売上報告送信設定」で設定を行った後、\n再度このボタンを押してください");
            return false;

        }

    if (vMode == 0) {
        if ($("#selGyomuNaiyo_" + vIdx).val() == "<% cwStr(P_CON_KBN_GYOMU_URIAGE_MAIL) %>") {
            if (!confirm("売上報告メール設定を登録します。\nよろしいですか？")) {

                return false;
            }

            //登録処理
            asInsert_UriageMailConfig(vMode,vIdx);
            return;
        }

    }else{
        if ($("#intGyomuNaiyo_Meisai_" + vIdx).val() == "<% cwStr(P_CON_KBN_GYOMU_URIAGE_MAIL) %>") {
            if (!confirm("売上報告メール設定を削除します。\n設定を削除すると、このメールアドレスには\nメールが送信されなくなりますがよろしいですか？")) {
                return false;
            }

            //削除処理
            asInsert_UriageMailConfig(<% cwStr(P_CON_KBN_MASTER_DELETE) %>,vIdx);
            return;
        }
    }

    if (vMode == 0 && $("#selGyomuNaiyo_" + vIdx).val() == -1 ) {
        <%'入力チェック'%>
		csFocus($("#selGyomuNaiyo_" + vIdx));
        alert("受信内容を設定して下さい");
        return false;
    }
	
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_Config").hide();
    $("#idMessageBlock_Config").hide();
    $("#idDupliMessageBlock_Config").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["intInsertMode"] = vMode;
    if (vMode == 0) {
        <%'新規登録時'%>
		xDataMap["strMailAddress_Config"] = $("#strMailAddress_" + vIdx).val();
        xDataMap["strJushinConfigName_Config"] = afAjaxSearch_EscapeSJIS($("#strJushinConfigName_" + vIdx).val());
        xDataMap["lngMailAddressID_Config"] = $("#strMailAddressId_" + vIdx).val();
        xConfigMode = $("#selGyomuNaiyo_" + vIdx).val();
		
    } else {
        <%'修正時'%>
		xDataMap["strMailAddress_Config"] = $("#strMailAddress_Meisai_" + vIdx).val();
        xDataMap["lngMailAddressID_Config"] = $("#strMailAddressId_Meisai_" + vIdx).val();
        xDataMap["lngShiiresakiCd_Config"] = $("#lngShiiresakiCd_Meisai_" + vIdx).val();
        xDataMap["strShiiresakiName_Config"] = afAjaxSearch_EscapeSJIS($("#strSelShiiresakiName").val());
        xDataMap["intEigyoshoCd_Config"] = $("#intEigyoshoCd_Meisai_" + vIdx).val();
        xDataMap["strEigyoshoName_Config"] = afAjaxSearch_EscapeSJIS($("#strEigyoshoName_Meisai_" + vIdx).val());
        xDataMap["lngKigyoCd_Config"] = $("#lngKigyoCd_Meisai_" + vIdx).val();
        xDataMap["strKigyoName_Config"] = afAjaxSearch_EscapeSJIS($("#strKigyoName_Meisai_" + vIdx).val());
        xDataMap["intTenpoCd_Config"] = $("#intTenpoCd_Meisai_" + vIdx).val();
        xDataMap["strTenpoName_Config"] = afAjaxSearch_EscapeSJIS($("#strTenpoName_Meisai_" + vIdx).val());
        xDataMap["intShokuzaiMeisaiDispKbn_Config"] = $("#intShokuzaiMeisaiDispKbn_Meisai_" + vIdx).val();
        xDataMap["intJuchuMeisaiDispKbn_Config"] = $("#intJuchuMeisaiDispKbn_Meisai_" + vIdx).val();
        xDataMap["intSendingKbn_Config"] = $("#intSendingKbn_Meisai_" + vIdx).val();
        xDataMap["strSendingTime_Config"] = afAjaxSearch_EscapeSJIS($("#strSendingTime_Meisai_" + vIdx).val());
        xDataMap["strSendingTimeKbn_Config"] = $("#strSendingTimeKbnCSV_Meisai_" + vIdx).val();
        xConfigMode = $("#intGyomuNaiyo_Meisai_" + vIdx).val();
    }
    xDataMap["intGyomuNaiyo"] = xConfigMode;
    asDebugShowMap(xDataMap, "asOpenPopupMailConfigLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMeisai_Config").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj50/kensakuAjax_registConfigLayer.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asOpenPopupMailConfigLayer");
            try {
                <%'メール受信設定レイヤの表示初期化処理・レイヤを表示 '%>
                apResultMailConfigLayer = $.parseJSON(text);
                if (apResultMailConfigLayer.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    asInitialize_Config(false);
            } else {
                    asShowMessage_Config("<% Response.Write MSG_ERR001 %>");
        }
                asShowLayer("divConfigLayer");
    if (vMode == 0) {
        <%'新規登録時'%>
        $("#divInsertMode_Config").html("新規登録");
        $(".clsInsert_Config").show();
        $(".clsUpdate_Config").hide();
        $("#tdSelKigyo").removeClass("cell_header");
        $("#tdSelEigyosho").removeClass("cell_header");
        $("#tdSelTenpo").removeClass("cell_header");
        $("#tdSelShiiresaki").removeClass("cell_header");
        <% If apstrWkComType = CON_SIIRE Then %>
        $("#tdSelKigyo").addClass("cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki");
        $("#tdSelEigyosho").addClass("cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki");
        $("#tdSelTenpo").addClass("cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki");	
        <% Else %>
        $("#tdSelShiiresaki").addClass("cell_header_search ShiiresakiSearchAreaOpenerSecond");
        $("#tdSelEigyosho").addClass("cell_header_search EigyoshoSearchAreaOpenerSecond");
        $("#tdSelTenpo").addClass("cell_header_search TenpoSearchAreaOpenerSecond");


        <% End If %>
        } else {
        <%'修正時'%>
        $("#divInsertMode_Config").html("更新");
        $(".clsInsert_Config").hide();
        $(".clsUpdate_Config").show();
        <% If apstrWkComType = CON_SIIRE Then %>	
        $("#tdSelKigyo").removeClass("cell_header_search KigyoSearchAreaOpenerSecond_Shiiresaki");
        $("#tdSelEigyosho").removeClass("cell_header_search EigyoshoSearchAreaOpenerSecond_Shiiresaki");
        $("#tdSelTenpo").removeClass("cell_header_search TenpoSearchAreaOpenerSecond_Shiiresaki");
        <% Else %>
        $("#tdSelShiiresaki").removeClass("cell_header_search ShiiresakiSearchAreaOpenerSecond");
        $("#tdSelEigyosho").removeClass("cell_header_search EigyoshoSearchAreaOpenerSecond");
        $("#tdSelTenpo").removeClass("cell_header_search TenpoSearchAreaOpenerSecond");	
        <% End If %>
        $("#tdSelKigyo").addClass("cell_header");
        $("#tdSelEigyosho").addClass("cell_header");
        $("#tdSelTenpo").addClass("cell_header");
        $("#tdSelShiiresaki").addClass("cell_header");
    }
    $("#trSelectKbn").hide();
    $("#trSelShiiresaki").hide();
    $("#trSelEigyosho").hide();
    $("#trSelKigyo").hide();
    $("#trSelTenpo").hide();
    $("#trSending").hide();
    $("#trMailMeisaiDispFlg").hide();
    $("#trTsuChiTime").hide();
    $("#divJuchuOshirase").hide();
    $("#divHacchuOshirase").hide();
    $("#divSendTime").hide();
    $("#divSendTimeMessage_Juchu").hide();
    $("#divSendTimeMessage_Hacchu").hide();
    <%'受信設定レイヤのモードに応じて、表示する項目を制御' %>
    switch (xConfigMode) {
    case "<% cwStr(P_CON_KBN_GYOMU_JUCHU_OSHIRASE) %>":
					ag_lngKigyo_Config_FlagNoSelect = 1;
					afLoadSelect_lngKigyo_Config();
				    $("#divTitle_Config").html("メール受信設定(受注のお知らせ)");
				    $("#trSelectKbn").show();
				    $("#trSelEigyosho").show();
				    $("#trSelKigyo").show();
				    $("#trSelTenpo").show();
				    $("#trSending").show();
					$("#divJuchuOshirase").show();
					$("#divSendTime").show();
                    
                    //トーホー（発注）対象企業選択時の処理（送信時刻）
                    asChangeTenpogotoTankaUseKbn($("#intTenpogotoTankaUseKbn_Meisai_" + vIdx).val());

				    break;
				case "<% cwStr(P_CON_KBN_GYOMU_KEIJIBAN) %>":
					<% If apstrWkComType = CON_SIIRE Then %>
					ag_lngKigyo_Config_FlagNoSelect = 1;
					afLoadSelect_lngKigyo_Config();
					<% End If %>
	                $("#divTitle_Config").html("メール受信設定(掲示板の投稿)");
					$("#divUpdate_Config").hide();
	                $("#trSelectKbn").show();
					$("#trSelShiiresaki").show();
				    $("#trSelEigyosho").show();
				    $("#trSelKigyo").show();
				    $("#trSelTenpo").show();
	                break;
				case "<% cwStr(P_CON_KBN_GYOMU_SHOKUZAI_SHONIN) %>":
					ag_lngKigyo_Config_FlagNoSelect = 1;
					afLoadSelect_lngKigyo_Config();
					$("#divTitle_Config").html("メール受信設定(食材の承認・却下)");
				    $("#trSelKigyo").show();
					$("#trMailMeisaiDispFlg").show();
					$("#trTsuChiTime").show();
					break;
				case "<% cwStr(P_CON_KBN_GYOMU_SHOKUZAI_HACCHU)%>":
					ag_lngKigyo_Config_FlagNoSelect = 0;
					afLoadSelect_lngKigyo_Config();
					$("#divTitle_Config").html("メール受信設定(発注コメント)");
				    $("#trSelectKbn").hide();
				    $("#trSelEigyosho").show();
				    $("#trSelKigyo").show();
				    $("#trSelTenpo").hide();
				    $("#trSending").show();
				    $("#divHacchuOshirase").show();	
					$("#divSendTime").show();
					$("#divSendTimeMessage_Hacchu").show();
					break;
                }

            } catch (e) {
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                $("#divMeisai").show();
                <%End If%>
                asConsoleLog(e, "asOpenPopupMailConfigLayer");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr.responseText);
            $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr, "asOpenPopupMailConfigLayer");
            asConsoleLog(errorThrown, "asOpenPopupMailConfigLayer");
        },
        complete: function(xhr, textStatus) {
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_UriageMailConfig
'*  機能概要    : 登録処理（メール受信設定レイヤ）
'*  引数        : vMode:登録モード 0:新規登録 2:削除
'*              : vIdx:明細Index
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function asInsert_UriageMailConfig(vMode,vIdx) {
    var xGyomuNaiyo;
    var xMailAddress;
    var xMailAddressId;

    <%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()

    if (vMode == 0) {
        xGyomuNaiyo = $("#selGyomuNaiyo_" + vIdx).val();
        xMailAddress = $("#strMailAddress_" + vIdx).val();
        xMailAddressId = $("#strMailAddressId_" + vIdx).val();
    }else{
        xGyomuNaiyo = $("#intGyomuNaiyo_Meisai_" + vIdx).val();
        xMailAddressId = $("#strMailAddressId_Meisai_" + vIdx).val();
    }

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName              : $("#strLogName").val()
        ,intGyomuNaiyo          : xGyomuNaiyo
        ,strMailAddress_Config  : xMailAddress
        ,lngMailAddressId_Config: xMailAddressId
        ,intMailConfigUpdateKbn : vMode
        ,rdoSelectKbn           : 1
        ,rdoSendingKbn          : 0
        ,intEigyoshoCd_Config   : 0
        ,strSendingTime         : ""
    };

    $("#spanMessage_UriageMail").html("");

    asDebugShowMap(xDataMap, "asInsert_UriageMailConfig");

    csAspitAjaxJSON({
        name       : "asInsert_UriageMailConfig"
        ,url        : "../tmfj50/kensakuAjax_insertConfig.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'明細画面を再表示'%>
				asReDisplay_MeisaiSearch();
            }else if(json.intResultCode == <% cwStr(G_CON_RESULT_CODE_DUPLICATE) %>){
                alert("このメールアドレスは既に売上報告メールの受信設定済みです");
            }else {
                $("#spanMessage_UriageMail").html(json.strResultMessage);
                $("#idMessageBlock_UriageMail").show();
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            $("#spanMessage_UriageMail").html(json.strResultMessage);
            $("#idMessageBlock_UriageMail").show();

        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });

}
<%
'******
'*----- メール受信設定レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Config
'*  機能概要    : メール受信設定レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
%>
function asInitialize_Config(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#lblMailAddress").text(apResultMailConfigLayer.strMailAddress);
    $("#lngMailAddressId_Config").val(apResultMailConfigLayer.lngMailAddressID);
    $("#lngShiiresakiCd_Config").val(apResultMailConfigLayer.lngShiiresakiCd);
    $("#lblShiiresakiName_Config").text(apResultMailConfigLayer.strShiiresakiName);
    $("#intEigyoshoCd_Config").val(apResultMailConfigLayer.intEigyoshoCd);
    $("#lblEigyoshoName_Config").text(apResultMailConfigLayer.strEigyoshoName);
	$("#lngKigyoCd_Config").val(apResultMailConfigLayer.lngKigyoCd);
    $("#lblKigyoName_Config").text(apResultMailConfigLayer.strKigyoName);
	$("#intTenpoCd_Config").val(apResultMailConfigLayer.intTenpoCd);
    $("#lblTenpoName_Config").text(apResultMailConfigLayer.strTenpoName);
    $("#rdoShokuzaiMeisaiDispKbn_" + apResultMailConfigLayer.intShokuzaiMeisaiDispKbn).prop("checked",true);
    $("#rdoJuchuMeisaiDispKbn_" + apResultMailConfigLayer.intJuchuMeisaiDispKbn).prop("checked",true);
    $("#rdoSendingKbn_" + apResultMailConfigLayer.intSendingKbn).prop("checked",true);
    $("#intTenpogotoTankaUseKbn_Config").val(apResultMailConfigLayer.intTenpogotoTankaUseKbn);
    
    $('#selSendingTime option').filter(function(index){
    	return $(this).val() !== apResultMailConfigLayer.strSendingTime; 
    }).prop('selected', false);
	$('#selSendingTime option').filter(function(index){
    	return $(this).val() === apResultMailConfigLayer.strSendingTime; 
    }).prop('selected', true);
    $("#lblSelectCdName").text(apResultMailConfigLayer.strSelectCdName);
    $("#intGyomuNaiyo").val(apResultMailConfigLayer.intGyomuNaiyo);

    $("#rdoSelectKbn_<% cwStr(P_CON_KBN_SELECT_EIGYOSHO) %>").prop("checked",true);
    $("#lngShiiresaki_Config").prop("selectedIndex",0);
    $("#intEigyosho_Config").prop("selectedIndex",0);
    $("#lngKigyo_Config").prop("selectedIndex",0);
    $("#intTenpo_Config").prop("selectedIndex",0);
    $("#lngShiiresaki_Config").trigger("change");   <%'営業所セレクトボックスをリフレッシュさせるため'%>
    var xSendTimeKbnCSV = apResultMailConfigLayer.strSendingTimeKbnCSV;
    var xSendTimeKbnList = xSendTimeKbnCSV.split(",");
    for (var xIdx = 0; xIdx < 24; xIdx++) {
    	if (xSendTimeKbnList[xIdx] == "1") {
    		$("#chkTimeList_" + xIdx).prop("checked",true);
    	} else {
    		$("#chkTimeList_" + xIdx).prop("checked",false);
    	}
    }
    if (!vResetFlg) {
        <%'ParameterObj取得'%>
        apInsertParameter = cfCreateParameterObj("frmConfig");
        
        <%'閉じる前の確認要求(共通関数を上書き) '%>
        cfConfirmClosePopup = function() {
            var xFlgModify = false;
            if ($("input[name=rdoShokuzaiMeisaiDispKbn]:checked").val() !== cfConfirmClosePopup.intShokuzaiMeisaiDispKbn_Insert) {
                xFlgModify = true;
            }
            if ($("input[name=rdoJuchuMeisaiDispKbn]:checked").val() !== cfConfirmClosePopup.intJuchuMeisaiDispKbn_Insert) {
                xFlgModify = true;
            }
            if ($("#selSendingTime").val() !== cfConfirmClosePopup.selSendingTime_Insert) {
                xFlgModify = true;
            }            
            if ($("input[name=rdoSendingKbn]:checked").val() !== cfConfirmClosePopup.intSendingKbn_Insert) {
                xFlgModify = true;
            }
			for (var xIdx = 0; xIdx < 24; xIdx++) {
				if ($("#chkTimeList_" + xIdx + ":checked").val() !== eval("cfConfirmClosePopup.intShokuzaiMeisaiDispKbn_" + xIdx + "_Insert")) {
					xFlgModify = true;
				}
			}
            if (xFlgModify) {
                if (!confirm(MSG_COMF010)) {
                    return false;
                }
            }
            cfConfirmClosePopup = function() {return true};
            return true;
        };
        
        cfConfirmClosePopup.intShokuzaiMeisaiDispKbn_Insert = $("input[name=rdoShokuzaiMeisaiDispKbn]:checked").val();
        cfConfirmClosePopup.intJuchuMeisaiDispKbn_Insert = $("input[name=rdoJuchuMeisaiDispKbn]:checked").val();
        cfConfirmClosePopup.selSendingTime_Insert = $("#selSendingTime").val();
        cfConfirmClosePopup.intSendingKbn_Insert = $("input[name=rdoSendingKbn]:checked").val();
		for (var xIdx = 0; xIdx < 24; xIdx++) {
			eval("cfConfirmClosePopup.intShokuzaiMeisaiDispKbn_" + xIdx + "_Insert = $('#chkTimeList_" + xIdx + ":checked').val();");
		}
    }
    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#divMain_Config").show();
	asChangeSelectKbn();
}

<%'
'************************************************************************
'*  JS関数名    : afValidateInput_ConfigInsert
'*  機能概要    : 登録処理（メール受信設定レイヤ）
'*  引数        : vMode:登録モード 0:新規登録 1:更新 2:削除
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
function afValidateInput_ConfigInsert() {
	for (var xIdx = 0; xIdx < 24; xIdx++) {
		if ($("input[name=chkTimeList_" + xIdx + "]:checked").val() == "on") {
			return true;
		}
	}

	return false;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_Config
'*  機能概要    : 登録処理（メール受信設定レイヤ）
'*  引数        : vMode:登録モード 0:新規登録 1:更新 2:削除
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
%>
function asInsert_Config(vMode) {
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	<%' パラメータ取得 '%>
	asConsoleLog("パラメータ取得");
	var xDataMap = apInsertParameter.getDataMap();
	xDataMap["intMailConfigUpdateKbn"] = vMode;
	xDataMap["strSendingTime"] = afAjaxSearch_EscapeSJIS($("#selSendingTime").val());
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asInsert_Config");
	asConsoleLog("Ajax実行");
	$.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
	$.ajax({
		url: "../tmfj50/kensakuAjax_insertConfig.asp",
		data: xDataMap,
		success: function(text, textStatus) {
			asConsoleLog(text, "asUpdate_Meisai");
			try {
				<%'結果メッセージ表示'%>
				var xResult = $.parseJSON(text);
				if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
					<%'レイヤ内Divをクリア'%>
					$("#divMain_Config").hide();
					cfConfirmClosePopup = function() {return true};
		            asShowMessage_Config(xResult.strResultMessage);
			    }else if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_DUPLICATE) %>){
			        asShowDupliMessage_Config(xResult.strResultMessage);
			    }else{
			        asShowMessage_Config(xResult.strResultMessage);
				}
				
				asReDisplay_MeisaiSearch();
			} catch (e) {
				asShowMessage_Config("<% Response.Write MSG_ERR001 %>");
				<%If apblnConst_DebugMode Then%>
				<%'エラー内容を明細部に表示 '%>
				$("#divMeisai_Config").html(text);
				<%End If%>
				asConsoleLog(e, "asInsert_Config");
			}
		},
		error: function(xhr, textStatus, errorThrown) {
			<%' ajaxエラー '%>
			asShowMessage_Config("<% Response.Write MSG_ERR001 %>");
			<%If apblnConst_DebugMode Then%>
			<%'エラー内容を明細部に表示 '%>
			$("#divMeisai_Config").html(xhr.responseText);
			<%End If%>
			<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
			asConsoleLog(xhr);
			asConsoleLog(errorThrown);
		},
		complete: function(xhr, textStatus) {
			csSessionCheck_Ajax(xhr.responseText);
			<%' ajaxWait画面非表示化 '%>
			afAjaxWaitHide();
		}
	});
}

<%'
'************************************************************************
'*  JS関数名    : asCopy_Config
'*  機能概要    : 複写処理（メールアドレス設定レイヤ）
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asCopy_Config() {
	<%' ajaxWait画像を表示 '%>
	asConsoleLog("ajaxWait画像を表示");
	afAjaxWaitShow()
	var xDataMap = apInsertParameter.getDataMap();
	asConsoleLog("パラメータ取得完了");
	asDebugShowMap(xDataMap, "asCopy_Config");
	asConsoleLog("Ajax実行");
	
	$.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
	$("#divMeisai_Insert").load
		(  "../tmfj50/kensakuAjax_copyConfig.asp"
		  , xDataMap
		  , function(text, status) {asCopy_Config_CallBack(text, status);}
		);		
	
}

function asCopy_Config_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#hidCopyMode").val(1);
            $("#divTitle").html("メールアドレス設定複写");
            <% If apstrWkComType = CON_SIIRE Then %>
                $("#divInsertLayer").css("width",1050);
            <% Else %>
                $("#divInsertLayer").css("width",800);
            <% End If %>

			$(".clsInsert_Insert").show();
			$(".clsUpdate_Insert").hide();
            $("#divSendMail").hide();
            $("#divMeisai_Insert").show();
            break;
        }
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai_Insert").html(text);
        
        $("#divMeisai_Insert").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asCopy_Config");
        if (text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asCopy_Config");
        }
    }
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asCopy_Back
'*  機能概要    : 戻る処理（メールアドレス設定レイヤ）
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>

function asCopy_Back() {
	$("#divMeisai_Insert").html("");
	$(".clsInsert_Insert").hide();
	$(".clsUpdate_Insert").show();
	$("#divSendMail").show();
	$("#divInsertLayer").css("width",600);
    
}
<%'
'************************************************************************
'*  JS関数名    : asChangeSelectKbn
'*  機能概要    : 選択区分変更時処理
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'************************************************************************
%>
function asChangeSelectKbn() {
	if ($("input[name=rdoSelectKbn]:checked").val() == "<% cwStr(P_CON_KBN_SELECT_EIGYOSHO) %>") {
		$("#intEigyosho_Config").prop("disabled",false);		
		$("#intTenpo_Config").prop("disabled",true);		
	} else {
		asChangeKigyoSelect();
		$("#intEigyosho_Config").prop("disabled",true);

	}
}

function asChangeKigyoSelect() {
    if ($("#lngKigyo_Config").prop("selectedIndex") == 0 || $("input[name=rdoSelectKbn]:checked").val() == "<% cwStr(P_CON_KBN_SELECT_EIGYOSHO) %>") {	
        $("#intTenpo_Config").prop("disabled",true);
    } else {
        $("#intTenpo_Config").prop("disabled",false);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeTenpogotoTankaUseKbn
'*  機能概要    : 店舗毎単価使用区分フラグ
'*  引数        : vTenpogotoTankaUseKbn: 0:使用しない 1:使用する
'*  備考        : 無し
'*  更新履歴    : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
%>

function asChangeTenpogotoTankaUseKbn(vTenpogotoTankaUseKbn) {

    if(vTenpogotoTankaUseKbn == 1){
        $("#selSendingSokuji").removeClass("nodisp");
        $("#divSendTimeMessage_Juchu").hide();
        $("#divSendTimeMessage_TohoHacchu").show();
    }else{
        $("#selSendingSokuji").addClass("nodisp");
        $("#divSendTimeMessage_Juchu").show();
        $("#divSendTimeMessage_TohoHacchu").hide();
    }

}

<%
'******
'*----- 売上報告メール送信設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asInitialize_UriageMail
'*  機能概要    : 売上報告メール送信設定レイヤの表示初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asInitialize_UriageMail() {

    asChangeTenpoKubun();
    asChangeSortKubun();

    cfConfirmClosePopup = function() {

        /* 売上報告メール送信設定レイヤ用 */
        var xFlgModify = false;
        if ($("#idUriageMail_TenpoKubun input[name=lngUriageMail_TenpoKubun]:checked").val() !== cfConfirmClosePopup.lngUriageMail_TenpoKubun) {
            xFlgModify = true;
        }

        if ($("#strUriageSetteiTenpoCd").val() !== cfConfirmClosePopup.strUriageSetteiTenpoCd) {
            xFlgModify = true;
        }

        for (var xIdx = 0; xIdx < 24; xIdx++) {
            if ($("#chkUriageMail_TimeList_" + xIdx + ":checked").val() !== eval("cfConfirmClosePopup.chkUriageMail_TimeList_" + xIdx )) {
                xFlgModify = true;
            }
        }

        if ($("#selUriageMail_SendingTime").val() !== cfConfirmClosePopup.selUriageMail_SendingTime) {
            xFlgModify = true;
        }

        if ($("#idUriageMail_SortKubun input[name=lngUriageMail_SortKubun]:checked").val() !== cfConfirmClosePopup.lngUriageMail_SortKubun) {
            xFlgModify = true;
        }else{
            if ($("#idUriageMail_SortKubun input[name=lngUriageMail_SortKubun]:checked").val() == "<% cwStr(P_CON_KBN_SORT_TENPO) %>") {
                // 店舗CD順

                if ($("#idUriageMail_SogokeiKubun input[name=lngUriageMail_SogokeiKubun]:checked").val() !== cfConfirmClosePopup.lngUriageMail_SogokeiKubun) {
                    xFlgModify = true;
                }
            }else{
                // 店舗CD順以外
                if ($("#idUriageMail_ShokeiKubun input[name=lngUriageMail_ShokeiKubun]:checked").val() !== cfConfirmClosePopup.lngUriageMail_ShokeiKubun) {
                    xFlgModify = true;
                }

                if ($("#idUriageMail_SogokeiKubun_GC input[name=lngUriageMail_SogokeiKubun_GC]:checked").val() !== cfConfirmClosePopup.lngUriageMail_SogokeiKubun_GC) {
                    xFlgModify = true;
                }
            }
        }

        if ($("#idUriageMail_OutputKubun input[name=lngUriageMail_OutputKubun]:checked").val() !== cfConfirmClosePopup.lngUriageMail_OutputKubun) {
            xFlgModify = true;
        }

        if ($("#strUriageSetteiItemId").val() !== cfConfirmClosePopup.strUriageSetteiItemId) {
            xFlgModify = true;
        }

        if (apblnUriageMailTenpoLayerModified) {
            // 店舗設定レイヤ変更確認チェック
            if (!confirm("変更した内容はクリアされます。よろしいですか？")) {
                return false;
            }

            //設定店舗を初期状態に戻す
            $('#hidlngUriageMail_SetteiTenpo option').prop("selected","");

            var xstrTenpoCd = String($("#strUriageSetteiTenpoCd").val()).split(",");
            var xlngTenpoCnt = xstrTenpoCd.length;

            for (var xIdx = 0; xIdx < xlngTenpoCnt ; xIdx++) {
                $("#hidlngUriageMail_SetteiTenpo_" + xstrTenpoCd[xIdx]).prop("selected", "selected");
            }

            apblnSecondLayerModified = false;
            apblnUriageMailTenpoLayerModified = false;

        } else if (apblnUriageMailItemLayerModified) {
            // 出力項目設定レイヤ変更確認チェック

            var xItemId_Before = String($("#strUriageSetteiItemId").val()).split(",");
            var xItemId_After = String($("#strUriageSetteiItemId_After").val()).split(",");
   
            xItemId_Before = String(xItemId_Before.sort());
            xItemId_After = String(xItemId_After.sort());

            if (xItemId_Before != xItemId_After) {
                // 出力項目設定レイヤ用
                if (!confirm("変更した内容はクリアされます。よろしいですか？")) {
                    return false;
                }
            }

            apblnSecondLayerModified = false;
            apblnUriageMailItemLayerModified = false;

        }else if (xFlgModify) {
            // 売上報告メール送信設定レイヤ変更確認チェック
            if (!apblnSecondLayerModified) {
                if (!confirm("変更した内容はクリアされます。よろしいですか？")) {
                    return false;
                }

                cfConfirmClosePopup = function() {return true};
            }

        }

        return true;
    };

    //画面項目の値を保存
    cfConfirmClosePopup.lngUriageMail_TenpoKubun = $("#idUriageMail_TenpoKubun input[name=lngUriageMail_TenpoKubun]:checked").val();
    cfConfirmClosePopup.strUriageSetteiTenpoCd = $("#strUriageSetteiTenpoCd").val();
    cfConfirmClosePopup.strUriageSetteiItemId = $("#strUriageSetteiItemId").val();
    for (var xIdx = 0; xIdx < 24; xIdx++) {
        eval("cfConfirmClosePopup.chkUriageMail_TimeList_" + xIdx + " = $('#chkUriageMail_TimeList_" + xIdx + ":checked').val();");
    } 
    cfConfirmClosePopup.selUriageMail_SendingTime = $("#selUriageMail_SendingTime").val();
    cfConfirmClosePopup.lngUriageMail_SortKubun = $("#idUriageMail_SortKubun input[name=lngUriageMail_SortKubun]:checked").val();
    if ($("#idUriageMail_SortKubun input[name=lngUriageMail_SortKubun]:checked").val() == "<% cwStr(P_CON_KBN_SORT_TENPO) %>") {
        cfConfirmClosePopup.lngUriageMail_SogokeiKubun = $("#idUriageMail_SogokeiKubun input[name=lngUriageMail_SogokeiKubun]:checked").val();
    }else{
        cfConfirmClosePopup.lngUriageMail_ShokeiKubun = $("#idUriageMail_ShokeiKubun input[name=lngUriageMail_ShokeiKubun]:checked").val();
        cfConfirmClosePopup.lngUriageMail_SogokeiKubun_GC = $("#idUriageMail_SogokeiKubun_GC input[name=lngUriageMail_SogokeiKubun_GC]:checked").val();
    }
    cfConfirmClosePopup.lngUriageMail_SortKubun = $("#idUriageMail_SortKubun input[name=lngUriageMail_SortKubun]:checked").val();
    cfConfirmClosePopup.lngUriageMail_OutputKubun = $("#idUriageMail_OutputKubun input[name=lngUriageMail_OutputKubun]:checked").val();

}
<%'
'************************************************************************
'*  JS関数名    : asChangeTenpoKubun
'*  機能概要    : 店舗名の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asChangeTenpoKubun() {

    var xTenpoKubun = $("#idUriageMail_TenpoKubun input[name=lngUriageMail_TenpoKubun]:checked").val();
    switch (xTenpoKubun) {
        case "<% cwStr(P_CON_KBN_TENPO_ALL) %>":
            //----------全ての店舗----------
				$("#imgUriageMailSetteiLayer_Setting_Tenpo").hide();
				$("#imgUriageMailSetteiLayer_Setting_Tenpo_Gray").show();
				$("#idSetteiTenpo").hide();
                
            break;

        case "<% cwStr(P_CON_KBN_TENPO_SELECT) %>":
            //----------店舗指定----------
            $("#imgUriageMailSetteiLayer_Setting_Tenpo").show();
				$("#imgUriageMailSetteiLayer_Setting_Tenpo_Gray").hide();
				$("#idSetteiTenpo").show();
           break;

    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeSortKubun
'*  機能概要    : 並び順の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asChangeSortKubun() {


    var xSortKubun = $("#idUriageMail_SortKubun input[name=lngUriageMail_SortKubun]:checked").val();
    switch (xSortKubun) {
        case "<% cwStr(P_CON_KBN_SORT_TENPO) %>":
            //----------店舗CD順----------
		    $("#trUriageMail_Sort_Tenpo").show();
		    $("#trUriageMail_Sort_GyotaiChiku").hide();

            break;

        case "<% cwStr(P_CON_KBN_SORT_GYOTAI_TENPO) %>":
            //----------業態CD、店舗CD順----------
            $("#lblUriageMail_Sort_GyotaiChiku").text("業態小計出力");
		    $("#trUriageMail_Sort_Tenpo").hide();
		    $("#trUriageMail_Sort_GyotaiChiku").show();

            break;

        case "<% cwStr(P_CON_KBN_SORT_CHIKU_TENPO) %>":
            //----------地区CD、店舗CD順----------
            $("#lblUriageMail_Sort_GyotaiChiku").text("地区小計出力");
		    $("#trUriageMail_Sort_Tenpo").hide();
		    $("#trUriageMail_Sort_GyotaiChiku").show();

            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUriageMailSetteiItemLayer
'*  機能概要    : 出力項目設定レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asOpenPopupUriageMailSetteiItemLayer() {

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName          : $("#strLogName").val()
        ,strOutputItemId      : $("#strUriageSetteiItemId").val()
    };

    asDebugShowMap(xDataMap, "asOpenPopupUriageMailSetteiItemLayer")

    <%' レイヤDivをクリア '%>
    $("#divMain_UriageMailSetteiItemLayer").html("");
    $("#idMessage_UriageMailSetteiItemLayer").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_UriageMailSetteiItemLayer"
        ,name       : "asOpenPopupUriageMailSetteiItemLayer"
        ,url        : "../tmfj50/kensakuAjax_uriageMailSetteiLayer_outputItem.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#hidUriageMailSetteiItemLayer_Result").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    break;
                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    $("#idMessage_UriageMailSetteiItemLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    $("#idMessageBlock_UriageMailSetteiItemLayer").show();
                    break;
                default:
                    <%' エラー '%>
                    $("#idMessage_UriageMailSetteiItemLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    $("#idMessageBlock_UriageMailSetteiItemLayer").show();
                    break;
            }

            cfOpenPopupSecond("divUriageMailSetteiItemLayer", (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
            asInitialize_UriageMail_Item();
        }

        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
        
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>        
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
});

}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_UriageMail
'*  機能概要    : 入力検索条件を検証する(売上報告メール送信設定レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function afValidateInput_UriageMail() {

    var $xObj;
    var xCheck = false;

    if ($("#idUriageMail_TenpoKubun input[name=lngUriageMail_TenpoKubun]:checked").val() =="<% cwStr(P_CON_KBN_TENPO_SELECT) %>") {
        if ($("#strUriageSetteiTenpoCd").val() == "") {
            alert("店舗を選択してください");
            return false;
        }
    }


    //送信時刻
    <%'送信時刻：必須チェック '%>
    for (var xIdx = 0; xIdx < 24; xIdx++) {
        if ($("#chkUriageMail_TimeList_" + xIdx + ":checked").val() == "1") {
            xCheck = true;
            break;
        }
    }

    if (!xCheck) {
        alert("送信時刻を選択してください");
        return false;
    }


    <%'出力項目：必須チェック '%>
    if ($("#strUriageSetteiItemId").val() == "") {
        alert("出力項目を選択してください");
        return false;
    }
    

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asUriageMailSettei_Update
'*  機能概要    : 登録・更新・削除処理
'*  引数        : vMode:登録モード 0:新規登録 1:更新 2:削除
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asUriageMailSettei_Update(vMode) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = apUriageMailParameter.getDataMap();
    xDataMap["lngUpdateKubun"]  = vMode;

    asDebugShowMap(xDataMap, "asUriageMailSettei_Update");

    $("#idMessage_UriageMailSetteiLayer").html("");

    csAspitAjaxJSON({
        name       : "asUriageMailSettei_Update"
        ,url        : "../tmfj50/kensakuAjax_uriageMailSetteiLayer_update.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divMain_UriageMailSetteiLayer").html("");
            }

            $("#idMessage_UriageMailSetteiLayer").html(json.strResultMessage);
            $("#idMessageBlock_UriageMailSetteiLayer").show();

            if (vMode != <% cwStr(P_CON_KBN_MASTER_UPDATE) %>) {
                <%'明細画面を再表示'%>
                asReDisplay_MeisaiSearch();
            }

        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            $("#idMessage_UriageMailSetteiLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#idMessageBlock_UriageMailSetteiLayer").show();

        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
            cfConfirmClosePopup = function() {return true};

        }
    });
}
<%
'******
'*----- 店舗設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asInitialize_UriageMail_Tenpo
'*  機能概要    : 店舗設定設定レイヤの表示初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asInitialize_UriageMail_Tenpo() {

    frmUriageMail_TenpoSearch.reset();
    apUriageMailTenpoParameter = cfCreateParameterObj("frmUriageMail_TenpoSearch");
    apblnSecondLayerModified = true;

}

<%'
'************************************************************************
'*  JS関数名    : asSetSetteiTenpo
'*  機能概要    : 一時保存処理（店舗設定レイヤ）
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function asSetSetteiTenpo() {

    if ($("#hidlngUriageMail_SetteiTenpo").val() == null) {
        alert("店舗を選択してください");
        return false;
    }

    apblnUriageMailTenpoLayerModified = false;

    var xstrTenpoCd = String($("#hidlngUriageMail_SetteiTenpo").val()).split(",");
    var xlngTenpoCnt = xstrTenpoCd.length;

    var xstrTenpoName = $("#hidlngUriageMail_SetteiTenpo option[value=" + xstrTenpoCd[0] + "]").text();

    if (xlngTenpoCnt > 1) {
        xstrTenpoName = "(" + xstrTenpoName + "、他"  + String(xlngTenpoCnt - 1) + "店舗）"

    }else{
        xstrTenpoName = "(" + xstrTenpoName + "）"

    }

    $("#idSetteiTenpo").html(xstrTenpoName);
    $("#strUriageSetteiTenpoCd").val($("#hidlngUriageMail_SetteiTenpo").val());

    cfClosePopupSecond();
    apblnSecondLayerModified = false;

}
<%'
'************************************************************************
'*  JS関数名    : asClear_UriageMailTenpoLayer
'*  機能概要    : 店舗設定レイヤのクリアボタン押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asClear_UriageMailTenpoLayer() {

    frmUriageMail_TenpoSearch.reset();
}
<%'
'************************************************************************
'*  JS関数名    : asSearch_UriageMail_TenpoData
'*  機能概要    : 店舗検索実行処理（店舗設定レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asSearch_UriageMail_TenpoData() {


    if (!afValidateInput_UriageMailTenpoLayer()) {
        return;
    }

    //設定店舗を初期状態に戻す
    $('#hidlngUriageMail_SetteiTenpo option').prop("selected","");

    var xstrTenpoCd = String($("#strUriageSetteiTenpoCd").val()).split(",");
    var xlngTenpoCnt = xstrTenpoCd.length;

    for (var xIdx = 0; xIdx < xlngTenpoCnt ; xIdx++) {
        $("#hidlngUriageMail_SetteiTenpo_" + xstrTenpoCd[xIdx]).prop("selected", "selected");
    }

    $("#divMain_UriageMailSetteiTenpoLayer_Meisai").html("");
    $("#idMessage_UriageMailSetteiTenpoLayer").html("");

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    var xDataMap = apUriageMailTenpoParameter.getDataMap();
    xDataMap["strSetteiTenpoCd"]  = String($("#strUriageSetteiTenpoCd").val());
    xDataMap["strSetteiTenpoCd_Select"]  = String($("#hidlngUriageMail_SetteiTenpo").val());

    asDebugShowMap(xDataMap, "asSearch_UriageMail_TenpoData")

    csAspitLoad({
        selector   : "#divMain_UriageMailSetteiTenpoLayer_Meisai"
        ,name       : "asSearch_UriageMail_TenpoData"
        ,url        : "../tmfj50/kensakuAjax_uriageMailSetteiLayer_searchTenpo.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR){

            switch ($("#hidUriageMailSetteiTenpoLayer_Result").val() - 0) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    apblnUriageMailTenpoLayerModified = true;
                    break;

                case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                    <%' 検索データなし '%>
                    $("#idMessage_UriageMailSetteiTenpoLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NO_DATA) %>");
                    $("#idMessageBlock_UriageMailSetteiTenpoLayer").show();
                    break;

                case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                    <%' エラー（リトライ可能） '%>
                    $("#idMessage_UriageMailSetteiTenpoLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    $("#idMessageBlock_UriageMailSetteiTenpoLayer").show();
                    break;
                default:
                    <%' エラー '%>
                    $("#idMessage_UriageMailSetteiTenpoLayer").html("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    $("#idMessageBlock_UriageMailSetteiTenpoLayer").show();
                    break;
            }

        }
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus){
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
            csSetPopupSize();
        }
});

}
<%'
'************************************************************************
'*  JS関数名    : afValidateInput_UriageMailTenpoLayer
'*  機能概要    : 店舗設定レイヤの入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function afValidateInput_UriageMailTenpoLayer() {

    <%'全角から半角へ変更(From) '%>
    cfConvertToHankaku_ById("idUriageMail_TenpoSearch_txtCodeFrom");
    <%'数値チェック(From) %>
    if (!cfValidateIsCode_ById("idUriageMail_TenpoSearch_txtCodeFrom", 1)) {
        return false;
    }
    <%'全角から半角へ変更(To) '%>
    cfConvertToHankaku_ById("idUriageMail_TenpoSearch_txtCodeTo");
    <%'数値チェック(To) %>
    if (!cfValidateIsCode_ById("idUriageMail_TenpoSearch_txtCodeTo", 1)) {
        return false;
    }
    <%'大小比較チェック) '%>
    if (!cfValidateNumCompare_ById("idUriageMail_TenpoSearch_txtCodeFrom", "idUriageMail_TenpoSearch_txtCodeTo")) {
        return false;
    }
    <%'名称検索SQLチェック '%>
    cfValidateSQL_ById("idUriageMail_TenpoSearch_txtName");
    <%'文字数チェック(30byte) '%>
    if (!cfValidateZenkakuLength_ById("idUriageMail_TenpoSearch_txtName", 30)) {
        return false;
    }
    return true;

}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_UriageMailSetteiTenpoLayer
'*  機能概要    : 店舗設定レイヤのページ遷移処理(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asReDisplay_UriageMailSetteiTenpoLayer() {

    var xlngDisplayCount = $("#hidUriageMailSetteiTenpoLayer_lngDisplayCount").val() - 0;
    var xlngPageHoukou;
    var xlngRcdNumber = $("#hidUriageMailSetteiTenpoLayer_lngRcdNumber").val() - 0;
    switch (this.id) {
        case "imgUriageMailSetteiTenpoLayer_PagePrev":    <%'前ページに戻る'%>
            xlngPageHoukou = 2;
            break;
        case "lngUriageMailSetteiTenpoLayer_CurrentPage":  <%'指定ページへ移動'%>
            xlngPageHoukou = 2;
            xlngRcdNumber = (xlngDisplayCount * ($("#lngUriageMailSetteiTenpoLayer_CurrentPage").val() - 0));
            break;
        case "imgUriageMailSetteiTenpoLayer_PageNext":    <%'次ページに進む'%>
            xlngPageHoukou = 1;
            break;
    }


    var xDataMap = {
        strLogName                                     : $("#strLogName").val()
        ,idUriageMailTenpoLayer_lngPageHoukou           : xlngPageHoukou
        ,idUriageMailTenpoLayer_lngDisplayCount         : xlngDisplayCount
        ,idUriageMailTenpoLayer_lngRcdNumber            : xlngRcdNumber
        ,idUriageMail_TenpoSearch_txtCodeFrom           : $("#hidUriageMailSetteiTenpoLayer_strTenpoCodeFrom").val()
        ,idUriageMail_TenpoSearch_txtCodeTo             : $("#hidUriageMailSetteiTenpoLayer_strTenpoCodeTo").val()
        ,idUriageMail_TenpoSearch_txtName               : afAjaxSearch_EscapeSJIS($("#hidUriageMailSetteiTenpoLayer_strTenpoName").val())
        ,lngUriageMail_Select                           : $("#hidUriageMailSetteiTenpoLayer_lngSelect").val()
        ,strSetteiTenpoCd                               : String($("#strUriageSetteiTenpoCd").val())
        ,strSetteiTenpoCd_Select                        : String($("#hidlngUriageMail_SetteiTenpo").val())
    };

    csAspitLoad({
        selector   : "#divMain_UriageMailSetteiTenpoLayer_Meisai"
        ,name       : "asReDisplay_UriageMailSetteiTenpoLayer"
        ,url        : "../tmfj50/kensakuAjax_uriageMailSetteiLayer_searchTenpo.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR){}
        ,error      : function(responseText, textStatus, jqXHR){ // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus){
            csSetPopupSize();
        }
});

}

<%
'************************************************************************
'*  JS関数名    : afTenpoMultiSelectCheckBox_AllCheck
'*  機能概要    : 店舗選択のチェックボックスボタンを全選択する
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function afTenpoMultiSelectCheckBox_AllCheck() {
    $("#idUriageMailTenpoSearchArea_MeisaiTable input:checkbox").prop("checked", true);
    $("#idUriageMailTenpoSearchArea_MeisaiTable input:checkbox").each(function(){
        afOnChangeTenpoMultiSelectCheckBox($(this)[0]);
    });
}

<%
'************************************************************************
'*  JS関数名    : afTenpoMultiSelectCheckBox_AllCheckOff
'*  機能概要    : 店舗選択のチェックボックスボタンを全選択解除する
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function afTenpoMultiSelectCheckBox_AllCheckOff() {
    $("#idUriageMailTenpoSearchArea_MeisaiTable input:checkbox").prop("checked", false);
    $("#idUriageMailTenpoSearchArea_MeisaiTable input:checkbox").each(function(){
        afOnChangeTenpoMultiSelectCheckBox($(this)[0]);
    });
}
<%
'************************************************************************
'*  JS関数名    : afOnChangeTenpoMultiSelectCheckBox
'*  機能概要    : 店舗選択のチェックボックス押下時処理
'*  引数        : xObj : オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function afOnChangeTenpoMultiSelectCheckBox(xObj) {
    if (xObj.checked == true) {
        $("#hidlngUriageMail_SetteiTenpo_" + xObj.value).prop("selected", "selected");
    } else {
        $("#hidlngUriageMail_SetteiTenpo_" + xObj.value).prop("selected","");
    }
}

<%
'******
'*----- 出力項目設定レイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asInitialize_UriageMail_Item
'*  機能概要    : 売上報告メール送信設定レイヤの表示初期化処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>

function asInitialize_UriageMail_Item() {

    apblnUriageMailItemLayerModified = true;
    apblnSecondLayerModified = true;

}
<%
'************************************************************************
'*  JS関数名    : afItemSelectCheckBox_AllCheck
'*  機能概要    : 出力項目選択のチェックボックスボタンを全選択する
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function afItemSelectCheckBox_AllCheck() {
    $("#divMain_UriageMailSetteiItemLayer input:checkbox").prop("checked", true);
    $("#divMain_UriageMailSetteiItemLayer input:checkbox").each(function(){
        afOnChangeItemSelectCheckBox($(this)[0]);
    });
}
<%
'************************************************************************
'*  JS関数名    : afItemSelectCheckBox_AllCheckOff
'*  機能概要    : 出力項目選択のチェックボックスボタンを全選択解除する
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function afItemSelectCheckBox_AllCheckOff() {
    $("#divMain_UriageMailSetteiItemLayer input:checkbox").prop("checked", false);
    $("#divMain_UriageMailSetteiItemLayer input:checkbox").each(function(){
        afOnChangeItemSelectCheckBox($(this)[0]);
    });
}
<%
'************************************************************************
'*  JS関数名    : afOnChangeItemSelectCheckBox
'*  機能概要    : 出力項目選択のチェックボックス押下時処理
'*  引数        : xObj : オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function afOnChangeItemSelectCheckBox(xObject) {

    var xItemId_After = $("#strUriageSetteiItemId_After").val();

    if (xObject.checked == true) {
        if (xItemId_After != "") {
            xItemId_After = xItemId_After + ","
        }
        xItemId_After = xItemId_After + xObject.value;


    } else {
        xItemId_After = xItemId_After.replace(xObject.value,"")
    }

    xItemId_After = xItemId_After.replace(",,",",");

    //先頭に「,」がある場合は削除
    if (xItemId_After.substring(0,1) == ",") {
        xItemId_After = xItemId_After.substring(1);
    }

    //後方に「,」がある場合は削除
    if (xItemId_After.substring(xItemId_After.length - 1) == ",") {
        xItemId_After = xItemId_After.substring(0,xItemId_After.length - 1);
    }

    $("#strUriageSetteiItemId_After").val(xItemId_After);
}
<%'
'************************************************************************
'*  JS関数名    : asSetOutputItem
'*  機能概要    : 一時保存処理（出力項目設定レイヤ）
'*  引数        : 
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function asSetOutputItem() {
var xstrItemId = "";
var xstrItemName = "";
var xlngItemCnt = 0;
var xlngRecordCnt = 0;

    xlngRecordCnt = $("#hidlngUriageSetteiItemRecordCnt").val();

    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        if($("#chkItemFlg_" + xIdx).prop('checked')) {
            if (xstrItemId == "") {
                xstrItemId = $("#lngItemId_" + xIdx).val();
                xstrItemName = $("#strItemName_" + xIdx).html();
                xlngItemCnt = 1;
            }else{
                xstrItemId = xstrItemId + "," + $("#lngItemId_" + xIdx).val();
                xstrItemName = xstrItemName + "、" + $("#strItemName_" + xIdx).html();
                xlngItemCnt = xlngItemCnt + 1;
            }
        }
    }

    if (xlngItemCnt == 0) {
        alert("出力項目を選択してください");
        return;
    }

    if (xlngItemCnt > <% cwStr(P_CON_OUTPUT_MAX) %>) {
        alert("出力設定できる項目は" + "<% cwStr(P_CON_OUTPUT_MAX) %>" + "項目までです");
        return;
    }

    apblnUriageMailItemLayerModified = false;

    $("#idUriageMail_OutputItemName").html(xstrItemName);
    $("#strUriageSetteiItemId").val(xstrItemId);
    $("#strUriageSetteiItemId_After").val(xstrItemId);

    cfClosePopupSecond();
    apblnSecondLayerModified = false;

}
    
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Config
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'************************************************************************
%>
function asShowMessage_Config(vMessage) {
    $("#spanMessage_Config").html(vMessage);
    $("#idMessageBlock_Config").show();
    afAjaxWaitHide();
}
    
<%'
'************************************************************************
'*  JS関数名    : asShowDupliMessage_Config
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************
%>
function asShowDupliMessage_Config(vMessage) {
    $("#spanDupliMessage_Config").html(vMessage);
    $("#idDupliMessageBlock_Config").show();
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : afValidateIsMailAddress
'*  機能概要    : メールアドレスRFC違反チェック
'*  引数        : $vObj : イベント発生元オブジェクト
'*  備考        : RFC違反のメールアドレスは登録不可とする
'*  更新履歴    : Rev 18.10.26  RFC違反メールアドレスチェック対応 by 末永
'*              : Rev 18.11.12  使用不可文字が取得できない不具合を修正 by 末永
'************************************************************************
%>
function afValidateIsMailAddress($vObj) {
    var xValue=$vObj.val();
    var xIdx = xValue.search(/[^0-9a-zA-Z\.~\-_@]/);
    if(xIdx >= 0){  	
        alert("メールアドレスに使用できない文字が含まれています。");
        return false;
    }

    if(xValue.match(/\.\.|\.@/)){
        alert("メールアドレスが不正です。もう一度確認して下さい。");
        return false;
    }
    return true;
}
// -->
</script>
<%
End Sub
%>
