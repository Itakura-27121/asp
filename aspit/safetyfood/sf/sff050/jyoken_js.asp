<!-- Rev 24.7.31 jyoken_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Jyoken()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Jyoken() 
'*  機能概要    : 条件入力画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.24 新規作成 by 鈴木
'*              : Rev 12.4.16 タブレット端末での表示に対応 by 鈴木
'*              : Rev 12.10.15 「予算グループ」の追加 by 吉村
'*              : Rev 13.9.24 項目選択ダウンロード対応 by 成尾
'*              : Rev 13.9.26  検索条件追加、画像無し商品一覧追加 by 吉村
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 16.11.16 No.16_037 国分商品検索画面改修(クッキー保存の追加・検索条件日付関連の修正) by 藤本
'*              : Rev 17.11.13 No.17_065 商品情報検索システム改修_2次(hidCommandInitFlagを追加) by 矢俣
'*              : Rev 24.7.31  V2A9-856 iOS17・Android13対応（s-1248）  by 堺
'************************************************************************

	'エラー発生時はJavascriptを読み込まない
	If agintDefault_ErrCd <> 0 Then Exit Sub
	
	'クッキー操作関数を呼び出し
	Call csSetCookie
	'jyoken/include.aspの検索条件の入力用Javascript生成関数を呼び出し
	Call asCreateHtml_JyokenJavascript_AllJyoken()
	
	'ダウンロードレイヤーのJavascript
	Call asCreateJavascriptHtml_DownloadLayer
	Call asCreateJavascriptHtml_CatalogLayer()
	Call asCreateJavascriptHtml_SelectDownloadLayer()
%>
<script type="text/javascript">
<!--

<%
Call csFuncIsBlank()
Call csFuncIsCode()
Call csFuncIsNumeric()
Call csFuncIsNumeric2()
Call csFuncNumcompare()
Call csFuncDatecompare()
Call csFuncChkLength()
Call csFuncChkSQL()
Call csFuncChkDate()
Call csFuncChkSyokuzaiCd()
Call csFuncChkZenkaku()
%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン(img_buttonクラスを保持)押下時処理
	//---------------------------------------------------
	$(".img_button").live("click", function(){
	
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			
			// 『検索実行』（コマンド）
			case "imgCmdSearch":
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// 入力値チェック + 検索フォームにセット
				if (afCheckAndSetKensakuInfo() == false) { break; }
				// 入力検索条件以外の値をフォームにセット
				$("#hidShoriMode"   ).val( "<%= P_CON_SHORI_MODE_MEISAI%>" );
				$("#hidCurrentPage" ).val( "1" );
				$("#hidMeisaiKubun" ).val( $("input[name=rdoMeisaiKubun]:checked").val() );
				$("#hidWithImage"   ).val( $("#chkWithImage:checked").val() );
				$("#hidDispCnt"     ).val( $("select[name=selDispCnt]").val() );
				$("#hidOrderTarget" ).val( $("input[name=rdoOrderTarget]:checked").val() );
				$("#hidOrderKubun"  ).val( $("select[name=selOrderKubun]").val() );
				$("#hidSearchTarget").val( $("#selSearchTarget").val() );
				$("#hidCommandInitFlag" ).val( "1" );
				// クッキー値保存
				csSetCookie("cookieWithImage", $("#hidWithImage").val());
				csSetCookie("cookieDispCnt", $("#hidDispCnt").val());
				csSetCookie("cookieDisp_A", $("#idLargeSegmentToggleBlock_A").css("display"));
				csSetCookie("cookieDisp_B", $("#idLargeSegmentToggleBlock_B").css("display"));
				csSetCookie("cookieDisp_C", $("#idLargeSegmentToggleBlock_C").css("display"));
				csSetCookie("cookieDisp_A1", $("#idMiddleSegmentBlock_A1").css("display"));
				csSetCookie("cookieDisp_A2", $("#idMiddleSegmentBlock_A2").css("display"));
				csSetCookie("cookieDisp_A3", $("#idMiddleSegmentBlock_A3").css("display"));
				csSetCookie("cookieDisp_A4", $("#idMiddleSegmentBlock_A4").css("display"));
				csSetCookie("cookieDisp_A5", $("#idMiddleSegmentBlock_A5").css("display"));
				csSetCookie("cookieDisp_C1", $("#idMiddleSegmentBlock_C1").css("display"));
				csSetCookie("cookieDisp_C2", $("#idMiddleSegmentBlock_C2").css("display"));
				csSetCookie("cookieDisp_C3", $("#idMiddleSegmentBlock_C3").css("display"));
				
				<%' 検索条件最上部についてクッキー値保存 '%>
				csSetCookie("rdoMeisaiKubun"  , $("input[name=rdoMeisaiKubun]:checked").val());
				csSetCookie("chkWithImage"    , $("#chkWithImage").prop("checked"));
				csSetCookie("rdoOrderTarget"  , $("input[name=rdoOrderTarget]:checked").val());
				csSetCookie("selOrderKubun"   , $("#selOrderKubun").val());
				csSetCookie("selSearchTarget" , $("#selSearchTarget").val());				
				
				// 検索実行
				afAjax_ExecuteSearch_Display();
				break;
			
			// 『ダウンロード』（コマンド）
			case "imgCmdDownload":
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// 入力値チェック + 検索フォームにセット
				if (afCheckAndSetKensakuInfo() == false) { break; }
				// ダウンロードレイヤー表示
				afAjax_ReloadDownloadLayer();
				afAjax_ReloadCatalogLayer();
				break;
			
			// 『再検索』（コマンド）
			case "imgCmdReSearch":
				// 条件入力画面に戻る
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JYOKEN%>");
				$("#hidWorkDateTime").val(""); // ← ワーク日時をクリアすることで現在のワークを破棄
				$("#hidMeisaiCount").val("");
				frmReload.submit();
				break;
			
			// 戻るボタン押下時処理
			case "imgReturn" :
				afAjaxWaitShow()
				// 条件修正フラグを立てて条件入力画面に戻る
				$("#hidJyokenReturnFlag").val("1");
				$("#hidMeisaiCount").val("");
				$("#hidShoriMode").val("<%= P_CON_SHORI_MODE_JYOKEN%>");
				frmReload.submit();
				break;
			
			// クリアボタン押下時処理
			case "imgClear_A" :
			case "imgClear_B" :
			case "imgClear_C" :
				afClearForm(xName.slice(-1));
				break;
				
			// 大ブロック表示切替ボタン押下時処理
			case "imgToggle_J" :
			case "imgToggle_A" :
			case "imgToggle_B" :
			case "imgToggle_C" :
				afToggleLargeBlock(xName.slice(-1));
				break;
				
			// 中ブロック表示切替ボタン押下時処理
			case "imgToggle_A1" :
			case "imgToggle_A2" :
			case "imgToggle_A3" :
			case "imgToggle_A4" :
			case "imgToggle_A5" :
			case "imgToggle_C1" :
			case "imgToggle_C2" :
			case "imgToggle_C3" :
				afToggleMiddleBlock(xName.slice(-2));
				break;
				
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

    <%'表示順選択ラジオボタン変更時処理'%>
	$("input[name=rdoOrderTarget]:checked").live("change", asChangeHyojiJun);

	// ▽▽▽▽ 初期実行処理 ▽▽▽▽
	
	// コマンドボタンの表示制御
	$("*[name=imgCmdSearch]").css("display", "block");   // 検索実行
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	$("*[name=imgCmdDownload]").css("display", "block"); // ダウンロード(PCのみ表示)
	<%End If%>
	<%If apintJyoken_WorkJyokenCnt > 0 Then%>
	$("*[name=imgCmdReSearch]").css("display", "block"); // 再検索(検索後のみ表示)
	<%End If%>

    <%' 検索条件最上部についてクッキー値の適用 '%>
		
	var xCookieVal = "";
    xCookieVal = csGetCookie("rdoMeisaiKubun")
    if(xCookieVal!=""){
        $("input[name=rdoMeisaiKubun]").val([xCookieVal]);
    }
    xCookieVal = csGetCookie("chkWithImage")
    if(xCookieVal!=""){
        $("#chkWithImage").prop("checked",(xCookieVal == "true"));
    }
    xCookieVal = csGetCookie("rdoOrderTarget")
    if(xCookieVal!=""){
        $("input[name=rdoOrderTarget]").val([xCookieVal]);
    }
    xCookieVal = csGetCookie("selOrderKubun")
    if(xCookieVal!=""){
        $("#selOrderKubun").val(xCookieVal);
    }
    xCookieVal = csGetCookie("selSearchTarget")
    if(xCookieVal!=""){
        $("#selSearchTarget").val(xCookieVal);
    }
	
	// 検索条件の初期表示を実行
	afInitDispJyoken();
	
	// 各ブロックの初期折りたたみ処理
	<%If Trim(CStr(Request("cookieDisp_A")))  = "none"  Then%>$("*[name=imgToggle_A]" ).trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_B")))  = "none"  Then%>$("*[name=imgToggle_B]" ).trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_C")))  = "none"  Then%>$("*[name=imgToggle_C]" ).trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_A1"))) = "block" Then%>$("*[name=imgToggle_A1]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_A2"))) = "block" Then%>$("*[name=imgToggle_A2]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_A3"))) = "block" Then%>$("*[name=imgToggle_A3]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_A4"))) = "block" Then%>$("*[name=imgToggle_A4]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_A5"))) = "block" Then%>$("*[name=imgToggle_A5]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_C1"))) = "block" Then%>$("*[name=imgToggle_C1]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_C2"))) = "block" Then%>$("*[name=imgToggle_C2]").trigger("click");<%End If%>
	<%If Trim(CStr(Request("cookieDisp_C3"))) = "block" Then%>$("*[name=imgToggle_C3]").trigger("click");<%End If%>
	
	// 検索条件表示を行う場合、入力の無いブロックは非表示
	<%If apintJyoken_WorkJyokenCnt > 0 Then%>
	if ($("#tblJyokenDisp_A").html().length <= 15) { $("#divJyokenDisp_A").hide(); }
	if ($("#tblJyokenDisp_B").html().length <= 15) { $("#divJyokenDisp_B").hide(); }
	if ($("#tblJyokenDisp_C").html().length <= 15) { $("#divJyokenDisp_C").hide(); }
	<%End If%>
	
	// 明細件数オーバー時、メッセージ表示
	<%If aplngJyoken_MeisaiCount > P_CON_MAX_MEISAI_COUNT Then%>
	afDisplayMessage("検索結果が<%= FormatNumber(P_CON_MAX_MEISAI_COUNT, 0, 0, 0, -1)%>件を超える(件数：<%= FormatNumber(aplngJyoken_MeisaiCount, 0, 0, 0, -1)%>)為、条件を絞り込んでください");
	<%End If%>
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	// △△△△ 初期実行処理 △△△△
	
})

// フォームのクリア処理
function afClearForm(xKubun) {
    $("#idLargeSegmentToggleBlock_" + xKubun + " :reset").click();
    if ($("input[name=rdoOrderTarget]:checked").val() == "<% = P_CON_HYOJIJUN_SHITEI_CODE %>") {
        asChangeHyojiJun();
    }
    asChange_ChkBox_SyubaiDate();
	$("#idLargeSegmentToggleBlock_" + xKubun + " input:radio:checked").trigger("click");
	$("#idLargeSegmentToggleBlock_" + xKubun + " select").trigger("change");
}

// 大ブロックの表示切替
function afToggleLargeBlock(xKubun) {
	if ($("#idImageToggle_" + xKubun).attr("src").indexOf("open") != -1) {
		$("#idLargeSegmentToggleBlock_" + xKubun).css("display", "block");
		$("#idImageToggle_" + xKubun).attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_CLOSE%>");
	} else {
		$("#idLargeSegmentToggleBlock_" + xKubun).css("display", "none");
		$("#idImageToggle_" + xKubun).attr("src", "<%= P_CON_IMG_LARGE_TOGGLE_OPEN%>");
	}
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// PC以外で縦表示が切れる現象への対応
	$(document).height(window.innerHeight);
	$(window).height(window.innerHeight);
	<%End If%>
}

// 中ブロックの表示切替
function afToggleMiddleBlock(xKubun) {
	if ($("#idImageToggle_" + xKubun).attr("src").slice(-6) == "on.gif") {
		$("#idMiddleSegmentBlock_" + xKubun).css("display", "none");
		$("#idImageToggle_" + xKubun).attr("src", $("#idImageToggle_" + xKubun).attr("src").replace("on.gif", "off.gif"));
	} else {
		$("#idMiddleSegmentBlock_" + xKubun).css("display", "block");
		$("#idImageToggle_" + xKubun).attr("src", $("#idImageToggle_" + xKubun).attr("src").replace("off.gif", "on.gif"));
	}
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	// PC以外で縦表示が切れる現象への対応
	$(document).height(window.innerHeight);
	$(window).height(window.innerHeight);
	<%End If%>
}

// 入力条件件数チェック用変数
var apInputJyokenCount = 0;

// 検索条件の初期表示処理を実行
function afInitDispJyoken() {
	
	// A1
	asInitDispJyoken_KKShnCode();
	asInitDispJyoken_JANCode();
	asInitDispJyoken_JICode();
	asInitDispJyoken_MkPbCode();
	asInitDispJyoken_JanMakerCode();
	asInitDispJyoken_JanMakerName();
	asInitDispJyoken_MakerCode();
	asInitDispJyoken_MakerName();
	asInitDispJyoken_ShnName();
	asInitDispJyoken_Kikaku();
	asInitDispJyoken_PbShnFlag();
	asInitDispJyoken_KijyunDate();
	// A2
	asInitDispJyoken_ShohinBumon();
	asInitDispJyoken_ToukeiBumon();
	asInitDispJyoken_ToukeiCode();
	asInitDispJyoken_GyoumuyoKubun();
	//asInitDispJyoken_Category(); ←後で
	asInitDispJyoken_CategoryShohin();
	// A3
	asInitDispJyoken_KikanDate();
	asInitDispJyoken_Youryo();
	asInitDispJyoken_YoukiKeitai();
	asInitDispJyoken_HozonHouhou();
	asInitDispJyoken_Irisu();
	asInitDispJyoken_Huteikan();
	asInitDispJyoken_SPSpec();
	asInitDispJyoken_DelicaSign();
	asInitDispJyoken_NetTuhanSign();
	asInitDispJyoken_FrotilSign();
	asInitDispJyoken_EndSaleFlag();
	asInitDispJyoken_RenewalShohinFlag();
	asInitDispJyoken_UribaBumon();
	asInitDispJyoken_KibouKouriKakaku();
	// A4
	asInitDispJyoken_KaikeiTanni();
	asInitDispJyoken_ShiiresakiCode();
	asInitDispJyoken_ShiiresakiName();
	asInitDispJyoken_ShiireTanka();
	asInitDispJyoken_KouriKakaku();
	// A5
	asInitDispJyoken_ShuruiTaste();
	asInitDispJyoken_ShubetsuDosu();
	asInitDispJyoken_ShuruiType1();
	asInitDispJyoken_JiiShuruiBunrui();
	asInitDispJyoken_ShuruiType2();
	asInitDispJyoken_AlcoholDosu();
	// B1
	asInitDispJyoken_KeyWord1();
	asInitDispJyoken_KeyWord1Target();
	// B2
	asInitDispJyoken_KeyWord2();
	asInitDispJyoken_KeyWord2Target();
	// C1
	asInitDispJyoken_Allergen();
	// C2
	asInitDispJyoken_Gensankoku();
	asInitDispJyoken_Genzairyo();
	asInitDispJyoken_GenzairyoGensanchi();
	asInitDispJyoken_SeisanTodouhuken();
	// C3
	asInitDispJyoken_RiceTraceability();
	asInitDispJyoken_RiceDenGimu();
	asInitDispJyoken_RiceSanchiMethod();
	asInitDispJyoken_RiceSanchi();
	// イベント駆動表示制御処理を実行
	$("#idLargeSegmentToggleBlock_A input:radio:checked").trigger("click");
	$("#idLargeSegmentToggleBlock_A select").trigger("change");
	asChangeHyojiJun();

	// カテゴリ大～小だけ最後に実行
	asInitDispJyoken_Category();
}

// 検索条件入力チェック + 検索フォームに値セット
function afCheckAndSetKensakuInfo() {
	var xDisplay
	var xDisplayLarge
	
	// SQLチェックを一気に行う(テキスト、テキストエリア)
	$("input[type=text]").each( function(){csFuncChkSQL($(this)[0]);} );
	$("textarea").each(         function(){csFuncChkSQL($(this)[0]);} );
	
	// 入力条件件数チェック変数を初期化
	apInputJyokenCount = 0;

	// A
	xDisplayLarge = $("#idLargeSegmentToggleBlock_A").css("display");
	if (xDisplayLarge == "none") { afToggleLargeBlock("A"); }
	// A1
	xDisplay = $("#idMiddleSegmentBlock_A1").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("A1"); }
	if (afCheckAndSetJyoken_KKShnCode()          == false) { return false; }
	if (afCheckAndSetJyoken_JANCode()            == false) { return false; }
	if (afCheckAndSetJyoken_JICode()             == false) { return false; }
	if (afCheckAndSetJyoken_MkPbCode()           == false) { return false; }
	if (afCheckAndSetJyoken_JanMakerCode()       == false) { return false; }
	if (afCheckAndSetJyoken_JanMakerName()       == false) { return false; }
	if (afCheckAndSetJyoken_MakerCode()          == false) { return false; }
	if (afCheckAndSetJyoken_MakerName()          == false) { return false; }
	if (afCheckAndSetJyoken_ShnName()            == false) { return false; }
	if (afCheckAndSetJyoken_Kikaku()             == false) { return false; }
	if (afCheckAndSetJyoken_PbShnFlag()          == false) { return false; }
	if (afCheckAndSetJyoken_KijyunDate()         == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("A1"); }
	// A2
	xDisplay = $("#idMiddleSegmentBlock_A2").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("A2"); }
	if (afCheckAndSetJyoken_ShohinBumon()        == false) { return false; }
	if (afCheckAndSetJyoken_ToukeiBumon()        == false) { return false; }
	if (afCheckAndSetJyoken_ToukeiCode()         == false) { return false; }
	if (afCheckAndSetJyoken_GyoumuyoKubun()      == false) { return false; }
	if (afCheckAndSetJyoken_CategoryDai()        == false) { return false; }
	if (afCheckAndSetJyoken_CategoryChu()        == false) { return false; }
	if (afCheckAndSetJyoken_CategorySho()        == false) { return false; }
	if (afCheckAndSetJyoken_CategoryShohin()     == false) { return false; }
	if (afCheckAndSetJyoken_YosanGroup()         == false) { return false; }
	if (afCheckAndSetJyoken_YosanKanri()         == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("A2"); }
	// A3
	xDisplay = $("#idMiddleSegmentBlock_A3").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("A3"); }
	if (afCheckAndSetJyoken_KikanDate  ()        == false) { return false; }
	if (afCheckAndSetJyoken_Youryo()             == false) { return false; }
	if (afCheckAndSetJyoken_YoukiKeitai()        == false) { return false; }
	if (afCheckAndSetJyoken_HozonHouhou()        == false) { return false; }
	if (afCheckAndSetJyoken_Irisu()              == false) { return false; }
	if (afCheckAndSetJyoken_Huteikan()           == false) { return false; }
	if (afCheckAndSetJyoken_SPSpec()             == false) { return false; }
	if (afCheckAndSetJyoken_DelicaSign()         == false) { return false; }
	if (afCheckAndSetJyoken_NetTuhanSign()       == false) { return false; }
	if (afCheckAndSetJyoken_FrotilSign()         == false) { return false; }
	if (afCheckAndSetJyoken_EndSaleFlag()        == false) { return false; }
	if (afCheckAndSetJyoken_RenewalShohinFlag()  == false) { return false; }
	if (afCheckAndSetJyoken_UribaBumon()         == false) { return false; }
	if (afCheckAndSetJyoken_KibouKouriKakaku()   == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("A3"); }
	// A4
	xDisplay = $("#idMiddleSegmentBlock_A4").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("A4"); }
	if (afCheckAndSetJyoken_KaikeiTanni()        == false) { return false; }
	if (afCheckAndSetJyoken_ShiiresakiCode()     == false) { return false; }
	if (afCheckAndSetJyoken_ShiiresakiName()     == false) { return false; }
	if (afCheckAndSetJyoken_ShiireTanka()        == false) { return false; }
	if (afCheckAndSetJyoken_KouriKakaku()        == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("A4"); }
	// A5
	xDisplay = $("#idMiddleSegmentBlock_A5").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("A5"); }
	if (afCheckAndSetJyoken_ShuruiTaste()        == false) { return false; }
	if (afCheckAndSetJyoken_ShubetsuDosu()       == false) { return false; }
	if (afCheckAndSetJyoken_ShuruiType1()        == false) { return false; }
	if (afCheckAndSetJyoken_JiiShuruiBunrui()    == false) { return false; }
	if (afCheckAndSetJyoken_ShuruiType2()        == false) { return false; }
	if (afCheckAndSetJyoken_AlcoholDosu()        == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("A5"); }
	// A
	if (xDisplayLarge == "none") { afToggleLargeBlock("A"); }

	// B
	xDisplayLarge = $("#idLargeSegmentToggleBlock_B").css("display");
	if (xDisplayLarge == "none") { afToggleLargeBlock("B"); }
	// B1
	if (afCheckAndSetJyoken_KeyWord1()           == false) { return false; }
	if (afCheckAndSetJyoken_KeyWord1Target()     == false) { return false; }
	// B2
	if (afCheckAndSetJyoken_KeyWord2()           == false) { return false; }
	if (afCheckAndSetJyoken_KeyWord2Target()     == false) { return false; }
	// B
	if (xDisplayLarge == "none") { afToggleLargeBlock("B"); }
	
	// C
	xDisplayLarge = $("#idLargeSegmentToggleBlock_C").css("display");
	if (xDisplayLarge == "none") { afToggleLargeBlock("C"); }
	// C1
	xDisplay = $("#idMiddleSegmentBlock_C1").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("C1"); }
	if (afCheckAndSetJyoken_Allergen()           == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("C1"); }
	// C2
	xDisplay = $("#idMiddleSegmentBlock_C2").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("C2"); }
	if (afCheckAndSetJyoken_Gensankoku()         == false) { return false; }
	if (afCheckAndSetJyoken_Genzairyo()          == false) { return false; }
	if (afCheckAndSetJyoken_GenzairyoGensanchi() == false) { return false; }
	if (afCheckAndSetJyoken_SeisanTodouhuken()   == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("C2"); }
	// C3
	xDisplay = $("#idMiddleSegmentBlock_C3").css("display")
	if (xDisplay == "none") { afToggleMiddleBlock("C3"); }
	if (afCheckAndSetJyoken_RiceTraceability()   == false) { return false; }
	if (afCheckAndSetJyoken_RiceDenGimu()        == false) { return false; }
	if (afCheckAndSetJyoken_RiceSanchiMethod()   == false) { return false; }
	if (afCheckAndSetJyoken_RiceSanchi()         == false) { return false; }
	if (xDisplay == "none") { afToggleMiddleBlock("C3"); }
	// C
	if (xDisplayLarge == "none") { afToggleLargeBlock("C"); }
	
	<% If apJyoken_JyokenId = 1 Then %>
	if($("input[name=rdoOrderTarget]:checked").val() == "<% = P_CON_HYOJIJUN_SHITEI_CODE %>") {
	    if(!afChkIsInputCode()) {
	        <% If SESSION("PROCID") = P_CON_PGID_SSO Then %> 
                alert("指定コード順を選択した場合は、KK商品コード・JANコード・JIコード・メーカー商品コードのいずれか1つ以上入力して下さい。");
	        <% Else %>
                alert("指定コード順を選択した場合は、JANコード・JIコード・メーカー商品コードのいずれか1つ以上入力して下さい。");
	        <% End If %>
            return false;
	    }
	    if(!afChkInputCodeCount()){
	        alert("検索結果が<%= FormatNumber(P_CON_MAX_MEISAI_COUNT, 0, 0, 0, -1)%>件を超える為、条件を絞り込んでください");
	        return false;
	    }
	}
	<% End If %>

	// 検索条件未入力チェック
	if (apInputJyokenCount == 0) {
		alert("検索条件が未入力です");
		return false;
	}
	
	// 正常終了
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeHyojiJun
'*  機能概要    : 表示初期化処理
'*  引数        : なし
'*  備考        : 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************
%>
function asChangeHyojiJun() {

    switch($("input[name=rdoOrderTarget]:checked").val()){
        case "<% cwStr(P_CON_HYOJIJUN_SHITEI_CODE) %>":
            <% '複数指定ボタンの非活性制御処理' %>
            <% 'KK商品コードの各指定ボタン活性制御' %>
            $("#rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>").click();
            $("#rdoKKShnCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_SINGLE)%>").attr("disabled", true);
            $("#rdoKKShnCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_FORWARD)%>").attr("disabled", true);
            $("#rdoKKShnCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_RANGE)%>").attr("disabled", true);

            <% 'JAN商品コードの各指定ボタン活性制御' %>
            $("#rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>").click();
            $("#rdoJANCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_SINGLE)%>").attr("disabled", true);
            $("#rdoJANCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_FORWARD)%>").attr("disabled", true);
            $("#rdoJANCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_RANGE)%>").attr("disabled", true);

            <% 'JI商品コードの各指定ボタン活性制御' %>
            $("#rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>").click();
            $("#rdoJICodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_SINGLE)%>").attr("disabled", true);
            $("#rdoJICodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_FORWARD)%>").attr("disabled", true);
            $("#rdoJICodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_RANGE)%>").attr("disabled", true);

            <% 'メーカー商品コードの各指定ボタン活性制御' %>
            $("#rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_MULTI%>").click();
            $("#rdoMkPbCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_SINGLE)%>").attr("disabled", true);
            $("#rdoMkPbCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_FORWARD)%>").attr("disabled", true);
            $("#rdoMkPbCodeKubun_<%cwStr(P_CON_SEARCH_KUBUN_CODE_RANGE)%>").attr("disabled", true);

            <% 'ソート順セレクトボックスを非活性化' %>
            $("select[name=selOrderKubun]").attr("disabled", true);

            break;
        default:

            <% '複数指定ボタンの活性制御処理' %>
            $("#rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>").attr("disabled", false);
            $("#rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>").attr("disabled", false);
            $("#rdoKKShnCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>").attr("disabled", false);

            $("#rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>").attr("disabled", false);
            $("#rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>").attr("disabled", false);
            $("#rdoJANCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>").attr("disabled", false);

            $("#rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>").attr("disabled", false);
            $("#rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>").attr("disabled", false);
            $("#rdoJICodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>").attr("disabled", false);

            $("#rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_SINGLE%>").attr("disabled", false);
            $("#rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_FORWARD%>").attr("disabled", false);
            $("#rdoMkPbCodeKubun_<%= P_CON_SEARCH_KUBUN_CODE_RANGE%>").attr("disabled", false);

            <% 'ソート順セレクトボックスを活性化' %>
            $("select[name=selOrderKubun]").attr("disabled", false);

            break;
    }



    
}

<%'
'************************************************************************
'*  JS関数名    : afChkIsInputCode
'*  機能概要    : KK_コード、JANコード、JIコード、メーカー商品コード入力必須チェック（表示順：『指定コード順（該当無し表示）』のみ）
'*  引数        : なし
'*  備考        : 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************
%>
function afChkIsInputCode() {
    <% If SESSION("PROCID") = P_CON_PGID_SSO Then %>
        if($("#txtKKShnCodeMulti").val() != "") {
            return true;
        }
    <% End If %>
    if($("#txtJANCodeMulti").val() != "") {
        return true;
    }
    if($("#txtJICodeMulti").val() != "") {
        return true;
    }
    if($("#txtMkPbCodeMulti").val() != "") {
        return true;
    }
    return false;
}

<%'
'************************************************************************
'*  JS関数名    : afChkInputCodeCount
'*  機能概要    : 指定コード数の合計件数が件数上限を超えていないかチェック
'*  引数        : なし
'*  戻り値      : True:成功 False:チェックNG
'*  備考        : 
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'************************************************************************
%>
function afChkInputCodeCount() {
    var xCount = 0;
    var xTemp;
    var xTempArray;
    <% If SESSION("PROCID") = P_CON_PGID_SSO Then %>
        if ($("#hidKKShnCodeMulti").val() != ""){ 
            xTemp = $("#hidKKShnCodeMulti").val();
            xTempArray = xTemp.split(",");
            xCount += xTempArray.length;
        }
    <% End If %>
    if ($("#hidJANCodeMulti").val() != ""){ 
        xTemp = $("#hidJANCodeMulti").val();
        xTempArray = xTemp.split(",");
        xCount += xTempArray.length;
    }
    if ($("#hidJICodeMulti").val() != ""){ 
        xTemp = $("#hidJICodeMulti").val();
        xTempArray = xTemp.split(",");
        xCount += xTempArray.length;
    }
    if ($("#hidMkPbCodeMulti").val() != ""){ 
        xTemp = $("#hidMkPbCodeMulti").val();
        xTempArray = xTemp.split(",");
        xCount += xTempArray.length;
    }
    if (xCount > <%=P_CON_MAX_MEISAI_COUNT%>) {
        return false;
    }
    return true;
}

<%
'************************************************************************
'*  Javascript関数名: asjSetCalender
'*  機能概要        : カレンダーボタン押下時処理
'*  引数            : vIdName：カレンダーIDの固有名部分
'*                  : vName：カレンダー名称
'*                  : vCallBackFnc：日付選択時に実行する関数
'*  備考            :
'*  更新履歴        : Rev 24.7.31 V2A9-856 iOS17・Android13対応（s-1248） 新規作成 by 堺
'************************************************************************
%>
function asjSetCalender(vIdName, vName, vCallBackFnc) {
    var xTop;
    var xLeft;
    xTop = $("#idCalender"+vIdName).position().top - 100;
    xLeft = 400;
    <%	If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    csSetCalender("txt"+vIdName+"Year", "sel"+vIdName+"Month", "sel"+vIdName+"Day", vName, "", vCallBackFnc, "0", "9999", xTop, xLeft);
    <%	Else %>
    csSetCalender("txt"+vIdName+"Year", "sel"+vIdName+"Month", "sel"+vIdName+"Day", vName, "", vCallBackFnc, "0", "9999", 0, 0);
    agTopPosition = xTop;
    agLeftPosition = xLeft
    csSetPosition();
    <%	End If %>
}
// -->
</script>
<%
End Sub
%>
