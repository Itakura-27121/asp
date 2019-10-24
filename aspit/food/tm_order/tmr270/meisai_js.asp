<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************	
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------	
    '〓ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」以外の場合〓    
    If apstrComType <> CON_SIIRE Then
        If apintFcMode = G_CON_FC_MODE_SEE or apintFcMode = G_CON_FC_MODE_SER Then
	        '企業セレクトボックスを利用
	        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)	        	        
	    End If
	            
        Call csCreateTenpoSearchLayerHtml_Param(False)                                                      '店舗検索レイヤー        
        Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)                    '業態セレクト
        Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)                      '店舗セレクト
        Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)                                  '店舗検索
        Call asIncludeHacchuBunruiGyotaiSelectHeader_Param_Special("idHacchuGyotaiSelector", apblnConst_DebugMode, apblnInitGyotaiFlg)  '発注分類セレクト（業態）
        Call asIncludeHacchuBunruiTenpoSelectHeader_Param_Special("idHacchuTenpoSelector", apblnConst_DebugMode, apblnInitTenpoFlg)    '発注分類セレクト（店舗）            
    '〓ﾛｸﾞｲﾝﾕｰｻﾞが「仕入先」の場合〓
    Else
        Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)                                                     '企業検索レイヤー        
        Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)                                                     '店舗検索レイヤー        
        Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)                     '企業セレクト
        Call csIncludeGyotaiSelectHeader_Shiiresaki("idGyotaiSelector", apblnConst_DebugMode)                   '業態セレクト
        Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)                     '店舗セレクト
        Call csIncludeKigyoSearchHeader_Shiiresaki(False , apblnConst_DebugMode)                                '企業検索
        Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)                                 '店舗検索
        Call asIncludeHacchuBunruiGyotaiSelectHeader_Shiiresaki_Special("idHacchuGyotaiSelector", apblnConst_DebugMode) '発注分類セレクト（業態）
        Call asIncludeHacchuBunruiTenpoSelectHeader_Shiiresaki_Special("idHacchuTenpoSelector", apblnConst_DebugMode)   '発注分類セレクト（店舗）            
    End If
%>

<script type="text/javascript">
<!--

	var xblnInitGyotaiFlg = "true"
	var xblnInitTenpoFlg  = "true"
<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
		    case "imgCmdPreview":   // 『プレビュー』（コマンド）		        
		        //※直接印刷の場合
	            // 入力検索条件をチェック
			    if (asCheckInput(0) == false) {break;};			            
	            asSetValue(0);      // 帳票出力処理用のhidden項目作成
				asPreviewAjax(0);	// 帳票出力処理
		        break;
		    case "imgPreview":
		        //※検索実行後場合
		        // 出力有りをチェック
		        if (afCheckOutPut() == false) {break;};        		        	            
	            asSetValue(1);          // 帳票出力処理用のhidden項目作成	            
				asPreviewAjax(1);       // 帳票出力処理
		        break;
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				asGetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput(0) == false) {break;};								
				
				// 検索実行				
				asMeisaiSearch();
				
				//検索後ﾌﾗｸﾞ=1
				$("#hidSearchFlg").val("1");
				break;
				
		    case "imgCmdTitle":	// 『タイトル登録』（コマンド）			
				asSubmitCreateTitle();
				break;
				
			case "imgCmdObMaster":  //ｵｰﾀﾞｰﾌﾞｯｸ（食材指定）			    
			    location.href="../../../food/tm_order/tmf260/default.asp";
                break;
                			
			case "imgReset":    //リセット
		        if (confirm(MSG_COMF016)) {
					asReset();
				}							
				break;
			case "imgCmdPDF":  
		        csMakePdfDisplay();
		        csGetPdfCookie();
		        break; 
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
    
	// 発注分類設定単位変更時・・・セレクト表示変更
	$("[name=rdoUnit]").change(asChangeUnit);
	
	// 出力順変更時
	$("[name=rdoOutput]").change(asChangeOutOrder);
	
	// 企業セレクト変更時・・・タイトルセレクトボックスの内容変更
	$("[name=selKigyo]").change(asCreateTitleSelect);
		
	// コマンドボタンの表示制御	
	$("img[name=imgCmdSearch]").css("display", "block");		
	$("img[name=imgCmdPDF]").css("display", "block");
	$("img[name=imgCmdPreview]").css("display", "block");
	//〓ﾛｸﾞｲﾝﾕｰｻﾞが「本部」の場合〓    
    <% If apstrComType = CON_HONBU AND apintFcMode = G_CON_FC_MODE_NORMAL Then %>
        <% If apstrStartMode <> "2" Then %>
            $("img[name=imgCmdTitle]").css("display", "block");
        <% End If %>
    <% End If %>
	//〓ﾛｸﾞｲﾝﾕｰｻﾞが「本部・店舗・仕入先」の場合〓    
    <% If (apstrComType = CON_HONBU OR apstrComType = CON_TENPO OR apstrComType = CON_SIIRE) AND apintFcMode = G_CON_FC_MODE_NORMAL Then %>
        <% If apstrStartMode <> "2" Then %>
	        $("img[name=imgCmdObMaster]").css("display", "block");
	    <% End If %>
	<% End If %>
	
	asChangeUnit();
	afGetYoubi();
	asChangeOutOrder();
	
	// コマンド部の横幅調整	
	csSetCommandWidth();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asCheckOutPut
'*	機能概要    : 出力有の必須チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function afCheckOutPut() {
    var xIdx
    var xTo
        
    xTo = $("#hidShowCnt").val();

    //明細の数分ループしてチェック
    for(xIdx = 0; xIdx <= xTo; xIdx++){
        if( $("#chkOutPut_" + xIdx).attr("checked") == true){
            return true;
            break;
        }
    }
    
    //アラートメッセージ
    alert("印刷対象が選択されていません。");
    return false;
}


<%
'************************************************************************
'*	JS関数名    : asPreviewAjax
'*	機能概要    : ﾌﾟﾚﾋﾞｭｰ処理
'*	引数        : vMode 0:明細更新無し　1:明細更新有り
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asPreviewAjax(vMode) {
	// 明細Divをクリア
	$("#divChouhyou").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});	
    
    //明細情報取得
    if(vMode == 1){
        var xstrSiireCode_csv = "" //仕入先CD(明細表示分)
	    var xstrOutPut_csv    = "" //出力有り(明細表示分)
	    var xstrNextPage_csv  = "" //改ページ有り(明細表示分)
	    
	    // 明細表示分の画面情報取得
	    for(var xIdx=0; xIdx<=$("#hidShowCnt").val(); xIdx++){
	        xstrSiireCode_csv = xstrSiireCode_csv + "," + $("#siireCode_"+ xIdx).val();
	        if($("#chkOutPut_"+ xIdx).attr("checked") == true){
                xstrOutPut_csv = xstrOutPut_csv + "," + 1;
            }else{
                xstrOutPut_csv = xstrOutPut_csv + "," + 0;
            }
	        if($("#chkKaiPage_"+ xIdx).attr("checked") == true){
                xstrNextPage_csv = xstrNextPage_csv + "," + 1;
            }else{
                xstrNextPage_csv = xstrNextPage_csv + "," + 0;
            }
	    }
	    xstrSiireCode_csv = xstrSiireCode_csv.slice(1);
	    xstrOutPut_csv    = xstrOutPut_csv.slice(1);
        xstrNextPage_csv  = xstrNextPage_csv.slice(1);
    }
    
	var xDataMap = {
		  strLogName        : "<%= apstrLogName %>"             // ログ名
		, intFcMode         : "<% = apintFcMode %>"             // FCモード			
		, lngKigyo          : $("#hidV_lngKigyoCd").val()       // 企業CD
		, intUnit           : $("#hidV_intUnit").val()          // 発注分類設定単位
		, intGyotai         : $("#hidV_intGyotaiCd").val()      // 業態CD
		, intTenpo          : $("#hidV_intTenpoCd").val()       // 店舗CD	
		, strHacchuCd       : $("#hidV_strHacchuCd").val()      // 発注分類ｺｰﾄﾞ（カンマ区切り）
		, intTitleCd        : $("#hidV_intTitleCd").val()       // ﾀｲﾄﾙｺｰﾄﾞ
		, intFormat         : $("#hidV_intFormat").val()        // フォーマット
		, hidPhase          : "<%= aphidPhase %>"               // hidPhase
		, intPreviewMode    : $("#hidV_intPreviewMode").val()   // 出力ｺｰﾄﾞ
		, intFoodInfo       : $("#hidV_intFoodInfo").val()      // 食材情報
		, strKitenDay       : $("#hidV_strKitenDay").val()      // 基準日
		, strGyomuOr        : $("#hidV_GyomuOr").val()          // 使用業務区分(発注・在庫)
		, strGyomuHacchu    : $("#hidV_GyomuHacchu").val()      // 使用業務区分(発注でのみ使用)
		, strGyomuZaiko     : $("#hidV_GyomuZaiko").val()       // 使用業務区分(在庫でのみ使用)			
		, strSiireCode_csv  : xstrSiireCode_csv                 // 仕入先CD(明細表示分)
	    , strOutPut_csv     : xstrOutPut_csv                    // 出力有り(明細表示分)
	    , strNextPage_csv   : xstrNextPage_csv                  // 改ページ有り(明細表示分)
	    , intMeisaiCount    : $("#hidShowCnt").val()            // 表示明細件数
	    , intMode           : vMode                             // プレビュー前の更新処理=1  通常=0	
	    , strKitenDay2      : $("#hidV_strKitenDay2").val()     // 基点日
	}	
	asDebugShowMap(xDataMap)
	$("#divChouhyou").load
		(  "../tmr270/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreviewAjax_CallBack(text, status);}
		);
}
function asPreviewAjax_CallBack(text, status) {    
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err_ajax': //SQLエラー
		    afShowMessage("<%= MSG_ERR001 %>");
		    break;
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR055 %>");
			break;						
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001 %>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示		
		$("#divChouhyou").html(text);
		$("#divChouhyou").show();
		<%End If%>
	}
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asSetValue
'*	機能概要    : ﾌﾟﾚﾋﾞｭｰ条件をセット
'*	引数        : vMode 0…直接ﾌﾟﾚﾋﾞｭｰ　1…検索後ﾌﾟﾚﾋﾞｭｰ
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asSetValue(vMode){
var xstrHacchuCd = ""

    if(vMode == 0){
        //●発注分類名称
	    if($("input[name=rdoUnit]:checked").val() == <%=P_CON_UNIT_GYOTAI %>){
	        if($("#idHacchuGyotaiSelector option:selected").val() != 0){
                $("#idHacchuGyotaiSelector option:selected").each(function() {
                    if (xstrHacchuCd == ""){
                        xstrHacchuCd = ("0000" + $(this).val()).slice(-5);
                    }else{
                        xstrHacchuCd = xstrHacchuCd + "," + ("0000" + $(this).val()).slice(-5);
                    }                
                });
            }else{
                xstrHacchuCd = "0"
            }
        }else{
            if($("#idHacchuTenpoSelector option:selected").val() != 0){
                $("#idHacchuTenpoSelector option:selected").each(function() {
                    if (xstrHacchuCd == ""){
                        xstrHacchuCd = ("0000" + $(this).val()).slice(-5);
                    }else{
                        xstrHacchuCd = xstrHacchuCd + "," + ("0000" + $(this).val()).slice(-5);
                    }
                });
            }else{
                xstrHacchuCd = "0"
            }
        }
        $("[name=hidV_lngKigyoCd]").val($("#idKigyoSelector").val());
        $("[name=hidV_intUnit]").val($("input[name=rdoUnit]:checked").val());
        $("[name=hidV_intGyotaiCd]").val($("#idGyotaiSelector").val());
        $("[name=hidV_intTenpoCd]").val($("#idTenpoSelector").val());
        $("[name=hidV_strHacchuCd]").val(xstrHacchuCd);
        $("[name=hidV_intTitleCd]").val($("#selTitleList option:selected").val().slice(-4));
        $("[name=hidV_intFormat]").val($("input[name=rdoFormat]:checked").val());
        $("[name=hidV_intPreviewMode]").val($("input[name=rdoOutput]:checked").val());        
        $("[name=hidV_intFoodInfo]").val($("input[name=rdoShokuzai]:checked").val());
        if( $("#idRecordYear").val() == "" ){
            $("[name=hidV_strKitenDay]").val(("9999/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val()));
        }else{
            $("[name=hidV_strKitenDay]").val(($("#idRecordYear").val() +"/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val()));
        }
        <% if apblnGyomuShowFlg = true Then %>
            $("[name=hidV_GyomuOr]").val($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"));
            $("[name=hidV_GyomuHacchu]").val($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"));
            $("[name=hidV_GyomuZaiko]").val($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"));
        <% Else %>
            $("[name=hidV_GyomuOr]").val("true");
            $("[name=hidV_GyomuHacchu]").val("true");
            $("[name=hidV_GyomuZaiko]").val("false");
        <% End If %>
    }else{
        $("[name=hidV_lngKigyoCd]").val($("#hidlngKigyo").val());
        $("[name=hidV_intUnit]").val($("#hidUnit").val());
        $("[name=hidV_intGyotaiCd]").val($("#hidGyotai").val());
        $("[name=hidV_intTenpoCd]").val($("#hidTenpo").val());
        $("[name=hidV_strHacchuCd]").val($("#hidHacchuCode").val());    
        $("[name=hidV_intTitleCd]").val($("#hidintTitleCode").val());
        $("[name=hidV_intFormat]").val($("#hidintFormat").val());
        $("[name=hidV_intPreviewMode]").val($("#hidintOutPutOrder").val());        
        $("[name=hidV_intFoodInfo]").val($("#hidintShokuzaiInfo").val());
        $("[name=hidV_strKitenDay]").val($("#hidstrKizyunbi2").val());
        $("[name=hidV_GyomuOr]").val($("#hidstrGyomu_Or").val());
        $("[name=hidV_GyomuHacchu]").val($("#hidstrGyomu_Hacchu").val());
        $("[name=hidV_GyomuZaiko]").val($("#hidstrGyomu_Zaiko").val());
    }
    // PDF出力設定(Cookie値より取得)
    frmPreview.hidPage.value = csGetCookie('hidPage');
    frmPreview.hidDate.value = csGetCookie('hidDate');
    frmPreview.hidTime.value = csGetCookie('hidTime');
}
<%
'************************************************************************
'*	JS関数名    : asSubmitCreateTitle
'*	機能概要    : タイトル新規登録画面へ遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asSubmitCreateTitle(){
    //タイトル登録画面への引継値作成
    $("#hidShoriMode").val(<%= P_CON_SHORI_MODE_TITLE %>);	            

    //ﾀｲﾄﾙ登録画面作成
    frmReload.submit();
}


<%
'************************************************************************
'*  関数名　　  : asReset() 
'*  機能概要　  : 初期値セット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asReset(){
    frmJyoken.reset();
    // 業態名・店舗名・業態発注分類・店舗発注分類を選択無しにする
    $("#idGyotaiSelector").val(0);
    $("#idTenpoSelector").val(0);
    $("#idHacchuGyotaiSelector").val(0);
    $("#idHacchuTenpoSelector").val(0);
    // 表示初期化
    asChangeUnit();
    asChangeOutOrder();
}

<%
'************************************************************************
'*	関数名      : asGetCookie
'*	機能概要	: クッキー生成
'*	引数		: なし
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asGetCookie() {
    csSetCookie("C_intInsatu", $("input[name=rdoInsatu]:checked").val());       //印刷方法[rdo]
    csSetCookie("C_intDisplayCount", $("#intDisplayCount").val());              //表示件数[sel]
    csSetCookie("C_intFormat", $("input[name=rdoFormat]:checked").val());       //フォーマット[rdo]
	csSetCookie("C_intOutput", $("input[name=rdoOutput]:checked").val());       //出力順[rdo]
	csSetCookie("C_intShokuzai", $("input[name=rdoShokuzai]:checked").val());   //食材情報[rdo]
	csSetCookie("C_intUnit", $("input[name=rdoUnit]:checked").val());           //発注分類設定単位[rdo]
	
	<% If apblnGyomuShowFlg = True Then %>
	csSetCookie("C_strGyomu_Or", $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"));          //使用業務区分（発注・在庫）[chk]	
	csSetCookie("C_strGyomu_Hacchu", $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"));  //使用業務区分（在庫のみ）[chk]
	csSetCookie("C_strGyomu_Zaiko", $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"));    //使用業務区分（発注のみ）[chk]
	<% End If %>
	
}

<%
'************************************************************************
'*	Javascript関数名: asClearRecordDate
'*	機能概要		: 基準日クリア
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asClearRecordDate() {
    <% If apstrComType_sub = CON_ASPIT Then %>
        $("#idRecordYear").val("");
    <% Else %>
        $("#idRecordYear").val("9999");
    <% End If %>
    
    $("#idRecordMonth").val("99");
    $("#idRecordDay").val("99").change();
    $("#idRecordYoubi").text("　　");
}

<%
'************************************************************************
'*	JS関数名    : asChangeUnit
'*	機能概要    : 発注分類設定単位の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asChangeUnit() {        
    // 業態選択時は業態セレクト表示
    if($("#rdoUnit_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true){        
        if (<%= apstrComType %> != <%= CON_TENPO %>){
            $("[name=NmTenpo]").hide();
            $("[name=NmGyotai]").show();
        }
        $("[name=HacchuTenpo]").hide();
        $("[name=HacchuGyotai]").show();
        if(xblnInitTenpoFlg == "true"){
            if(xblnInitGyotaiFlg == "true"){            
                $("#idGyotaiSelector").val("0").click();
            }else{
                $("#idGyotaiSelector").val("0").change();    
            }
            xblnInitTenpoFlg = "false";
        }else{
            $("#idGyotaiSelector").prop('selectedIndex', 0).change(); 
        }   
    }else{ 
    // 店舗選択時は店舗セレクト表示
        if (<%= apstrComType %> != <%= CON_TENPO %>){
            $("[name=NmTenpo]").show();
            $("[name=NmGyotai]").hide();
        }
        $("[name=HacchuTenpo]").show();
        $("[name=HacchuGyotai]").hide();
        if(xblnInitGyotaiFlg == "true"){
            if(xblnInitTenpoFlg == "true"){            
                $("#idTenpoSelector").val("0").click();
            }else{
                $("#idTenpoSelector").val("0").change();    
            }
            xblnInitGyotaiFlg = "false";
        }else{
            $("#idTenpoSelector").prop('selectedIndex', 0).change(); 
        }            
    }    
}

<%
'************************************************************************
'*	JS関数名    : asChangeOutOrder
'*	機能概要    : 出力順の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asChangeOutOrder() {
    // "食材別"選択時、「食材情報」の"業者食材コードを表示"非活性とする
    if($("#rdoOutput_<%=P_CON_OUTPUT_SIIRE %>").attr("checked") == true){        
        // "仕入先別"選択時、「食材情報」の"業者食材コードを表示"活性とする
        $("#rdoShokuzai_<%=P_CON_SHOKUZAI_GYOSYA %>").removeAttr("disabled");   
    }else{ 
        $("#rdoShokuzai_<%=P_CON_SHOKUZAI_GYOSYA %>").attr("disabled", "true");
        //業者コードが選択されていたら食材コードに選択変更
        if($("#rdoShokuzai_<%=P_CON_SHOKUZAI_GYOSYA %>").attr("checked") == true){
            $("#rdoShokuzai_<%=P_CON_OUTPUT_SHOKUZAI %>").attr("checked", "checked");
        }  
    }
}

<%
'************************************************************************
'*	関数名      : afGetYoubi
'*	機能概要    : 曜日名表示(基準日)
'*	引数		: なし
'*	備考		:
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi() {    
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
}

<%
'************************************************************************
'*	関数名      : afGetYoubi2
'*	機能概要    : 曜日名表示(基準日)
'*	引数		: なし
'*	備考		:
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi2() {    
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
	asChangeUnit();
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 0:警告有り　1:警告なし
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'*  備考        : 業態名と発注分類名、もしくは店舗名と発注分類名が
'*              : 未入力の場合警告ダイアログ表示
'************************************************************************
%>
function asCheckInput(vMode){  
    
    //必須チェック
    //〓業態選択時〓
    if($("#rdoUnit_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true && ($("#idHacchuGyotaiSelector").val() == null)) {
        alert(cfReplaceMessage(MSG_ERR001, '発注分類'));
	    $("#idHacchuGyotaiSelector").focus();
	    return false
	//〓店舗選択時〓
    }else if ($("#rdoUnit_<%=P_CON_UNIT_TENPO %>").attr("checked") == true && ($("#idHacchuTenpoSelector").val() == null)) {
        alert(cfReplaceMessage(MSG_ERR001, 'a発注分類'));
        $("#idHacchuTenpoSelector").focus();
        return false
    }       
    //基準日チェック（管理者ﾛｸﾞｲﾝ時）
    <% If apstrComType_Sub = CON_ASPIT Then %>        
        if (($("#idRecordYear").val() == "" && $("#idRecordMonth").val() == "99" && $("#idRecordDay").val() == "99") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "" || $("#idRecordMonth").val() == "99" || $("#idRecordDay").val() == "99"){
                alert('基準日の値が正しくありません。');
                if($("#idRecordYear").val() == ""){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "99"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "99"){ $("#idRecordDay").focus(); }
                return false;
            }            
            //--全角⇒半角
            cfConvertToHankaku_ById('idRecordYear');
            //--基準日数値
            if (!cfValidateIsNumeric_ById("idRecordYear")){ return false; }
            //--基準日範囲
            if ($("#idRecordYear").val() != ""){                
                if (!cfValidateYearRange_ById("idRecordYear")){ return false; }
            }            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) { return false; }                        
         }   
	<% End If %>
	
    //基準日チェック（管理者以外ﾛｸﾞｲﾝ）
	<% If Not apstrComType_Sub = CON_ASPIT Then %>
	    // 基準日・妥当性チェック
        if (($("#idRecordYear").val() == "9999" && $("#idRecordMonth").val() == "99" && $("#idRecordDay").val() == "99") == false) {
            //--NULLチェック
            if ($("#idRecordYear").val() == "9999" || $("#idRecordMonth").val() == "99" || $("#idRecordDay").val() == "99"){
                alert('基準日の値が正しくありません。');
                if($("#idRecordYear").val() == "9999"){ $("#idRecordYear").focus(); }
                else if($("#idRecordMonth").val() == "99"){ $("#idRecordMonth").focus(); }
                else if($("#idRecordDay").val() == "99"){ $("#idRecordDay").focus(); }
                return false;
            }
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) { return false; }
         } 	
    <% End If %>
    
    //使用業務区分の未選択チェック
    <% If apblnGyomuShowFlg = true Then %>
	if( ($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == false) &&
        ($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == false) &&
	    ($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == false)){
	        alert("使用業務区分を選択してください。");
	        $("#chkGyomu_<%=P_CON_GYOMU_OR %>").focus();
	        return false;
    }
    <% End If %>
    
    <% If NOT ((apstrComType = CON_TENPO AND apintFcMode = G_CON_FC_MODE_NORMAL) OR ( apintFcMode = G_CON_FC_MODE_SVR )) Then %>
    //警告
    if (vMode == "0"){
        //〓業態選択時〓
        if($("#rdoUnit_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true && $("#idGyotaiSelector").val() == 0 && $("#idHacchuGyotaiSelector").val() == 0 ){
	        if(!confirm("発注分類および業態が選択されていませんがよろしいですか？")){
	            return false
	        }
	    }
	    //〓店舗選択時〓
	    else if($("#rdoUnit_<%=P_CON_UNIT_TENPO %>").attr("checked") == true && $("#idTenpoSelector").val() == 0 && $("#idHacchuTenpoSelector").val() == 0 ){
	        if(!confirm("発注分類および店舗が選択されていませんがよろしいですか？")){
	            return false
	        }
	    }
	}
	<% End If %>
	return true
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	//alert('【prototype】検索条件の表示を切り替えます');
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を開く'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '検索条件を閉じる'
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asMeisaiSearch() {
    var xUnit
    var xGyotai
    var xTenpo
    var xKigyo
    var xstrFormat              //フォーマット
	var xstrTitleOutPut         //タイトル出力
	var xstrOutPutOrder         //出力順
	var xstrShokuzaiInfo        //食材情報
	var xstrKigyoName = ""      //企業名
	var xstrKizyunbi            //基準日
	var xstrKizyunbi2
	var xstrGyotaiTenpoName     //業態名 or 店舗名
	var xstrGyotaiTenpoTani     //発注分類設定単位
	var xstrHacchuName = ""     //発注分類名称
	var xstrGyomuKubun = ""     //使用業務区分
	var xstrHacchuCd = "0"       //発注分類コード
	var xCount	
	// 明細Divをクリア
	//$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	xUnit   = $("input[name=rdoUnit]:checked").val()
	if (xUnit == <%= P_CON_UNIT_GYOTAI %>){
        xGyotai = $("#idGyotaiSelector").val()
    }else{
        xTenpo  = $("#idTenpoSelector").val()
    } 
	xKigyo = $("#idKigyoSelector option:selected").val()
	//表示件数
	$("#hidMaxCount").val($("#intDisplayCount option:selected").val());
	//ページ方向
	$("#hidPageHoukou").val(0);
	
	//----------------------------------------------------------
	// 検索条件表示用の文字列を作成
	//----------------------------------------------------------
	//●フォーマット
	if($("input[name='rdoFormat']:checked").val() == <%= P_CON_FORMAT_A4 %>){
	    xstrFormat = "A4縦"
	}else{
	    xstrFormat = "B4横"
    }    
    //●タイトル出力
	xstrTitleOutPut =  $("#selTitleList option:selected").text();
    //●出力順
	if($("input[name='rdoOutput']:checked").val() == <%= P_CON_OUTPUT_SHOKUZAI %>){
	    xstrOutPutOrder = "食材別（優先順位・大分類・中分類・食材）"
	}else{
	    xstrOutPutOrder = "仕入先別（優先順位・仕入先・大分類・中分類・食材）"
    }
    //●食材情報
	switch ($("input[name='rdoShokuzai']:checked").val()){
	case "<%=P_CON_SHOKUZAI_NONE %>":
	    xstrShokuzaiInfo = "食材コード非表示"
	    break;
	case "<%=P_CON_SHOKUZAI_GYOSYA %>":
	    xstrShokuzaiInfo = "業者食材コード表示"
	    break;
	case "<%=P_CON_SHOKUZAI_KIGYO %>":
	    xstrShokuzaiInfo = "企業食材コード表示"
	    break;
	}	
    //●企業名
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER OR apstrComType = CON_SIIRE Then %>
	    xstrKigyoName = $("#idKigyoSelector option:selected").text();	    
	<% End If %>
	//●発注分類設定単位
	if(xUnit == <%=P_CON_UNIT_GYOTAI %>){
	    xstrGyotaiTenpoTani = "業態"
	}else{
	    xstrGyotaiTenpoTani = "店舗"
	}
	//●業態名 or 店舗名
	if (xUnit == <%= P_CON_UNIT_GYOTAI %>){
        xstrGyotaiTenpoName = $("#idGyotaiSelector option:selected").text()
    }else{
        xstrGyotaiTenpoName = $("#idTenpoSelector option:selected").text()
    }    		    
	//●発注分類名称
	if(xUnit == <%=P_CON_UNIT_GYOTAI %>){
	    if($("#idHacchuGyotaiSelector option:selected").val() != 0){
            xCount=0;
            $("#idHacchuGyotaiSelector option:selected").each(function() {
                xCount += 1;
                if (xstrHacchuName == ""){
                    xstrHacchuName = $(this).text();
                    xstrHacchuCd = ("0000" + $(this).val()).slice(-5);
                }else{
                    xstrHacchuCd = xstrHacchuCd + "," + ("0000" + $(this).val()).slice(-5);
                }                
            });
            xCount -= 1;
            if(xCount != 0){
                xstrHacchuName = xstrHacchuName + "、他" + xCount + "発注分類";                
            }
        }else{
            xstrHacchuName = "選択無し"
        }
    }else{
        if($("#idHacchuTenpoSelector option:selected").val() != 0){
            xCount=0;
            $("#idHacchuTenpoSelector option:selected").each(function() {
                xCount += 1;
                if (xstrHacchuName == ""){
                    xstrHacchuName = $(this).text();
                    xstrHacchuCd = ("0000" + $(this).val()).slice(-5);
                }else{
                    xstrHacchuCd = xstrHacchuCd + "," + ("0000" + $(this).val()).slice(-5);
                }
            });
            xCount -= 1;
            if(xCount != 0){
                xstrHacchuName = xstrHacchuName + "、他" + xCount + "発注分類";                
            }
        }else{
            xstrHacchuName = "選択無し"
        }
    }
    //●基準日
    if(($("#idRecordYear").val() +"/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val() != "9999/99/99") && ($("#idRecordYear").val() +"/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val() != "/99/99")){
        if($("#idRecordYear").val() == ""){
            xstrKizyunbi = ("9999/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val()) + " 時点で使用中"        
        }else{
            xstrKizyunbi = ($("#idRecordYear").val() +"/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val()) + " 時点で使用中"        
        }
    }else{
        xstrKizyunbi = "全て"
	}
	if($("#idRecordYear").val() == ""){
        xstrKizyunbi2 = ("9999/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val())
    }else{
        xstrKizyunbi2 = ($("#idRecordYear").val() +"/"+ $("#idRecordMonth").val() +"/"+ $("#idRecordDay").val())
    }
	
	
	//●使用業務区分
    if($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == true){
	    xstrGyomuKubun = "在庫・発注で使用、"
	}
    if($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == true){
	    xstrGyomuKubun = xstrGyomuKubun + "発注でのみ使用、"
	}
	if($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == true){
	    xstrGyomuKubun = xstrGyomuKubun + "在庫でのみ使用、"
	}
	if(xstrGyomuKubun != "" ){
    	xstrGyomuKubun = xstrGyomuKubun.slice(0,-1);
	}
	if($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == true &&
	    $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == true &&
	    $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == true){
	    xstrGyomuKubun = "全て"
	}
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<%= apstrLogName %>"                         // ログ名
		, intFcMode         : "<%= apintFcMode %>"                          // FCモード	
		, intUnit           : xUnit                                         // 発注分類設定単位（店舗ログイン時以外）
		, lngKigyo          : xKigyo                                        // 選択企業CD（仕入先ログイン時）
		, intGyotai         : xGyotai                                       // 選択業態CD
		, intTenpo          : xTenpo                                        // 選択店舗CD（店舗ログイン時以外）（※仕入ログイン時以外はINDEX値）
		, strKitenDay       : $("#idSelect_Common_KitenDay").val()          // 基点日
		, intMaxCount       : $("#hidMaxCount").val()                       // 表示件数
		, intPageHoukou     : $("#hidPageHoukou").val()                     // ページ方向
		, lngRcdNum         : $("#hidRcdNum").val()                         // レコード数
		, strFormat         : afAjaxSearch_EscapeSJIS(xstrFormat)           // フォーマット名
	    , strTitleOutPut    : afAjaxSearch_EscapeSJIS(xstrTitleOutPut)      // タイトル出力
	    , strOutPutOrder    : afAjaxSearch_EscapeSJIS(xstrOutPutOrder)      // 出力順
	    , strShokuzaiInfo   : afAjaxSearch_EscapeSJIS(xstrShokuzaiInfo)     // 食材情報
	    , strKigyoName      : afAjaxSearch_EscapeSJIS(xstrKigyoName)        // 企業名	    
	    , strKizyunbi       : afAjaxSearch_EscapeSJIS(xstrKizyunbi)         // 基準日
	    , strGyotaiTenpoName: afAjaxSearch_EscapeSJIS(xstrGyotaiTenpoName)  // 業態名 or 店舗名
	    , strGyotaiTenpoTani: afAjaxSearch_EscapeSJIS(xstrGyotaiTenpoTani)  // 発注分類設定単位名称
	    , strHacchuName     : afAjaxSearch_EscapeSJIS(xstrHacchuName)       // 発注分類名称
	    , strGyomuKubun	    : afAjaxSearch_EscapeSJIS(xstrGyomuKubun)       // 使用業務区分
	    , intUpdateFlg      : 0                                             // 更新フラグOFF	    
	    , strHacchuCd       : xstrHacchuCd                                  // 発注分類コード
	    , intFormat         : $("input[name=rdoFormat]:checked").val()      // フォーマット
	    , intTitleCode      : $("#selTitleList option:selected").val().slice(-4)      // ﾀｲﾄﾙｺｰﾄﾞ
	    , intOutPutOrder    : $("input[name=rdoOutput]:checked").val()      // 出力順	    
	    , intShokuzaiInfo   : $("input[name=rdoShokuzai]:checked").val()    // 食材情報
	    , strKizyunbi2      : xstrKizyunbi2                                 // 基準日
	    , strGyomu_Or       : $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked")       //発注・在庫で使用
	    , strGyomu_Hacchu   : $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked")   //発注でのみ使用
	    , strGyomu_Zaiko    : $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked")    //在庫でのみ使用
	    , intMode           : 0
	}	
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmr270/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status, 0);}
		);
}
function asMeisaiSearch_CallBack(text, status, vMode) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		case 'preview':
			break;
		default:	// 正常終了
			// 明細Divを表示化			
			$("#divMeisai").show();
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
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	if( vMode != 1){
	    afAjaxWaitHide();
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiReSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 再検索時処理
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asMeisaiReSearch(vMode) { 
    var xstrSiireCode_csv = "" //仕入先CD(明細表示分)
	var xstrOutPut_csv    = "" //出力有り(明細表示分)
	var xstrNextPage_csv  = "" //改ページ有り(明細表示分)
	       
	// 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示	
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	// 明細表示分の画面情報取得
	for(var xIdx=0; xIdx<=$("#hidShowCnt").val(); xIdx++){
	    xstrSiireCode_csv = xstrSiireCode_csv + "," + $("#siireCode_"+ xIdx).val();
	    if($("#chkOutPut_"+ xIdx).attr("checked") == true){
            xstrOutPut_csv = xstrOutPut_csv + "," + 1;
        }else{
            xstrOutPut_csv = xstrOutPut_csv + "," + 0;
        }
	    if($("#chkKaiPage_"+ xIdx).attr("checked") == true){
            xstrNextPage_csv = xstrNextPage_csv + "," + 1;
        }else{
            xstrNextPage_csv = xstrNextPage_csv + "," + 0;
        }
	}
	xstrSiireCode_csv = xstrSiireCode_csv.slice(1);
	xstrOutPut_csv    = xstrOutPut_csv.slice(1);
    xstrNextPage_csv  = xstrNextPage_csv.slice(1);
    
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<%= apstrLogName %>"                                     // ログ名
		, intFcMode         : $("#hidFcMode").val()                                     // FCモード	
		, intUnit           : $("#hidUnit").val()                                       // 発注分類設定単位（店舗ログイン時以外）
		, lngKigyo          : $("#hidlngKigyo").val()                                   // 選択企業CD（仕入先ログイン時）
		, intGyotai         : $("#hidGyotai").val()                                     // 選択業態CD
		, intTenpo          : $("#hidTenpo").val()                                      // 選択店舗CD（店舗ログイン時以外）（※仕入ログイン時以外はINDEX値）
		, strKitenDay       : $("#hidKitenDay").val()                                   // 基点日
		, intMaxCount       : $("#hidMaxCount").val()                                   // 表示件数
		, intPageHoukou     : $("#hidPageHoukou").val()                                 // ページ方向
		, lngRcdNum         : $("#hidRcdNum").val()                                     // レコード数
		, strFormat         : afAjaxSearch_EscapeSJIS($("#hidFormat").val())            // フォーマット
	    , strTitleOutPut    : afAjaxSearch_EscapeSJIS($("#hidOutPutTitle").val())       // タイトル出力
	    , strOutPutOrder    : afAjaxSearch_EscapeSJIS($("#hidOutPutOrder").val())       // 出力順
	    , strShokuzaiInfo   : afAjaxSearch_EscapeSJIS($("#hidShokuzaiInfo").val())      // 食材情報
	    , strKigyoName      : afAjaxSearch_EscapeSJIS($("#hidKigyoName").val())         // 企業名	    
	    , strKizyunbi       : afAjaxSearch_EscapeSJIS($("#hidKizyunbi").val())          // 基準日
	    , strGyotaiTenpoName: afAjaxSearch_EscapeSJIS($("#hidGyotaiTenpoName").val())   // 業態名 or 店舗名
	    , strGyotaiTenpoTani: afAjaxSearch_EscapeSJIS($("#hidGyotaiTenpoTani").val())   // 発注分類設定単位名称
	    , strHacchuName     : afAjaxSearch_EscapeSJIS($("#hidHacchuName").val())        // 発注分類名称
	    , strGyomuKubun	    : afAjaxSearch_EscapeSJIS($("#hidGyomuKubun").val())        // 使用業務区分
	    , strHacchuCd       : $("#hidHacchuCode").val()                                 // 発注分類コード
	    , intFormat         : $("#hidintFormat").val()                                  // フォーマット
	    , intTitleCode      : $("#hidintTitleCode").val()                               // ﾀｲﾄﾙｺｰﾄﾞ
	    , intShokuzaiInfo   : $("#hidintShokuzaiInfo").val()                            // 食材情報
	    , strKizyunbi2      : $("#hidstrKizyunbi2").val()                               // 基準日
	    , strGyomu_Or       : $("#hidstrGyomu_Or").val()                                // 発注・在庫で使用
	    , strGyomu_Hacchu   : $("#hidstrGyomu_Hacchu").val()                            // 発注でのみ使用
	    , strGyomu_Zaiko    : $("#hidstrGyomu_Zaiko").val()                             // 在庫でのみ使用	    
	    , intUpdateFlg      : 1                                                         // 更新フラグON
	    , strSiireCode_csv  : xstrSiireCode_csv                                         // 仕入先CD(明細表示分)
	    , strOutPut_csv     : xstrOutPut_csv                                            // 出力有り(明細表示分)
	    , strNextPage_csv   : xstrNextPage_csv                                          // 改ページ有り(明細表示分)
	    , intMeisaiCount    : $("#hidShowCnt").val()                                    // 表示明細件数
	    , intMode           : vMode                                                     // プレビュー前の更新のみ処理=1  通常=0
	}	
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmr270/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status, vMode);}
		);
}

function asPageButton(vId){
    switch(vId){
    case "imgPagePrev2_MeisaiSearch": // 先頭ページに戻る
		$("#hidPageHoukou").val(0);
		$("#hidMaxCount").val($("#intMeisaiDisplayCount").val());		
		break;
		
    case "imgPagePrev_MeisaiSearch": // 前ページに戻る
        $("#hidPageHoukou").val(2);
        $("#hidMaxCount").val($("#intMeisaiDisplayCount").val());
		break;

	case "imgPageNext_MeisaiSearch": // 次ページに進む
	    $("#hidPageHoukou").val(1);
		$("#hidMaxCount").val($("#intMeisaiDisplayCount").val());
		break;
    
    case "imgPageNext2_MeisaiSearch": // 最終ページに進む
		$("#hidRcdNum").val(($("#hidMaxPage").val()-2) * $("#intMeisaiDisplayCount").val());
        $("#hidPageHoukou").val(1);
        $("#hidMaxCount").val($("#intMeisaiDisplayCount").val());
		break;
	}
	asMeisaiReSearch(0);
}
<%
'************************************************************************
'*	JS関数名    : asKensuChange
'*	機能概要    : 件数切替時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asKensuChange(){
    $("#hidPageHoukou").val(0);
    $("#hidMaxCount").val($("#intMeisaiDisplayCount").val());
    asMeisaiReSearch(0);
}
<%
'************************************************************************
'*	JS関数名    : asPageChange
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asPageChange(xPage){
    $("#hidRcdNum").val((xPage-2) * $('#intMeisaiDisplayCount').val());
    $("#hidPageHoukou").val(1);
    $("#hidMaxCount").val($('#intMeisaiDisplayCount').val());
    asMeisaiReSearch(0);
}

<%
'************************************************************************
'*	JS関数名    : asCreateTitleSelect
'*	機能概要    : タイトルセレクト内容設定実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function asCreateTitleSelect() {
    var xDataMap = {
		  strLogName    : "<%= apstrLogName %>"                 // ログ名	
		, lngKigyoCode  : $("#idKigyoSelector").val()           // 選択企業CD
		, intFcMode     : "<%= apintFcMode %>"
	}	
	asDebugShowMap(xDataMap)
	$("#tdTitle").load
		(  "../tmr270/title_ajax_selectbox.asp"
		  , xDataMap
		  , function(text, status) {asCreateSelectbox_CallBack(text, status);}
		);
}
function asCreateSelectbox_CallBack(text, status) {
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
		default:	// 正常終了
			// 明細Divを表示化			
			//$("#divMeisai").show();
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
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : afValidateIsDate_ById
'*	JS関数名    : afValidateIsDate
'*	JS関数名    : afValidateIsDate_jQueryObj
'*	JS関数名    : afValidateYearRange_jQueryObj
'*	機能概要    : 日付妥当性チェック
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'************************************************************************
%>
function afValidateIsDate_ById(xIdYear,xIdMonth,xIdDay) {
	return afValidateIsDate_jQueryObj($("#"+xIdYear), $("#"+xIdMonth), $("#"+xIdDay));
}
function afValidateIsDate(xObjYear,xObjMonth,xObjDay) {
	return afValidateIsDate_jQueryObj($(xObjYear), $(xObjMonth), $(xObjDay));
}
function afValidateIsDate_jQueryObj($ObjYear,$ObjMonth,$ObjDay) {
	var xYear=$ObjYear.val();
	var xMonth=$ObjMonth.val();
	var xDay=$ObjDay.val();
	var xDate = new Date(xYear,xMonth - 1,xDay);
	var chkMonth
	
	if (xYear==''){	
		return false;
	}
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		return false;
	}
	if (!afValidateYearRange_jQueryObj($ObjYear)) {
		return false;
	}
	return true;
}
function afValidateYearRange_jQueryObj($Obj) {
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	var xValue = $Obj.val();
	if (xValue < J_MIN_YEAR || J_MAX_YEAR < xValue) {
		return false;
	}
	return true;
}

//機能概要 数値チェック
function afValidateIsNumeric_ById(xId) {
	return afValidateIsNumeric_jQueryObj($("#"+xId))
}
function afValidateIsNumeric(xObj) {
	return afValidateIsNumeric_jQueryObj($(xObj))
}
function afValidateIsNumeric_jQueryObj($Obj) {
	var xValue=$Obj.val();
	var xFugou="";
	var xDotChk=0;
	
	while(xValue.search("[ 　]")!=-1){
		xValue=xValue.replace(" ", "").replace("　", "");
	}
	if (xValue.charAt(0)=="+"||xValue.charAt(0)=="-"){
		xFugou = xValue.charAt(0);
		xValue = xValue.slice(1,99);
	}
	i=0;
	while (xValue.charAt(i)=="0"){
		xValue = xValue.slice(1,99)
	}
	if (xValue=="" && $Obj.val()!=""){
		xValue = "0";
	}
	if (xValue.charAt(0)=="."){
		xValue = "0" + xValue;
	}
	if (xValue.charAt(xValue.length - 1)=="."){
		xValue = xValue.slice(0,eval(xValue.length) - 1);
	}
	
	for (i=0; i<xValue.length; i++){
		if ("0123456789.".indexOf(xValue.charAt(i),0) < 0){
			return false;
		}
		if (xValue.charAt(i)=="."){
			xDotChk = xDotChk + 1;
		}
		if (xDotChk==2){
			return false;
		}
	}
	if (xFugou=="-"){
		$Obj.val(xFugou + xValue);
	}else{
		$Obj.val(xValue);
	}
	return true;
}

//機能概要 最小年・最大年のチェック
function afValidateYearRange_ById(xId) {
	return afValidateYearRange_jQueryObj($("#"+xId));
}
function afValidateYearRange(xObj) {
	return afValidateYearRange_jQueryObj($(xObj));
}
function afValidateYearRange_jQueryObj($Obj) {
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	var xValue = $Obj.val();
	if (xValue < J_MIN_YEAR || J_MAX_YEAR < xValue) {
		return false;
	}
	return true;
}
// -->
</script>
<%
End Sub
%>
