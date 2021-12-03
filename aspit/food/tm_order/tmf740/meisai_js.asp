<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 15.2.23 店舗検索レイヤが表示されない不具合対応 by 土井
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*              : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'*              : Rev 19.9.2   【保守対応】仕入先ログイン時のアップロードを一時的に不可能とする対応(help-4433) by 末永
'*              : Rev 19.10.31 No.19_039 仕入先側のオーダーブックのアップロードについて(s-1004) by 廣瀬
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No33&34 by 吉村
'************************************************************************

	'【レイヤーの読込】
	'◆ログインユーザが「仕入先」以外の場合
    If apstrComType <> CON_SIIRE Then
        Call csCreateTenpoSearchLayerHtml_Param(True)          '店舗検索レイヤー(登録状況DLレイヤーでも使うのでTURE）
    '◆ログインユーザが「仕入先」の場合
    Else
        Call csCreateKigyoSearchLayerHtml_Shiiresaki(false)     '企業検索レイヤー
        Call csCreateTenpoSearchLayerHtml_Shiiresaki(false)     '店舗検索レイヤー
    End If
	
	'【セレクト・検索用インクルードの読込】
    '◆ログインユーザーが「店舗」以外の場合
    If apstrComType <> CON_TENPO Then
	    '◆ログインユーザが「仕入先」以外の場合
	    If apstrComType <> CON_SIIRE Then	        
            Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)      '店舗セレクト            
            Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)    '業態セレクト
            Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)                  '店舗検索レイヤー
        '◆ログインユーザが「仕入先」の場合
	    Else 
	        Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)         '企業セレクト
	        Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)         '店舗セレクト	        
	        Call csIncludeGyotaiSelectHeader_Shiiresaki("idGyotaiSelector", apblnConst_DebugMode)       '業態セレクト
	        Call csIncludeKigyoSearchHeader_Shiiresaki(False , apblnConst_DebugMode)                    '企業検索レイヤー
	        Call csIncludeTenpoSearchHeader_Shiiresaki(False , apblnConst_DebugMode)                    '店舗検索レイヤー
        End If   
    End If 
%>

<script type="text/javascript">
<!--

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
		    case "imgTest":
		        $("#idGyotaiSelector_Z").val($("input[name=hidZ_Gyotai]").val());       // 業態CDセット
		        break;
		        
		    case "imgCmdObMaster":  //ｵｰﾀﾞｰﾌﾞｯｸ（食材指定）			    
			    location.href="../../../food/tm_order/tmf260/default.asp";
                break;
                    
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// コマンド部の横幅調整	
	            csSetCommandWidth();	
	
				// クッキー値保存
				asGetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				//検索条件表示用hidden作成
                asCreateJoken();
                
                // 登録状況セット
	            $("input[name=hidD_Status]").val($("input[name=rdoStatus]:checked").val());
	
				// 検索実行
				$("#hidPageHoukou").val(0);
				asMeisaiSearch(0);
				break;
			
			case "imgCmdDownload":	// 『ダウンロード』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// コマンド部の横幅調整	
	            csSetCommandWidth();
	            
			    // 選択チェック
				if (asCheckMeisai() == false) {break;};
				
				// サブミット用フォームに値セット
				asHiddenSet();				
				
			    //ajaxWait画像を表示
				afAjaxWaitShow()

			    //ダウンロード処理
				asDownload(0);

				break;			
            
            case "imgDownload":	    // 『ダウンロード』（明細埋め込みボタン）
                var xIdx = $(this).attr("value");
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				// コマンド部の横幅調整	
	            csSetCommandWidth();
	            
				// サブミット用フォームに値セット
				asHiddenSet3(xIdx);
				
                //ajaxWait画像を表示
				afAjaxWaitShow()

                //ダウンロード処理
				asDownload_Row(xIdx);

				break;
				
            case "imgCmdRegist":	// 『登録状況ダウンロード』（コマンド）
                //入力チェック
                if (asCheckInput2() == false) {break;};
                
				//登録状況DLレイヤー表示
				asOpenPopupZyoukyouLayer(0);
				break;
				
            case "imgCmdUpload":	// 『アップロード』（コマンド）                
                // アップロードレイヤ表示
				asOpenPopupUploadLayer();
				break;
			
			case "imgCmdUpdateHistory": // 『アップロード履歴』（コマンド）
				$("#hidPageHoukouL").val(0);
				asOpenPopupUploadHistoryLayer();
				break;										   
				
			case "imgFirstPage": // 先頭ページに戻る
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(1);
				break;

		    case "imgPrevPage": // 前ページに戻る
		        $("#hidPageHoukou").val(2);
		        $("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(1);
				break;

			case "imgNextPage": // 次ページに進む
			    $("#hidPageHoukou").val(1);
			    $("#hidMaxCount").val($("#selKensu").val());
				asMeisaiSearch(1);
				break;
		    
		    case "imgLastPage": // 最終ページに進む			
				$("#hidRcdNum").val(($("#hidMaxPage").val()-2) * $('#selKensu').val());
                $("#hidPageHoukou").val(1);
                $("#hidMaxCount").val($('#selKensu').val());
                asMeisaiSearch(1);
				break;
		    
		    case "imgAllCheck":     // 全選択
		        asAllCheck(0);
		        break
		        
		    case "imgNoAllCheck":   // 全選択解除
		        asAllCheck(1);
		        break;
            
            case "imgReset":	    // 入力リセット
				if (confirm(MSG_COMF016)) {
					asReset();
				}
				break;										 			

			//-----------アップロード履歴用------------------
			case "imgFirstPageL": // 先頭ページに戻る
				$("#hidPageHoukouL").val(0);
				asOpenPopupUploadHistoryLayer();
				break;

		    case "imgPrevPageL": // 前ページに戻る
		        $("#hidPageHoukouL").val(2);		        
		        asOpenPopupUploadHistoryLayer();
				break;

			case "imgNextPageL": // 次ページに進む
			    $("#hidPageHoukouL").val(1);			    
			    asOpenPopupUploadHistoryLayer();
				break;
		    
		    case "imgLastPageL": // 最終ページに進む
				$("#hidRcdNumL").val(($("#hidMaxPageL").val()-2) * <%= P_CON_RIREKI_MAX %>);
                $("#hidPageHoukouL").val(1);
                asOpenPopupUploadHistoryLayer();
				break;
				
			//-----------アップロード履歴詳細用------------------
			case "imgFirstPageH": // 先頭ページに戻る
				$("#H_hidPageHoukou").val(0);
				$("#H_hidMaxCount").val($("#selKensuH").val());
				asHacchuSearch();
				break;

		    case "imgPrevPageH": // 前ページに戻る
		        $("#H_hidPageHoukou").val(2);		        
		        $("#H_hidMaxCount").val($("#selKensuH").val());
				asHacchuSearch();
				break;

			case "imgNextPageH": // 次ページに進む
			    $("#H_hidPageHoukou").val(1);			    
			    $("#H_hidMaxCount").val($("#selKensuH").val());
				asHacchuSearch();
				break;
		    
		    case "imgLastPageH": // 最終ページに進む
				$("#H_hidRcdNum").val(($("#H_hidMaxPage").val()-2) * <%= P_CON_RIREKI_MAX %>);
                $("#H_hidPageHoukou").val(1);
                $("#H_hidMaxCount").val($("#selKensuH").val());
				asHacchuSearch();
				break;
		}
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
    // 使用期間・ラベルの設定
    asReset();	
	
	// 発注分類設定単位変更時・・・セレクト表示変更
	$("[name=rdoUnit]").change(asChangeUnit);
	
	// 発注分類の指定方法変更時・・・セレクト表示変更
	$("[name=rdoHacchuRange]").change(asChangeHacchuCode);
	
	// 基準日変更時・・・ラベル名変更
	$("[name=selRecord]").change(asSet_ShiyouKikan);
	
    // コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").show();
	$("img[name=imgCmdUpload]").show();
	$("img[name=imgCmdUpdateHistory]").show();	
	$("img[name=imgCmdObMaster]").show();
	if (<%= apstrComType %> != <%= CON_SIIRE %>){
	    $("img[name=imgCmdRegist]").show();
    }
	// コマンド部の横幅調整	
	csSetCommandWidth();	
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	Javascript関数名: asOBPrintSubmit
'*	機能概要		: 『OB印刷』押下
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asOBPrintSubmit() {

var apWindowRegistTMF490;

	if (apWindowRegistTMF490 != null && !apWindowRegistTMF490.closed) {
		apWindowRegistTMF490.close();
	}
	apWindowRegistTMF490
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowRegistTMF490"
					, " Width=880px,Height=670px,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");	
	frmGotoOrderBookPrint.submit();
}

<%
'************************************************************************
'*	JS関数名    : asAllCheck
'*	機能概要    : 明細のチェックボックスを全てON　or 全てOFF
'*	引数        : vFlg(true:全選択　false:全選択解除）
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asAllCheck(vFlg){
    if(vFlg == 0){
        //●選択行分ループ	
	    for(var i=0; i<$("#hidViewRcd").val()+1; i++){
            $("#chk_" + i).attr("checked", true);
        }
    }
    else{
        for(var i=0; i<$("#hidViewRcd").val()+1; i++){
            $("#chk_" + i).attr("checked", false);
        }
    }
}

<%
'************************************************************************
'*	JS関数名    : asPageChange
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
%>
function asPageChange(xPage){
    $("#hidRcdNum").val((xPage-2) * $('#selKensu').val());
    $("#hidPageHoukou").val(1);
    $("#hidMaxCount").val($('#selKensu').val());
    asMeisaiSearch(1);
}
<%
'************************************************************************
'*	JS関数名    : asPageChangeL
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asPageChangeL(xPage){
    $("#hidRcdNumL").val((xPage-2) * <%= P_CON_RIREKI_MAX %>);
    $("#hidPageHoukouL").val(1);
    $("#hidMaxCountL").val(<%= P_CON_RIREKI_MAX %>); 
    asOpenPopupUploadHistoryLayer();
}
<%
'************************************************************************
'*	JS関数名    : asPageChangeH
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asPageChangeH(xPage){
    $("#H_hidRcdNum").val((xPage-2) * $('#selKensuH').val());
    $("#H_hidPageHoukou").val(1);
    $("#H_hidMaxCount").val($('#selKensuH').val());
    asHacchuSearch();
}
<%
'************************************************************************
'*	JS関数名    : asKensuChange
'*	機能概要    : 件数切替時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
%>
function asKensuChange(){
    $("#hidPageHoukou").val(0);
    $("#hidMaxCount").val($('#selKensu').val());
    asMeisaiSearch(0);
}

<%
'************************************************************************
'*	JS関数名    : asKensuChangeH
'*	機能概要    : 件数切替時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asKensuChangeH(){
    $("#H_hidPageHoukou").val(0);
    $("#H_hidMaxCount").val($("#selKensuH").val());
    asHacchuSearch();
}

<%
'************************************************************************
'*	関数名      : asHiddenSet
'*	機能概要	: フォームに値セット(コマンドボタン"ダウンロード")
'*	引数		: なし
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asHiddenSet() {
var xTenpoCd  = ""
var xGyotaiCd = ""
var xHacchuCd = ""

    //◆ログインユーザ（仕入先）
	if (<%= apstrComType %> == <%= CON_SIIRE %>){
	    // 選択企業セット
	    $("input[name=hidD_SelectKigyo]").val($("#idKigyoSelector" ).val());
	    // 未承認ﾌﾗｸﾞセット
	    $("input[name=hidD_Mishou]").val($("input[name=rdoUnapproved]:checked").val());
	}else{
	    // ログイン企業セット
	    $("input[name=hidD_SelectKigyo]").val("<%= aplngLogonKigyoCd %>");
	}		
	
	//●選択行分ループ	
	for(var i=0; i<$("#hidViewRcd").val(); i++){
	    if($("#chk_" + i).attr("checked") == true){
        	// 店舗CD取得   
        	if($("#hidTenpo_" + i ).val() != "0"){
            	if(xTenpoCd == ""){
                	xTenpoCd = $("#hidTenpo_" + i ).val();
                }else{
    	            xTenpoCd = xTenpoCd + "," + $("#hidTenpo_" + i ).val();
    	        }
    	    }
	        // 業態CD取得
	        if(xGyotaiCd == ""){
            	xGyotaiCd = $("#hidGyotai_" + i ).val();
            }else{
    	        xGyotaiCd = xGyotaiCd + "," + $("#hidGyotai_" + i ).val();
    	    }
	        // 選択発注分類CD取得
	        if(xHacchuCd == ""){
            	xHacchuCd = $("#hidHacchu_" + i ).val();
            }else{
    	        xHacchuCd = xHacchuCd + "," + $("#hidHacchu_" + i ).val();
    	    }    	   
	    }
	}
	
	//◆店舗ﾛｸﾞｲﾝ時
    <% If apstrComType = CON_TENPO Then %>    
	    // 発注分類設定単位セット
	    $("input[name=hidD_Unit]").val("<%= P_CON_UNIT_TENPO %>");
	<% Else %>	    
	    // 発注分類設定単位セット
	    $("input[name=hidD_Unit]").val($("input[name=rdoUnit]:checked").val());
	<% End If %>		
	
	// 業態CDセット
	$("input[name=hidD_Gyotai]").val(xGyotaiCd)
	
	// 店舗CDセット
	$("input[name=hidD_Tenpo]").val(xTenpoCd)	    
	        
	// 選択発注分類CDセット
	$("input[name=hidD_Hacchu]").val(xHacchuCd)	
	
	// 使用業務区分
	<% If apblnGyomuShowFlg = true Then %>
    	$("input[name=hidD_GyomuOr]").val($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"))          //使用業務区分（発注・在庫）
	    $("input[name=hidD_GyomuHacchu]").val($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"))  //使用業務区分（発注）
	    $("input[name=hidD_GyomuZaiko]").val($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"))    //使用業務区分（在庫）     	    
	<% Else %>
	    $("input[name=hidD_GyomuOr]").val("true")         //使用業務区分（発注・在庫）
	    $("input[name=hidD_GyomuHacchu]").val("true")     //使用業務区分（発注）
	    $("input[name=hidD_GyomuZaiko]").val("false")     //使用業務区分（在庫）     	    
	<% End If %>
}

<%
'************************************************************************
'*	関数名      : asHiddenSet3
'*	機能概要	: フォームに値セット(明細埋込みボタン"ダウンロード")
'*	引数		: vIdx：選択行番号
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asHiddenSet3(vIdx) {
var xTenpoCd  = ""
var xGyotaiCd = ""
var xHacchuCd = ""
    //◆ログインユーザ（仕入先）
	if (<%= apstrComType %> == <%= CON_SIIRE %>){
	    // 選択企業セット
	    $("input[name=hidD_SelectKigyo]").val($("#idKigyoSelector" ).val());
	    // 未承認ﾌﾗｸﾞセット
	    $("input[name=hidD_Mishou]").val($("input[name=rdoUnapproved]:checked").val());
	}else{
	    // ログイン企業セット
	    $("input[name=hidD_SelectKigyo]").val("<%= aplngLogonKigyoCd %>");
	}		
		
	// 店舗CD取得   
	xTenpoCd = $("#hidTenpo_" + vIdx ).val();
    // 業態CD取得    
    xGyotaiCd = $("#hidGyotai_" + vIdx ).val();
    // 選択発注分類CD取得
    xHacchuCd = $("#hidHacchu_" + vIdx ).val();    	   
	
	//◆店舗ﾛｸﾞｲﾝ時
    <% If apstrComType = CON_TENPO Then %>    
	    // 発注分類設定単位セット
	    $("input[name=hidD_Unit]").val("<%= P_CON_UNIT_TENPO %>");
	<% Else %>	    
	    // 発注分類設定単位セット
	    $("input[name=hidD_Unit]").val($("input[name=rdoUnit]:checked").val());
	<% End If %>		
	
	// 業態CDセット
	$("input[name=hidD_Gyotai]").val(xGyotaiCd)
	
	// 店舗CDセット
	$("input[name=hidD_Tenpo]").val(xTenpoCd)	    
	        
	// 選択発注分類CDセット
	$("input[name=hidD_Hacchu]").val(xHacchuCd)	
	
	// 使用業務区分
	<% If apblnGyomuShowFlg = true Then %>
    	$("input[name=hidD_GyomuOr]").val($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"))          //使用業務区分（発注・在庫）
	    $("input[name=hidD_GyomuHacchu]").val($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"))  //使用業務区分（発注）
	    $("input[name=hidD_GyomuZaiko]").val($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"))    //使用業務区分（在庫）     
	<% Else %>
	    $("input[name=hidD_GyomuOr]").val("true")         //使用業務区分（発注・在庫）
	    $("input[name=hidD_GyomuHacchu]").val("true")     //使用業務区分（発注）
	    $("input[name=hidD_GyomuZaiko]").val("false")     //使用業務区分（在庫）     
	<% End If %>	
}

<%
'************************************************************************
'*	関数名      : asHiddenSet_Print
'*	機能概要	: フォームに値セット("OB印刷")
'*	引数		: vIdx(選択行番号)
'*  更新履歴    : Rev 14.5.19 新規作成 by 原田
'************************************************************************
%>
function asHiddenSet_Print(vIdx) {

    switch ("<%= apstrComType %>"){
    case "<%= CON_HONBU %>" :
        $("input[name=hidP_KigyoCd]").val("<%= aplngLogonKigyoCd %>");                      // 企業コード（ﾛｸﾞｲﾝ企業ｺｰﾄﾞ）        
        if($("input[name=hidP_GyotaiTenpoKbn]").val() == <%= P_CON_UNIT_GYOTAI %>){         // 業態/店舗コード
            $("input[name=hidP_GyotaiTenpoCd]").val($("#hidGyotai_" + vIdx ).val());
        }else{
            $("input[name=hidP_GyotaiTenpoCd]").val($("#hidTenpo_" + vIdx ).val());
        }        
        break;
    case "<%= CON_TENPO %>" :
        $("input[name=hidP_KigyoCd]").val("<%= aplngLogonKigyoCd %>");                      // 企業コード（ﾛｸﾞｲﾝ企業ｺｰﾄﾞ）
        $("input[name=hidP_GyotaiTenpoKbn]").val("<%= P_CON_UNIT_TENPO %>");                // 発注分類設定単位（＝店舗）
        $("input[name=hidP_GyotaiTenpoCd]").val($("#hidTenpo_" + vIdx ).val());             // 店舗コード      
        break;
    case "<%= CON_SIIRE %>" :
        $("input[name=hidP_KigyoCd]").val($("#idKigyoSelector").val());                     // 企業企業コード（選択企業ｺｰﾄﾞ）        
        if($("input[name=hidP_GyotaiTenpoKbn]").val() == <%= P_CON_UNIT_GYOTAI %>){         // 業態/店舗コード
            $("input[name=hidP_GyotaiTenpoCd]").val($("#hidGyotai_" + vIdx ).val());
        }else{
            $("input[name=hidP_GyotaiTenpoCd]").val($("#hidTenpo_" + vIdx ).val());
        }
        break;
    }
    $("input[name=hidP_HacchuCd]").val($("#hidHacchu_" + vIdx ).val());                     // 発注分類コード
        
}

<%
'************************************************************************
'*	関数名      : asGetCookie
'*	機能概要	: クッキー生成
'*	引数		: なし
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asGetCookie() {
	csSetCookie("C_sel_MaxCount", $("#sel_MaxCount").val());                            //表示件数[sel]
	
	<% If apstrComType <> CON_TENPO Then %>	
	    csSetCookie("C_rdoUnit", $("input[name=rdoUnit]:checked").val());               //発注分類設定単位[rdo]
	<% End If %>
	
	csSetCookie("C_rdoHacchuRange", $("input[name=rdoHacchuRange]:checked").val());     //発注分類コード範囲指定[rdo]
	
	<% If apblnGyomuShowFlg = true Then %>
    	csSetCookie("C_chk_Or", $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"));          //使用業務区分（発注・在庫）[chk]	
	    csSetCookie("C_chk_Hacchu", $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"));  //使用業務区分（発注のみ）[chk]
	    csSetCookie("C_chk_Zaiko", $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"));    //使用業務区分（在庫のみ）[chk]
	<% Else %>
	    csSetCookie("C_chk_Or", "");      //使用業務区分（発注・在庫）[null]	
	    csSetCookie("C_chk_Hacchu", "");  //使用業務区分（発注のみ）[null]
	    csSetCookie("C_chk_Zaiko", "");   //使用業務区分（在庫のみ）[null]
	<% End If %>
	
	csSetCookie("C_Status", $("input[name=rdoStatus]:checked").val());               //登録状況[rdo]
	
	<% If apstrComType = CON_SIIRE Then %>
	    csSetCookie("C_rdoMishou", $("input[name=rdoUnapproved]:checked").val());       //企業未承認[rdo]
	<% End If %>
}

<%
'************************************************************************
'*	関数名      : asSetCookieZ
'*	機能概要	: クッキー生成
'*	引数		: なし
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asSetCookieZ() {
	csSetCookie("C_rdoUnitZ", $("input[name=rdoUnitZ]:checked").val());     //表示対象[rdo]
	csSetCookie("C_rdoNoneZ", $("input[name=rdoNoneZ]:checked").val());     //未設定食材[rdo]
	csSetCookie("C_rdoAssyuku", $("input[name=rdoAssyuku]:checked").val()); //圧縮形式[rdo]	
}

<%
'************************************************************************
'*  関数名　　  : asReset() 
'*  機能概要　  : 初期値セット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asReset(){
    frmJyoken.reset();
    //業態・店舗を選択無しにする
    $("#idGyotaiSelector").val(0);
    $("#idTenpoSelector").val(0);
    //セレクトボックス初期化
    asChangeUnit();
    asChangeHacchuCode();
    //ラベル初期化
    asSet_ShiyouKikan();
}

<%
'************************************************************************
'*  関数名　　  : asSet_ShiyouKikan() 
'*  機能概要　  : 検索条件の使用期間データセット
'*  引数　　　  : 無し
'*  戻り値　　  : 無し
'*  備考　　　  : 
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asSet_ShiyouKikan(){
var xString
xString = $("#idRecordYear").val() + "/" + $("#idRecordMonth").val() + "/" + $("#idRecordDay").val();

$("#labUse_<%=P_CON_DATE_FIN %>").html(xString + "時点で使用終了");
$("#labUse_<%=P_CON_DATE_NOW %>").html(xString + "時点で使用中");
$("#labUse_<%=P_CON_DATE_BEFORE %>").html(xString + "時点で使用開始前");
afGetYoubi(); 
}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi
'*	機能概要		: 曜日名表示(基準日)
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi() {
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
}

<%
'************************************************************************
'*	JS関数名    : asChangeBunrui
'*	機能概要    : 発注分類の切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asChangeBunrui() {
	if ($("input[name=rdoUnitFrom]:checked").val() == "<%=P_CON_UNIT_GYOTAI %>"){
	    //業態名セレクトボックス表示
	    $("#id_cell_Gyotai").show();
	    $("#id_cell_Tenpo").hide();
	    $("#idHacchuBunrui_Gyotai").show();
	    $("#idHacchuBunrui_Tenpo").hide();
	    
	    $('#idGyotaiSelector option:eq(0)').attr('selected','selected')
	    $("#idGyotaiSelector").click();
	    $('#idHacchuBunruiSelector option:eq(0)').attr('selected','selected')
	    $("#idHacchuBunruiSelector").click();   
	}else{
	    //店舗名セレクトボックス表示
	    $("#id_cell_Gyotai").hide();
        $("#id_cell_Tenpo").show();
        $("#idHacchuBunrui_Gyotai").hide();
	    $("#idHacchuBunrui_Tenpo").show();
	    
	    $('#idTenpoSelector option:eq(0)').attr('selected','selected')
	    $("#idTenpoSelector").click(); 
	    $('#idHacchuBunruiTenpoSelector option:eq(0)').attr('selected','selected')
	    $("#idHacchuBunruiTenpoSelector").click();   
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeHacchuCode
'*	機能概要    : 発注分類コード指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asChangeHacchuCode() {
	var xMethod = $("input[name=rdoHacchuRange]:checked").val();
	
	switch (xMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_HACCHURANGE_VALUE %>":
	case "<%= P_CON_HACCHURANGE_FRONTMATCH %>":
		$("#idHacchuCode_To").attr("disabled", "disabled");
		$("#idHacchuCode_To").addClass("txtDisabled");
		$("#idHacchuCode_To").val('');
        $("#idHacchuCode_Multi").val('');        	
		$("#idHacchuCode_From").show();
		$("#idHacchuCode_Multi").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_HACCHURANGE_FANGE %>": 
		$("#idHacchuCode_To").removeAttr("disabled");
		$("#idHacchuCode_To").removeClass("txtDisabled");
		$("#idHacchuCode_To").val('');
        $("#idHacchuCode_Multi").val('');
		$("#idHacchuCode_From").show();
		$("#idHacchuCode_Multi").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_HACCHURANGE_MULTI %>": 
		$("#idHacchuCode_To").attr("disabled", "disabled");
		$("#idHacchuCode_To").addClass("txtDisabled");
		$("#idHacchuCode_From").val('');
		$("#idHacchuCode_To").val('');
		$("#idHacchuCode_From").hide();
		$("#idHacchuCode_Multi").show();		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeUnit
'*	機能概要    : 発注分類設定単位の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*  　　　　    : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'************************************************************************
%>
function asChangeUnit() {
    // 業態選択時は業態セレクトのみ表示
    if($("#rdoUnit_<%=P_CON_UNIT_GYOTAI %>").attr("checked") == true){        
        $("[name=aaa]").hide(); 
        //店舗ログイン出ない場合、業態セレクトを店舗セレクト分長くする
        <% If apstrComType <> CON_TENPO Then %>
            idGyotaicol.colSpan = 3;
        <% End If %>
    }else{ 
    // 店舗選択時は業態・店舗セレクト両方表示
        $("[name=aaa]").show();  
        //店舗ログイン出ない場合、業態セレクトを店舗セレクト分短くする
        <% If apstrComType <> CON_TENPO Then %>
            idGyotaicol.colSpan = 1;
        <% End If %>
    }        
}


<%
'************************************************************************
'*	JS関数名    : asCheckMeisai
'*	機能概要    : 選択項目が選択されているか確認
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asCheckMeisai(){
    var To=$("#hidViewRcd").val();
    
    for(var i=0;i<To;i++){
        if($("#chk_" + i).attr("checked") == true){
            return true;
        }
    }
    alert("ダウンロードする発注分類を選択してください。");
    return false;
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asCheckInput(){

    // 店舗ﾛｸﾞｲﾝ時以外、業態名・店舗名チェック
    <% If apstrComType <> CON_TENPO Then %>
        // 業態名（必須）
	    if ($("#idGyotaiSelector").val() == null) {
		    alert(cfReplaceMessage(MSG_ERR001, '業態名'));
		    $("#idGyotaiSelector").focus();
		    return false;
	    }
    	
	    // 店舗名（発注単位=店舗の場合必須）
        if ($("input[name=rdoUnit]:checked").val() == <%= P_CON_UNIT_TENPO %>){
            if ($("#idTenpoSelector").val() == null) {
		        alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
		        $("#idTenpoSelector").focus();
		        return false;
	        }
	    }
    <% End If %>
    
	// 発注分類コード（複数指定）
	if ($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_MULTI %>) {
	// 改行ごとに配列化して各要素に対してチェックを行う
		var xHacchuF =  $("#idHacchuCode_Multi").val()		
		xHacchuF = xHacchuF.replace(/\r\n/g, ",");
		xHacchuF = xHacchuF.replace(/\r/g, ",");
		xHacchuF = xHacchuF.replace(/\n/g, ",");
		xHacchuF = xHacchuF .replace(",,", ",");	

		var xTempArray = xHacchuF.split(",");
		
		for (var i in xTempArray) {	    
			if (xTempArray[i] != "") {
			    $("#hidHacchuCodeTmp").val( $.trim(xTempArray[i]) );
	            
	            // SQLチェック
                cfValidateSQL_ById('hidHacchuCodeTmp');
			    
			    //--全角⇒半角
                cfConvertToHankaku_ById('hidHacchuCodeTmp');
        
			    // 数値チェックTo
			    if (!cfValidateIsNumeric_ById("hidHacchuCodeTmp")){ 
			        $("#idHacchuCode_Multi").focus();
			        return false; 
			    }

				// 桁数チェック
				if (!cfValidateLength_ById("hidHacchuCodeTmp", '4')) {
				    $("#idHacchuCode_Multi").focus();
					return false;
				}
				
			} else {
				xTempArray.splice(i, 1);
			}
		}
		if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			return false;
		}		
	} else {
	// 発注分類コード（複数指定以外）
	    
	    // SQLチェック
        cfValidateSQL_ById('idHacchuCode_From');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('idHacchuCode_From');
        
	    // 数値チェックFrom
        if (!cfValidateIsNumeric_ById("idHacchuCode_From")){ 
            return false; 
        }

	    // 桁数チェックFrom
		if (!cfValidateLength_ById("idHacchuCode_From", '4')) {
			return false;
		}

		if ($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_FANGE %>) {
		    // SQLチェック
            cfValidateSQL_ById('idHacchuCode_To');
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idHacchuCode_To');
        
			// 数値チェックTo
			if (!cfValidateIsNumeric_ById("idHacchuCode_To")){ 
			    return false; 
			}
			
			// 桁数チェックTo
		    if (!cfValidateLength_ById("idHacchuCode_To", '4')) {
			    $("#idHacchuCode_To").focus();
			    return false;
		    }
		    
		    //大小比較
			if (!(cfValidateNumCompare_ById('idHacchuCode_From', 'idHacchuCode_To'))) {
				return false;
			}	
		}
	}
	
	// 発注分類名称：SQLチェック、桁数チェック
	cfValidateSQL_ById('idHacchuName');
	
	if (cfValidateZenkakuLength_ById('idHacchuName', '20')==false){
		return false;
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
            if (!cfValidateIsNumeric_ById("idRecordYear")){ 
                return false; 
            }
            
            //--基準日範囲
            if ($("#idRecordYear").val() != ""){
                if (!cfValidateYearRange_ById("idRecordYear")){ 
                    return false; 
                }
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
            
            //取扱期間の未選択チェック
	        if( ($("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked") == false) &&
                ($("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked") == false) &&
	            ($("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked") == false)){
	                alert("基準日を選択してください。");
	                $("#chkUse_<%=P_CON_DATE_FIN %>").focus();
	                return false;
            }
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
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
            
            
            //取扱期間の未選択チェック
	        if( ($("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked") == false) &&
                ($("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked") == false) &&
	            ($("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked") == false)){
	                alert("基準日を選択してください。");
	                $("#chkUse_<%=P_CON_DATE_FIN %>").focus();
	                return false;
            }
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
    
	return　true;
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput2
'*	機能概要    : 検索条件入力部の入力チェック(登録状況レイヤー表示前）
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asCheckInput2(){
    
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
            if (!cfValidateIsNumeric_ById("idRecordYear")){ 
                return false; 
            }
            
            //--基準日範囲
            if ($("#idRecordYear").val() != ""){
                if (!cfValidateYearRange_ById("idRecordYear")){ 
                    return false; 
                }
            }
            
            //--妥当性チェック
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
            
            //取扱期間の未選択チェック
	        if( ($("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked") == false) &&
                ($("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked") == false) &&
	            ($("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked") == false)){
	                alert("基準日を選択してください。");
	                $("#chkUse_<%=P_CON_DATE_FIN %>").focus();
	                return false;
            }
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
            if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
                return false;
            }
            
            
            //取扱期間の未選択チェック
	        if( ($("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked") == false) &&
                ($("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked") == false) &&
	            ($("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked") == false)){
	                alert("基準日を選択してください。");
	                $("#chkUse_<%=P_CON_DATE_FIN %>").focus();
	                return false;
            }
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
    
	return　true;
}
<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asChangeKensakuDisplay() {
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
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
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
'*	JS関数名    : asCreateJoken
'*	機能概要    : 検索条件を隠し項目へセット
'*	引数        : なし
'*	備考        : 食材コード、食材名称は別の関数でセット
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asCreateJoken() {
    
    var xCount = 0;
    var xNum = 0;
    
    //表示件数
    $("#hidMaxCount").val($("#sel_MaxCount option:selected").val());
    
    //企業名称
    <% If apstrComType = CON_SIIRE Then %>
        $('#hidKigyoNm').val($('#idKigyoSelector option:selected').val());
    <% End If %>
    
    <% If apstrComType <> CON_TENPO Then %>
        //業態名称
        $('#idGyotaiSelector option:selected').each(function() {
            xCount += 1;
        });
        
        $('#idGyotaiSelector option:selected').each(function() {
            $('#hidGyotaiNm').val($(this).text());
            xNum = $(this).val();
            return false;
        });
        
        if(xNum == 0){
            $('#hidGyotaiNm').val('選択無し');
        }else if(xCount > 1){
            $('#hidGyotaiNm').val($('#hidGyotaiNm').val() + ' 他' + (xCount-1) + '項目');
        }
        xCount = 0;
        xNum = 0;
        
        //店舗名称
        $('#idTenpoSelector option:selected').each(function() {
            xCount += 1;
        });
        
        $('#idTenpoSelector option:selected').each(function() {
            $('#hidTenpoNm').val($(this).text());
            xNum = $(this).val();
            return false;
        });
        
        if(xNum == 0){
            $('#hidTenpoNm').val('選択無し');
        }else if(xCount > 1){
            $('#hidTenpoNm').val($('#hidTenpoNm').val() + ' 他' + (xCount-1) + '項目');
        }
    <% ELSE %> 
    <% End If %>    
    $("input[name=hidP_GyotaiTenpoKbn]").val($("input[name=rdoUnit]:checked").val()); // 業態/店舗コード
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : vPageMoveFlg:ページ遷移フラグ(0:初回検索or表示件数変更、1:ページ遷移)
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　    : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'************************************************************************
%>
function asMeisaiSearch(vPageMoveFlg) {
    var xKigyoCd;
    var xHacchuCd_From;
    var xUnit
    var xGyotai
    var xTenpo
    var xGyomuOr
    var xGyomuHacchu
    var xGyomuZaiko
    
    // 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	//◆ログインユーザが「仕入先」の場合
	if (<%= apstrComType %> == <%= CON_SIIRE %>){
	    xKigyoCd = $("#idKigyoSelector" ).val(); 
	}
	else{
	    xKigyoCd = "<%= aplngLogonKigyoCd %>";
	}
	
    //発注分類コード取得
    if($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_MULTI %>){
		// 複数選択時
		xHacchuCd_From = $("#idHacchuCode_Multi").val();
		xHacchuCd_From = xHacchuCd_From.replace(/\r\n/g, ",");
		xHacchuCd_From = xHacchuCd_From.replace(/\r/g, ",");
		xHacchuCd_From = xHacchuCd_From.replace(/\n/g, ",");
		xHacchuCd_From = xHacchuCd_From.replace(",,", ",");
        xTempArray = xHacchuCd_From.split(",");
		for (var i in xTempArray) {
		    if (xTempArray[i] != "") {
			} else {
				xTempArray.splice(i, 1);
			}
		}
		xHacchuCd_From = xTempArray.join(",");
	}else{
		// 複数選択以外
		xHacchuCd_From = $("#idHacchuCode_From" ).val()
	}    
	
	//◆ログインユーザが「店舗」の場合
	if (<%= apstrComType %> == <%= CON_TENPO %>){
	    xUnit   = <%=P_CON_UNIT_TENPO %>
	    xGyotai = 0
	    xTenpo  = "<%= aplngTenpoCd %>";
	}else{
	    xUnit   = $("input[name=rdoUnit]:checked").val()
	    xGyotai = $("#idGyotaiSelector" ).val().join()
	    xTenpo  = $("#idTenpoSelector" ).val().join()
	}
	
	//◆使用業務区分の値取得
	<% If apblnGyomuShowFlg = true Then %>
	    xGyomuOr     = $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked")
	    xGyomuHacchu = $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked")
	    xGyomuZaiko  = $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked")
	<% Else %>
	    xGyomuOr     = "true"
	    xGyomuHacchu = "true"
	    xGyomuZaiko  = "false"
	<% End If %>
	
    //選択した出力順をDL条件に追加する為hidden値に保存
    $("#hidDisplayPattern").val($("#selDisplayPattern").val())

	var xDataMap = {
		  strLogName            : "<%= apstrLogName %>"                                     //ログ名
		, lngPageMoveFlg        : vPageMoveFlg                                              //ページ遷移フラグ
        , strWorkCreateDate     : $("#hidWorkCreateDate").val()                             //ワーク作成日時
		, strKitenDay           : $("#idSelect_Common_KitenDay").val()                      //基点日
		, intMaxCount           : $("#hidMaxCount").val()                                   //表示件数
		, lngKigyoCd            : xKigyoCd                                                  //企業CD
		, intUnit               : xUnit                                                     //発注分類設定単位
		, intGyotaiCd           : xGyotai                                                   //業態CD
		, intTenpoCd            : xTenpo                                                    //店舗CD
		, intHacchuCode_From    : xHacchuCd_From                                            //発注分類コード(FROM)
        , intHacchuCode_To      : $("#idHacchuCode_To" ).val()                              //発注分類コード(TO)
        , intHacchuRange        : $("input[name=rdoHacchuRange]:checked").val()             //発注分類指定範囲
        , strHacchuName         : afAjaxSearch_EscapeSJIS($("#idHacchuName").val())         //発注分類名称
	    , intRecordYear         : $("#idRecordYear" ).val()                                 //基準日（年）
	    , intRecordMonth        : $("#idRecordMonth" ).val()                                //基準日（月）
	    , intRecordDay          : $("#idRecordDay" ).val()                                  //基準日（日）
        , blnUse_Fin            : $("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked")         //基準日時点で使用終了
        , blnUse_Now            : $("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked")         //基準日時点で使用中
        , blnUse_Before         : $("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked")      //基準日時点で使用開始前
		, blnGyomuOr            : xGyomuOr                                                  //使用業務区分（発注・在庫）
	    , blnGyomuHacchu        : xGyomuHacchu                                              //使用業務区分（発注）
	    , blnGyomuZaiko         : xGyomuZaiko                                               //使用業務区分（在庫）
	    //, intStatus             : $("input[name=rdoStatus]:checked").val()                  //登録状況
	    , intMishou             : $("input[name=rdoUnapproved]:checked").val()              //承認フラグ
	    , intPageHoukou         : $("#hidPageHoukou").val()                                 //ページ方向
		, lngRcdNum             : $("#hidRcdNum").val()                                     //レコード数 
		, blnGyomuFlg           : "<%= apblnGyomuShowFlg %>"                                //使用業務区分表示フラグ
		
		, strKigyoNm            : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected").text()) //企業名称
		, strGyotaiNm           : afAjaxSearch_EscapeSJIS($("#hidGyotaiNm" ).val())         //業態名称	
		, strTenpoNm            : afAjaxSearch_EscapeSJIS($("#hidTenpoNm" ).val())          //店舗名称 
        
	}
    
	asDebugShowMap(xDataMap, "asMeisaiSearch")
	$("#divMeisai").load
		(  "../tmf740/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}

function asMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
		    $("img[name=imgCmdDownload]").hide();
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
            //件数表示
		    asDisplayShokuzaiCount();

		    // コマンド表示
		    $("img[name=imgCmdDownload]").show();
		    if (<%= apstrComType %> != <%= CON_SIIRE %>){
	            $("img[name=imgCmdRegist]").show();
	        }
		    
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
	    // ajaxWait画面非表示化
	    afAjaxWaitHide();
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
}

<%
'************************************************************************
'*	JS関数名    : asDisplayShokuzaiCount
'*	機能概要    : 件数表示(ajax)
'*	引数        : 無し
'*	備考        : asMeisaiSearch_CallBackで呼ばれる
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'************************************************************************
%>
var xDisplayRowCount;
var xGetShokuzaiCount_Count = 0;
function asDisplayShokuzaiCount() {
    xDisplayRowCount = $(".clsShokuzaiCount:contains('読込中')").length;

    if (xDisplayRowCount == 0) {
        //ページ内の件数が全て読み込み済みの場合は件数取得処理は行わない
        // ajaxWait画面非表示化
        afAjaxWaitHide();
        return;
    }

    //明細行分ループ
    for (var xIdx = 0; xIdx < xDisplayRowCount; xIdx++) {
        var xDataMap = {
            strLogName            : "<%cwStr(apstrLogName)%>"       //ログ名
            , strWorkCreateDate     : $("#hidWorkCreateDate").val() //ワーク作成日時
            , lngKigyoCd            : $("#hidKigyo").val()          //企業CD
            , intUnit               : $("#hidUnit").val()           //発注分類設定単位
            , intMishou             : $("#hidUnapproved").val()     //承認フラグ(仕入先ログイン時のみ使用)
            , intGyotaiCd           : $("#hidGyotai_" + xIdx).val() //業態CD
            , intTenpoCd            : $("#hidTenpo_" + xIdx).val()  //店舗CD
            , intHacchuBunruiCd     : $("#hidHacchu_" + xIdx).val() //発注分類CD
        }

        asDebugShowMap(xDataMap, "asDisplayShokuzaiCount")

        //明細行毎に件数を取得
        $("#spanShokuzaiCount_" + xIdx).load
            (  "../tmf740/meisai_ajax_search_shokuzaiCount.asp"
              , xDataMap
              , function(text, status) {asDisplayShokuzaiCount_CallBack(text, status);}
            );
    }
}
function asDisplayShokuzaiCount_CallBack(text, status) {
    // 処理結果確認
    if (status == "success") {
        switch (text) {
            case 'err':	// エラー
                afShowMessage("<%cwStr(MSG_ERR001)%>");
                break;
            default:	// 正常終了
                xGetShokuzaiCount_Count++;
                if (xDisplayRowCount == xGetShokuzaiCount_Count) {
                    //ページ行数分、処理が返ってきた場合

                    //クリア
                    xGetShokuzaiCount_Count = 0;

                    // ajaxWait画面非表示化
                    afAjaxWaitHide();
                }
        }
    } else {
        // ajaxエラー
        afShowMessage("<%cwStr(MSG_ERR001)%>");
        <%If apblnConst_DebugMode Then%>
        // エラー内容をHTML表示
		$("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>

        // ajaxWait画面非表示化
        afAjaxWaitHide();
    }
}

<%
'************************************************************************
'*	JS関数名    : asDownload
'*	機能概要    : ダウンロード処理
'*	引数        : vRowIdx:処理対象行Index、ダウンロードボタン押下時は 0 を指定
'*	備考        : 
'*  更新履歴    : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No34 by 吉村
'************************************************************************
%>
var xDownloadTargetCount = 1;   //ダウンロード対象数
var xDownloadWorkInsertCount = 0;
function asDownload(vRowIdx) {
    //ダウンロード対象数をセット
    xDownloadTargetCount = $("#divMeisai input.dlTarget:checked").length;
    
    var $checkbox = $("#chk_" + vRowIdx);
    if ($checkbox.length) {
        if ($checkbox.prop("checked")) {
            asDownload_Row(vRowIdx);
        } else {
            asDownload(vRowIdx + 1);
        }
    }
}

function asDownload_Row(vRowIdx) {

    var xDataMap = {
        strLogName              : "<%cwStr(apstrLogName)%>"             //ログ名
        , strWorkCreateDate     : $("#hidWorkCreateDate_Download").val()//ワーク作成日時
        , lngKigyoCd            : $("#hidKigyo").val()                  //企業CD
        , intUnit               : $("#hidUnit").val()                   //発注分類設定単位
        , intRegistrationStatus : $("input[name=hidD_Status]").val()    //登録状況
        , intMishou             : $("#hidUnapproved").val()             //承認フラグ(仕入先ログイン時のみ使用)
        , intGyotaiCd           : $("#hidGyotai_" + vRowIdx).val()      //業態CD
        , intTenpoCd            : $("#hidTenpo_" + vRowIdx).val()       //店舗CD
        , intHacchuBunruiCd     : $("#hidHacchu_" + vRowIdx).val()      //発注分類CD
    }

    asDebugShowMap(xDataMap, "asDownload_Row")

    //明細行毎に件数を取得
    $("#divDownload").load
        ("../tmf740/download_ajax.asp"
         , xDataMap
         , function(text, status) {asDownload_Row_CallBack(text, status,vRowIdx);}
        );
}

function asDownload_Row_CallBack(text, status , vRowIdx) {
    // 処理結果確認
    if (status == "success") {
        switch (text) {
            case 'err':	// エラー
                afShowMessage("<%cwStr(MSG_ERR001)%>");
                break;
            default:	// 正常終了
                xDownloadWorkInsertCount++;
                if (xDownloadTargetCount == xDownloadWorkInsertCount) {
                    //ダウンロード対象数分、処理が返ってきた場合

                    //submit用hiddenにワーク作成日時をセット
                    $("#strWorkCreateDate").val($("#hidWorkCreateDate_Download").val());

                    //クリア
                    $("#hidWorkCreateDate_Download").val('');
                    xDownloadWorkInsertCount = 0;
                    xDownloadTargetCount = 1;

                    //ダウンロード処理Submit
                    frmDownload.submit();

                    // ajaxWait画面非表示化
                    afAjaxWaitHide();
                } else {
                    asDownload(vRowIdx + 1);
                }
        }
    } else {
        // ajaxエラー
        afShowMessage("<%cwStr(MSG_ERR001)%>");
        <%If apblnConst_DebugMode Then%>
        // エラー内容をHTML表示
		$("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        // ajaxWait画面非表示化
        afAjaxWaitHide();
    }
}

<%
'************************************************************************
'*  JS関数名    : asOpenPopupUploadLayer
'*  機能概要    : アップロードレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'*              : Rev 14.7.8 仕入先ログイン時処理修正 by 福岡
'************************************************************************
%>
function asOpenPopupUploadLayer() {
// Add -S- Rev 14.7.8
    var xKigyoCd;

	//◆ログインユーザが「仕入先」の場合
	if (<%= apstrComType %> == <%= CON_SIIRE %>){
	    xKigyoCd = $("#idKigyoSelector" ).val(); 
	}
	else{
	    xKigyoCd = "<%= aplngLogonKigyoCd %>";
	}
// Add -E- Rev 14.7.8

	// 明細Divをクリア
	$("#idUploadLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName      : "<% = apstrLogName %>"
// Add -S- Rev 14.7.8
		, lngKigyoCd      : xKigyoCd  //企業CD
// Add -E- Rev 14.7.8
	}
	
	asDebugShowMap(xDataMap, "asOpenPopupUploadLayer")
	$("#idUploadLayerMeisai").load
		(  "../tmf740/upload_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idUploadLayer");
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
'*  JS関数名    : asOpenPopupUploadHistoryLayer
'*  機能概要    : アップロード履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asOpenPopupUploadHistoryLayer(vstrShoriId) {        
	if (vstrShoriId == undefined) {
		vstrShoriId = "0"
	}
	// 明細Divをクリア	
	$("#idUploadLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName		: "<% = apstrLogName %>"
		, strShoriId		: vstrShoriId
		, intPageHoukou     : $("#hidPageHoukouL").val()                                 //ページ方向
		, lngRcdNum         : $("#hidRcdNumL").val()                                     //レコード数		
	}
	asDebugShowMap(xDataMap, "asOpenPopupUploadHistoryLayer")
	$("#idUploadHistoryLayerMeisai").load
		(  "../tmf740/uploadHistory_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupUploadHistoryLayer_CallBack(text, status);}
		);
}
function asOpenPopupUploadHistoryLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		afShowLayer("idUploadHistoryLayer");
		var xReloadShoriId = $("#hidUploadHistoryLayer_ReloadShoriId").val();
		if (xReloadShoriId != "0") {
			// 5秒後にリロード
			setTimeout("asOpenPopupUploadHistoryLayer(" + xReloadShoriId + ")", 5000);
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
'*  JS関数名    : asOpenPopupZyoukyouLayer
'*  機能概要    : 登録状況ダウンロードレイヤー表示(ajax)
'*  引数        : vMode 0:初期表示　1:戻り時
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asOpenPopupZyoukyouLayer(vMode) {
    var xGyotai = 0
    var xTenpo  = ""
    var xHacchu = ""
    var xDLFileName = ""
    
    var strkizyunbi
    var strAfter
    var strNow
    var strBefore
    var strOr
    var strHacchu
    var strZaiko
    
	// 明細Divをクリア
	$("#idZyoukyouLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//基準日を取得
	strkizyunbi = $("#idRecordYear" ).val() +"/"+ $("#idRecordMonth" ).val() +"/"+ $("#idRecordDay" ).val()
	
	//基準日の範囲取得
	strAfter    = $("#chkUse_<%=P_CON_DATE_FIN %>").attr("checked")
	strNow      = $("#chkUse_<%=P_CON_DATE_NOW %>").attr("checked")
	strBefore   = $("#chkUse_<%=P_CON_DATE_BEFORE %>").attr("checked")
	
	//使用業務区分の値取得
	<% If apblnGyomuShowFlg = true Then %>
	    strOr     = $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked")
	    strHacchu = $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked")
	    strZaiko  = $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked")
	<% Else %>
	    strOr     = "true"
	    strHacchu = "true"
	    strZaiko  = "false"
	<% End If %>
	
	if(vMode == 1){	        
        xGyotai = $("input[name=hidZ_Gyotai]").val();           // 業態CDセット
        xTenpo  = $("input[name=hidZ_Tenpo]").val();            // 店舗CDセット
        xHacchu = $("input[name=hidZ_Hacchu]").val();           // 発注分類CDセット
        xDLFileName = $("input[name=hidZ_DLFileName]").val();   // DLファイル名
    }        
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		 ,strKitenDay   : "<% = apstrKitenDay %>"    //基点日
		 ,intGyotaiCd   : xGyotai
		 ,strTenpoCd    : xTenpo
		 ,strHacchuCd   : xHacchu
		 ,strDLFileName : afAjaxSearch_EscapeSJIS(xDLFileName)
		 ,strkizyunbi   :   strkizyunbi
		 ,strAfter      :   strAfter
		 ,strNow        :   strNow
		 ,strBefore     :   strBefore
		 ,strOr         :   strOr
		 ,strHacchu     :   strHacchu
		 ,strZaiko      :   strZaiko
	}
	asDebugShowMap(xDataMap, "asOpenPopupZyoukyouLayer")	    
	$("#idZyoukyouLayerMeisai").load
		(  "../tmf740/zyoukyou_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupZyoukyouLayer_CallBack(text, status,vMode);}
		);
}
function asOpenPopupZyoukyouLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
        if($("#hiddenErr").val() == 0){
	        //初期処理
	        $("[name=rdoUnitZ]").change(asChangeUnitZ);	        
	        asResetZ();
	    }
	    
	    // レイヤーを表示
		afShowLayer("idZyoukyouLayer");		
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
'*  JS関数名    : asOpenPopupZyoukyouDLLayer
'*  機能概要    : 登録状況ダウンロードのボタン押下後レイヤー表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asOpenPopupZyoukyouDLLayer() {
	// 明細Divをクリア
	$("#idZyoukyouLayer").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()			
		
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"                    //ログ名
		 ,strKitenDay   : "<% = apstrKitenDay %>"                   //基点日
		 ,intUnit       : $("input[name=rdoUnitZ]:checked").val()   //表示条件
		 ,intGyotaiCd   : $("#idGyotaiSelector_Z").val()            //業態コード（単一選択分）
		 ,strTenpoCd    : $("#idTenpoSelector_Z").val().join()      //店舗コード（マルチ選択分）
	}
	
	asDebugShowMap(xDataMap, "asOpenPopupZyoukyouDLLayer")	    
	$("#idZyoukyouLayerMeisai").load
		(  "../tmf740/zyoukyouDL_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupZyoukyouDLLayer_CallBack(text, status);}
		);
}
function asOpenPopupZyoukyouDLLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示		
		afShowLayer("idZyoukyouLayer");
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
'*  JS関数名    : asDownloadFile
'*  機能概要    : アップロード履歴のダウンロードsubmit
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:エラーファイル)
'*  備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asDownloadFile(vShoriId, vFileType) {
	$("#hidUploadHistoryLayer_DownloadFile_ShoriId").val(vShoriId);
	$("#hidUploadHistoryLayer_DownloadFile_FileType").val(vFileType);
	frmUploadHistoryLayer_DownloadFile.submit();
}

<%
'************************************************************************
'*	JS関数名    : asHacchuSearch
'*	機能概要    : 発注分類の中身検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.13 新規作成 by 原田
'************************************************************************
%>
function asHacchuSearch() {
    var xShoriID
    
    // 明細Divをクリア
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

    xShoriID = $("#hidShoriId").val();
    
	var xDataMap = {
		  strLogName    : "<%= apstrLogName %>"         //ログ名
		, lngShoriID    : xShoriID                      //処理ID
	    , intPageHoukou : $("#H_hidPageHoukou").val()   //ページ方向
		, lngRcdNum     : $("#H_hidRcdNum").val()       //レコード数 
		, intMaxCount   : $("#H_hidMaxCount").val()     //表示件数 	    		
	}
    
	asDebugShowMap(xDataMap, "asHacchuSearch")
	$("#divMeisai").load
		(  "../tmf740/hacchu_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asHacchuSearch_CallBack(text, status);}
		);
}

function asHacchuSearch_CallBack(text, status) {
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
			$("#divMeisai").show();			
			$("img[name=imgCmdDownload]").hide();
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
	afAjaxWaitHide();
}

function asHacchuAjax(xShoriId) {    
    $("#hidShoriId").val(xShoriId);
    cfClosePopup();
    $('#H_hidPageHoukou').val(0);
    asHacchuSearch();
}
// -->
</script>
<%
End Sub
%>
