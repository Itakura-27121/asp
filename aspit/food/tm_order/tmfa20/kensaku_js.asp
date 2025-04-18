<!-- meisai_js.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*              : Rev 14.8.27  店舗別食材取扱終了設定の画面遷移追加 by 吉村
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 23.4.12  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 25.4.11  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366 by メーダーヴィ
'************************************************************************

	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	'【レイヤーの読込】
	'■ログインユーザが「仕入先」以外の場合
    If Not apstrComType = CON_SIIRE Then
        Call csCreateTenpoSearchLayerHtml_Param(False)          '店舗検索レイヤー利用   
        Call csCreateShiiresakiSearchLayerHtml_Param(False)     '仕入先検索レイヤー利用
        Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
    '■ログインユーザが「仕入先」の場合
    Else
        Call csCreateKigyoSearchLayerHtml_Shiiresaki(False)     '企業検索レイヤー利用
        Call csCreateTenpoSearchLayerHtml_Shiiresaki(False)     '店舗検索レイヤー利用
        Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaiBunruiSelector", apblnConst_DebugMode)
    End If
    
    '【セレクト・検索用インクルードの読込】
    '■ログインユーザーが「店舗」以外の場合
    If Not apstrComType = CON_TENPO Then
	    '■ログインユーザが「仕入先」以外の場合
	    If Not apstrComType = CON_SIIRE Then
	        Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)                            '業態セレクト利用       
            Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)                              '店舗セレクト利用                       
            Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)                                          '店舗検索レイヤー利用 
                      
        '■ログインユーザが「仕入先」の場合
	    Else 
	        Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)                         '企業セレクト利用   
	        Call csIncludeKigyoSearchHeader_Shiiresaki(False , apblnConst_DebugMode)                                    '企業検索レイヤー利用
	        Call csIncludeGyotaiSelectHeader_Shiiresaki("idGyotaiSelector", apblnConst_DebugMode)                       '業態セレクト利用
	        Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)                         '店舗セレクト利用
	        Call csIncludeTenpoSearchHeader_Shiiresaki(False , apblnConst_DebugMode)                                    '店舗検索レイヤー利用
        End If   
    End If       
%>

<script type="text/javascript">
<!--
var xValue;
var xUpdateMessage;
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
						
		    case "imgCmdObMaster":  //ｵｰﾀﾞｰﾌﾞｯｸ（食材指定）
			    if($("#hidCommentFlg").val() == 'true'){
			        if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
			    }
			    location.href="../../../food/tm_order/tmf260/default.asp";
                break;
                
            case "imgCmdHacchu":  //発注分類マスタ
			    if($("#hidCommentFlg").val() == 'true'){
			        if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
			    }
			    location.href="../../../food/tm_order/tmf410/default.asp";
                break;
                
		    case "imgCmdEndDateMaster":  //食材使用可否・取扱終了設定
                if($("#hidCommentFlg").val() == 'true'){
                    if (confirm('処理途中の場合、入力データは破棄されます。\nよろしいですか？')==false){ break; }
                }    
                asPopupFunction("TMFK00");
                break;
                
		    case "imgCmdUpdate": //更新
		        //入力チェック
		        if (afCheckYuusen() == false) { break; };
		        
		        switch($("input[name=rdoMethod]:checked").val()){
		        case "<%=P_CON_METHOD_SINGLE %>":
		            xUpdateMessage = "更新しますか？\n優先順位、色設定の反映は、選択した発注分類に対してのみ行われます。";
		            break;
		        case "<%=P_CON_METHOD_MULTI_INSERT %>":
		            xUpdateMessage = "更新しますか？\n色設定の反映は、選択した発注分類に対してのみ行われます。";
		            break;
		        case "<%=P_CON_METHOD_MULTI_DELETE %>":
		            xUpdateMessage = "更新しますか？";
		            break;
		        }
		        
		        if (confirm(xUpdateMessage)==true){
                //更新確認		        
				    if(($("input[name=rdoMethod]:checked").val() != <%=P_CON_METHOD_MULTI_DELETE %>) &&
				        ($("#idChangeC_<%=P_CON_CHANGE_COLOR_ON %>").attr("checked") == true) &&
				        ($("#idColorS_<%= P_CON_COLOR_NONE %>").attr("checked") == true)){
				        //複数食材削除ではなく、色設定有りの場合、かつ、色設定解除の場合				        
			            if (confirm('色設定が解除されますが、よろしいですか？')==false){
			                break;   
			            }
				    }
		            asMeisaiSearch('<%= P_CON_PAGE_FIRST %>','<%= P_CON_PROCESS_UPDATE %>');
		            
		            //コマンドボタン表示（更新）
                    $("img[name=imgCmdUpdate]").css("display", "none"); 
		        }
		        break; 
		        
		    case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				// クッキー値保存
				asjSetCookie();

				// 入力検索条件をチェック
				if (afCheckInput() == false) { break;};		
								
				//コメント表示フラグtrue
				$("#hidCommentFlg").val('true');

				//選択フラグを全件に設定
				$("#hidSentaku_Flg").val("<%= P_CON_SELECT_ALL %>");

				//検索条件表示用hidden作成
                asCreateJoken();

	    	    // 検索実行
	    	    asMeisaiSearch('<%= P_CON_PAGE_FIRST %>','<%= P_CON_PROCESS_SEARCH %>');
	    	   	
	    	   	//コマンドボタン表示（更新）
                $("img[name=imgCmdUpdate]").css("display", "block"); 
                   	    
				break;
			
			case "imgReset":    //リセット
			    if (confirm(MSG_COMF016)) {
					asInit();
				    asFoodClear();	
				}			
				break;
		    
		    case "imgFoodClear":    //食材情報リセット
		        asFoodClear();		        
		        break;
		        
		    case "ShokuzaiShitei_Label":  //食材指定(ラベル)
		    case "imgShokuzaiShitei":       //食材指定(虫眼鏡)

                //食材選択レイヤー表示
                afShowLayer("idFoodSetLayer");
                //食材選択レイヤー初期化
                asInit_P();
                //食材リスト表示部-非表示
	            $("#divFoodList").hide();
				break;  
		    
		    case "imgAllCheck": // 全選択
		        asMeisaiAllCheck(true);
		        break;
		        
		    case "imgNoAllCheck": // 全選択解除
		        asMeisaiAllCheck(false);
		        break; 
		        
		    case "imgCheakSelect": // 選択分表示
		        //選択フラグを選択分に設定
				$("#hidSentaku_Flg").val("<%= P_CON_SELECT_CHECK %>");
		        asMeisaiSearch('<%= P_CON_PAGE_FIRST %>','<%= P_CON_PROCESS_PAGE %>');
		        break;
		    
		    case "imgNoCheakSelect": // 未選択分表示
		        //選択フラグを未選択に設定
				$("#hidSentaku_Flg").val("<%= P_CON_SELECT_NONE %>");
		        asMeisaiSearch('<%= P_CON_PAGE_FIRST %>','<%= P_CON_PROCESS_PAGE %>');
		        break;     
		         
		    case "imgAllSelect": // 全件表示
		        //選択フラグを全件に設定
				$("#hidSentaku_Flg").val("<%= P_CON_SELECT_ALL %>");
				asMeisaiSearch('<%= P_CON_PAGE_FIRST %>','<%= P_CON_PROCESS_PAGE %>');
		        break;
		        
		    case "imgFirstPage": // 先頭ページに戻る
				asMeisaiSearch('<%= P_CON_PAGE_FIRST %>','<%= P_CON_PROCESS_PAGE %>');
				break;

			case "imgPrevPage": // 前ページに戻る
				asMeisaiSearch('<%= P_CON_PAGE_PREV %>','<%= P_CON_PROCESS_PAGE %>');
				break;

			case "imgNextPage": // 次ページに進む
				asMeisaiSearch('<%= P_CON_PAGE_NEXT %>','<%= P_CON_PROCESS_PAGE %>');
				break;
		    
		    case "imgLastPage": // 最終ページに進む
				var xMaxPage = $("input[name=hidMaxpage]").val();
				var xHyojiKensu = $("#selKensu").val();
				var xRcdNumber = xHyojiKensu * xMaxPage - xHyojiKensu * 2
				$("#hidRcdNum").val(xRcdNumber);
				asMeisaiSearch('<%= P_CON_PAGE_NEXT %>','<%= P_CON_PROCESS_PAGE %>');
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    	
	// コマンド部の横幅調整
	csSetCommandWidth();
    
    // コマンドボタンの表示制御
    //パソコンの場合
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <% If apstrStartMode <> "2" Then %>
    	    $("img[name=imgCmdHacchu]").css("display", "block");
    	 <% End If %>
    <% End If %>
        
    $("img[name=imgCmdSearch]").css("display", "block");
    <% If apstrStartMode <> "2" Then %>
	    $("img[name=imgCmdObMaster]").css("display", "block");
	<% End If %>			
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        $("img[name=imgCmdEndDateMaster]").show();
    <% End If %>
    
    //発注分類コードのラジオボタン変更時処理
	$("input[name=rdoHacchuRange]").click(asChangeHacchuCodeShiteiMethod);
	
	//登録方法のラジオボタン変更時処理
	$("input[name=rdoMethod]").change(asFoodClear); 
	
	//表示順のラジオボタン変更時処理
	$("input[name=rdoOrder]").change(asOrderChange);			
        
	// 初期化	
	asInit();       //フォームの入力値初期化				    
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	Javascript関数名: asColorChange()
'*	機能概要		: 色設定変更時処理
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asChangeColorChange() {
    if($("#idChangeC_<%=P_CON_CHANGE_COLOR_OFF %>").attr("checked") == true){
        $("#tdColor1").hide();
        $("#tdColor2").hide(); 
    }else{        
        $("#tdColor1").show();
        $("#tdColor2").show();  
    }
}
<%
'************************************************************************
'*	Javascript関数名: asOrderChange()
'*	機能概要		: 食材情報消去
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asOrderChange() {
    if($("#rdoOrder_<%=P_CON_ORDER_GYOTAI %>").attr("checked") == false){
        $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr( "disabled", "disabled" );         
        $("#idGyotaiSelector").attr( "disabled", "disabled" ); 
        $("#idGyotaiSelector").val("0");
        $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr("checked", false);
        $("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr("checked", true);
        $("#idTenpoSelector").removeAttr( "disabled" ); 
        $("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr( "disabled", "disabled" ); 
    }else{        
        $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").removeAttr( "disabled" ); 
        $("#idGyotaiSelector").removeAttr( "disabled" ); 
        $("#idGyotaiSelector").val("0");
        $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr("checked", true);
        $("#chkJoken_<%=P_CON_CHECK_TENPO %>").removeAttr( "disabled" ); 
    }
}

<%
'************************************************************************
'*	Javascript関数名: asFoodClear()
'*	機能概要		: 食材情報消去
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asFoodClear() {
    $("#hidSelectFoodCD").val("");
    $("#hidSelectFoodNM").val("");
    $("#idFoodName").html("");    
    $("#hidSelectFoodCDSub").val("");
    $("#hidSelectFoodNMSub").val("");
    $("#hidTouroku").val($("input[name=rdoMethod]:checked").val());         
}

<%
'************************************************************************
'*	Javascript関数名: asFoodClear2(vValue)
'*	機能概要		: 食材情報消去
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asFoodClear2(vValue) {
    xValue = vValue
}

<%
'************************************************************************
'*	Javascript関数名: asFoodClear3(vValue)
'*	機能概要		: 食材情報消去
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asFoodClear3(vValue) {
    if(xValue != undefined && xValue != vValue){
       $("#hidSelectFoodCD").val("");
        $("#hidSelectFoodNM").val("");
        $("#idFoodName").html("");    
        $("#hidSelectFoodCDSub").val("");
        $("#hidSelectFoodNMSub").val("");
        $("#hidTouroku").val($("input[name=rdoMethod]:checked").val());         
    }
}

<%
'************************************************************************
'*	Javascript関数名: asjSetCookie
'*	機能概要		: クッキー保存
'*	引数			: なし
'*	備考			:
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asjSetCookie() {
    csSetCookie("rdoMethod", $("input[name=rdoMethod]:checked").val());                                         //登録方法[rdo]
	csSetCookie("idselList", $("#idselList").val());                                                            //表示件数[sel]
	csSetCookie("rdoOrder", $("input[name=rdoOrder]:checked").val());                                           //表示順[rdo]
	csSetCookie("chkJoken_Gyotai" , $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr("checked"));                   //発注分類設定単位（業態)[chk]
	csSetCookie("chkJoken_Tenpo", $("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr("checked"));                      //発注分類設定単位（店舗)[chk]
	csSetCookie("rdoHacchuRange", $("input[name=rdoHacchuRange]:checked").val());                               //発注分類コード検索方法指定[rdo]
	<% If apblnGyomuShowFlg = True Then %>
	    csSetCookie("chkGyomu_<%=P_CON_GYOMU_OR %>", $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked"));          //使用業務区分（発注・在庫）[chk]
	    csSetCookie("chkGyomu_<%=P_CON_GYOMU_ZAIKO %>", $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked"));    //使用業務区分（発注のみ）[chk]
	    csSetCookie("chkGyomu_<%=P_CON_GYOMU_HACCHU %>", $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked"));  //使用業務区分（在庫のみ）[chk]
	<% End If %>
	
	//仕入先ﾛｸﾞｲﾝ時
    <% If apstrComType = CON_SIIRE Then %> 
        csSetCookie("rdoUnapproved_Search", $("input[name=rdoUnapproved]:checked").val());  //企業未承認[rdo]
    <% End If %>
}

<%
'************************************************************************
'*	JS関数名    : asInit
'*	機能概要    : 初期値設定
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asInit() {
    var str = "true"   
    var xValue;    
	frmJyoken.reset();
	//●Cookie値を設定
	
	// 登録方法
	xValue = asGetCookieWithDefault("rdoMethod", "<%= P_CON_METHOD_DEFAULT %>");
    $("input[name=rdoMethod]").val([xValue]);
    $("#hidTouroku").val(xValue);
    
	// 表示件数
	xValue = asGetCookieWithDefault("idselList", "<%= P_CON_MAX_COUNT_DEFAULT %>");
    $("#idselList").val(xValue);
	
	// 表示順
	xValue = asGetCookieWithDefault("rdoOrder", "<% = P_CON_RAD_ORDER_DEFAULT %>");
	$("input[name=rdoOrder]").val([xValue]);
	    
	// 発注分類設定単位（業態)
	xValue = asGetCookieWithDefault("chkJoken_Gyotai", "<% = P_CON_CHK_GYOTAI_DEFAULT %>");
	
	if(xValue == "true"){
	    $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr("checked", true);
	}
	else{
	    $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr("checked", false);
	}

	// 発注分類設定単位（店舗)
	xValue = asGetCookieWithDefault("chkJoken_Tenpo", "<% = P_CON_CHK_TENPO_DEFAULT %>");
    if(xValue.toLowerCase() == str.toLowerCase()){
	    $("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr("checked", true);
	}
	else{
	    $("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr("checked", false);
	}

	// 発注分類コード
	xValue = asGetCookieWithDefault("rdoHacchuRange", "<% = P_CON_RAD_HACCHUCD_DEFAULT %>");
	$("input[name=rdoHacchuRange]").val([xValue]);
	asChangeHacchuCodeShiteiMethod();
		
	//基準日の曜日設定
	afGetYoubi_R(); 
	
	//業態・店舗リスト表示非表示
	asChangeJoken(<%=P_CON_CHECK_GYOTAI %>);
	asChangeJoken(<%=P_CON_CHECK_TENPO %>);
	asOrderChange();
}

function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asCreateJoken
'*	機能概要    : 検索条件を隠し項目へセット
'*	引数        : なし
'*	備考        : 食材コード、食材名称は別の関数でセット
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asCreateJoken() {
    
    var xCount = 0;
    var xNum = 0;
    
    //企業名称
    <% If apstrComType = CON_SIIRE Then %>
        $('#hidKigyoNm').val($('#idKigyoSelector option:selected').val());
    <% End If %>
    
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
    
}
<%
'************************************************************************
'*	JS関数名    : asChangeJoken
'*	機能概要    : 検索条件のチェックボックスON/OFF処理
'*	引数        : vFlg(1...業態　2...店舗)
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asChangeJoken(vFlg) {
    switch (vFlg){
        case <%= P_CON_CHECK_GYOTAI %>:
            if($("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr("checked") == false){
                $("#idGyotaiSelector").attr( "disabled", "disabled" ); 
                $("#idGyotaiSelector").val("0");
            }else{
                $("#idGyotaiSelector").removeAttr( "disabled" ); 
                $("#idGyotaiSelector").val("0");
                
            }
            break;
        case <%= P_CON_CHECK_TENPO %>:
            if($("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr("checked") == false){
                
                $("#idTenpoSelector").attr( "disabled", "disabled" ); 
                $("#idSearch_Glass").attr( "disabled", "disabled" ); 
                $("#idSearch_Label").attr( "disabled", "disabled" ); 
                $("#idTenpoSelector").val("0");
                document.getElementById('idSearch_Glass').style.visibility = 'hidden';
                <% If apstrComType = CON_SIIRE Then %>
                    $("#idTenpoSearch_Shiiresaki").removeClass('TenpoSearchAreaOpener_Shiiresaki');
                <% Else %>
                     $("#idTenpoSearch").removeClass('TenpoSearchAreaOpener');
                <% End If %>                
            }else{
                $("#idTenpoSelector").removeAttr( "disabled" ); 
                $("#idSearch_Glass").removeAttr( "disabled" ); 
                $("#idSearch_Label").removeAttr( "disabled" );  
                $("#idTenpoSelector").val("0");  
                document.getElementById('idSearch_Glass').style.visibility = 'visible';
                <% If apstrComType = CON_SIIRE Then %>
                    $("#idTenpoSearch_Shiiresaki").addClass('TenpoSearchAreaOpener_Shiiresaki');
                <% Else %>
                     $("#idTenpoSearch").addClass('TenpoSearchAreaOpener');
                <% End If %> 
            }
            break;
   } 
}  

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_R
'*	機能概要		: 曜日名表示(基準日)
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi_R() {
	cfSetWeekdayName_ById("idRecordYear","idRecordMonth","idRecordDay","idRecordYoubi");
	return true;
}



<%
'************************************************************************
'*	Javascript関数名: asClearRecordDate
'*	機能概要		: 基準日クリア
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asClearRecordDate() {

    $("#idRecordYear").val("0");
    $("#idRecordMonth").val("0");
    $("#idRecordDay").val("0");
    $("#idRecordYoubi").text("　　");
    
    <% If apstrComType_sub = CON_ASPIT Then %>
        $("#idRecordYear").val("");
    <% End If %>
    
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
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
'*	JS関数名    : asChangeHacchuCodeShiteiMethod
'*	機能概要    : 発注分類コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asChangeHacchuCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoHacchuRange]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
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
'*	JS関数名    : afCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function afCheckInput(){
    //●食材コード・名称
    //--必須チェック
    if ($("#idFoodName").html() == '') {
	    alert(cfReplaceMessage(MSG_ERR001, '食材'));
	    return false;
	}
        
    //●業態
    if (($("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr('checked') == true) && ($("#idGyotaiSelector").val() == null)) {
		alert(cfReplaceMessage(MSG_ERR001, '業態'));
		$("#idGyotaiSelector").focus();
		return false;
	}
    
    //●店舗
	if (($("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr('checked') == true) && ($("#idTenpoSelector").val() == null)) {
		alert(cfReplaceMessage(MSG_ERR001, '店舗'));
		$("#idTenpoSelector").focus();
		return false;
	}
        
    //使用業務区分の未選択チェック
    <% If apblnGyomuShowFlg = True Then %>
	if( ($("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked") == false) &&
        ($("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked") == false) &&
	    ($("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked") == false)){
	        alert("使用業務区分を選択してください。");
	        $("#chkGyomu_<%=P_CON_GYOMU_OR %>").focus();
	        return false;
    }
    <% End If %>
    
    //●発注分類コード
    //■複数指定
    if ($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_MULTI %>) {
	    //--SQLチェック
        cfValidateSQL_ById('idHacchuCode_Multi');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('idHacchuCode_Multi');
        
		// 改行ごとに配列化して各要素に対してチェックを行う
		var xHacchuF =  $("#idHacchuCode_Multi").val()		
		xHacchuF = xHacchuF.replace(/\r\n/g, ",");
		xHacchuF = xHacchuF.replace(/\r/g, ",");
		xHacchuF = xHacchuF.replace(/\n/g, ",");
		xHacchuF = xHacchuF.replace(",,", ",");	

		var xTempArray = xHacchuF.split(",");
		
		for (var i in xTempArray) {
		    
			if (xTempArray[i] != "") {
			    $("#hidHacchuCodeTmp").val( $.trim(xTempArray[i]) );

			    //--数値チェックFrom
                if (!cfValidateIsNumeric_ById("hidHacchuCodeTmp")){ 
                    $("#idHacchuCode_Multi").focus();
                    return false; 
                }

				//--桁数チェック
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
	//■複数指定以外
	    //--SQLチェック
        cfValidateSQL_ById('idHacchuCode_From');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('idHacchuCode_From');
        		
	    //--数値チェックFrom
        if (!cfValidateIsNumeric_ById("idHacchuCode_From")){ 
            return false; 
        }

	    //--桁数チェックFrom
		if (!cfValidateLength_ById("idHacchuCode_From", '4')) {
			return false;
		}

		if ($("input[name=rdoHacchuRange]:checked").val() == <%= P_CON_HACCHURANGE_FANGE %>) {
		    //--SQLチェック
            cfValidateSQL_ById('idHacchuCode_To');
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idHacchuCode_To');
        
			//--数値チェックTo
			if (!cfValidateIsNumeric_ById("idHacchuCode_To")){ 
			    return false; 
			}
			
			//--桁数チェックTo
		    if (!cfValidateLength_ById("idHacchuCode_To", '4')) {
			    $("#idHacchuCode_To").focus();
			    return false;
		    }
		    
		    //--大小比較
			if (!(cfValidateNumCompare_ById('idHacchuCode_From', 'idHacchuCode_To'))) {
				return false;
			}	
		}
	}
	
	//●発注分類名称
    //--SQLチェック
	cfValidateSQL_ById('idHacchuName');
	
	//--桁数チェック
	if (cfValidateZenkakuLength_ById('idHacchuName', '20')==false){
		return false;
	}	
    
    //--全角⇒半角
    cfConvertToHankaku_ById('idRecordYear');        
    
    //--妥当性チェック
	if (($("#idRecordYear").val() != "0") && ($("#idRecordYear").val() != "") || $("#idRecordMonth").val() != "0" || $("#idRecordDay").val() != "0") {    
	    if (!cfValidateIsDate_ById("idRecordYear", "idRecordMonth", "idRecordDay")) {
	        if($("#idRecordYear").val() == "0" || $("#idRecordYear").val() == ""){ $("#idRecordYear").focus(); }
            else if($("#idRecordMonth").val() == "0"){ $("#idRecordMonth").focus(); }
            else if($("#idRecordDay").val() == "0"){ $("#idRecordDay").focus(); }
		    return false;
	    }
    }
     
    //●基準日（管理者）
    <% If apstrComType_sub = CON_ASPIT Then %>
    //--範囲チェック
    if ($("#idRecordYear").val() != ""){
        if (!cfValidateYearRange_ById("idRecordYear")){ 
            return false; 
        }
    }
    <% End If %>          
	
	return　true;
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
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
'*	JS関数名    : asCheck_Table
'*	機能概要    : 明細のチェック処理＆登録用の変更フラグの設定
'*	引数        : vProcess : ボタンフラグ
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asCheck_Table(vProcess){

    //初回に限り変更チェックを行わない    
    if($("#hidWK_Flg").val() == ""){
        $('#hidWK_Flg').val(false);
	    $('#hidM_Flg').val(false);
	    $('#hidWKRe_Flg').val(true);   
	    $('#hidPast_Flg').val(false);
	    $('#hidView_Flg').val(true);  
	    return;
	}
	
    var jIdx;
    var jMax = $('input[name=chkSelection]').length;
    var jYuusen_Before = $('#hidCsvYuusen').val();
    var jCheck_Before  = $('#hidCsvCheck').val();
    
    var jYuusen_After = '';	
    var jCheck_After  = '';
		
    //●表示中の優先順位、選択状況をカンマ区切りでセット
    for (jIdx=0; jIdx<jMax; jIdx++){
        if(jIdx > 0){
            jYuusen_After += ',';
            jCheck_After  += ',';
        }
        //現在の値を取得（選択状態、優先順位）
        if($("#hidTourokuBefore").val() == <%= P_CON_METHOD_SINGLE %>){
            if($('#txtPriority_' + jIdx).val() == "" ){
        		jYuusen_After += '9999';
            }else{
                jYuusen_After += $('#txtPriority_' + jIdx).val();
            }
        }
        else{
            jYuusen_After += '9999';
            
        }
		jCheck_After  += (($('#chkSelection_' + jIdx).attr('checked')) ? 1: 0);
    }
    
    //選択状況 or 優先順位に変更があれば変更フラグを立てる
    if((jYuusen_Before != jYuusen_After) || (jCheck_Before != jCheck_After)){
        $('#hidWK_Flg').val(true);
	}
	else{
	    $('#hidWK_Flg').val(false);
	}
	
    //押下ボタンによって確認メッセージ表示 ＆ 結果によってフラグ変更
	switch(vProcess){
	    case "<%= P_CON_PROCESS_SEARCH %>":	        
    	    if(($('#hidWK_Flg').val() == 'true') || ($('#hidM_Flg').val() == 'true' ) || ($('#hidPast_Flg').val() == 'true' ) || ($("#idChangeC_<%=P_CON_CHANGE_COLOR_ON %>").attr("checked") == true)){
    	        
    	        switch($("input[name=rdoMethod]:checked").val()){
		        case "<%=P_CON_METHOD_SINGLE %>":
		            xUpdateMessage = "更新後検索実行しますが、よろしいですか？\n優先順位、色設定の反映は、選択した発注分類に対してのみ行われます。";
		            break;
		        case "<%=P_CON_METHOD_MULTI_INSERT %>":
		            xUpdateMessage = "更新後検索実行しますが、よろしいですか？\n色設定の反映は、選択した発注分類に対してのみ行われます。";
		            break;
		        case "<%=P_CON_METHOD_MULTI_DELETE %>":
		            xUpdateMessage = "更新後検索実行しますが、よろしいですか？";
		            break;
		        }
		        
    	        if (confirm(xUpdateMessage) == false){                        	            
		            $('#hidWK_Flg').val(false);
		            $('#hidM_Flg').val(false); 
		            $('#hidPast_Flg').val(false); 
		        }else{		            
		            $('#hidM_Flg').val(true);
		        }
		    }
            
            if($('#hidM_Flg').val()){
            //更新を行う場合
                if(($("input[name=rdoMethod]:checked").val() != <%=P_CON_METHOD_MULTI_DELETE %>) &&
		            ($("#idChangeC_<%=P_CON_CHANGE_COLOR_ON %>").attr("checked") == true) &&
		            ($("#idColorS_<%= P_CON_COLOR_NONE %>").attr("checked") == true)){
		            //複数食材削除ではなく、色設定有りの場合、かつ、色設定解除の場合				        
	                if (confirm('色設定が解除されますが、よろしいですか？')==false){
	                    $('#hidWK_Flg').val(false);
	                    $('#hidM_Flg').val(false); 
	                    $('#hidPast_Flg').val(false); 
	                }else{		            
	                    $('#hidM_Flg').val(true);
	                }
		        }
		    }
				    
    		$('#hidWKRe_Flg').val(true); 
    		$('#hidView_Flg').val(true); 
    		break;
        
        case "<%= P_CON_PROCESS_PAGE %>":
        case "<%= P_CON_PROCESS_KENSU %>":
            if($('#hidWK_Flg').val() == 'true'){        	    
    		    $('#hidPast_Flg').val(true);
    		}
    		$('#hidView_Flg').val(true); 
    		break;
    	
    	case "<%= P_CON_PROCESS_UPDATE %>":
    	    $('#hidWKRe_Flg').val(false);
	        $('#hidWK_Flg').val(true);
            $('#hidM_Flg').val(true); 
            $('#hidPast_Flg').val(false); 
            $('#hidView_Flg').val(false); 
    	    break;
    }
    
    //優先順位、選択状態の現在値を格納   
    $('#hidCsvYuusen_After').val(jYuusen_After);
    $('#hidCsvCheck_After').val(jCheck_After);
}

<%
'************************************************************************
'*	JS関数名    : afCheckYuusen
'*	機能概要    : 優先順位の入力チェック
'*  戻り値      : true：成功　/　false:失敗
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function afCheckYuusen() { 
    var xIdx
	var xMaxLen
    
    //if($("input[name=rdoMethod]:checked").val() != <%=P_CON_METHOD_SINGLE %>){
    //	return　true;
    //}   
    
    if($("#hidTourokuBefore").val() != <%=P_CON_METHOD_SINGLE %>){
    	return　true;
    }   
    
    //■優先順位入力チェック
    //--数値チェック
    xMaxLen = $('input[name=chkSelection]').length;
    for (xIdx=0; xIdx<xMaxLen; xIdx++){
        if($('#txtPriority_' + xIdx).val()!=""){
            //--全角⇒半角
            cfConvertToHankaku_ById('txtPriority_' + xIdx);
            //--数値チェック
            if(!cfValidateIsNumeric_ById('txtPriority_' + xIdx)){
                 //ページセレクト、件数セレクトを変更前に戻す             
                var jpage = parseInt($("#hidPageIndex").val());
                $("#selPage").val(jpage);
                var jkensu = parseInt($("input[name=hidHyojiKensu]").val());
                $("#selKensu").val(jkensu);    
                return　false;
	        }
	    }
	}
    return　true;
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索処理(ajax)
'*	引数        : vPage:    ページ方向　【初回(=0), 次ページ処理(=1), 前ページ処理(=2), 指定(=3)】
'*  引数        : vProcess: ボタンフラグ【検索(=1), ページ送り(=2), 更新(=3)】
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asMeisaiSearch(vPage,vProcess) { 
    
	var xDataMap
	var xWK_Flg
	var xM_Flg
    var xKigyoCd        
    var xHacchuCd_From
    var intList
	var xTenpo
	var xGyotai
	var xOrder
	var xblnGyomuOr
    var xblnGyomuHacchu
    var xblnGyomuZaiko

	//■優先順位入力チェック
	if (afCheckYuusen() == false) { return; };

    // ajaxWait画像を表示
	afAjaxWaitShow();
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
 	
    //■変数セット
    //--変更フラグ
    xWK_Flg = $('#hidWK_Flg').val();
    xM_Flg  = $('#hidM_Flg').val();
    
    //--企業コード
    <% If apstrComType = CON_SIIRE Then %>
        xKigyoCd = $("#idKigyoSelector").val();
    <% Else %>
        xKigyoCd = <%= aplngLogonKigyoCd %>
    <% End If %>
    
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
    
	//表示件数
	if(vProcess == <%= P_CON_PROCESS_SEARCH %>){
        intList = $("#idselList").val();
    }else{
        intList = $("#selKensu").val();
    }
    
    //変更チェック
    asCheck_Table(vProcess);
    
    //■店舗ﾛｸﾞｲﾝ時
    <% If apstrComType = CON_TENPO Then %>
        xTenpo  = "";
        xGyotai = "";
        xOrder  = <%= P_CON_ORDER_TENPO %>
    <% Else %>
        xTenpo  = $("#idTenpoSelector" ).val().join();
        xGyotai = $("#idGyotaiSelector" ).val().join();
        xOrder  = $("input[name=rdoOrder]:checked").val();
    <% End If %>
    
    <% If apblnGyomuShowFlg = True Then %>
        xblnGyomuOr     = $("#chkGyomu_<%=P_CON_GYOMU_OR %>").attr("checked")
        xblnGyomuHacchu = $("#chkGyomu_<%=P_CON_GYOMU_HACCHU %>").attr("checked")
        xblnGyomuZaiko  = $("#chkGyomu_<%=P_CON_GYOMU_ZAIKO %>").attr("checked")
    <% Else %>
        xblnGyomuOr     = "true"
        xblnGyomuHacchu = "true"
        xblnGyomuZaiko  = "false"
    <% End If %>
    
   	xDataMap = {
   	      strLogName            : "<% = apstrLogName %>"
   	    , strKitenDay           : $("#idSelect_Common_KitenDay").val()                      //基点日
   	    , strSysDate            : $("#hidTime").val()                                       //ワーク作成日時
        , lngKigyoCd            : xKigyoCd                                                  //企業コード
        , hidSelectFoodCd       : $("#hidSelectFoodCD").val()                               //選択食材コード
        , intTouroku            : $("input[name=rdoMethod]:checked").val()                  //登録方法（現在指定中）
        , intTourokuBefore      : $("#hidTourokuBefore").val()                              //登録方法（前回指定）
        , intOrder              : xOrder                                                    //表示順
        , blnGyotaiChk          : $("#chkJoken_<%=P_CON_CHECK_GYOTAI %>").attr("checked")   //業態チェックボックス判定
        , blnTenpoChk           : $("#chkJoken_<%=P_CON_CHECK_TENPO %>").attr("checked")    //店舗チェックボックス判定
        , intGyotaiCd           : xGyotai                                                   //業態コード	
		, intTenpoCd            : xTenpo                                                    //店舗コード
        , intHacchuCode_From    : xHacchuCd_From                                            //発注分類コード(FROM)
        , intHacchuCode_To      : $("#idHacchuCode_To" ).val()                              //発注分類コード(TO)
        , intHacchuRange        : $("input[name=rdoHacchuRange]:checked").val()             //発注分類指定範囲[rdo]
        , strHacchuName         : afAjaxSearch_EscapeSJIS($("#idHacchuName").val())         //発注分類名称
        , blnGyomuOr            : xblnGyomuOr                                               //使用業務区分（発注・在庫）[chk]
        , blnGyomuHacchu        : xblnGyomuHacchu                                           //使用業務区分（発注）[chk]
        , blnGyomuZaiko         : xblnGyomuZaiko                                            //使用業務区分（在庫）[chk]
        , intRecordYear         : $("#idRecordYear" ).val()                                 //最終更新日（年）
        , intRecordMonth        : $("#idRecordMonth" ).val()                                //最終更新日（月）
        , intRecordDay          : $("#idRecordDay" ).val()                                  //最終更新日（日）        
        , blnWK_Flg             : $('#hidWK_Flg').val()                                     //ワーク変更フラグ
        , blnM_Flg              : $('#hidM_Flg').val()                                      //マスタ更新フラグ                               
        , blnWKRe_Flg           : $('#hidWKRe_Flg').val()                                   //ワーク再作成フラグ         
        , intMode               : $("#hidSentaku_Flg").val()                                //選択フラグ
        , intPage               : vPage                                                     //ページ方向
        , intListCnt            : intList                                                   //表示件数
        , intRcdNum             : $("input[name=hidRcdNum]").val()                          //開始レコード位置        
        , hidCsvKeyCode         : $("#hidCsvKeyCode").val()                                 //ワーク更新用のKEYCD
        , hidCsvHacchuCode      : $("#hidCsvHacchuCode").val()                              //ワーク更新用の発注分類CD
        , hidCsvFoodCode        : $("#hidCsvFoodCode").val()                                //ワーク更新用の食材CD
        , hidCsvGyotaiTenpo     : $("#hidCsvGyotaiTenpo").val()                             //ワーク更新用の業態店舗区分
        , hidCsvYuusen_After    : $('#hidCsvYuusen_After').val()                            //ワーク更新用の優先順位
        , hidCsvCheck_After     : $('#hidCsvCheck_After').val()                             //ワーク更新用の選択状態        
        , strKigyoNm            : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected").text()) //企業名称
        , strSelectFoodCD       : afAjaxSearch_EscapeSJIS($("#hidSelectFoodCDSub").val())               //選択食材コード（２件以上略）
        , strSelectFoodNm       : afAjaxSearch_EscapeSJIS($("#hidSelectFoodNMSub").val())               //選択食材名（２件以上略） 
        , strGyotaiNm           : afAjaxSearch_EscapeSJIS($("#hidGyotaiNm" ).val())                     //業態名称	
		, strTenpoNm            : afAjaxSearch_EscapeSJIS($("#hidTenpoNm" ).val())                      //店舗名称       		
		, intColorFlg           : $("input[name=rdoChangeColor]:checked").val()             //色設定有無
		, intSetColor           : $("input[name=rdoColor]:checked").val()                   //色設定 		
	}
	
	asDebugShowMap(xDataMap)

	$("#divMeisai").load
		(  "meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch_CallBack
'*	機能概要    : コールバック(明細)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asMeisaiSearch_CallBack(text, status) {
	
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
    // メンテ不可
	if(text == 'MENTE_NG'){ 
       $("#hidWK_Flg").val("");   
	   //コマンドボタン非表示（更新）
       $("img[name=imgCmdUpdate]").css("display", "none"); 
       afShowMessage("オーダーブックマスタのメンテナンスを行うことはできません。");
       // 明細Divを非表示化
	   $("#divMeisai").hide();
	   asSetKensakuDisplay(0);
       // ajaxWait画面非表示化
	   afAjaxWaitHide();
	    return 0;
	}
						
	if(text == 'data_none'){
	   $("#hidWK_Flg").val("");   
	   //コマンドボタン非表示（更新）
       $("img[name=imgCmdUpdate]").css("display", "none"); 
       afShowMessage("<%= MSG_INF007%>");
       // 明細Divを非表示化
	   $("#divMeisai").hide();
	   asSetKensakuDisplay(0);
       // ajaxWait画面非表示化
	   afAjaxWaitHide();
	   return 0; 
	}
	
	if(text == 'err'){
	    $("#hidWK_Flg").val("");   
	   //コマンドボタン非表示（更新）
       $("img[name=imgCmdUpdate]").css("display", "none"); 
       afShowMessage("<%= MSG_ERR001%>");
       // 明細Divを非表示化
	   $("#divMeisai").hide();
	   asSetKensakuDisplay(0);
       // ajaxWait画面非表示化
	   afAjaxWaitHide();
	   return 0; 
	}
	
	// 処理結果確認
	if (status == "success") {
	    $('#hidWK_Flg').val(false);
	    
		//選択ボタンの表示切替
	    if($("#hidSentaku_Flg").val() == <%= P_CON_SELECT_CHECK %>){
            $("#idNoCheakSelect").show();
            $("#idCheakSelect").hide();
        }
        else if($("#hidSentaku_Flg").val() == <%= P_CON_SELECT_NONE %>){
            $("#idNoCheakSelect").hide();
		    $("#idCheakSelect").show();
	    }

	    //更新ボタン押下時は明細を表示しない
		if($('#hidView_Flg').val() == 'true'){
		    // 明細Divを表示化
	        $("#divMeisai").show();
	        asSetKensakuDisplay(0);
        }
        else{
	        // 明細Divを非表示化
	        $("#divMeisai").hide();
	        asSetKensakuDisplay(0);
	        $("#hidWK_Flg").val("");
	        afShowMessage("更新が終了しました。");
		}
		
		//更新フラグリセット
		if($('#hidM_Flg').val() == 'true'){
		    $('#hidPast_Flg').val(false);   
		}

        $('#hidM_Flg').val(false);
        $('#hidWKRe_Flg').val(false);  
        $('#hidView_Flg').val(true);  
	} else {
		// ajaxエラー
		$("#hidWK_Flg").val("");  
		afShowMessage("<%= MSG_ERR001%>");
		<% If apblnConst_DebugMode Then %>
		    // エラー内容をHTML表示
		    $("#divMeisai").html(text);
		    $("#divMeisai").show();
		<% End If %>
	}
   
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'***********************************************************************
'*	JS関数名    : asMeisaiAllCheck
'*	機能概要    : 明細のチェックボックスを全てON　or 全てOFF
'*	引数        : vFlg(true:全選択　false:全選択解除）
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asMeisaiAllCheck(vFlg){
    if(vFlg == true){
        for(i=0; i < $("input[name=hidMeisaiCount]").val(); i++){
            if ($("#chkSelection_" + i).is(':disabled') == false){ 
                $("#chkSelection_" + i).attr("checked", true);
            }
        }
    }
    else{
        for(i=0; i < $("input[name=hidMeisaiCount]").val(); i++){
            if ($("#chkSelection_" + i).is(':disabled') == false){ 
                $("#chkSelection_" + i).attr("checked", false);
            }
        }
    }
}

// -->
</script>
<%
End Sub
%>
