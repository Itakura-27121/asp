<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.5.19  No.15_014 全部門発注タブレット対応
'*              : Rev 15.12.1  遷移時各リスト作成完了チェック追加 by tamura
'*              : Rev 16.11.25 発注分類セレクトの初期値取得方法を修正 by 吉村
'*              : Rev 18.5.21  No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
	Dim xIdx
	'共通使用DIV
	Call csCommonDivHtml()
	
	'--------------------------------------------------
	' 明細画面JS関数
	'--------------------------------------------------
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param_ALL("idBumonSelector", apblnConst_DebugMode)
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	'発注分類セレクトボックスを利用
	Call csIncludeHacchuBunruiHacchuSelectHeader_Param("idOrderBunruiSelector", apblnConst_DebugMode)

	If apstrwkComType <> CON_TENPO Then
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		'店舗検索レイヤーを利用
		Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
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
			case "imgCommonOrderTouroku":	// 『通常発注方法として登録』
				
				// 入力検索条件をチェック
				if (asCheckInput(3) == false) {break;};
								
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 登録実行
				asMeisaiTouroku();
				break;
				
			case "imgCmdOrderView":			// 『発注状況一覧』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput(0) == false) {break;};
				
				asjSubmit("0")
				break;
				
			case "imgCmdOrderInput":		// 『発注入力』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput(1) == false) {break;};
				
				asjSubmit("1")
				break;
			
			case "imgCmdWeekOrderInput":	// 『週間発注入力』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput(2) == false) {break;};
				
				asjSubmit("2")
				break;
		}

		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");

	}).css("cursor","pointer");
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //■ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末
    	//ダミーボタンを表示
		$("#TabSmaCommand").css("display", "none");
		$("#DummyTabSmaCommand").css("display", "block");
		$("img[name=imgCommonOrderTouroku]").css("display", "none");
		$("img[name=imgDummyCommonOrderTouroku]").css("display", "block");

	<%End If%>

	<%'全画面部門チェックによるアラート
	If apBumonCheck = "1" Then%>
		alert("部門を指定して入力してください。");
	<%ElseIf apBumonCheck = "2" Then%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			alert("部門の登録数が10個より多い場合は全部門での発注入力は\n行えません。部門を指定して入力してください。");
		<%Else%>
			alert("部門の登録数が5個より多い場合は全部門での発注入力は行えません。部門を指定して入力してください。");
		<%End If%>
	
	<%ElseIf apBumonCheck = "3" Then%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			alert("部門名に全部門が選択された場合は、\n週間発注入力を行うことはできません。");
		<%Else%>
			alert("部門名に全部門が選択された\n場合は、週間発注入力を\n行うことはできません。");
		<%End If%>
	<%ElseIf apBumonCheck = "4" Then%>
			alert("ｽﾏｰﾄﾌｫﾝ端末で\n全部門発注は行えません。\n部門を選択してください。");
	<%ElseIf apBumonCheck = "5" Then%>
		<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
			alert("部門名に全部門が選択された場合は、\n発注状況一覧より発注入力を行う仕入先を選択してください。");
		<%Else%>
			alert("部門名に全部門が選択された\n場合は、発注状況一覧より\n発注入力を行う仕入先を選択\nしてください。");
		<%End If%>
    <%ElseIf apBumonCheck = "6" Then%>
        alert("部門毎の小数チェックを行う場合は、\n全部門以外の発注は出来ません。");
	<%End If%>

	//★店舗変更時
	$("#idTenpoSelector").change(function() {
		<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	    //■ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末
	    	// ダミーボタンを表示
			$("#TabSmaCommand").css("display", "none");
			$("#DummyTabSmaCommand").css("display", "block");
			$("img[name=imgCommonOrderTouroku]").css("display", "none");
			$("img[name=imgDummyCommonOrderTouroku]").css("display", "block");
		<%Else%>
		//■PC端末
			// コマンドボタンをdisabled化
			$("img[name=imgCmdOrderView]").attr("disabled", "true");
			$("img[name=imgCmdOrderInput]").attr("disabled", "true");
			$("img[name=imgCmdWeekOrderInput]").attr("disabled", "true");
			$("img[name=imgCommonOrderTouroku]").attr("disabled", "true");
		<%End If%>
		setTimeout("afMeisaiChange()",200);
	})
	
	//★店舗ログイン時
    <%If apstrwkComType = CON_TENPO Then %>
    	setTimeout("afMeisaiChange()",200);	
    <%End If%>
	
	
	<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		//■ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末   
		// 店舗検索ボタン押下時処理
		$(".TenpoSearchAreaOpener").click(function(){
		asSetLayerScroll("idTenpoSearchArea");
		})
	<%End If%>
	//初期値曜日取得
	afGetYoubi();



})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 画面遷移前コマンドボタン、『通常発注方法として登録』ボタン押下時
'*              : 設定内容入力チェック
'*	引数        : 
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'************************************************************************
%>
function asCheckInput( afjCheckFlag ){

	//発注分類：セレクトボックスの中身なし→エラー
	if($("#idOrderBunruiSelector").children().length == 0){
		alert("発注分類にデータが存在しないため、操作できません。");
		$("#idTenpoSelector").focus();
		return false;
	}

	//『発注状況一覧』、『発注入力』、『週間発注入力』ボタン押下時処理
	if (afjCheckFlag < 3 ){
	
		//部門：選択なし選択時
		if($("#idBumonSelector").children().length != 1 && $("#idBumonSelector option:selected" ).val() == "0"){
			alert("部門を指定して入力してください。");
			$("#idBumonSelector").focus();
			return false;
		}

		if (afjCheckFlag == 1 ){
		//部門：全部門選択時(発注入力)
			if ($("#idBumonSelector").val() == "99999" ){
				<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
					alert("部門名に全部門が選択された場合は、\n発注状況一覧より発注入力を行う仕入先を選択してください。");
				<%Else%>
					alert("部門名に全部門が選択された\n場合は、発注状況一覧より\n発注入力を行う仕入先を選択\nしてください。");
				<%End If%>
				$("#idBumonSelector").focus();
				return false;
			}
		}else if(afjCheckFlag == 2){
		//部門：全部門選択時(週間発注入力)
			if ($("#idBumonSelector").val() == "99999" ){
				<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
					alert("部門名に全部門が選択された場合は、\n週間発注入力を行うことはできません。");
				<%Else%>
					alert("部門名に全部門が選択された\n場合は、週間発注入力を\n行うことはできません。");
				<%End If%>
				$("#idBumonSelector").focus();
				return false;
			}
		}
	    //日付の妥当性チェック
		if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}

	    //過去日チェック
		if( $("#idFromYear").val() + "/" + $("#idFromMonth").val() + "/" + $("#idFromDay").val() < $("#idSysDate").val()){
		    alert("過去日は入力できません。");
		    $("#idFromYear").focus();
		    return false;
		}
	}

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiTouroku
'*	機能概要    : 登録・更新実行(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiTouroku() {
	$("#divSyousai").html("");
	$("#divSyousai").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
		
	<%If apstrwkComType = CON_TENPO Then %>
		//店舗ﾛｸﾞｲﾝ
		var xjTenpoCd = "<%=aplngLogonTempoCd%>";
		var xjTenpoName = "<%=Trim(Session("wk_BrcName"))%>";
	<%Else%>
		//本部ログイン
		var xjTenpoCd = $("#idTenpoSelector").val();
		var xjTenpoName = $("#idTenpoSelector option:selected").text();
	<%End If%>
	
	if ($("#idBumonSelector option:selected" ).val() == "99999"){
		//部門ｾﾚｸﾄﾎﾞｯｸｽ：全部門選択
		var xjAllBumonFlag = 1;
		var xjBumonCd	   = 0;
	}else{
		//部門ｾﾚｸﾄﾎﾞｯｸｽ：全部門以外選択
		var xjAllBumonFlag = 0;
		var xjBumonCd	   = $("#idBumonSelector" ).val();
	}
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      			: "<% = apstrLogName %>"
		  , lngTenpo				: xjTenpoCd
		  , strTenpoName			: afAjaxSearch_EscapeSJIS(xjTenpoName)
		  , lngBumon				: xjBumonCd
		  , intAllBumonFlag			: xjAllBumonFlag
		  , strOrderBunrui			: $("#idOrderBunruiSelector" ).val()
		  , lngKamoku				: $("#idKamokuSelector" ).val()
		  , intHyojijun				: $("#idViewNumberSelector" ).val()
		  , lngKitenYoubi			: $("#idKitenWeek" ).val()
		  , lngKirikaeYoubi			: $("#idChangeWeek" ).val()
		  , intMeisaiAutomatic		: $("#chkMeisaiJidoHyoji:checked" ).val()
		  , intZensyuJissi			: $("#chkZensyuJiseki:checked" ).val()		  
		  , intSearch_OrderBunrui	: $("#chkKensaku_HatyuBunrui:checked" ).val()
		  , intSearch_Shiiresaki	: $("#chkKensaku_Shiiresaki:checked" ).val()
		  , intSearch_HaisouPattern : $("#chkKensaku_HaisouPattern:checked" ).val()
		  , intSearch_SyokuzaiDai	: $("#chkKensaku_SyokuzaiDaiBunrui:checked" ).val()
		  , intSearch_SyokuzaiTyu	: $("#chkKensaku_SyokuzaiTyuBunrui:checked" ).val()
		  , intSearch_SyokuzaiCd	: $("#chkKensaku_SyokuzaiCd:checked" ).val()
		  , intSearch_SyokuzaiName	: $("#chkKensaku_SyokuzaiName:checked" ).val()
		  , strKitenDay				: $("#idSelect_Common_KitenDay").val()
		  , intFcMode				: $("#idSelect_Common_Mode").val()
	}
	asDebugShowMap(xDataMap)

	csAspitLoad({
	    selector   : "#divSyousai"
        ,name       : "asMeisaiTouroku"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf010/meisai_ajax_Update.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    asErrorHtml("<%= MSG_ERR057%>");
                    break;
                case 'timeout': // タイムアウト
                    asErrorHtml("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    asErrorHtml("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    // 明細Divを表示化
                    afShowMessage( $("#hidstrMessage").val() );
                    break;
            }
        }
        ,error    : function(responseText, textStatus, jqXHR) { // 通信タイムアウト時処理
            // ajaxエラー
            asErrorHtml("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi
'*	機能概要		: 曜日名表示(更新日)
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13.11.13 新規作成 by安田
'************************************************************************
%>
function afGetYoubi() {
	cfSetWeekdayName_ById("idFromYear","idFromMonth","idFromDay","idFromYoubi");
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 13.11.13 新規作成 by安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	<%If apstrwkComType <> CON_TENPO Then %>
		frmMeisai.selTenpo.options[0].selected = true;
	<%End If%>
	$("#idTenpoSelector").change();
}

<%
'************************************************************************
'*	Javascript関数名: asjSubmit
'*	機能概要		: コマンドボタン押下時の処理(Submit)
'*	引数			: jFlag(0:発注状況一覧,1:発注入力,2:週間発注入力)
'*	備考			:
'*	更新履歴		: Rev 13.11.13 新規作成 by安田
'*					: Rev 15.12.1  遷移時各リスト作成完了チェック追加 by tamura
'*					: Rev 18.5.21  No.18_027 【ウオクニ】小分け可否設定、発注入力画面のPHP対応(s-845、s-857) by 鈴木
'************************************************************************
%>
function asjSubmit(jFlag){
	
	//◆リストが作成される前に遷移時チェック用
    <%If apstrwkComType = CON_HONBU Then %>
    //店舗チェック追加
	if (!cfValidateSelected_ById("idTenpoSelector","店舗","")) {return false;};
    <%End If%>
    //部門チェック追加
	if (!cfValidateSelected_ById("idBumonSelector","部門","")) {return false;};
    //発注分類チェック追加
    if (!cfValidateSelected_ById("idOrderBunruiSelector","発注分類","")) {return false;};
    //科目チェック追加
    if (!cfValidateSelected_ById("idKamokuSelector","科目","")) {return false;};
	
	
	<%If apstrwkComType = CON_TENPO Then %>
		var xjTenpoName = "<%=Trim(Session("wk_BrcName"))%>";
	<%Else%>
		var xjTenpoName = $("#idTenpoSelector option:selected").text();
	<%End If%>
	
	if ($("#idBumonSelector option:selected" ).val() == "99999"){
		var xjAllBumonFlag = 1;
		var xjBumonCd	   = 0;
	}else{
		var xjAllBumonFlag = 0;
		var xjBumonCd	   = $("#idBumonSelector" ).val();
	}
	
	if(jFlag == 0){
	    <%If Right(SESSION("PROCID"), 1) = "p" Then%>
        $("#formsubmit").attr("action","../../th_order/thf10p/default.asp");
	    <%Else%>
		$("#formsubmit").attr("action","../../th_order/thf100/default.asp");
	    <%End If%>
	}else if(jFlag == 1){
	    <%If Right(SESSION("PROCID"), 1) = "p" Then%>
        $("#formsubmit").attr("action","<%=LOAD_MAPPATH_2%>/food/hacchu/thf020");
        <%Else%>
		$("#formsubmit").attr("action","../../th_order/thf020/default.asp");
	    <%End If%>
	}else{
		$("#formsubmit").attr("action","../../th_order/thf110/default.asp");
	}

	$("#hidTenpoMeisho").val(xjTenpoName);
	$("#hidBumonCD").val(xjBumonCd);
	$("#hidZenBumonFlag").val(xjAllBumonFlag);
	$("#hidBumonMeisho").val($("#idBumonSelector option:selected").text());
	$("#hidHatchuBunruiShubetsu").val($("#idOrderBunruiSelector option:selected" ).val().slice(0,1));
	if($("#idOrderBunruiSelector  option:selected" ).val() != 0){$("#hidHatchuBunruiCD").val($("#idOrderBunruiSelector  option:selected" ).val());}
	if ($("#chkZensyuJiseki:checked" ).val() == 1){	$("#hidZenshuJissekiHyojiKubun").val($("#chkZensyuJiseki:checked" ).val());}
	if ($("#chkMeisaiJidoHyoji:checked" ).val() == 1){$("#hidJidoHyojiKubun").val($("#chkMeisaiJidoHyoji:checked" ).val());}
	$("#hidHyojiJun").val($("#idViewNumberSelector").val());
	$("#hidHatchuSoteibi").val($("#idFromYear").val() + "/" + $("#idFromMonth").val() + "/" + $("#idFromDay").val() );
	$("#hidShiteiKamokuCD").val($("#idKamokuSelector option:selected").val());
	$("#hidShiteiKamokuMeisho").val($("#idKamokuSelector option:selected").text());
	if ($("#chkKensaku_HatyuBunrui:checked" ).val() 	  == 1){$("#hidKensakuHyojiKubun_HatchuBunrui").val($("#chkKensaku_HatyuBunrui:checked" ).val());}
	if ($("#chkKensaku_Shiiresaki:checked" ).val() 		  == 1){$("#hidKensakuHyojiKubun_Shiiresaki").val($("#chkKensaku_Shiiresaki:checked" ).val());}
	if ($("#chkKensaku_HaisouPattern:checked" ).val() 	  == 1){$("#hidKensakuHyojiKubun_HaisoPattern").val($("#chkKensaku_HaisouPattern:checked" ).val());}
	if ($("#chkKensaku_SyokuzaiDaiBunrui:checked" ).val() == 1){$("#hidKensakuHyojiKubun_Daibunrui").val($("#chkKensaku_SyokuzaiDaiBunrui:checked" ).val());}
	if ($("#chkKensaku_SyokuzaiTyuBunrui:checked" ).val() == 1){$("#hidKensakuHyojiKubun_Chubunrui").val($("#chkKensaku_SyokuzaiTyuBunrui:checked" ).val());}
	if ($("#chkKensaku_SyokuzaiCd:checked" ).val() 		  == 1){$("#hidKensakuHyojiKubun_ShokuzaiCD").val($("#chkKensaku_SyokuzaiCd:checked" ).val());}
	if ($("#chkKensaku_SyokuzaiName:checked" ).val() 	  == 1){$("#hidKensakuHyojiKubun_ShokuzaiMeisho").val($("#chkKensaku_SyokuzaiName:checked" ).val());}
	$("#hidKirikaeYobi").val($("#idChangeWeek option:selected").val());
	$("#hidKitenYobi").val($("#idKitenWeek option:selected").val());

	document.formsubmit.submit();
}

<%
'************************************************************************
'*	JS関数名    : afMeisaiChange
'*	機能概要    : 店舗変更(ajax)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.11.25 発注分類セレクトの初期値取得方法を修正 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
function afMeisaiChange() {
	$("#divSyousai").html("");
	$("#divSyousai").hide();
	
    // ajaxWait画像を表示
    // afAjaxWaitShow()		
	
	<%If apstrwkComType = CON_TENPO Then %>
		var xjTenpoCd = "<%=aplngLogonTempoCd%>";
	<%Else%>
		var xjTenpoCd = $("#idTenpoSelector").val();
	<%End If%>
	
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName      		: "<% = apstrLogName %>"
		  , lngTenpo			: xjTenpoCd
		  , strKitenDay			: $("#idSelect_Common_KitenDay").val()
		  , intFcMode			: $("#idSelect_Common_Mode").val()
		  ,	strSysDate			: $("#idSysDate").val()
		  ,	strOederBaseList 	: $("#idOederBaseList").val()
	}
	asDebugShowMap(xDataMap)

	csAspitLoad({
	    selector   : "#divSyousai"
        ,name       : "afMeisaiChange"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../thf010/meisai_ajax_Change.asp"
        ,data       : xDataMap
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    asErrorHtml("<%= MSG_ERR057%>");
                    break;
                case 'timeout':	// タイムアウト
                    asErrorHtml("<%= MSG_ERR001%>");
                    break;
                default:	// 正常終了
                    // 明細Divを表示化
                    $("#divSyousai").show();
			
                    //【各項目初期値セット】--------------------------------------------------------------
			
                    // 部門の初期値設定
                    ag_idBumonSelector_SetValue = $("input[name=hidBumonSyoki]").val();
                    ag_idBumonSelector_InitFlag = true;
			
                    // 発注分類の初期値設定
                    ag_idOrderBunruiSelector_TenpoCD = $("input[name=hidTenpoSubmit]").val()
                    ag_idOrderBunruiSelector_SetValue = $("input[name=hidkanri_orderbunrui]").val()
                    ag_idOrderBunruiSelector_InitFlag = true;
			
                    // 部門セレクトの内容初期化処理を呼ぶ
                    cfLoadSelect_idBumonSelector();

                    //frmMeisai.selKamoku.options[0].selected = true;																			//科目指定
                    $("#idFromYear").val($("input[name=hidHachuSouteiYear]").val()).trigger("selected")										//発注想定日(年)
                    $("#idFromMonth").val($("input[name=hidHachuSouteiMonth]").val()).trigger("selected")									//発注想定日(月)
                    $("#idFromDay").val($("input[name=hidHachuSouteiDay]").val()).trigger("selected")										//発注想定日(日)
                    $("#idViewNumberSelector").val($("input[name=hidHyojiNumSyoki]").val()).trigger("selected")								//表示順
                    $("#idChangeWeek").val($("input[name=hidChangeWeek]").val()).trigger("selected");										//切替曜日
                    $("#idKitenWeek").val($("input[name=hidKitenWeek]").val()).trigger("selected");											//基点曜日
                    $("#hidTenpoCD").val($("input[name=hidTenpoSubmit]").val())																	//Submit用店舗CDをセット
                    $("#chkMeisaiJidoHyoji").attr("checked", Boolean(Number($("input[name=hidMeisaiJidoHyoji]").val()) )) 						//明細自動表示
                    $("#chkZensyuJiseki").attr("checked", Boolean(Number($("input[name=hidZensyuJiseki]").val()) )) 							//前週同曜日実績
                    $("#chkKensaku_HatyuBunrui").attr("checked", Boolean(Number($("input[name=hidKensaku_HatyuBunrui]").val()) )) 				//表示検索項目_発注分類
                    $("#chkKensaku_Shiiresaki").attr("checked", Boolean(Number($("input[name=hidKensaku_Shiiresaki]").val()) )) 				//表示検索項目_仕入先
                    $("#chkKensaku_HaisouPattern").attr("checked", Boolean(Number($("input[name=hidKensaku_HaisouPattern]").val()) )) 			//表示検索項目_配送ﾊﾟﾀｰﾝ
                    $("#chkKensaku_SyokuzaiDaiBunrui").attr("checked", Boolean(Number($("input[name=hidKensaku_SyokuzaiDaiBunrui]").val()) )) 	//表示検索項目_食材大分類
                    $("#chkKensaku_SyokuzaiTyuBunrui").attr("checked", Boolean(Number($("input[name=hidKensaku_SyokuzaiTyuBunrui]").val()) )) 	//表示検索項目_食材中分類
                    $("#chkKensaku_SyokuzaiCd").attr("checked", Boolean(Number($("input[name=hidKensaku_SyokuzaiCd]").val()) )) 				//表示検索項目_食材ｺｰﾄﾞ
                    $("#chkKensaku_SyokuzaiName").attr("checked", Boolean(Number($("input[name=hidKensaku_SyokuzaiName]").val()) )) 			//表示検索項目_食材名称
			
                    //曜日取得
                    afGetYoubi();			
			   
                    <%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                    //■ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末   
                    // コマンドボタンを表示
                    // css("display", "block");だと、スマホ起動時に中身が{width:100%}で表示されない。
                    $("#TabSmaCommand").show();
                    $("#DummyTabSmaCommand").css("display", "none");
                    $("img[name=imgCommonOrderTouroku]").css("display", "block");
                    $("img[name=imgDummyCommonOrderTouroku]").css("display", "none");
	
                    <%Else%>
                    //■PC端末
                    // コマンドボタンの表示制御
                        <%If (aparrItiranCmd) Then%>	//発注状況一覧
                            $("img[name=imgCmdOrderView]").css("display", "block");
                    <%End If%>
                    <%If (aparrInputCmd) Then%>		//発注入力
                        $("img[name=imgCmdOrderInput]").css("display", "block");
                    <%End If%>
                    <%If(aparrWeekInputCmd) Then%>	//週間発注入力
                        $("img[name=imgCmdWeekOrderInput]").css("display", "block");
                    <%End If%>
				
                    // ボタンのDisabled解除
                    $("img[name=imgCmdOrderView]").removeAttr("disabled");
                    $("img[name=imgCmdOrderInput]").removeAttr("disabled");
                    $("img[name=imgCmdWeekOrderInput]").removeAttr("disabled");
                    $("img[name=imgCommonOrderTouroku]").removeAttr("disabled");
				
                    // コマンド部の横幅調整
                    csSetCommandWidth();
                    <%End If%>
                    break;
            }
        }
        ,error    : function(responseText, textStatus, jqXHR) { // 通信タイムアウト時処理
            // ajaxエラー
            asErrorHtml("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            // afAjaxWaitHide();
        }
	});
}

//--------------------------------------------------
// ｶﾚﾝﾀﾞｰ・店舗検索ﾚｲﾔｰ表示位置ｾｯﾄ
//--------------------------------------------------
function asSetLayerScroll(vObjectId){
	var jheight
	jheight = $(window).scrollTop();
	jwidth = $(window).scrollLeft();
	$("html,body").animate({ scrollTop: jheight }, "slow");
	$("#" + vObjectId).css("top", jheight + 30);
}

<%
'************************************************************************
'*	JS関数名    : asErrorHtml
'*	機能概要    : エラー時の画面制御
'*	引数        : vMessage:メッセージ
'*	備考        : 
'*  更新履歴    : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asErrorHtml(vMessage) {
    afShowMessage(vMessage);
    $("#divMeisai").html("");
    $("#divMeisai").hide();
    $("img[name=imgCmdOrderView]").hide();
    $("img[name=imgCmdOrderInput]").hide();
    $("img[name=imgCmdWeekOrderInput]").hide();
}

// -->
</script>
<%
End Sub
%>
