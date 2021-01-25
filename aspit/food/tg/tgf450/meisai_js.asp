<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*			    : Rev 14.8.26 部門セレクタの初期値を未選択に変更 by 末永
'*			    : Rev 15.1.30 検索条件の追加(廃棄一覧からの遷移時) by 末永
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.11.30  共通セレクト項目（店舗・部門）が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'*              : Rev 19.10.25  No.19_035 廃棄一覧がタブレット非対応のため廃棄一覧ボタンを非表示 by 小川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apstrwkComType <> 4 Then
	    '店舗セレクトボックスを利用
	    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	    '店舗検索レイヤーを利用
	    Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	End If

	'店舗発注分類セレクトボックスを利用
	Call csIncludeHacchuBunrui_tg_SelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	'-- 大分類セレクト
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	'-- 中分類セレクト
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
	'メニューグループセレクトボックスを利用（Value：ﾒﾆｭｰｸﾞﾙｰﾌﾟCD4桁+ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称）
	Call csIncludeMenuGroupSelectHeader_Param("idMenuGroupSelector", apblnConst_DebugMode)
	'メニュー部門セレクトボックスを利用（Value:ﾒﾆｭｰ部門CD4桁+ﾒﾆｭｰ部門名称）
	Call csIncludeMenuBumonSelectHeader_Param("idMenuBumonSelector", apblnConst_DebugMode)
	'メニュー分類セレクトボックスを利用（Value:ﾒﾆｭｰ分類CD）
	Call csIncludeMenuBunrui1SelectHeader_Param("idMenuBunrui1Selector", apblnConst_DebugMode)
	Call csIncludeMenuBunrui2SelectHeader_Param("idMenuBunrui2Selector", apblnConst_DebugMode)
	
	Call cfFmtPoint()
%>

<script type="text/javascript">
<!--
    var apPreDispCnt
    var apPreDispFlg = true;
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
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				csSetCookie("selMenuKensu", $("#idSelMenuKensu").val());
				csSetCookie("selShokuzaiKensu", $("#idselShokuzaiKensu").val());
				csSetCookie("rdoHaiki", $("input[name=rdoHaiki]:checked").val());
				csSetCookie("selJissekiMenu", $("#idSelJissekiMenu").val());
				csSetCookie("selJissekiShokuzai", $("#idSelJissekiShokuzai").val());
				csSetCookie("rdoInputTani", $("input[name=rdoInputTani]:checked").val());
				csSetCookie("rdoProductionControlMenu", $("input[name=rdoProductionControlMenu]:checked").val());
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};

                if ($("#hidDispFlg").val() == 1){
                    //再検索確認
    				if (!confirm("入力中のデータは破棄されますがよろしいですか？")) {
        				break;
	                }
                }
            	$("img[name=imgUpdate]").css("display", "none");
				// 検索実行
				asMeisaiSearch(true);
				break;
			case "imgReset":        // 『入力リセット』（コマンド）
                if (confirm(MSG_COMF016)) {
                    //リセット処理
                    asReset(true);
                }
                break;

			case "imgUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				// 必須入力チェック
				if (asCheckRequired() == false) {break;};
				
				// 実行確認
				if (!confirm("登録しますか？")) {
					break;
				}
				
				// 検索実行
				asUpdate();
				break;
				
			case "imgCmdHaikiIchiran":  //『廃棄一覧』（コマンド）
                if ($("#hidDispFlg").val() == 1){
                    //再検索確認
	                if(window.confirm('入力中のデータは破棄されますがよろしいですか？') == false){
        				break;
	                }
                }
			    frmHaikiIchiran.submit();
			    break;
			case "imgBackToPreUrl":     //『戻る』（コマンド）
                if ($("#hidDispFlg").val() == 1){
                    //再検索確認
	                if(window.confirm('入力中のデータは破棄されますがよろしいですか？') == false){
        				break;
	                }
                }
			    frmHaikiIchiran.submit();
			    break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	<%' メニューコードのラジオボタン変更時処理 %>
	$("input[name=rdoMenuCode]").click(asChangeMenuCodeShiteiMethod);

	<%' 食材コードのラジオボタン変更時処理 %>
	$("input[name=rdoShokuzaiCode]").click(asChangeSyokuzaiCodeShiteiMethod);

	<%' 廃棄対象のラジオボタン変更時処理 %>
	$("input[name=rdoHaiki]").click(asChangerdoHaikiTargetMethod);

	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgPageBack]").css("display", "block");
	$("img[name=imgUpdate]").css("display", "none");
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	    <%If cfRequestToCStr("TransitFlag") = "" Then%>
	        $("img[name=imgCmdHaikiIchiran]").css("display", "block");
        <%Else%>
	        $("img[name=imgBackToPreUrl]").css("display", "block");
        <%End If%>
    <%End If%>

	// コマンド部の横幅調整
	csSetCommandWidth();

	// divJyoken内要素の表示制御
	asReset(false);

	if ($("#hidTransitFlag").val() == 2){
		// 廃棄一覧金額リンク時、検索実行
		csSetCookie("rdoHaiki", $("input[name=rdoHaiki]:checked").val());
		asMeisaiSearch(false);
    }
    //遷移フラグ初期化
	$("#hidTransitFlag").val("");
    
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*              : Rev 14.8.26 部門セレクタの初期値を未選択に変更 by 末永
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
	    //入力リセット押下時
	    apPreTenpoData = "";
	    ag_idTenpoSelector_InitValue = 0;   //店舗セレクタの初期値を0に
	    ag_idBumonSelector_InitValue = 0;   //部門セレクタの初期値を0に
		frmKensaku.reset();
//	    $("#idTenpoSelector").change();
	    <%' 店舗セレクト連動 %>
	}else{
	    //初期表示時
	    if ($("#hidTransitFlag").val() != ""){
	        //前画面からリンク遷移時
	        //廃棄日
	        var intYear     = $('#hidhaikibi').val().substring(0, 4)
	        var intMonth    = $('#hidhaikibi').val().substring(5, 7)
	        var intDay      = $('#hidhaikibi').val().substring(8, 10)
	    
	        $('#idSelYearFrom').val(intYear).trigger('selected');
	        $('#idSelMonthFrom').val(intMonth).trigger('selected');
	        $('#idSelDayFrom').val(intDay).trigger('selected');
	    }
	}

	<%' Cookie値で初期化 %>
	var xValue;
	var xValueJM;
	var xValueJS;

	<%' 表示件数(メニュー) %>
	xValue = asGetCookieWithDefault("selMenuKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	$("#idSelMenuKensu").val(xValue);

	<%' 表示件数(食材) %>
	xValue = asGetCookieWithDefault("selShokuzaiKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	$("#idselShokuzaiKensu").val(xValue);

	<%' 生産管理ﾒﾆｭｰ %>
	xValue = asGetCookieWithDefault("rdoProductionControlMenu", "<%= P_CON_PRODUCTION_CONTROL_UNSPECIFIED %>");
	$("input[name=rdoProductionControlMenu]").val([xValue]);

	<%' 廃棄対象・実績入力(メニュー)・実績入力(食材)・入力・経費科目食材 %>
	if ($("#hidTransitFlag").val() == 2){
	    // 廃棄一覧金額リンク時
		if ($("#hidmenu").val() == 0){
	        // メニュー
    	    xValue = "<% = P_CON_HAIKI_TAISHO_MENU %>";
            //入力
            $("input[name=rdoInputMenu]").val([<%= P_CON_MEISAI_DATA_INPUT %>]);
            
            //食材指定でﾒﾆｭｰ列リンク押下時にセットされる配列の件数があるかどうか
            if( $("#hidMenuListCnt").val() > "0" ){
            	if( $("#hidMenuListCnt").val() == "1" ){
            		//ﾒﾆｭｰﾘｽﾄが1つの場合は、単数指定
            		$("input[name=rdoMenuCode]").val(["<% = P_CON_MEISAI_MENU_VALUE %>"]);
			        $("#txtMenuCode_From").val($("#hidMenuListCsv").val());
            	}else{
            		//ﾒﾆｭｰﾘｽﾄが複数の場合は、複数指定
            		$("input[name=rdoMenuCode]").val(["<% = P_CON_MEISAI_MENU_VALUES %>"]);
					$("#txtMenuCode").val($("#hidMenuListCsv").val().replace(/,/g,"\n"));
            	}
            }else{
	            //メニューコード
	            $("input[name=rdoMenuCode]").val([$("#hidMenuCdKbn").val()]);
	            switch ($("#hidMenuCdKbn").val()) {
					case <% = P_CON_MEISAI_MENU_VALUE %> :
			            $("#txtMenuCode_From").val($("#hidMenuCdFrom").val());
						break;    
			        case "<% = P_CON_MEISAI_MENU_VALUES %>" :
						$("#txtMenuCode").val($("#hidMenuCdFrom").val().replace(/,/g,"\n\r"));
						break;
			        case "<% = P_CON_MEISAI_MENU_FRONTMATCH %>" :
						$("#txtMenuCode_From").val($("#hidMenuCdFrom").val());
						break;
			        case "<% = P_CON_MEISAI_MENU_FANGE %>" :
						$("#txtMenuCode_From").val($("#hidMenuCdFrom").val());
						$("#txtMenuCode_To").val($("#hidMenuCdTo").val());
						break;
				}
				//メニュー名称
				$("#txtMenuNm").val($("#hidMenuName").val());
			}
        }else {
	        // 食材・半製品
    	    xValue = "<% = P_CON_HAIKI_TAISHO_SHOKUZAI %>";
    	    //対象食材
    	    if ($("#hidmenu").val() == 1){
    	        $("input[name=rdoShokuzai]").val([<%= P_CON_TAISHO_SHOKUZAI_HANSEIHIN %>]);
    	    }else{
    	        $("input[name=rdoShokuzai]").val([<%= P_CON_TAISHO_SHOKUZAI_SHOKUZAI %>]);
    	    }
            //入力
            $("input[name=rdoInputShokuzai]").val([<%= P_CON_MEISAI_DATA_INPUT %>]);
    	    //経費科目食材
		    if (<%= apintZaikoKeijoKbn %> == <%=P_CON_ZAIKOKEIJO_KBN_ON %>) {
		        $("input[name=rdoKeihiKamoku]").val([<%= P_CON_KEIHI_KAMOKU_ON %>]);
		    }
            //食材コード
            $("input[name=rdoShokuzaiCode]").val([$("#hidShokuzaiCdKbn").val()]);
            switch ($("#hidShokuzaiCdKbn").val()) {
				case "<% = P_CON_MEISAI_SYOKUZAI_VALUE %>" :
		            $("#txtSyokuzaiCode_From").val($("#hidShokuzaiCdFrom").val());
					break;    
		        case "<% = P_CON_MEISAI_SYOKUZAI_VALUES %>" :
					$("#txtSyokuzaiCode").val($("#hidShokuzaiCdFrom").val().replace(/,/g,"\n"))
					break;
		        case "<% = P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>" :
					$("#txtSyokuzaiCode_From").val($("#hidShokuzaiCdFrom").val());
					break;
		        case "<% = P_CON_MEISAI_SYOKUZAI_FANGE %>" :
					$("#txtSyokuzaiCode_From").val($("#hidShokuzaiCdFrom").val());
					$("#txtSyokuzaiCode_To").val($("#hidShokuzaiCdTo").val());
					break;
            }
            //食材名称
            $("#txtShokuzaiNm").val($("#hidShokuzaiName").val());
        }
        //入力実績
        xValueJM = 0
        xValueJS = 0
    }else{
        if($("#hidTransitFlag").val() == 1){
            // 廃棄一覧日付リンク時
            //入力実績
            xValueJM = 0
            xValueJS = 0
        }else{
            // 初期表示、入力リセット時
    	    xValueJM = asGetCookieWithDefault("selJissekiMenu", 0);
    	    xValueJS = asGetCookieWithDefault("selJissekiShokuzai", 0);
        }
        //廃棄対象
    	xValue = asGetCookieWithDefault("rdoHaiki", "<% = P_CON_HAIKI_TAISHO_MENU %>");
    }
	$("input[name=rdoHaiki]").val([xValue]);
	$("#idSelJissekiMenu").val(xValueJM);
	$("#idSelJissekiShokuzai").val(xValueJS);
	
	<%' 入力単位 %>
	$("input[name=rdoInputTani]").val([asGetCookieWithDefault("rdoInputTani", "<%= P_CON_MEISAI_TANI_CHORI %>")]);

	<%' 廃棄対象 %>
	asChangerdoHaikiTargetMethod();
	<%' メニューコード %>
	asChangeMenuCodeShiteiMethod();
	<%' 食材コード %>
	asChangeSyokuzaiCodeShiteiMethod();
	<%' 大分類、中分類 %>
	$("#idDaiBunruiSelector").val(0);
	$("#idChuBunruiSelector").val(0);
	
	
	afGetYoubiFrom();
	
	if (vResetFlg) {
	$("#idTenpoSelector").val(1);
        //店舗
        var Temp = $("#idTenpoSelector option:first").val();
	    $("#idTenpoSelector").val(Temp);
    }
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.8.26 部門セレクタの初期値を未選択に変更 by 末永
'*			    : Rev 15.1.30 検索条件の追加(廃棄一覧からの遷移時) by 末永
'*              : Rev 15.11.30  共通セレクト項目（店舗・部門）が空の場合、エラーとなるように対応 by 森川
'************************************************************************
%>
function asCheckInput(){
	
	//廃棄日の妥当性チェック
	if (!cfValidateIsDate_ById("idSelYearFrom","idSelMonthFrom","idSelDayFrom")) {
		return false;
	}
	
	//廃棄日の未来日チェック
	if (!cfValidateNotFutureDate_ById("idSelYearFrom","idSelMonthFrom","idSelDayFrom")) {
		return false;
	}
    //店舗空白チェック（店舗ログイン時以外）
	<%If apstrwkComType <> CON_TENPO Then %>
	    if (!cfValidateSelected_ById("idTenpoSelector","店舗","")){
	        return false;
	    }
	<%End If%>
    
	//部門チェック(部門がある場合は選択必須)
	if(($("#hidExistBumonFlg").val() == "True" || $("#hidTanaoroshiJisshiKbn").val() == <%=P_CON_TANAOROSHI_JISSHI_KBN_TENPO %>) && $("#idBumonSelector").children().length != 1) {
	    if(!cfValidateSelected_ById("idBumonSelector","部門")){
	        return false;
	    }
	}
	
    if ($("input[name=rdoHaiki]:checked").val() == "<%= P_CON_HAIKI_TAISHO_MENU %>"){
        //廃棄対象がﾒﾆｭｰの場合
	    //メニューコードチェック
	    switch($("input[name='rdoMenuCode']:checked").val() - 0) {
	    case <%=P_CON_MEISAI_MENU_VALUE%>:
	    case <%=P_CON_MEISAI_MENU_FRONTMATCH%>:
	    case <%=P_CON_MEISAI_MENU_FANGE%>:
		    <%'メニューコードFrom/To：不正文字チェック・大小チェック%>
		    cfValidateSQL_ById("txtMenuCode_From");
		    cfConvertToHankaku_ById("txtMenuCode_From");
		    if (!cfValidateHankakuLength_ById("txtMenuCode_From", 14)) {
			    return false;
		    }
		    if ($("input[name='rdoMenuCode']:checked").val() - 0 == <%=P_CON_MEISAI_MENU_FANGE%>) {
			    cfValidateSQL_ById("txtMenuCode_To");
			    cfConvertToHankaku_ById("txtMenuCode_To");
			    if (!cfValidateHankakuLength_ById("txtMenuCode_To", 14)) {
				    return false;
			    }
			    if ($("#txtMenuCode_From").val() != "" && $("#txtMenuCode_To").val() != "") {
				    if ($("#txtMenuCode_From").val() > $("#txtMenuCode_To").val()) {
					    alert("コードの範囲指定が誤っています");
					    $("#txtMenuCode_From").focus();
					    return false;
				    }
			    }
		    } else {
			    $("#txtMenuCode_To").val("");
		    }
		    break;
	    case <%=P_CON_MEISAI_MENU_VALUES%>:
		    <%'メニューコード：不正文字チェック・桁数チェック%>
		    cfValidateSQL_ById("txtMenuCode");
		    cfConvertToHankaku_ById("txtMenuCode");
		    var xMenuArray = $("#txtMenuCode").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		    for (var xIdx in xMenuArray) {
			    if (xMenuArray[xIdx] != "") {
				    $("#hidMenuCodeMulti").val(jQuery.trim(xMenuArray[xIdx]));
				    if (!cfValidateHankakuLength_ById("hidMenuCodeMulti", 14)) {
					    $("#txtMenuCode").focus();
					    return false;
				    }
			    } else {
				    xMenuArray.splice(xIdx, 1);
			    }
		    }
		    if (xMenuArray.length > <% = P_CON_MAX_JYOKEN_MULTI %>) {
			    alert("<% = P_CON_MAX_JYOKEN_MULTI %>件まで指定可能です");
			    $("#txtMenuCode").focus();
			    return false;
		    }
		    break;
	    }
    	
	    //メニュー名称不正文字削除
	    if (!cfValidateSQL_ById("txtMenuNm")) {
		    return false;
	    }
    	
	    //メニュー名称文字数チェック
	    if (!cfValidateZenkakuLength_ById("txtMenuNm", 50)) {
		    return false;
	    }
	}else{
        //廃棄対象が食材・半製品の場合
	    //食材コードチェック
	    switch($("input[name='rdoShokuzaiCode']:checked").val() - 0) {
	    case <%=P_CON_MEISAI_SYOKUZAI_VALUE%>:
	    case <%=P_CON_MEISAI_SYOKUZAI_FRONTMATCH%>:
	    case <%=P_CON_MEISAI_SYOKUZAI_FANGE%>:
		    <%'メニューコードFrom/To：不正文字チェック・大小チェック%>
		    cfValidateSQL_ById("txtSyokuzaiCode_From");
		    cfConvertToHankaku_ById("txtSyokuzaiCode_From");
		    if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_From", 14)) {
			    return false;
		    }
		    if ($("input[name='rdoShokuzaiCode']:checked").val() - 0 == <%=P_CON_MEISAI_SYOKUZAI_FANGE%>) {
			    cfValidateSQL_ById("txtSyokuzaiCode_To");
			    cfConvertToHankaku_ById("txtSyokuzaiCode_To");
			    if (!cfValidateHankakuLength_ById("txtSyokuzaiCode_To", 14)) {
				    return false;
			    }
			    if ($("#txtSyokuzaiCode_From").val() != "" && $("#txtSyokuzaiCode_To").val() != "") {
				    if ($("#txtSyokuzaiCode_From").val() > $("#txtSyokuzaiCode_To").val()) {
					    alert("コードの範囲指定が誤っています");
					    $("#txtSyokuzaiCode_From").focus();
					    return false;
				    }
			    }
		    } else {
			    $("#txtSyokuzaiCode_To").val("");
		    }
		    break;
	    case <%=P_CON_MEISAI_SYOKUZAI_VALUES%>:
		    <%'メニューコード：不正文字チェック・桁数チェック%>
		    cfValidateSQL_ById("txtSyokuzaiCode");
		    cfConvertToHankaku_ById("txtSyokuzaiCode");
		    var xShokuzaiArray = $("#txtSyokuzaiCode").val().replace(/\r\n/g, ",").replace(/\r/g, ",").replace(/\n/g, ",").split(",");
		    for (var xIdx in xShokuzaiArray) {
			    if (xShokuzaiArray[xIdx] != "") {
				    $("#hidSyokuzaiCodeMulti").val(jQuery.trim(xShokuzaiArray[xIdx]));
				    if (!cfValidateHankakuLength_ById("hidSyokuzaiCodeMulti", 13)) {
					    $("#txtSyokuzaiCode").focus();
					    return false;
				    }
			    } else {
				    xShokuzaiArray.splice(xIdx, 1);
			    }
		    }
		    if (xShokuzaiArray.length > <% = P_CON_MAX_JYOKEN_MULTI %>) {
			    alert("<% = P_CON_MAX_JYOKEN_MULTI %>件まで指定可能です");
			    $("#txtSyokuzaiCode").focus();
			    return false;
		    }
		    break;
	    }

	    //食材名称不正文字削除
	    if (!cfValidateSQL_ById("txtShokuzaiNm")) {
		    return false;
	    }
    	
	    //食材名称文字数チェック
	    if (!cfValidateZenkakuLength_ById("txtShokuzaiNm", 50)) {
		    return false;
	    }
    }
}

<%
'************************************************************************
'*	JS関数名    : asCheckRequired
'*	機能概要    : 廃棄理由の必須入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'************************************************************************
%>
function asCheckRequired(){
	
    var xWkArray    = new Array();
    var xRetFlg
    var xShosuKeta
    
    xRetFlg = true

    //廃棄理由選択時の廃棄数量未入力チェック
    $("#idDisplayMeisai select").each(function(){
        xWkArray = $(this).attr("id").split("_");

        if (!($(this).val() == 0)){
            //廃棄理由が選択されている
            if ($("#txtHaikiSuryo_" + xWkArray[1] + "_" + xWkArray[2]).val() == ""){
                //廃棄理由が初期値以外の場合のみ必須チェック
                if ($(this).val() != $("#hidHaikiRiyuInit").val()) {
                //廃棄数量が選択されていない場合は中断
                alert("廃棄数量を入力してください");
                $("#txtHaikiSuryo_" + xWkArray[1] + "_" + xWkArray[2]).focus();
                xRetFlg = false
                return false;
            }
        }
        }
	});

    if(xRetFlg == false){
        return false;
    }

    //廃棄数量入力時の廃棄理由未選択チェック
    $("#idDisplayMeisai input:text").each(function(){
        xWkArray = $(this).attr("id").split("_");

        if (!($(this).val() == 0 || $(this).val() == "")){
            //廃棄数量が入力されている
            if ($("#selHaikiRiyuCD_" + xWkArray[1] + "_" + xWkArray[2]).val() == 0){
                //廃棄理由が選択されていない場合は中断
                alert("廃棄理由を選択してください");
                $("#selHaikiRiyuCD_" + xWkArray[1] + "_" + xWkArray[2]).focus();

                xRetFlg = false
                return false;
            }
	        //マイナスチェック
        	if (!cfValidateMinus_ById($(this).attr("id"))) {
                xRetFlg = false
        		return false;
        	}
        	
            //カンマ除去（以下入力チェックのため　※引数がオブジェクト
    		if (cfChgStrToNum($(this).val().split(",").join("")) != null) {
                $(this).val($(this).val().split(",").join(""));
            }
            
            if($("#hidInputTani").val() == <%=P_CON_MEISAI_TANI_CHORI %>){
                xShosuKeta = <%= P_CON_MEISAI_TEXT_DEC_C %>
            }else{
                xShosuKeta = <%= P_CON_MEISAI_TEXT_DEC_T %>
            }
	        //整数桁指定,小数桁指定を含んだ数値チェック
        	if(!cfValidateIsNumeric2_ById($(this).attr("id"),<%= P_CON_MEISAI_TEXT_INT %>, xShosuKeta)){
        	    //カンマ編集
                if (!(isNaN($(this).val()))){
        	        $(this).val(cfChgNumToStr($(this).val()));
        	    }
        		$(this).focus();
                xRetFlg = false
        		return false;
        	}
    	    //カンマ除去
    	    $(this).val(cfChgNumToStr($(this).val()));
		    //計算結果の整数桁数チェック
		    
		    if ((""+Math.floor($("#idKingakulbl_" + xWkArray[1]).val())).length > <%= P_CON_KINGAKU_TEXT_INT %>) {
			    alert("金額が規定以上の数値となります");
			    $(this).focus();
                xRetFlg = false
			    return false;
		    }
		    //「E」存在チェック
            if ($("#idtxtErr_Warning_" + xWkArray[1] + "_" + xWkArray[2]).html() == "E"){
                //在庫計上不可
                alert("入力エラーを解消してください");
                $("#txtHaikiSuryo_" + xWkArray[1] + "_" + xWkArray[2]).focus();

                xRetFlg = false
                return false;
            }
        }
	});

    return xRetFlg;
}

<%
'************************************************************************
'*	JS関数名    : asChangerdoHaikiTargetMethod
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function asChangerdoHaikiTargetMethod(){
    if ($("input[name=rdoHaiki]:checked").val() == "<%= P_CON_HAIKI_TAISHO_MENU %>"){
		//廃棄メニュー検索を表示する
		asSetMenuDisplay(0);
	} else {
		//廃棄食材検索を表示する
		asSetMenuDisplay(1);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetMenuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function asSetMenuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divShokuzai').style.display = 'none';
		document.getElementById('divMenu').style.display = 'block';
	}else{
		document.getElementById('divShokuzai').style.display = 'block';
		document.getElementById('divMenu').style.display = 'none';
	}
}


<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (document.getElementById('divJyoken').style.display == 'none'){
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
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divJyoken').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divJyoken").toggle()
		document.getElementById('divJyoken').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}



<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : vSearchFlg : 検索ボタン押下時はtrue、画面遷移自動検索時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*			    : Rev 15.1.30 検索条件の追加(廃棄一覧からの遷移時) by 末永
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'************************************************************************
%>
function asMeisaiSearch(vSearchFlg) {
	// 変数セット
	//-- 廃棄日
	var xHaikiDate = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	//-- メニューコード
	var xMenuCd_From
	if($("input[name=rdoMenuCode]:checked").val() == <%= P_CON_MEISAI_MENU_VALUES %>){
		// 複数選択時
		xMenuCd_From = $("#txtMenuCode").val();
		xMenuCd_From = xMenuCd_From.replace(/\r\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\r/g, ",");
		xMenuCd_From = xMenuCd_From.replace(/\n/g, ",");
		xMenuCd_From = xMenuCd_From.replace(",,", ",");
		
	}else{
		// 複数選択以外
		xMenuCd_From = $("#txtMenuCode_From").val();
	}
	//-- 食材コード
	var xShokuzaiCd_From
	if($("input[name=rdoShokuzaiCode]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
		// 複数選択時
		xShokuzaiCd_From = $("#txtSyokuzaiCode").val();
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
		
	}else{
		// 複数選択以外
		xShokuzaiCd_From = $("#txtSyokuzaiCode_From").val();
	}
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow();


	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	if (vSearchFlg == true){
	    //検索ボタン押下時
        if ($("input[name=rdoHaiki]:checked").val() == "<%= P_CON_HAIKI_TAISHO_MENU %>"){
            //廃棄対象がメニュー
	        var xDataMap = {
    		      strLogName		        : $("#idLogName").val()
		        , hidKessanDay		        : $("#hidKessanDay").val()
		        , hidGatsudoFlg		        : $("#hidGatsudoFlg").val()
		        , strKitenDay		        : $("#idKitenDay").val()
		        , strHaikiDate              : xHaikiDate
		        , intHaikiTaisho            : $("input[name=rdoHaiki]:checked").val()
	            , intTenpo		            : $("#idTenpoSelector" ).val()
	            , intBumon		            : $("#idBumonSelector" ).val()
	            , strMenuGroup	            : $("#idMenuGroupSelector").val().join(",")
	            , strMenuBumon	            : $("#idMenuBumonSelector").val().join(",")
	            , strMenuBunrui1            : $("#idMenuBunrui1Selector").val().join(",")
	            , strMenuBunrui2            : $("#idMenuBunrui2Selector").val().join(",")
	            , strMenuCd_From            : xMenuCd_From
	            , strMenuCd_To              : $("#txtMenuCode_To").val()
	            , intMenuKbn                : $("input[name=rdoMenuCode]:checked").val()
		        , strMenuNm	                : afAjaxSearch_EscapeSJIS($("#txtMenuNm").val())
		        , intInputJisseki           : $("#idSelJissekiMenu" ).val()
		        , intProductionControlMenu  : $("input[name=rdoProductionControlMenu]:checked").val()
		        , intInput                  : $("input[name=rdoInputMenu]:checked").val()
		        , intKensu                  : $("#idSelMenuKensu" ).val()
        		, intOutputFlg  	        : '<%= P_CON_SHORI_MODE_MEISAI %>'
		        , strWorkDateTime           : '<%= apstrStartUpDateTime %>'
		        , lngDispPage			    : 1
		        , lngMeisaiDispCnt		    : $("#idSelMenuKensu" ).val()
		        , intMeisaiAllCnt	        : 0
		        , strShiborikomi            : ''
	        }
        }else{
            //廃棄対象が食材・半製品
	        var xDataMap = {
    		      strLogName		        : $("#idLogName").val()
		        , hidKessanDay		        : $("#hidKessanDay").val()
		        , hidGatsudoFlg		        : $("#hidGatsudoFlg").val()
		        , strKitenDay		        : $("#idKitenDay").val()
		        , strHaikiDate              : xHaikiDate
		        , intHaikiTaisho            : $("input[name=rdoHaiki]:checked").val()
	            , intTenpo		            : $("#idTenpoSelector" ).val()
	            , intBumon		            : $("#idBumonSelector" ).val()
	            , intDaiBunrui	            : $("#idDaiBunruiSelector").val()
	            , intChuBunrui	            : $("#idChuBunruiSelector").val()
	            , lngHacchuBunrui           : $("#idHacchuBunruiSelector").val()
	            , intTaishoShokuzai         : $("input[name=rdoShokuzai]:checked").val()
	            , strShokuzaiCd_From        : xShokuzaiCd_From
	            , strShokuzaiCd_To          : $("#txtSyokuzaiCode_To").val()
	            , intShokuzaiKbn            : $("input[name=rdoShokuzaiCode]:checked").val()
		        , strShokuzaiNm             : afAjaxSearch_EscapeSJIS($("#txtShokuzaiNm").val())
		        , intInputJisseki           : $("#idSelJissekiShokuzai" ).val()
        		, intProductionControlMenu  : '<%= P_CON_PRODUCTION_CONTROL_UNSPECIFIED %>'
		        , intInput                  : $("input[name=rdoInputShokuzai]:checked").val()
		        , intKensu                  : $("#idselShokuzaiKensu" ).val()
		        , intTani                   : $("input[name=rdoInputTani]:checked").val()
		        <%If apintZaikoKeijoKbn = P_CON_ZAIKOKEIJO_KBN_ON Then%>
		            , intKeihiKamoku        : $("input[name=rdoKeihiKamoku]:checked").val()
		        <%End If%>
        		, intOutputFlg  	        : '<%= P_CON_SHORI_MODE_MEISAI %>'
		        , strWorkDateTime           : '<%= apstrStartUpDateTime %>'
		        , lngDispPage			    : 1
		        , lngMeisaiDispCnt		    : $("#idselShokuzaiKensu" ).val()
		        , intMeisaiAllCnt	        : 0
		        , strShiborikomi            : ''
	        }
        }
    }else{
        //画面遷移自動検索時
        if ($("input[name=rdoHaiki]:checked").val() == "<%= P_CON_HAIKI_TAISHO_MENU %>"){
            //廃棄対象がメニュー
	        var xDataMap = {
    		      strLogName		        : $("#idLogName").val()
		        , hidKessanDay		        : $("#hidKessanDay").val()
		        , hidGatsudoFlg		        : $("#hidGatsudoFlg").val()
		        , strKitenDay		        : $("#idKitenDay").val()
		        , strHaikiDate              : xHaikiDate
		        , intHaikiTaisho            : $("input[name=rdoHaiki]:checked").val()
	            , intTenpo		            : $("#hidtempo").val()
	            , intBumon		            : $("#hidbumon").val()
	            , strMenuGroup	            : '0'
	            , strMenuBumon	            : '0'
	            , strMenuBunrui1            : '0'
	            , strMenuBunrui2            : '0'
	            , strMenuCd_From            : xMenuCd_From
	            , strMenuCd_To              : $("#txtMenuCode_To").val()
	            , intMenuKbn                : $("input[name=rdoMenuCode]:checked").val()
		        , strMenuNm	                : afAjaxSearch_EscapeSJIS($("#txtMenuNm").val())
		        , intInputJisseki           : $("#idSelJissekiMenu" ).val()
		        , intProductionControlMenu  : $("input[name=rdoProductionControlMenu]:checked").val()
		        , intInput                  : $("input[name=rdoInputMenu]:checked").val()
		        , intKensu                  : $("#idSelMenuKensu" ).val()
        		, intOutputFlg  	        : '<%= P_CON_SHORI_MODE_SEARCH %>'
		        , strWorkDateTime           : '<%= apstrStartUpDateTime %>'
		        , lngDispPage			    : 1
		        , lngMeisaiDispCnt		    : $("#idSelMenuKensu" ).val()
		        , intMeisaiAllCnt	        : 0
		        , strShiborikomi            : ''
	        }
        }else{
            //廃棄対象が食材・半製品
            var xTaishoVal
            if ($("#hidmenu").val() == 1){
	            <%'対象食材(全画面引継値)が半製品 %>
            	xTaishoVal = <%= P_CON_TAISHO_SHOKUZAI_HANSEIHIN %>
            }else{
	            <%'対象食材(全画面引継値)が食材 %>
	        	xTaishoVal = <%= P_CON_TAISHO_SHOKUZAI_SHOKUZAI %>
            }
	        var xDataMap = {
    		      strLogName		        : $("#idLogName").val()
		        , hidKessanDay		        : $("#hidKessanDay").val()
		        , hidGatsudoFlg		        : $("#hidGatsudoFlg").val()
		        , strKitenDay		        : $("#idKitenDay").val()
		        , strHaikiDate              : xHaikiDate
		        , intHaikiTaisho            : $("input[name=rdoHaiki]:checked").val()
	            , intTenpo		            : $("#hidtempo").val()
	            , intBumon		            : $("#hidbumon").val()
	            , intDaiBunrui	            : '0'
	            , intChuBunrui	            : '0'
	            , lngHacchuBunrui           : 0
                , intTaishoShokuzai         : xTaishoVal
	            , strShokuzaiCd_From        : xShokuzaiCd_From
	            , strShokuzaiCd_To          : $("#txtSyokuzaiCode_To").val()
	            , intShokuzaiKbn            : $("input[name=rdoShokuzaiCode]:checked").val()
		        , strShokuzaiNm             : afAjaxSearch_EscapeSJIS($("#txtShokuzaiNm").val())
		        , intInputJisseki           : $("#idSelJissekiShokuzai" ).val()
        		, intProductionControlMenu  : '<%= P_CON_PRODUCTION_CONTROL_UNSPECIFIED %>'
		        , intInput                  : $("input[name=rdoInputShokuzai]:checked").val()
		        , intKensu                  : $("#idselShokuzaiKensu" ).val()
		        , intTani                   : $("input[name=rdoInputTani]:checked").val()
		        <%If apintZaikoKeijoKbn = P_CON_ZAIKOKEIJO_KBN_ON Then%>
		            , intKeihiKamoku        : $("input[name=rdoKeihiKamoku]:checked").val()
		        <%End If%>
        		, intOutputFlg	            : '<%= P_CON_SHORI_MODE_SEARCH %>'
		        , strWorkDateTime           : '<%= apstrStartUpDateTime %>'
		        , lngDispPage			    : 1
		        , lngMeisaiDispCnt		    : $("#idselShokuzaiKensu" ).val()
		        , intMeisaiAllCnt	        : 0
		        , strShiborikomi            : ''
	        }
        }

    }
    // Ajax実行
	asDebugShowMap(xDataMap)
	csAspitLoad({
		selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf450/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,success    : function(text) { // 正常系処理
        	switch (text) {
        		case 'timeout':	// タイムアウト
        			afShowMessage("<%= MSG_ERR001%>");
        			break;
        		case 'err':	// エラー
        			afShowMessage("<%= MSG_ERR057%>");
        			break;
        		case 'err_food':	// 食材ループ中エラー
        			afShowMessage("<%= MSG_ERR057%>");
        			break;
        		case 'data_none':	// 検索データ無し
        			afShowMessage("<%= MSG_INF007%>");
        			break;
        		case 'haiki_target_err':	// メニュー廃棄対象外
        			afShowMessage("本部・配送部門でﾒﾆｭｰ廃棄は行えません");
        			break;
        		case 'shime_processing':	// 在庫締処理中
        			afShowMessage("在庫締処理中のため検索結果を表示できません。時間をおいて再度実行してください。");
        			break;
        		default:	// 正常終了
        			//再検索確認フラグOFF
        			$("#hidDispFlg").val(0);
        			//在庫締処理中
        			if (text.length == 7) {
        				afShowMessage(text.substring(0,4) + "年" + text.substring(5,7) + "月度の在庫締め処理中です。<br>時間をおいて再度実行してください。");
        				break;	
        			}
        			// 明細Divを表示化
        			$("#divMeisai").show();

        			if ($("#hidZaikoKanri").val() == <%= P_CON_ZAIKO_KANRI_IN %>) {
						$("img[name=imgUpdate]").css("display", "block");
        			//再検索確認フラグON
        			$("#hidDispFlg").val(1);
        			} else {
            			$("img[name=imgUpdate]").css("display", "none");
					}
			}
        }
        ,error      : function(text) { // 通信タイムアウト時処理
        	//再検索確認フラグOFF
        	$("#hidDispFlg").val(0);
        	// ajaxエラー
        	afShowMessage("<%= MSG_ERR057%>");
        	<%If apblnConst_DebugMode Then%>
        	// エラー内容をHTML表示
			$("#divMeisai").html(text);
        	$("#divMeisai").show();
        	<%End If%>
        }
        ,complete   : function(text) { // 共通後処理
        	// 検索条件入力部非表示化
        	asSetKensakuDisplay(0);
        	// ajaxWait画面非表示化
        	afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*  JS関数名    : afGetDispCnt
'*  機能概要    : フォーカス時に現在の表示件数を取得
'*  引数        : vVal : 表示件数
'*	備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function afGetDispCnt(vVal){
    if(apPreDispFlg == true) {
        apPreDispCnt = vVal;
        apPreDispFlg = false;
    }
}
<%
'************************************************************************
'*  JS関数名    : afPageMove
'*  機能概要    : 明細部のページ遷移、追加ボタン押下時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 処理ﾌﾗｸﾞ(2：更新処理)
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'*              : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
%>
function afPageMove(vObj) {

	if (asCheckRequired() == false) {
	    if ((vObj.id) == "selMeisaiDispCnt"){
	        //表示件数を変更前に戻す
	        $("#selMeisaiDispCnt").val(apPreDispCnt);
	        apPreDispFlg = true;
        }
	    return false;
	}
    apPreDispFlg = true;

	//-- 現在のページセット
	var xDispPage = $("#selPage").val();
	var xShiborikomi = $("#hidShiborikomi").val();

	switch (vObj.id) {
	case "imgPagePrev2":
		xDispPage = 1;						//-- 先頭ページ
		break;
	case "imgPagePrev":
		xDispPage = xDispPage - 1;			//-- 現在のページ - 1
		break;
	case "selPage":
//		xDispPage = vObj.value;				//-- 現在のページ
		break;
	case "imgPageNext":
		xDispPage = eval(xDispPage) + 1;	//-- 現在のページ + 1
		break;
	case "imgPageNext2":
		xDispPage = $("#hidPageMax").val();	//-- 最終ページ
		break;
	case "selMeisaiDispCnt":
		xDispPage = 1;						//-- 先頭ページ
		break;
	case "imgAll":
		xDispPage = 1;						//-- 先頭ページ
		xShiborikomi = '';
		break;
	case "imgWarning":
		xDispPage = 1;						//-- 先頭ページ
		xShiborikomi = 'W';
		break;
	
	}
	
	var xExeFlg
	switch (vObj.name) {
	case "imgSubAddtion":
	    xExeFlg = <%= P_CON_SHORI_MODE_ROWADD %>;
        break;
	case "imgWarning":
	    xExeFlg = <%= P_CON_SHORI_MODE_WARNING %>;
        break;
	default:
	    xExeFlg = <%= P_CON_SHORI_MODE_PAGEMOVE %>;
        break;
	}

	var xstrDataList_Select_Riyu	= new Array();  //廃棄理由
	var xstrDataList_Input_Suryo	= new Array();  //廃棄数量
	var xstrDataList_Disp_Num		= new Array();  //表示順(更新用)
	var xstrDataList_Row_Num		= new Array();  //行番号
    var xWkArray                    = new Array();
    var xstrDataList_Err_Warning    = new Array();  //エラー・警告判定
	var xstrDisp_Num    //表示順(挿入用)

    $("#idDisplayMeisai select").each(function(){
        xWkArray = $(this).attr("id").split("_");

		xstrDataList_Disp_Num.push(xWkArray[1]);        //IDから表示順を抽出し格納
		xstrDataList_Row_Num.push(xWkArray[2]);         //IDから行番号を抽出し格納
		xstrDataList_Select_Riyu.push($(this).val());
		if($("#hidInputTani").val() == <%=P_CON_MEISAI_TANI_CHORI %>){
		    xstrDataList_Input_Suryo.push(($("#idtxtTaniSuryo_" + xWkArray[1] + "_" + xWkArray[2]).html()).replace(/^\s+|\s+$/g, ""));
    	}else{
    		xstrDataList_Input_Suryo.push($("#txtHaikiSuryo_" + xWkArray[1] + "_" + xWkArray[2]).val());
    	}
    	xstrDataList_Err_Warning.push($("#idtxtErr_Warning_" + xWkArray[1] + "_" + xWkArray[2]).html());
	});

    xWkArray = (vObj.id).split("_");
	xstrDisp_Num = xWkArray[1];

	// ajaxWait画像を表示
	afAjaxWaitShow();


	// 引継ぎデータ作成
    if (xExeFlg == <%= P_CON_SHORI_MODE_PAGEMOVE %>){
        //ページ遷移
        var xDataMap = {
		      strLogName		: $("#idLogName").val()
	        , hidKessanDay		: $("#hidKessanDay").val()
	        , hidGatsudoFlg		: $("#hidGatsudoFlg").val()
	        , strKitenDay		: $("#idKitenDay").val()
    		, hidZaikoShimeYM	: $("#hidZaikoShimeYM").val()
	        , strHaikiDate      : $("#hidHaikiDate").val()
	        , intHaikiTaisho    : $("#hidHaikiTaisho").val()
	        , intHaikiTaisho    : $("#hidHaikiTaisho").val()
	        , intZaikoKanri     : $("#hidZaikoKanri").val()
	        , intTani           : $("#hidInputTani").val()
	        , lngHaikiWarningVal    : $("#hidHaikiWarningVal").val()

            , intTenpo		    : $("#hidTenpoCd" ).val()
            , strTenpoNm        : afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val())
            , intBumon	        : $("#hidBumonCd" ).val()
            , strBumonNm        : afAjaxSearch_EscapeSJIS($("#hidBumonNm").val())

    		, intOutputFlg  	: xExeFlg
	        , strWorkDateTime   : '<%= apstrStartUpDateTime %>'
	        , lngDispPage		: xDispPage
	        , lngMeisaiDispCnt	: $("#selMeisaiDispCnt").val()
	        , intMeisaiAllCnt   : $("#hidMeisaiAllCnt").val()
		    , strDataList_Disp_Num	    : xstrDataList_Disp_Num.join("\n")
		    , strDataList_Row_Num	    : xstrDataList_Row_Num.join("\n")
		    , strDataList_Select_Riyu	: xstrDataList_Select_Riyu.join("\n")
		    , strDataList_Input_Suryo	: xstrDataList_Input_Suryo.join("\n")
		    , strDataList_Err_Warning   : xstrDataList_Err_Warning.join("\n")
            , strShiborikomi            : xShiborikomi
            , lngHaikiRiyuInit          : $("#hidHaikiRiyuInit").val()
			, hidZaikoShimeJyokyoYM		: $("#hidZaikoShimeJyokyoYM").val()
			, hidZaikoShimeJyokyoStatus	: $("#hidZaikoShimeJyokyoStatus").val()
        }
    }else{
        //追加ボタン
        var xDataMap = {
		      strLogName		    : $("#idLogName").val()
	        , hidKessanDay		    : $("#hidKessanDay").val()
	        , hidGatsudoFlg		    : $("#hidGatsudoFlg").val()
	        , strKitenDay		    : $("#idKitenDay").val()
    		, hidZaikoShimeYM	    : $("#hidZaikoShimeYM").val()
	        , strHaikiDate          : $("#hidHaikiDate").val()
	        , intHaikiTaisho        : $("#hidHaikiTaisho").val()
	        , intZaikoKanri         : $("#hidZaikoKanri").val()
	        , intTani               : $("#hidInputTani").val()
	        , lngHaikiWarningVal    : $("#hidHaikiWarningVal").val()
	        
            , intTenpo		        : $("#hidTenpoCd" ).val()
            , strTenpoNm            : afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val())
            , intBumon		        : $("#hidBumonCd" ).val()
            , strBumonNm            : afAjaxSearch_EscapeSJIS($("#hidBumonNm").val())
            
    		, intOutputFlg  	    : xExeFlg
	        , strWorkDateTime       : '<%= apstrStartUpDateTime %>'
	        , lngDispPage			: xDispPage
	        , lngMeisaiDispCnt		: $("#selMeisaiDispCnt").val()
	        , intMeisaiAllCnt		: $("#hidMeisaiAllCnt").val()
		    , strDataList_Disp_Num	    : xstrDataList_Disp_Num.join("\n")
		    , strDataList_Row_Num	    : xstrDataList_Row_Num.join("\n")
		    , strDataList_Select_Riyu	: xstrDataList_Select_Riyu.join("\n")
		    , strDataList_Input_Suryo	: xstrDataList_Input_Suryo.join("\n")
		    , strDataList_Err_Warning   : xstrDataList_Err_Warning.join("\n")
		    , strDisp_Num	            : xstrDisp_Num
            , strShiborikomi            : xShiborikomi
            , lngHaikiRiyuInit          : $("#hidHaikiRiyuInit").val()
			, hidZaikoShimeJyokyoYM		: $("#hidZaikoShimeJyokyoYM").val()
			, hidZaikoShimeJyokyoStatus	: $("#hidZaikoShimeJyokyoStatus").val()
        }
	}

	asMeisaiDisplay(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	// Ajax実行
	
	asDebugShowMap(vDataMap);

	csAspitLoad({
		selector   : "#divMeisai"
		,name       : "asMeisaiDisplay"
        ,procid     : "<%=SESSION("PROCID")%>"
		,url        : "../tgf450/meisai_ajax_search.asp"
		,data       : vDataMap
		,success    : function(text) { // 正常系処理
			switch (text) {
				case 'timeout': //タイムアウト
					afShowMessage("<%= MSG_ERR001%>");
					$("img[name=imgUpdate]").css("display", "none");
					//再検索確認フラグOFF
					$("#hidDispFlg").val(0);
					break;
				case 'err':	// エラー
					afShowMessage("<%= MSG_ERR057%>");
					$("img[name=imgUpdate]").css("display", "none");
					//再検索確認フラグOFF
					$("#hidDispFlg").val(0);
					break;
				case 'data_none':	// 検索データ無し
					afShowMessage("<%= MSG_INF007%>");
					$("img[name=imgUpdate]").css("display", "none");
					//再検索確認フラグOFF
					$("#hidDispFlg").val(0);
					break;
				default:	// 正常終了
					//在庫締処理中
					if (text.length == 7) {
						afShowMessage(text.substring(0,4) + "年" + text.substring(5,7) + "月度の在庫締め処理中です。<br>時間をおいて再度実行してください。");
						break;	
					}				
					// 明細Divを表示化;
					$("#divMeisai").show();
					break;
			}
		}
		,error      : function(text) { // 通信タイムアウト時処理
			// ajaxエラー
			afShowMessage("<%= MSG_ERR057%>");
			<%If apblnConst_DebugMode Then%>
			// エラー内容をHTML表示
			$("#divMeisai").html(text);
			$("#divMeisai").show();
			<%End If%>
			//再検索確認フラグOFF
			$("#hidDispFlg").val(0);
		}
		,complete   : function(text) { // 共通後処理
			// 検索条件入力部非表示化
			asSetKensakuDisplay(0);
			// ajaxWait画面非表示化
			afAjaxWaitHide();
		}
	});
}


<%
'************************************************************************
'*	JS関数名    : asUpdate
'*	機能概要    : 更新(ajax)
'*	引数        : 
'*	備考        : 処理ﾌﾗｸﾞ(2：更新処理)
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.1.29 No.15_021 生産管理(ベーカリー店舗内向け)廃棄理由の初期値設定対応 by 佐藤
'*              : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'************************************************************************
%>
function asUpdate() {

	var xstrDataList_Select_Riyu	= new Array();  //廃棄理由
	var xstrDataList_Input_Suryo	= new Array();  //廃棄数量
	var xstrDataList_Disp_Num		= new Array();  //表示順(更新用)
	var xstrDataList_Row_Num		= new Array();  //行番号
	var xstrDisp_Num    //表示順(挿入用)

    $("#idDisplayMeisai select").each(function(){
        xWkArray = $(this).attr("id").split("_");

		xstrDataList_Disp_Num.push(xWkArray[1]);        //IDから表示順を抽出し格納
		xstrDataList_Row_Num.push(xWkArray[2]);         //IDから行番号を抽出し格納
		xstrDataList_Select_Riyu.push($(this).val());
		if($("#hidInputTani").val() == <%=P_CON_MEISAI_TANI_CHORI %>){
            xstrDataList_Input_Suryo.push(($("#idtxtTaniSuryo_" + xWkArray[1] + "_" + xWkArray[2]).html()).replace(/^\s+|\s+$/g, ""));
    	}else{
    		xstrDataList_Input_Suryo.push($("#txtHaikiSuryo_" + xWkArray[1] + "_" + xWkArray[2]).val());
    	}
	});

	// ajaxWait画像を表示
	afAjaxWaitShow();

    var xDataMap = {
	      strLogName		    : $("#idLogName").val()
        , hidKessanDay		    : $("#hidKessanDay").val()
        , hidGatsudoFlg		    : $("#hidGatsudoFlg").val()
        , strKitenDay		    : $("#idKitenDay").val()
		, hidZaikoShimeYM		: $("#hidZaikoShimeYM").val()
        , strHaikiDate          : $("#hidHaikiDate").val()
        , intHaikiTaisho        : $("#hidHaikiTaisho").val()
        
        , intTenpo		        : $("#hidTenpoCd" ).val()
        , strTenpoNm            : afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val())
        , intBumon		        : $("#hidBumonCd" ).val()
        , strBumonNm            : afAjaxSearch_EscapeSJIS($("#hidBumonNm").val())
        
		, intOutputFlg  	    : '<%= P_CON_SHORI_MODE_UPDATE %>'
        , strWorkDateTime       : '<%= apstrStartUpDateTime %>'
        , lngDispPage			: $("#selPage").val()
        , lngMeisaiDispCnt		: $("#selMeisaiDispCnt").val()
        , intMeisaiAllCnt		: $("#hidMeisaiAllCnt").val()
	    , strDataList_Disp_Num	    : xstrDataList_Disp_Num.join("\n")
	    , strDataList_Row_Num	    : xstrDataList_Row_Num.join("\n")
	    , strDataList_Select_Riyu	: xstrDataList_Select_Riyu.join("\n")
	    , strDataList_Input_Suryo	: xstrDataList_Input_Suryo.join("\n")
		, hidZaikoShimeJyokyoYM		: $("#hidZaikoShimeJyokyoYM").val()
		, hidZaikoShimeJyokyoStatus	: $("#hidZaikoShimeJyokyoStatus").val()
    }

	asMeisaiDisplay_Update(xDataMap);
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiDisplay_Update
'*	機能概要    : 更新(ajax)
'*	引数        : vDataMap	: キーと値の組み合わせデータ
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*				: Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiDisplay_Update(vDataMap) {

	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow();
	
	asDebugShowMap(vDataMap);
	csAspitLoad({
		selector   : "#divMeisai"
        ,name       : "asMeisaiDisplay_Update"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf450/meisai_ajax_search.asp"
        ,data       : vDataMap
        ,success    : function(text) { // 正常系処理
        	switch (text) {
        		case 'timeout': //タイムアウト
        			afShowMessage("<%= MSG_ERR001%>");
        			break;
        		case 'err':	// エラー
        			afShowMessage("<%= MSG_ERR057%>");
        			break;
        		case 'err_food':	// エラー
        			afShowMessage("処理が完了していない食材があります。再度検索を実行して確認をしてください。");
        			break;
        		case 'data_none':	// 検索データ無し
        			afShowMessage("更新対象が存在しませんでした。<br>（数量、廃棄理由に変更のないデータは更新対象外となります。）");
        			break;
        		default:	// 正常終了
        			//在庫締処理中
        			if (text.length == 7) {
        				afShowMessage(text.substring(0,4) + "年" + text.substring(5,7) + "月度の在庫締め処理中です。<br>時間をおいて再度実行してください。");
        				break;	
        			}
			
        			afShowMessage("<%= MSG_INF001%>");
        			break;
        	}			
        }
        ,error      : function(text) { // 通信タイムアウト時処理
        	// ajaxエラー
        	afShowMessage("<%= MSG_ERR057%>");
        	<%If apblnConst_DebugMode Then%>
        	// エラー内容をHTML表示
			$("#divMeisai").html(text);
        	$("#divMeisai").show();
        	<%End If%>
        }
        ,complete   : function(text) { // 共通後処理
        	// 更新ﾎﾞﾀﾝ非表示
        	$("img[name=imgUpdate]").css("display", "none");
        	// 検索条件入力部非表示化
        	asSetKensakuDisplay(0);
        	// ajaxWait画面非表示化
        	afAjaxWaitHide();
        	//再検索確認フラグOFF
        	$("#hidDispFlg").val(0);
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiFrom
'*	機能概要    : 生産日の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubiFrom() {
	<% csGetDayname "$('#idSelYearFrom')[0]", "$('#idSelMonthFrom')[0]", "$('#idSelDayFrom')[0]","idYoubiFrom" %>
}

<%
'************************************************************************
'*	JS関数名    : asChangeMenuCodeShiteiMethod
'*	機能概要    : メニューコード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function asChangeMenuCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoMenuCode]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_MEISAI_MENU_VALUE %>":
	case "<%= P_CON_MEISAI_MENU_FRONTMATCH %>":

		$("#txtMenuCode_To").attr("disabled", "disabled");
		$("#txtMenuCode_To").addClass("txtDisabled");
		$("#txtMenuCode_To").val('');

	
		$("#txtMenuCode_From").show();
		$("#txtMenuCode").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_MEISAI_MENU_FANGE %>": 

		$("#txtMenuCode_To").removeAttr("disabled");
		$("#txtMenuCode_To").removeClass("txtDisabled");


		$("#txtMenuCode_From").show();
		$("#txtMenuCode").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_MEISAI_MENU_VALUES %>": 

		$("#txtMenuCode_To").attr("disabled", "disabled");
		$("#txtMenuCode_To").addClass("txtDisabled");
		$("#txtMenuCode_To").val('');

		$("#txtMenuCode_From").hide();
		$("#txtMenuCode").show();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShokuzaiCode]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUE %>":
	case "<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>":

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

	
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_FANGE %>": 

		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");


		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUES %>": 

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").hide();
		$("#txtSyokuzaiCode").show();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : afHaikiSuryoChange
'*	機能概要    : 廃棄数量入力チェック処理
'*	引数        : vObj		: 廃棄数量入力オブジェクト
'*		        : vObj2		: 廃棄数量再計算オブジェクト
'*		        : vhidObj	: 廃棄数量入力値保持用hidden項目
'*		        : vRow		: 入力行
'*		        : vRowDisp	: 入力行内の起点行
'*	備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'************************************************************************
%>
function afHaikiSuryoChange(vObj, vObj2, vhidObj, vRow, vRowDisp) {

	var xTanka		= $("#hidInput_Tanka_" + vRow).val();
	var xObjVal		= $("#"+vObj).val();
	var xObjValSum	= 0;
	var xObj2Val	= "";
	var xhidObjVal	= $("#"+vhidObj).val();
	var xValue		= 0;
	var xValue2		= 0;
	var xCnt
    var xWk
    var xTaniSuryo
    var xChkSuryo

	xObjVal = xObjVal.replace(/\s/g,"");

//	if (xObjVal == "" && xhidObjVal == 0) {xhidObjVal = "";}

    //廃棄数量カンマ除去
	if (xObjVal != "") {
		<%' カンマ除去（以下入力チェックのため　※引数がオブジェクト） %>
		if (cfChgStrToNum(xObjVal.split(",").join("")) == null) {
		    //数値変換できない場合
			xObjVal = $("#"+vObj).val();
		}else{
		    //数値変換可能な場合
			xObjVal = xObjVal.split(",").join("");
			$("#"+vObj).val(xObjVal);
		}
	}
    //廃棄単価カンマ除去
	if (xTanka != "") {
		<%' カンマ除去（以下入力チェックのため　※引数がオブジェクト） %>
		if (cfChgStrToNum(xTanka.split(",").join("")) == null) {
		    //数値変換できない場合
			xTanka = $("#hidInput_Tanka_" + vRow).val();
		}else{
		    //数値変換可能な場合
			xTanka = cfChgStrToNum(xTanka.split(",").join(""));
			$("#hidInput_Tanka_" + vRow).val(xTanka);
		}
	}
	<%' 入力に変更がない場合は以降の処理を行わない %>
	if (xObjVal == xhidObjVal) {
		<%' カンマ編集で表示 %>
		//数値のみカンマ編集
        if (isNaN(xObjVal)){
    	    xValue = xObjVal;
	    }else{
    	    xValue = cfChgNumToStr(xObjVal);
	    }
    	//ALL0を0に編集
	    if(xValue * 1 == 0 && xValue != ""){
	        xValue = 0;
	    }
		$("#"+vObj).val(xValue);
		return;
	}
		
	xObjValSum = xObjVal;

	//同じ表示順の廃棄数量加算
	for(xCnt = 1; xCnt <= $("#hidMaxRowCnt_" + vRow).val(); xCnt++){
        //呼び元のオブジェクトは除く
	    if ($("#"+vObj).get(0) != $("#txtHaikiSuryo_" + vRow + "_" + xCnt).get(0)) {
		    xObjValSum = Number(xObjValSum) + Number($("#hidHaikiSuryo_" + vRow + "_" + xCnt).val());
	    }
	}

	<%' 入力値から対象項目の数量を計算しセット %>
	if (!(xObjValSum == 0)) {
		<%'	廃棄数量 × 単価
		  ' ※計算値は小数4位を四捨五入%>
		  
		if($("#hidHaikiTaisho").val() == <%=P_CON_HAIKI_TAISHO_MENU %>){
		    //メニューの場合
		    xObj2Val = xObjValSum * xTanka;

		    xObj2Val = xObj2Val * 1000;
		    xObj2Val = Math.round(xObj2Val)
    		
		    xValue2 = Math.round(xObj2Val / 1000);
		    xObj2Val = xObj2Val / 1000;
        }else{
	        //単価単位の場合
	        //金額 = 廃棄数量 × 単価
	        xObj2Val = xObjValSum * xTanka;

	        xObj2Val = xObj2Val * 1000;
	        xObj2Val = Math.round(xObj2Val)

	        xValue2 = Math.round(xObj2Val / 1000);
	        xObj2Val = xObj2Val / 1000;

            xTaniSuryo = xObjVal * $("#hidCyoriBairitu_" + vRow).val();
	        
	        //調理単位数量を四捨五入
	        xTaniSuryo = xTaniSuryo * 100;
	        xTaniSuryo = Math.round(xTaniSuryo);
	        xTaniSuryo = xTaniSuryo / 100;
	        
	        xTaniSuryo = cfChgNumToStr(xTaniSuryo)
	        //調理単位数量が0以上でない場合、空白とする
	        if(xTaniSuryo == "NaN" || xTaniSuryo == 0.00 || xObjVal == 0){
    		    $("#idtxtTaniSuryo_" + vRow + "_" + vRowDisp).html("");
    		}else{
    		    $("#idtxtTaniSuryo_" + vRow + "_" + vRowDisp).html(xTaniSuryo);
    		}

            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).removeClass();  //文字色を指定しているクラスを削除
	        if($("#hidHaikiWarningVal").val() != 9999999 && (xObjVal * xTanka > $("#hidHaikiWarningVal").val())){
	            //廃棄ﾜｰﾆﾝｸﾞ金額に設定あり(9999999以外)且つ、個別の金額が廃棄ﾜｰﾆﾝｸﾞ金額を超えている場合、廃棄数量横に"W"を表示
	            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).html("W");
                $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).addClass("ErrWarning_font_Blue");
	        }else{
	            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).html("");
	        }

        }
	}

	if (String(xObj2Val) == "") {
	    xObj2Val = 0;
	    $("[id^='idtxtTaniSuryo_" + vRow + "_']").html("");
	    $("[id^='idtxtErr_Warning_" + vRow + "_']").html("");
	}

	<%' 値保持のためhidden項目にセット %>
		xObj2Val = xObjValSum * xTanka;
		$("#idKingakulbl_" + vRow).val(xObj2Val);
		$("#"+vhidObj).val(xObjVal);	

	<%' 値セット（入力項目、計算項目　※カンマ編集） %>
    //廃棄数量
    //数値のみカンマ編集を行う
	xValue = xObjVal;
    if (!(isNaN(xValue))){
	    if(xValue * 1 == 0 && xValue != ""){
	        //ALL0の時は0とする
	        xValue = 0;
	    }
    	xValue = cfChgNumToStr(xValue);
	}

	$("#"+vObj).val(xValue);
    
    //金額
	xValue = cfChgNumToStr(xValue2);
	if (xObjValSum == 0 || xValue == "NaN") {
	    $("."+vObj2).html("");
	}else{
	    $("."+vObj2).html(xValue);
	}
}



<%
'************************************************************************
'*	JS関数名    : afChgTab
'*	機能概要    : Enterキーによるフォーカス移動
'*	引数        : vRow		：対象行
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function afChgTab2(vRow)
{
	var xCount		= $("#hidTotalTextCnt").val();
	var xNextFocus  = vRow + 1;

	if($("input[name=hid_" + vRow + "]").val() == xCount){
	    //最下行なら先頭行へ
		$("input[name=1]").focus();
	}else{
		$("input[name=" + xNextFocus + "]").focus();
	}

}

<%
'************************************************************************
'*	JS関数名    : afHaikiSuryoChangeCyori
'*	機能概要    : 廃棄数量入力チェック処理
'*	引数        : vObj		: 廃棄数量入力オブジェクト
'*		        : vObj2		: 廃棄数量再計算オブジェクト
'*		        : vhidObj	: 廃棄数量入力値保持用hidden項目
'*		        : vRow		: 入力行
'*		        : vRowDisp	: 入力行内の起点行
'*	備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 14.3.18 新規作成 by 内田
'************************************************************************
%>
function afHaikiSuryoChangeCyori(vObj, vObj2, vhidObj, vRow, vRowDisp) {

	var xTanka		= $("#hidInput_Tanka_" + vRow).val();
	var xObjVal		= $("#"+vObj).val();
	var xObjValSum	= 0;
	var xObj2Val	= "";
	var xhidObjVal	= $("#"+vhidObj).val();
	var xValue		= 0;
	var xValue2		= 0;
	var xCnt
    var xWk
    var xTaniSuryo
    var xChkSuryo

	xObjVal = xObjVal.replace(/\s/g,"");

//	if (xObjVal == "" && xhidObjVal == 0) {xhidObjVal = "";}

    //廃棄数量カンマ除去
	if (xObjVal != "") {
		<%' カンマ除去（以下入力チェックのため　※引数がオブジェクト） %>
		if (cfChgStrToNum(xObjVal.split(",").join("")) == null) {
		    //数値変換できない場合
			xObjVal = $("#"+vObj).val();
		}else{
		    //数値変換可能な場合
			xObjVal = xObjVal.split(",").join("");
			$("#"+vObj).val(xObjVal);
		}
	}
    //廃棄単価カンマ除去
	if (xTanka != "") {
		<%' カンマ除去（以下入力チェックのため　※引数がオブジェクト） %>
		if (cfChgStrToNum(xTanka.split(",").join("")) == null) {
		    //数値変換できない場合
			xTanka = $("#hidInput_Tanka_" + vRow).val();
		}else{
		    //数値変換可能な場合
			xTanka = cfChgStrToNum(xTanka.split(",").join(""));
			$("#hidInput_Tanka_" + vRow).val(xTanka);
		}
	}
	<%' 入力に変更がない場合は以降の処理を行わない %>
	if (xObjVal == xhidObjVal) {
		<%' カンマ編集で表示 %>
		//数値のみカンマ編集
        if (isNaN(xObjVal)){
    	    xValue = xObjVal;
	    }else{
    	    xValue = cfChgNumToStr(xObjVal);
	    }
    	//ALL0を0に編集
	    if(xValue * 1 == 0 && xValue != ""){
	        xValue = 0;
	    }
		$("#"+vObj).val(xValue);
		return;
	}
		
	<%' 入力値から対象項目の数量を計算しセット %>
	<%'	廃棄数量 × 単価
	  ' ※計算値は小数4位を四捨五入%>
	  
    //食材・半製品の場合(単位数量を加味して金額算出)
    if($("#hidInputTani").val() == <%=P_CON_MEISAI_TANI_CHORI %>){
        //調理単位の場合
        xTaniSuryo = xObjVal / $("#hidCyoriBairitu_" + vRow).val();
        
        //単価単位数量を四捨五入
        xTaniSuryo = xTaniSuryo * 1000;
        xTaniSuryo = Math.round(xTaniSuryo);
        xTaniSuryo = xTaniSuryo / 1000;
        
        xTaniSuryo = cfChgNumToStr(xTaniSuryo)
        if(xTaniSuryo == "NaN" || xTaniSuryo == 0){
		    $("#idtxtTaniSuryo_" + vRow + "_" + vRowDisp).html("");
		}else{
		    $("#idtxtTaniSuryo_" + vRow + "_" + vRowDisp).html(xTaniSuryo);
		}
	    //エラーチェック用変数算出
	    xChkSuryo = (xTaniSuryo.split(",").join("")) * $("#hidCyoriBairitu_" + vRow).val();
	    xChkSuryo = xChkSuryo * 100;
	    xChkSuryo = Math.round(xChkSuryo);
	 	xChkSuryo = xChkSuryo / 100;
	 	$("#hidCheckSuryo_" + vRow + "_" + vRowDisp).val(xChkSuryo);
   
        xObj2Val = xTaniSuryo * xTanka;
    }
    
     $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).removeClass(); //文字色を指定しているクラスを削除
    if(xChkSuryo != xObjVal.split(",").join("")){
        if (!(isNaN(xObjVal))){
            //算出した単位数量×調理倍率が廃棄数量と異なる場合、廃棄数量横に"E"を表示
            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).html("E");
            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).addClass("forLinkText");
        }
    }else{
        if($("#hidHaikiWarningVal").val() != 9999999 && ($("#idtxtTaniSuryo_" + vRow + "_" + vRowDisp).html().split(",").join("") * xTanka > $("#hidHaikiWarningVal").val())){
            //廃棄ﾜｰﾆﾝｸﾞ金額に設定あり(9999999以外)且つ、個別の金額が廃棄ﾜｰﾆﾝｸﾞ金額を超えている場合、廃棄数量横に"W"を表示
            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).html("W");
            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).addClass("ErrWarning_font_Blue");
        }else{
            $("#idtxtErr_Warning_" + vRow + "_" + vRowDisp).html("");
        }
    }

    xObjValSum = 0;

    //同じ表示順の廃棄数量加算
    for(xCnt = 1; xCnt <= $("#hidMaxRowCnt_" + vRow).val(); xCnt++){
        xObjValSum = Number(xObjValSum) + Number($("#idtxtTaniSuryo_" + vRow + "_" + xCnt).html().split(",").join(""));
    }

	if (xObjValSum == 0) {
	    xObj2Val = 0;
    }else{
        xObj2Val = xObjValSum * xTanka;

	    xObj2Val = xObj2Val * 1000;
	    xObj2Val = Math.round(xObj2Val)
    	
	    xValue2 = Math.round(xObj2Val / 1000);
	    xObj2Val = xObj2Val / 1000;
	}

	<%' 値保持のためhidden項目にセット %>
		xObj2Val = xObjValSum * xTanka;
		$("#idKingakulbl_" + vRow).val(xObj2Val);
		$("#"+vhidObj).val(xObjVal);	

	<%' 値セット（入力項目、計算項目　※カンマ編集） %>
    //廃棄数量
    //数値のみカンマ編集を行う
	xValue = xObjVal;
    if (!(isNaN(xValue))){
	    if(xValue * 1 == 0 && xValue != ""){
	        //ALL0の時は0とする
	        xValue = 0;
	    }
    	xValue = cfChgNumToStr(xValue);
	}

	$("#"+vObj).val(xValue);
    
    //金額
	xValue = cfChgNumToStr(xValue2);
	if (xObjValSum == 0 || xValue == "NaN") {
	    $("."+vObj2).html("");
	}else{
	    $("."+vObj2).html(xValue);
	}
}

<%
'************************************************************************
'*	JS関数名    : asCheckErrorSuryo_Button
'*	機能概要    : 廃棄数量の"E"チェック
'*	引数        : vObj:イベント起点オブジェクト
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'************************************************************************
%>
function asCheckErrorSuryo_Button(){
	
    var xWkArray    = new Array();
    var xRetFlg     = true;
    var xWkVal;
    
    //廃棄数量入力時の廃棄理由未選択チェック
    $("#idDisplayMeisai input:text").each(function(){
        xWkArray = $(this).attr("id").split("_");

	    //「E」が存在する
        if ($("#idtxtErr_Warning_" + xWkArray[1] + "_" + xWkArray[2]).html() == "E"){
            $("#txtHaikiSuryo_" + xWkArray[1] + "_" + xWkArray[2]).focus();
            alert("入力エラーを解消してください");
            xRetFlg = false;
		    return false;
        }
	});

    if(xRetFlg == true){
        alert("エラーデータはありません！");
    }

    return;
}


<%
'************************************************************************
'*	JS関数名    : asCheckErrorSuryo_Link
'*	機能概要    : 廃棄数量の"E"チェック
'*	引数        : vObj:イベント起点オブジェクト
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'************************************************************************
%>
function asCheckErrorSuryo_Link(vObj){
	
    var xWkArray    = new Array();
    var xRetFlg     = true;
    var xWkVal;
    var xObjSuryo;
    
    xWkArray = vObj.id.split("_");
    //エラーではない場合は処理終了
    if($("#idtxtErr_Warning_" + xWkArray[2] + "_" + xWkArray[3]).html() != "E"){
        return;
    }

    //廃棄数量のID設定
    xObjSuryo = $("#txtHaikiSuryo_" + xWkArray[2] + "_" + xWkArray[3]).attr("id");

    //マイナスチェック
    if (!cfValidateMinus_ById(xObjSuryo)) {
        xRetFlg = false;
	    return false;
    }
	
    //カンマ除去（以下入力チェックのため　※引数がオブジェクト
    if (cfChgStrToNum($("#" + xObjSuryo).val().split(",").join("")) != null) {
        $("#" + xObjSuryo).val($("#" + xObjSuryo).val().split(",").join(""));
    }
    
    //整数桁指定,小数桁指定を含んだ数値チェック
    if(!cfValidateIsNumeric2_ById(xObjSuryo,<%= P_CON_MEISAI_TEXT_INT %>, <%= P_CON_MEISAI_TEXT_DEC_C %>)){
        //カンマ編集
        if (!(isNaN($("#" + xObjSuryo).val()))){
            $("#" + xObjSuryo).val(cfChgNumToStr($("#" + xObjSuryo).val()));
        }
	    $("#" + xObjSuryo).focus();
        xRetFlg = false;
	    return false;
    }
    //カンマ付加
    $("#" + xObjSuryo).val(cfChgNumToStr($("#" + xObjSuryo).val()));

    xWkVal = $("#hidCheckSuryo_" + xWkArray[2] + "_" + xWkArray[3]).val();
    xWkVal = cfChgNumToStr(xWkVal);
    //在庫計上不可
    if (!confirm(xWkVal + " に置換します。よろしいですか？")){
        //キャンセル時はフォーカス移動のみ
        $("#" + xObjSuryo).focus();
        xRetFlg = false;
        return false;
    }else{
        //OK時は値を置換し、"E"を消去
        $("#" + xObjSuryo).val(xWkVal);
        $("#" + xObjSuryo).focus();
        $("#idtxtErr_Warning_" + xWkArray[2] + "_" + xWkArray[3]).html("");
        xRetFlg = false;
        return false;
    }
    
    return;
}

// -->
</script>
<%
End Sub
%>
