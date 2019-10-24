<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.12.3  発注区分対象追加対応 by 藤本
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
    '企業セレクトを使用
    Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
    '店舗セレクトを使用
    Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)
    '科目セレクトを使用
    Call csIncludeKamokuSelectHeader_Shiiresaki("idKamokuSelector", apblnConst_DebugMode)
    '配送パターンセレクトボックスを利用
    Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idHaisoPatternSelector", apblnConst_DebugMode)

    '企業検索レイヤーを利用
    Call csIncludeKigyoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
    '店舗検索レイヤーを利用
    Call csIncludeTenpoSearchHeader_Shiiresaki(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

var winShukkaKakutei;

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){


    //ﾒﾆｭｰに戻るボタン押下
    $("#imgBackToMenu").removeAttr("onclick");  //共通関数でセットされるonclickを削除
	$("#imgBackToMenu").click(function () {
        if(confirm('<%= Replace(MSG_COMF001, "{0}", P_CON_TITLE_BROWSER) %>')==false) {
		    return;
        }
	    //マスタ単価反映チェック済み明細チェック
        if(afCheckMstTankaHanei() == false){
            return;
        }
        frmMenu.submit();
	});

    //閉じるボタン押下
    $("#imgClose").removeAttr("onclick");  //共通関数でセットされるonclickを削除
	$("#imgClose").click(function () {
        if(confirm('<%= Replace(MSG_COMF001, "{0}", P_CON_TITLE_BROWSER) %>')==false) {
		    return;
        }
	    //マスタ単価反映チェック済み明細チェック
        if(afCheckMstTankaHanei() == false){
            return;
        }
        window.close();
	});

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
				
			    // 入力検索条件をチェック
			    if (asCheckInput(0) == false) {break;};

				// クッキー値保存
				csSetCookie("selKensu", $("#idSelKensu").val());

				// 検索実行
				asMeisaiSearch();
				break;

			case "imgUriage_Ins":	// 『売上伝票登録』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

                //マスタ単価反映チェック済み明細チェック
                if(afCheckMstTankaHanei() == false){
                    break;
                }
				
				if(asHikitugiDataSet(3) == false) {break;};
				frmShukkaKakutei.submit();
				break;

			case "imgHenpin_Ins":	// 『返品伝票登録』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
                //マスタ単価反映チェック済み明細チェック
                if(afCheckMstTankaHanei() == false){
                    break;
                }
				
				if(asHikitugiDataSet(4) == false) {break;};
				frmShukkaKakutei.submit();
				break;

			case "imgNohinMeisai":	// 『納品明細書』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

                //マスタ単価反映チェック済み明細チェック
                if(afCheckMstTankaHanei() == false){
                    break;
                }
				
				frmNohinMeisai.submit();
				break;

			case "imgMst_Tanka":	// 『マスタ単価反映』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 出荷確定件数が０件の場合、処理終了
	            if(afCountCheckBox() == 0 && $("#hidTankaHaneiCnt").val() == 0){
		            alert("1件以上ﾏｽﾀ単価反映をチェックしてください");
		            break;
                }
                
                //マスタ単価反映処理
                afPageMove(this);

				break;

			case "imgCmdDenpyo":	// 『伝票表示』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);

				// 入力検索条件をチェック
				if (asCheckInput(2) == false) {break;};

            	//Close処理
            	asCloseDenpyou();

                <%If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>
                    //Androidスマホのみ伝票検索後ではwindow.openが動作しないのでこの段階でopenする
        	        winShukkaKakutei = window.open('','winShukkaKakutei','Width=1200,Height=800,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes');
				<%End If %>
				
				// 伝票検索実行
				asDenpyoSearch();
				break;

		    case "imgReset":	// 『入力リセット』
		        //セレクトボックス未生成の状態では入力リセットボタン押下を不可とする
		        if (!$("#idKigyoSelector").val() || !$("#idTenpoSelector").val() || !$("#idKamokuSelector").val() || !$("#idHaisoPatternSelector").val()) {
		            break;
		        }
                if (confirm(MSG_COMF016)) {
                    //リセット処理
                    asReset(true);
                }
                break;
				
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

	//仕入日のラジオボタン変更時処理
	$("input[name=rdoKikan]").click(asChangeShiteibiMethod);
	//伝票番号のラジオボタン変更時処理
	$("input[name=rdoDenpyoNum]").click(asChangeDenpyoNumMethod);

    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
        //PC端末
        //発注書兼納品書No.のラジオボタン変更時処理
	    $("input[name=rdoHacchushoKenNohinshoNo]").click(asChangeHacchushoKenNohinshoNoMethod);
        //備考のラジオボタン変更時処理
        $("input[name=rdoBiko]").click(asChangeBikoKubun);
        // コマンドボタンの表示制御
	    $("img[name=imgCmdSearch]").css("display", "block");
	    $("img[name=imgNohinMeisai]").css("display", "block");
	    $("img[name=imgUriage_Ins]").css("display", "block");
	    $("img[name=imgHenpin_Ins]").css("display", "block");
    	
	    // コマンド部の横幅調整
	    csSetCommandWidth();

        //検索条件入力部表示化
	    asSetKensakuDisplay(1);
    <%Else %>
    //PC以外端末
        //クリアボタン押下
        $(".tblResetBtn").click(function() {
            //セレクトボックス未生成の状態ではクリアボタン押下を不可とする
            if (!$("#idKigyoSelector").val() || !$("#idTenpoSelector").val() || !$("#idKamokuSelector").val() || !$("#idHaisoPatternSelector").val()) {
                return false;
            }
            if (confirm(MSG_COMF016)) {
                //リセット処理
                asReset(true);
            }
        });

        //検索ボタン押下
        $(".tblSearchBtn").click(function() {
		    // 入力検索条件をチェック
		    if (asCheckInput(0) == false) {return;};

		    // クッキー値保存
		    csSetCookie("selKensu", $("#idSelKensu").val());
    		
		    // 検索実行
		    asMeisaiSearch();
        });

    <%End If %>
	
	// divJyoken内要素の表示制御
	asReset(false);
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function asReset(vResetFlg) {
    if (vResetFlg) {
        //入力リセット押下時
        frmKensaku.reset();
	    <%' 企業セレクト連動 %>
        $("#idKigyoSelector").change();
	}

	<%' Cookie値で初期化 %>
	var xValue;
	
	<%' 表示件数 %>
	xValue = asGetCookieWithDefault("selKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	$("#idSelKensu").val(xValue);

	$("input[name=rdoHiduke]").val([<%=P_CON_HIDUKE_NOHINBI%>]);
	//日付指定クリック処理
	afOnClickRdoHiduke(<%=P_CON_HIDUKE_NOHINBI%>);

	//指定日日のラジオボタン変更時処理
	asChangeShiteibiMethod();
	//伝票番号のラジオボタン変更時処理
	asChangeDenpyoNumMethod();
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        //発注書兼納品書No.のラジオボタン変更時処理
	    asChangeHacchushoKenNohinshoNoMethod();
    <% End If %>
    //備考のラジオボタン変更時処理
	asChangeBikoKubun();

	afGetYoubiFrom();
	afGetYoubiTo();
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiFrom
'*	機能概要    : 指定日(開始)の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubiFrom() {
    cfSetWeekdayName_ById("idSelYearFrom", "idSelMonthFrom", "idSelDayFrom","idYoubiFrom")
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiTo
'*	機能概要    :  指定日(終了)の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
// 終了日の曜日取得
function afGetYoubiTo() {
    cfSetWeekdayName_ById("idSelYearTo", "idSelMonthTo", "idSelDayTo","idYoubiTo")
}

<%
'************************************************************************
'*	JS関数名    : asChangeShiteibiMethod
'*	機能概要    : 指定日のラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function asChangeShiteibiMethod() {
	var xShiteibiMethod = $("input[name=rdoKikan]:checked").val();
	
	switch (xShiteibiMethod) {
	
	//【単日指定】
	case "<%= P_CON_KIKAN_SINGLE %>":

		$("#idKikanArea_T select, #idKikanArea_T input").attr("disabled", true);
        $("#imgCalendarOn").hide();
        $("#imgCalendarOff").show();
		break;
		
	//【範囲指定】
	case "<%= P_CON_KIKAN_RANGE %>": 

		$("#idKikanArea_T select, #idKikanArea_T input").removeAttr("disabled");
        $("#imgCalendarOn").show();
        $("#imgCalendarOff").hide();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : vFlg 0:検索実行 2:伝票表示
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
%>
function asCheckInput(vFlg){

    //セレクトボックス未生成の状態では検索ボタン押下を不可とする
    if (!$("#idKigyoSelector").val() || !$("#idTenpoSelector").val() || !$("#idKamokuSelector").val() || !$("#idHaisoPatternSelector").val()) {
        return false;
    }

    //---------------------------------------------------
    //企業名必須チェック(伝票表示の場合のみ)
    //---------------------------------------------------
    if (vFlg == 2){
		if ($("#idKigyoSelector").val()=="0"){
		    alert('伝票表示時は企業名を選択してください。');
			$("#idKigyoSelector").focus();
			return false;
		}
    }

    //---------------------------------------------------
    //指定開始日(検索実行の場合のみ)
    //---------------------------------------------------
    if (vFlg == 0){
	    //全角文字から半角文字へ変換
	    cfConvertToHankaku_ById("idSelYearFrom");
    	
	    //数値チェック
	    if (!cfValidateIsNumeric_ById("idSelYearFrom")){ return false; }
    	
	    //最小年・最大年のチェック
	    if (!cfValidateYearRange_ById("idSelYearFrom")){ return false; }
    	
	    //日付の妥当性チェック
	    if (!cfValidateIsDate_ById("idSelYearFrom","idSelMonthFrom","idSelDayFrom")) {return false;}

	    //範囲指定の場合
	    if ($("input[name=rdoKikan]:checked").val() == <%=P_CON_KIKAN_RANGE %>){
	        //全角文字から半角文字へ変換
	        cfConvertToHankaku_ById("idSelYearTo");
        	
	        //数値チェック
	        if (!cfValidateIsNumeric_ById("idSelYearTo")){ return false; }
        	
	        //最小年・最大年のチェック
	        if (!cfValidateYearRange_ById("idSelYearTo")){ return false; }
        	
	        //日付の妥当性チェック
	        if (!cfValidateIsDate_ById("idSelYearTo","idSelMonthTo","idSelDayTo")) {return false;}
	        
	        //日付の大小チェック
	        if (!cfValidateDateCompare_ById("idSelYearFrom","idSelMonthFrom","idSelDayFrom","idSelYearTo","idSelMonthTo","idSelDayTo")) {return false;}
	    }
	}

    //---------------------------------------------------
    //伝票番号(検索実行・伝票表示の場合のみ)
    //---------------------------------------------------
    if (vFlg == 0 || vFlg == 2){
        //必須チェック(伝票表示の場合のみ)
        if (vFlg == 2){
            if ($("#idDenpyoNo_From").val() == ""){
                alert("伝票番号を入力してください。");
                $("#idDenpyoNo_From").focus();
                return false;
            }
            //全角文字から半角文字へ変換
            cfConvertToHankaku_ById("idDenpyoNo_From");

            //数値チェック
            if (cfValidateIsCode_ById("idDenpyoNo_From", 1)==false){return false;}
        }else{
            //検索実行
            if ($("input[name=rdoDenpyoNum]:checked").val() == <%=P_CON_DENPYO_VALUES %>){
                //複数指定
                //全角文字から半角文字へ変換
                cfConvertToHankaku_ById("idDenpyoNo");

        		// 改行ごとに配列化して各要素に対してチェックを行う
                xDenpyoNo = $("#idDenpyoNo").val();
	            xDenpyoNo = xDenpyoNo.replace(/\r\n/g, ",");
	            xDenpyoNo = xDenpyoNo.replace(/\r/g, ",");
	            xDenpyoNo = xDenpyoNo.replace(/\n/g, ",");
	            xDenpyoNo = xDenpyoNo.replace(",,", ",");	
                
                xTempArray = xDenpyoNo.split(",");
                
                for(var i in xTempArray) {
    			    if (xTempArray[i] != "") {
                        $("#hidMenuCodeMulti").val($.trim(xTempArray[i]));
                        
	                    //数値チェック(先に食材CDチェックで空白などをNGとする)
	                    if (!cfValidateIsSyokuzaiCd_ById('hidMenuCodeMulti', '伝票番号', 'ture')){
	                        $("#idDenpyoNo").focus();
	                        return false; 
	                    }
	                    if (!cfValidateIsCode_ById("hidMenuCodeMulti", 1)){
	                        $("#idDenpyoNo").focus();
	                        return false; 
	                    }
                    
				        //桁数チェック
				        if (!cfValidateHankakuLength_ById("hidMenuCodeMulti",8)) {
					        $("#idDenpyoNo").focus();
					        return false;
				        }
                    }else{
                        //空白行は考慮しない
        				xTempArray.splice(i, 1);
                    }
		            if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			            alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			            return false;
		            }		
                }
            }else{
                //値指定、範囲指定
                //全角文字から半角文字へ変換
                cfConvertToHankaku_ById("idDenpyoNo_From");

                //数値チェック
                if (!cfValidateIsCode_ById("idDenpyoNo_From", 1)){
                    return false; 
                }
                
                if ($("input[name=rdoDenpyoNum]:checked").val() == <%=P_CON_DENPYO_RANGE %>){
                    //範囲指定の場合
                    //全角文字から半角文字へ変換
                    cfConvertToHankaku_ById("idDenpyoNo_To");

                    //数値チェック
                    if (!cfValidateIsCode_ById("idDenpyoNo_To", 1)){
                        return false; 
                    }
                
			        // 大小比較チェック
			        if (!cfValidateNumCompare_ById('idDenpyoNo_From', 'idDenpyoNo_To')) {
			            return false;
			        }
                }
            }
        }
    }
    
    <% If cfEqDeviceType(G_CON_DEVICE_PC) And apintSoftoMerit_UseFlg = 1 Then %>
    //---------------------------------------------------
    //発注書兼納品書No.(検索実行の場合のみ)(PCのみ)
    //---------------------------------------------------
    if (vFlg == 0){
        if ($("input[name=rdoHacchushoKenNohinshoNo]:checked").val() == <%=P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES %>){
            //複数指定
            //全角文字から半角文字へ変換
            cfConvertToHankaku_ById("idHacchushoKenNohinshoNo");

            // 改行ごとに配列化して各要素に対してチェックを行う
            xHacchushoKenNohinshoNo = $("#idHacchushoKenNohinshoNo").val();
            xHacchushoKenNohinshoNo = xHacchushoKenNohinshoNo.replace(/\r\n/g, ",");
            xHacchushoKenNohinshoNo = xHacchushoKenNohinshoNo.replace(/\r/g, ",");
            xHacchushoKenNohinshoNo = xHacchushoKenNohinshoNo.replace(/\n/g, ",");
            xHacchushoKenNohinshoNo = xHacchushoKenNohinshoNo.replace(",,", ",");	
                
            xTempArray = xHacchushoKenNohinshoNo.split(",");
                
            for(var i in xTempArray) {
                if (xTempArray[i] != "") {
                    $("#hidMenuCodeMulti").val($.trim(xTempArray[i]));
                        
                    //数値チェック(先に食材CDチェック関数を使い、空白などをNGとする)
                    if (!cfValidateIsSyokuzaiCd_ById('hidMenuCodeMulti', '発注書兼納品書No.', 'true')){
                        $("#idHacchushoKenNohinshoNo").focus();
                        return false; 
                    }
                    if (!cfValidateIsCode_ById("hidMenuCodeMulti", 1)){
                        $("#idHacchushoKenNohinshoNo").focus();
                        return false; 
                    }
                    
                    //桁数チェック
                    if (!cfValidateHankakuLength_ById("hidMenuCodeMulti",12)) {
                        $("#idHacchushoKenNohinshoNo").focus();
                        return false;
                    }
                }else{
                    //空白行は考慮しない
                    xTempArray.splice(i, 1);
                }
                if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
                    alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
                    return false;
                }		
            }
        }else{
            //値指定
            //全角文字から半角文字へ変換
            cfConvertToHankaku_ById("idHacchushoKenNohinshoNo_From");

            //数値チェック
            if (!cfValidateIsCode_ById("idHacchushoKenNohinshoNo_From", 1)){
                return false; 
            }

            //桁数チェック
            if (!cfValidateHankakuLength_ById("idHacchushoKenNohinshoNo_From",12)) {
                $("#idHacchushoKenNohinshoNo_From").focus();
                return false;
            }
        }
    }
    <% End If %>
    
    <%If cfEqDeviceType(G_CON_DEVICE_PC) And apintBikoFlg = 1 Then %>
    //---------------------------------------------------
    //備考(検索実行の場合のみ)(PCのみ)
    //---------------------------------------------------
    if (vFlg == 0){
        //不正文字チェック
        cfValidateSQL_ById("txtBiko")
        //桁数チェック
        if (!cfValidateZenkakuLength_ById("txtBiko",100)) {
            $("#txtBiko").focus();
            return false;
        }
    }
    <% End If %>

}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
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
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TJ%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeDenpyoNumMethod
'*	機能概要    : 伝票番号の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function asChangeDenpyoNumMethod() {
	var xDenpyoNumMethod = $("input[name=rdoDenpyoNum]:checked").val();
	
	switch (xDenpyoNumMethod) {
	
	//【値指定】
	case "<%= P_CON_DENPYO_VALUE %>":

		$("#idDenpyoNo_To").attr("disabled", "disabled");
		$("#idDenpyoNo_To").addClass("txtDisabled");
		$("#idDenpyoNo_To").val('');

	
		$("#idDenpyoNo_From").show();
		$("#idDenpyoNo").hide();
		$("#imgCmdDenpyo").show();
		break;
		
	//【範囲指定】
	case "<%= P_CON_DENPYO_RANGE %>": 

		$("#idDenpyoNo_To").removeAttr("disabled");
		$("#idDenpyoNo_To").removeClass("txtDisabled");
		$("#idDenpyoNo_To").val('');


		$("#idDenpyoNo_From").show();
		$("#idDenpyoNo").hide();
		$("#imgCmdDenpyo").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_DENPYO_VALUES %>": 

		$("#idDenpyoNo_To").attr("disabled", "disabled");
		$("#idDenpyoNo_To").addClass("txtDisabled");
		$("#idDenpyoNo_To").val('');

		$("#idDenpyoNo_From").hide();
		$("#idDenpyoNo").show();
		$("#imgCmdDenpyo").hide();
		break;
	}
}


<%
'************************************************************************
'*	JS関数名    : asChangeHacchushoKenNohinshoNoMethod
'*	機能概要    : 発注書兼納品書No.の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 16.5.19 新規作成 by 藤本
'************************************************************************
%>
function asChangeHacchushoKenNohinshoNoMethod() {
    var xHacchushoKenNohinshoNoMethod = $("input[name=rdoHacchushoKenNohinshoNo]:checked").val();
	
    switch (xHacchushoKenNohinshoNoMethod) {
	
        //【値指定】
        case "<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE %>":	
            $("#idHacchushoKenNohinshoNo_From").show();
            $("#idHacchushoKenNohinshoNo").hide();
            break;

            //【複数指定】
        case "<%= P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES %>": 
            $("#idHacchushoKenNohinshoNo_From").hide();
            $("#idHacchushoKenNohinshoNo").show();
            break;
    }
}

<%
'************************************************************************
'*	JS関数名    : asChangeBikoKubun
'*	機能概要    : 備考ラジオボタンの変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 16.5.19 新規作成 by 藤本
'************************************************************************
%>
function asChangeBikoKubun() {
    var xBikoKubun = $("input[name=rdoBiko]:checked").val();
	
    switch (xBikoKubun) {
	
        case "<%= P_CON_BIKO_ON %>":	
            //【有り】
            $("#txtBiko").attr("disabled","");
            $("input[name=rdoBikoShiteiMethod]").attr("disabled","");
            break;
        default: 
            $("#txtBiko").attr("disabled","disabled");
            $("input[name=rdoBikoShiteiMethod]").attr("disabled","disabled");
            break;
    }
}

<%
'************************************************************************
'*	JS関数名    : afOnClickRdoHiduke
'*	機能概要    : 日付指定のラジオボタンクリック時処理
'*	引数        : vVal イベント発生Value値
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function afOnClickRdoHiduke(vVal) {

	switch (parseInt(vVal)) {
	case <%=P_CON_HIDUKE_NOHINBI %>:	// 納品日指定
		$("#idLblNouhinbi").html("<%=apstrLblNouhinbiDate %>");

		$("#idHidukeArea select, #idHidukeArea input").removeAttr("disabled");
        $("#imgCalendarOn").show();
        $("#imgCalendarOff").hide();
		break;
	default:	// ﾋﾟｯｷﾝｸﾞ日指定
		$("#idLblNouhinbi").html("ﾋﾟｯｷﾝｸﾞ日");

		$("#idHidukeArea select, #idHidukeArea input").removeAttr("disabled");
        $("#imgCalendarOn").show();
        $("#imgCalendarOff").hide();
		break;
    }

}

<%
'************************************************************************
'*	JS関数名    : asSetCalenderTitle
'*	機能概要    : カレンダー表示の引数セット
'*	引数        : vVal イベント発生Value値
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function asSetCalenderTitle(vSelYear, vSelMonth, vSelDay, vFromTo, vFuncName, vStartYear, vEndYear, vTop, vLeft) {

    //指定日付をタイトルに設定
    var xCalendarTitle = $("#idLblNouhinbi").html() + vFromTo;
    
    //カレンダー表示
    csSetCalender(vSelYear, vSelMonth, vSelDay, xCalendarTitle, '', vFuncName, vStartYear, vEndYear, vTop, vLeft);
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : なし
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function asMeisaiSearch() {

    //マスタ単価反映チェック済み明細チェック
    if(afCheckMstTankaHanei() == false){
        return;
    }

	//-- 対象期間
	var xStratDate = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
	var xEndDate = $("#idSelYearTo").val() + "/" + $("#idSelMonthTo").val() + "/" + $("#idSelDayTo").val();

    var xDenpyoValues;
    //複数指定の場合
    if ($("input[name=rdoDenpyoNum]:checked").val() == <%=P_CON_DENPYO_VALUES %>){
        //カンマ区切りにする
        xDenpyoValues = $("#idDenpyoNo").val();
        xDenpyoValues = xDenpyoValues.replace(/\r\n/g, ",");
        xDenpyoValues = xDenpyoValues.replace(/\r/g, ",");
        xDenpyoValues = xDenpyoValues.replace(/\n/g, ",");
        xDenpyoValues = xDenpyoValues.replace(",,", ",");	
    }else{
        xDenpyoValues = "";
    }

    //-- 発注書兼納品書No.
    var xHacchushoKenNohinshoValues = "";
    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //複数指定の場合
    if ($("input[name=rdoHacchushoKenNohinshoNo]:checked").val() == <%=P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES %>){
        //カンマ区切りにする
        xHacchushoKenNohinshoValues = $("#idHacchushoKenNohinshoNo").val();
        xHacchushoKenNohinshoValues = xHacchushoKenNohinshoValues.replace(/\r\n/g, ",");
        xHacchushoKenNohinshoValues = xHacchushoKenNohinshoValues.replace(/\r/g, ",");
        xHacchushoKenNohinshoValues = xHacchushoKenNohinshoValues.replace(/\n/g, ",");
        xHacchushoKenNohinshoValues = xHacchushoKenNohinshoValues.replace(",,", ",");	
    }else{
        xHacchushoKenNohinshoValues = "";
    }
    <% End If %>

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {
	      strLogName            : "<% = apstrLogName %>"
        , strKitenDay		    : $("#idSelect_Common_KitenDay").val()
        , intFcMode             : $("#idSelect_Common_Mode").val()
        , intHiduke             : $("input[name=rdoHiduke]:checked").val()
        , strHidukeLbl          : afAjaxSearch_EscapeSJIS("<%=apstrLblNouhinbiDate %>")
        , intShiteiDate_Kikan   : $("input[name=rdoKikan]:checked").val()
        , strStartDate          : xStratDate
        , strEndDate            : xEndDate
        , lngKigyoCD            : $("#idKigyoSelector").val()
	    , strKigyoNm            : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected" ).text())
	    , strTenpoCD            : $("#idTenpoSelector" ).val()
	    , strTenpoNm            : afAjaxSearch_EscapeSJIS($("#idTenpoSelector option:selected" ).text())
        , intKamokuCD           : $("#idKamokuSelector").val()
	    , strKamokuNm           : afAjaxSearch_EscapeSJIS($("#idKamokuSelector option:selected" ).text())
        , intHaisoPatternCD     : $("#idHaisoPatternSelector").val()
	    , strHaisoPatternNm     : afAjaxSearch_EscapeSJIS($("#idHaisoPatternSelector option:selected" ).text())
        , intDenpyoType         : $("input[name=rdoDenpyoType]:checked").val()
        , intDenpyoFlg          : $("input[name=rdoDenpyoNum]:checked").val()
        , lngDenpyoNo_From      : $("#idDenpyoNo_From" ).val()
        , lngDenpyoNo_To        : $("#idDenpyoNo_To" ).val()
        , strDenpyoNo           : xDenpyoValues
        <%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        , intSoftoMeritUseFlg   : $("#hidSoftoMeritUseFlg").val()
        , intHacchushoKenNohinshoNoKubun      : $("input[name=rdoHacchushoKenNohinshoNo]:checked").val()
        , lngHacchushoKenNohinshoNo_From      : $("#idHacchushoKenNohinshoNo_From" ).val()
        , strHacchushoKenNohinshoNo           : xHacchushoKenNohinshoValues
        <% End If %>
	    , intTankaSai           : $("input[name=rdoTankaSai]:checked").val()
	    , intTekiyo             : $("input[name=rdoTekiyo]:checked").val()
	    , intBiko               : $("input[name=rdoBiko]:checked").val()
	    , intHacchuKbn          : $("input[name=rdoHacchuKbnTaisho]:checked").val()
	    , intTekiyoFlg          : $("#hidTekiyoFlg" ).val()
	    , intBikoFlg            : $("#hidBikoFlg" ).val()
		, intBikoWordKubun      : $("input[name=rdoBikoShiteiMethod]:checked").val()
        <%If cfEqDeviceType(G_CON_DEVICE_PC) And apintBikoFlg = 1 Then %>
		, strBikoWord           : afAjaxSearch_EscapeSJIS($("#txtBiko" ).val())
        <%End If %>
	    , intHacchuKbnFlg       : $("#hidHacchuKbnFlg").val()
	    , intPickingbiFlg       : $("#hidPickingbiFlg" ).val()
        , lngDispPage			: 1
        , lngMeisaiDispCnt		: $("#idSelKensu" ).val()
        , intShoriMode          : 0
    }
	
    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //PC端末
    	asMeisaiDisplay(xDataMap);
    <%Else %>
    //PC以外端末
    	asMeisaiDisplay_ST(xDataMap);
    <%End If %>

}

<%
'************************************************************************
'*  JS関数名    : afPageMove
'*  機能概要    : 明細部のページ遷移、追加ボタン押下時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function afPageMove(vObj) {

	//-- 現在のページセット
	var xDispPage = $("#selPage").val();
    //-- ページ遷移方向
    var xPageHoukou = 0;
    //-- 検索開始レコード位置
    var xRcdNumber = 0;
    //-- 処理判定ﾌﾗｸﾞ
    var xShoriMode = 1;

	switch (vObj.id) {
	case "imgPagePrev2":
		xDispPage = 1;						//-- 先頭ページ
		break;
	case "imgPagePrev":
		xDispPage = xDispPage - 1;			//-- 現在のページ - 1
		xPageHoukou = 2;
		xRcdNumber = $("#hidRcdNumber").val();
		break;
	case "selPage":
//		xDispPage = vObj.value;				//-- 現在のページ
        xPageHoukou = 1;
		xRcdNumber = $("#selMeisaiDispCnt").val() * (vObj.value - 2);
		break;
	case "imgPageNext":
		xDispPage = eval(xDispPage) + 1;	//-- 現在のページ + 1
		xPageHoukou = 1;
		xRcdNumber = $("#hidRcdNumber").val();
		break;
	case "imgPageNext2":
		xDispPage = $("#hidPageMax").val();	//-- 最終ページ
		xPageHoukou = 1;
		xRcdNumber = $("#selMeisaiDispCnt").val() * ($("#hidPageMax").val() - 2);
		break;
	case "selMeisaiDispCnt":
	    //表示件数変更
		xDispPage = 1;						//-- 先頭ページ
		break;
	case "imgMst_Tanka":
	    //マスタ単価反映
		xDispPage = 1;						//-- 先頭ページ
		xShoriMode = 2;
		break;
	}
	
    var xChkDenpyoNo    = new Array();   //検品指定されている伝票番号
    var xDispDenpyoNo   = new Array();   //画面に表示されている伝票番号

    $("input[name='chkKenpin']").each(function(){
        if ($(this).attr("checked") == true){
            xChkDenpyoNo.push($(this).val());
        }
        xDispDenpyoNo.push($(this).val());
    });
    
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strSysDate            : $("#hidSysDate").val()
        , intFcMode             : "<% = apintFcMode %>"
        , intHiduke             : $("#hidHiduke").val()
        , strHidukeLbl          : afAjaxSearch_EscapeSJIS($("#hidHidukeLbl").val())
        , intShiteiDate_Kikan   : $("#hidShiteiDate_Kikan").val()
        , strStartDate          : $("#hidStartDate").val()
        , strEndDate            : $("#hidEndDate").val()
        , lngKigyoCD            : $("#hidKigyoCD").val()
	    , strKigyoNm            : afAjaxSearch_EscapeSJIS($("#hidKigyoNm").val())
	    , strTenpoCD            : $("#hidTenpoCD" ).val()
	    , strTenpoNm            : afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val())
        , intKamokuCD           : $("#hidKamokuCD").val()
	    , strKamokuNm           : afAjaxSearch_EscapeSJIS($("#hidKamokuNm").val())
        , intHaisoPatternCD     : $("#hidHaisoPatternCD").val()
	    , strHaisoPatternNm     : afAjaxSearch_EscapeSJIS($("#hidHaisoPatternNm").val())
        , intDenpyoType         : $("#hidDenpyoType").val()
        , intDenpyoFlg          : $("#hidDenpyoFlg").val()
        , lngDenpyoNo_From      : $("#hidDenpyoBango_From" ).val()
        , lngDenpyoNo_To        : $("#hidDenpyoBango_To" ).val()
        , strDenpyoNo           : $("#hidDenpyoBango" ).val()
        , intSoftoMeritUseFlg   : $("#hidSoftoMeritUseFlg").val()
        , intHacchushoKenNohinshoNoKubun      : $("#hidHacchushoKenNohinshoNoKubun").val()
        , lngHacchushoKenNohinshoNo_From      : $("#hidHacchushoKenNohinshoNo_From" ).val()
        , strHacchushoKenNohinshoNo           : $("#hidHacchushoKenNohinshoNo" ).val()
	    , intTankaSai           : $("#hidTankaSai" ).val()
	    , intTekiyo             : $("#hidTekiyo" ).val()
	    , intBiko               : $("#hidBiko" ).val()
	    , intHacchuKbn          : $("input[name=rdoHacchuKbnTaisho]:checked").val()
	    , intTekiyoFlg          : $("#hidTekiyoKbn" ).val()
	    , intBikoFlg            : $("#hidBikoKbn" ).val()
        , intBikoWordKubun      : $("#hidBikoWordKubun").val()
		, strBikoWord           : $("#hidBikoWord" ).val()
	    , intHacchuKbnFlg       : $("#hidHacchuKbnFlg").val()
	    , intPickingbiFlg       : $("#hidPickingbiKbn" ).val()
        , lngDispPage			: xDispPage
        , lngMeisaiDispCnt		: $("#selMeisaiDispCnt" ).val()
        , intPageHoukou		    : xPageHoukou
        , intRcdNumber		    : xRcdNumber
        , intShoriMode          : xShoriMode
        , strChkDenpyoNo        : xChkDenpyoNo.join(",")
        , strDispDenpyoNo       : xDispDenpyoNo.join(",")
        , intEigyoshoDispFlg    : $("#hidEigyoshoDispFlg").val()
	}

    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //PC端末
    	asMeisaiDisplay(xDataMap);
    <%Else %>
    //PC以外端末
    	asMeisaiDisplay_ST(xDataMap);
    <%End If %>
}


<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function asMeisaiDisplay(vDataMap) {
	
    // 明細Divをクリア
    $("#divMeisai").html("");
    $("#divMeisai").hide();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	asDebugShowMap(vDataMap);
	$("#divMeisai").load
		(  "../tjf050/meisai_ajax_search.asp"
		  , vDataMap
		  , function(text, status) {asDisplay_CallBack(text, status);}
		);
}
function asDisplay_CallBack(text, status) {

    var xCnt;

    //ﾏｽﾀ単価反映ボタン非表示
    $("img[name=imgMst_Tanka]").css("display", "none");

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
		case 'no_select':	// ﾏｽﾀ単価反映対象なし
			afShowMessage("1件以上ﾏｽﾀ単価反映をチェックしてください");
			break;
		case 'kaikake_shime':	// 買掛締済
			afShowMessage("買掛締済みのﾃﾞｰﾀはﾏｽﾀ単価反映できません");
			break;
		default:	// 正常終了
            //ﾏｽﾀ単価反映ボタン表示
    	    $("img[name=imgMst_Tanka]").css("display", "block");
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

    //ﾏｽﾀ単価反映対象件数から画面表示されているﾏｽﾀ単価反映件数を除く(各ボタン押下時のチェックのため)
    xCnt = $("#hidTankaHaneiCnt").val();
    $("#hidTankaHaneiCnt").val(xCnt - afCountCheckBox());

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asDenpyoSearch
'*	機能概要    : 伝票検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function asDenpyoSearch() {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
        , intFcMode             : "<% = apintFcMode %>"
        , lngKigyoCD            : $("#idKigyoSelector").val()
        , intDenpyoType         : $("input[name=rdoDenpyoType]:checked").val()
        , lngDenpyoNo_From      : $("#idDenpyoNo_From" ).val()
        , intShoriMode          : 3
	}
	
	asDebugShowMap(xDataMap);
	$("#divDenpyo").load
		(  "../tjf050/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asDenpyo_CallBack(text, status);}
		);
}
function asDenpyo_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}

	$("#divDenpyo").hide();

	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
            //Close処理
            asCloseDenpyou();
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			alert("対象伝票がありません。再度検索してください。");
            //Close処理
            asCloseDenpyou();
			$("#idDenpyoNo_From").focus();
			break;
		default:	// 正常終了
			// 仕入伝票画面をポップアップ表示
	        $("#hidDenpyoNo").val(text);
            $("#hidKigyoCdL").val($("#idKigyoSelector").val());
	        $("#hidPhaseL").val(1);
	
            <%If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>
                //Androidスマホ以外は伝票検索後にwindow.openする
                <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                //PC端末
                	winShukkaKakutei = window.open('','winShukkaKakutei','Width=1200,Height=800,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes');
                <%Else %>
                //PC以外端末(タブレットで縦表示だとタブではなくポップアップで表示されるためオプション指定なし)
                	winShukkaKakutei = window.open('','winShukkaKakutei','');
                <%End If %>
	        <%End If %>
	        
	        frmDenpyoNoLink.submit();
			break;
		}
	} else {
		// ajaxエラー
        //Close処理
        asCloseDenpyou();
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divDenpyo").html(text);
		$("#divDenpyo").show();
		<%End If%>
	}

	$("#divDenpyo").html("");
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

// ====================================================
// 機能概要: 明細の伝票番号ﾘﾝｸ押下時、設定画面表示
// ====================================================
function asjSubmit(jDenpyoNo, jKigyoCD){
	//Close処理
	asCloseDenpyou();
	
	$("#hidDenpyoNo").val(jDenpyoNo);
	$("#hidKigyoCdL").val(jKigyoCD);
	$("#hidPhaseL").val(1);
	
	// 仕入伝票画面をポップアップ表示
    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //PC端末
    	winShukkaKakutei = window.open('','winShukkaKakutei','Width=1200,Height=800,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes');
    <%Else %>
    //PC以外端末(タブレットで縦表示だとタブではなくポップアップで表示されるためオプション指定なし)
    	winShukkaKakutei = window.open('','winShukkaKakutei','');
    <%End If %>
	frmDenpyoNoLink.submit();
}

//伝票WindowClose
function asCloseDenpyou(){

	if (winShukkaKakutei != null){
		if (winShukkaKakutei.closed == false){
			winShukkaKakutei.close();
		}
	}
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay_ST
'*  機能概要    : divMeisaiの再表示（ｽﾏｰﾄﾌｫﾝ・ﾀﾌﾞﾚｯﾄ用ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'************************************************************************
%>
function asMeisaiDisplay_ST(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	//検索部非表示
	$("#divKensaku").hide();

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	
	asDebugShowMap(vDataMap);
    $("#divMeisai").load
	    (  "../tjf050/meisai_ajax_search.asp"
	      , vDataMap
	      , function(text, status) {asDisplay_CallBack_ST(text, status);}
	    );

}
function asDisplay_CallBack_ST(text, status) {

    // 一番上にScrollTopさせる
	$(window).scrollTop(0);

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
		    //ヘッダ生成
            $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
        	$("#iddivCommand").html('');
		    $("#iddivCommand").load("../tjf050/ajax_multidevice.asp"
		    , {
			    Phase               : <%= P_CON_PHASE_COMMAND2 %>
		    }
		    , function (text, status, request) {
		    });
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
		    //ヘッダ生成
            $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
        	$("#iddivCommand").html('');
		    $("#iddivCommand").load("../tjf050/ajax_multidevice.asp"
		    , {
			    Phase               : <%= P_CON_PHASE_COMMAND2 %>
		    }
		    , function (text, status, request) {
		    });
			afShowMessage("<%= MSG_INF007%>");
			break;
		case 'no_select':	// ﾏｽﾀ単価反映対象なし
		    //ヘッダ生成
            $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
        	$("#iddivCommand").html('');
		    $("#iddivCommand").load("../tjf050/ajax_multidevice.asp"
		    , {
			    Phase               : <%= P_CON_PHASE_COMMAND2 %>
		    }
		    , function (text, status, request) {
		    });
			afShowMessage("1件以上ﾏｽﾀ単価反映をチェックしてください");
			break;
		default:	// 正常終了
		    //ヘッダ生成
            $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
        	$("#iddivCommand").html('');
		    $("#iddivCommand").load("../tjf050/ajax_multidevice.asp"
		    , {
			    Phase               : <%= P_CON_PHASE_COMMAND3 %>
		    }
		    , function (text, status, request) {
		    });
			// 明細Divを表示化
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
	    //ヘッダ生成
        $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
    	$("#iddivCommand").html('');
	    $("#iddivCommand").load("../tjf050/ajax_multidevice.asp"
	    , {
		    Phase               : <%= P_CON_PHASE_COMMAND2 %>
	    }
	    , function (text, status, request) {
	    });
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}

    //ﾏｽﾀ単価反映件数から画面表示されているﾏｽﾀ単価反映件数を除く(各ボタン押下時のチェックのため)
    xCnt = $("#hidTankaHaneiCnt").val();
    $("#hidTankaHaneiCnt").val(xCnt - afCountCheckBox());

	// ajaxWait画面非表示化
	afAjaxWaitHide();
}


// ====================================================
// 機能概要: タブレット・ｽﾏｰﾄﾌｫﾝの明細ボタン表示押下処理
// ====================================================
function disabledSwitch(vIdx){

	// 既に開いている伝票番号を閉じる
	if(($("#hidOpenedIndex").val() != "") && ($("#hidOpenedIndex").val() != vIdx)){
	    disabledSwitch($("#hidOpenedIndex").val());
	}
	
    if ($("#divDenpyou_" + vIdx).css("display") == "none")
    {
        //選択したインデックスの領域を表示
        $("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(0deg)");
        $("#divDenpyou_" + vIdx).css("display", "block");
        $("#hidOpenedIndex").val(vIdx);
    }else{
        //選択したインデックスの領域を非表示
        $("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(-90deg)");
        $("#divDenpyou_" + vIdx).css("display", "none");
        $("#hidOpenedIndex").val("");
    }
}

// ====================================================
// 機能概要: チェックされているチェックボックスの件数を取得
// ====================================================
function afCountCheckBox(){
    var jCount = 0;
    
    $("input[name='chkKenpin']").each(function(){
        if ($(this).attr("checked") == true){
            jCount++;
        }
    });

    return(jCount);
}

// ====================================================
// 機能概要: //マスタ単価反映チェック済み明細チェック
// ====================================================
function afCheckMstTankaHanei(){

    if(afCountCheckBox() != 0 || ($("#hidTankaHaneiCnt").val() != 0 && $("#hidTankaHaneiCnt").val() != undefined)){
	    if (confirm("マスタ単価反映がチェック済みのデータがありますが、キャンセルしてよろしいですか？")==false) {
		    return false;
	    }
    }
    
    return true;
}


// ====================================================
// 機能概要: //出荷確定入力への引継情報セット
// ====================================================
function asHikitugiDataSet(vPhase){

    var jYear;
    var jMonth;
    var jDay;

    //納品日指定時のみ日付を設定
    if($("input[name=rdoHiduke]:checked").val() == <%=P_CON_HIDUKE_NOHINBI %>){
        <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
            //PC端末
	        //数値チェック
	        if (!cfValidateIsNumeric_ById("idSelYearFrom")){ return false; }
        	
	        //最小年・最大年のチェック
	        if (!cfValidateYearRange_ById("idSelYearFrom")){ return false; }
        	
	        //日付の妥当性チェック
	        if (!cfValidateIsDate_ById("idSelYearFrom","idSelMonthFrom","idSelDayFrom")) {return false;}
        <%End If %>

        jYear = $("#idSelYearFrom").val();
        jMonth = $("#idSelMonthFrom").val();
        jDay = $("#idSelDayFrom").val();
    }

	$("#hidPhase").val(vPhase);
	$("#hidKigyoCD_S").val($("#idKigyoSelector").val());
	$("#hidTenpoCD_S").val($("#idTenpoSelector" ).val());
	$("#hidKamokuCD_S").val($("#idKamokuSelector").val());
	$("#hidHaisouPatternCD_S").val($("#idHaisoPatternSelector").val());
	$("#hidYear").val(jYear);
	$("#hidMonth").val(jMonth);
	$("#hidDay").val(jDay);
}

// ====================================================
// 機能概要: ﾏｽﾀ単価反映ボタン押下時処理(ｽﾏﾎ・タブレット用)
// ====================================================
function asExeShukka(vObj){

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	
	// 出荷確定件数が０件の場合、処理終了
    if(afCountCheckBox() == 0 && $("#hidTankaHaneiCnt").val() == 0){
        alert("1件以上ﾏｽﾀ単価反映をチェックしてください");
        return false;
    }

    //ﾏｽﾀ単価反映処理
    afPageMove(vObj);
}

// ====================================================
// 機能概要: 売上伝票登録・返品伝票登録ボタン押下で出荷確定入力画面へ遷移
// ====================================================
function asMoveShukkaKakutei(vFlg){
	
    //マスタ単価反映チェック済み明細チェック
    if(afCheckMstTankaHanei() == false){
        return;
    }

    //引継情報セット
	asHikitugiDataSet(vFlg);

	frmShukkaKakutei.submit();
}

// -->
</script>
<%
End Sub
%>
