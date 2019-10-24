<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'ザーログイン時のみ
	If apintFcMode = G_CON_FC_MODE_SER Then
	    '企業セレクトボックスを利用
	    Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If
	'店舗ログイン時以外
	If apstrWkComType <> CON_TENPO Then
	    '店舗セレクトボックスを利用
	    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
    End If
    '部門セレクトボックスを利用
    Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
    '仕入先セレクトボックスを利用
    Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
    '配送パターンセレクトボックスを利用
    Call csIncludeShiiresakiHaisouPatternSelectHeader_Param("idHaisouPatternSelector", apblnConst_DebugMode)

	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

var xRetFlg
var winShiireDenpyo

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
				
				// 入力検索条件をチェック
				if (asCheckInput(0) == false) {break;};

				// クッキー値保存
				csSetCookie("selKensu", $("#idSelKensu").val());
				csSetCookie("rdoKingaku", $("input[name=rdoKingaku]:checked").val());
				
				// 検索実行
				asMeisaiSearch();
				break;

			case "imgCmdInsert":	// 『新規登録』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 入力検索条件をチェック
				if (asCheckInput(1) == false) {break;};

                //仕入伝票画面へ遷移
				if (asInsertDispMove() == false) {break;};
                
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
        	        winShiireDenpyo = window.open('','winShiireDenpyo','Width=1200,Height=800,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes');
				<%End If %>

				// 伝票検索実行
				asDenpyoSearch();
				break;
		    case "imgNouhinMeisaisho":	// 『納品/返品明細書』
		        asLocationHrefCommand("tsr140");
		        break;
			case "imgReset":	// 『入力リセット』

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
	$("input[name=rdoKikan]").click(asChangeShiirebiMethod);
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
	    $("img[name=imgCmdInsert]").css("display", "block");
	    $("img[name=imgNouhinMeisaisho]").css("display", "block");    	
	    // コマンド部の横幅調整
	    csSetCommandWidth();
    	
        //検索条件入力部表示化
	    asSetKensakuDisplay(1);
    <%Else %>
    //PC以外端末
        //クリアボタン押下
        $(".tblResetBtn").click(function() {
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
		    csSetCookie("rdoKingaku", $("input[name=rdoKingaku]:checked").val());
    		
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
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
	    //入力リセット押下時
		frmKensaku.reset();
        <%If apintFcMode = G_CON_FC_MODE_SER Then%>
            <%' 企業セレクト連動 %>
            $("#idKigyoSelector").change();
        <%End If %>
        <%If apstrWkComType <> CON_TENPO Then %>
            <%' 店舗セレクト連動 %>
            $("#idTenpoSelector").change();
        <%End If %>
        $("#idShiiresakiSelector").change();
	}

    afGetYoubi_From();
    afGetYoubi_To();

	<%' Cookie値で初期化 %>
	var xValue;
	<%' 表示件数 %>
	xValue = asGetCookieWithDefault("selKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	$("#idSelKensu").val(xValue);

	<%' 金額表示区分 %>
	xValue = asGetCookieWithDefault("rdoKingaku", "<% = P_CON_KINGAKU_HONBU %>");
	$("input[name=rdoKingaku]").val([xValue]);
	
	//仕入日のラジオボタン変更時処理
	asChangeShiirebiMethod();
	//伝票番号のラジオボタン変更時処理
	asChangeDenpyoNumMethod();
    //発注書兼納品書No.のラジオボタン変更時処理
	<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	asChangeHacchushoKenNohinshoNoMethod();
    <% End If %>
    //備考のラジオボタン変更時処理
	asChangeBikoKubun();
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : vFlg 0:検索実行 1:新規登録 2:伝票表示
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************
%>
function asCheckInput(vFlg){

    //---------------------------------------------------
    //企業名必須チェック(ザーログイン且つ、新規登録・伝票表示の場合のみ)
    //---------------------------------------------------
    if ((vFlg == 1 || vFlg == 2) && $("#idSelect_Common_Mode").val() == <%=G_CON_FC_MODE_SER %>){
		if ($("#idKigyoSelector").val()=="0"){
		    if(vFlg == 1){
		        //新規登録時
			    alert('新規登録時は企業名（E）を選択してください。');
			}else{
		        //伝票表示時
			    alert('伝票表示時は企業名（E）を選択してください。');
			}
			$("#idKigyoSelector").focus();
			return false;
		}
    }
    //---------------------------------------------------
    //仕入年月日(検索実行・新規登録の場合のみ)
    //---------------------------------------------------
    if (vFlg == 0 || vFlg == 1){
	    //全角文字から半角文字へ変換
	    cfConvertToHankaku_ById("idSelYear_From");
    	
	    //数値チェック
	    if (!cfValidateIsNumeric_ById("idSelYear_From")){ return false; }
    	
	    //最小年・最大年のチェック
	    if (!cfValidateYearRange_ById("idSelYear_From")){ return false; }
    	
	    //日付の妥当性チェック
	    if (!cfValidateIsDate_ById("idSelYear_From","idSelMonth_From","idSelDay_From")) {return false;}
	    
	    //範囲指定の場合
	    if ($("input[name=rdoKikan]:checked").val() == <%=P_CON_KIKAN_RANGE %>){
	        //全角文字から半角文字へ変換
	        cfConvertToHankaku_ById("idSelYear_To");
        	
	        //数値チェック
	        if (!cfValidateIsNumeric_ById("idSelYear_To")){ return false; }
        	
	        //最小年・最大年のチェック
	        if (!cfValidateYearRange_ById("idSelYear_To")){ return false; }
        	
	        //日付の妥当性チェック
	        if (!cfValidateIsDate_ById("idSelYear_To","idSelMonth_To","idSelDay_To")) {return false;}
	        
	        //日付の大小チェック
	        if (!cfValidateDateCompare_ById("idSelYear_From","idSelMonth_From","idSelDay_From","idSelYear_To","idSelMonth_To","idSelDay_To")) {return false;}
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
    //発注書兼納品書No.(検索実行の場合のみ)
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
    
    <%If cfEqDeviceType(G_CON_DEVICE_PC) And ( apintBikoFlg = 1 Or apintSoftoMerit_UseFlg = 1 ) Then %>
    //---------------------------------------------------
    //備考(検索実行の場合のみ)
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
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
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
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubi_From
'*	機能概要    : 仕入日(FROM)の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubi_From() {
    cfSetWeekdayName_ById("idSelYear_From", "idSelMonth_From", "idSelDay_From","idYoubi_From")
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubi_To
'*	機能概要    : 仕入日(TO)の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubi_To() {
    cfSetWeekdayName_ById("idSelYear_To", "idSelMonth_To", "idSelDay_To","idYoubi_To")
}

<%
'************************************************************************
'*	JS関数名    : asChangeShiirebiMethod
'*	機能概要    : 仕入日のラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'************************************************************************
%>
function asChangeShiirebiMethod() {
	var xShiirebiMethod = $("input[name=rdoKikan]:checked").val();
	
	switch (xShiirebiMethod) {
	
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
'*	JS関数名    : asChangeDenpyoNumMethod
'*	機能概要    : 伝票番号の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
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
'*	JS関数名    : asInsertDispMove
'*	機能概要    : 仕入伝票へ画面遷移
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'************************************************************************
%>
function asInsertDispMove() {

    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
        //数値チェック
        if (!cfValidateIsNumeric_ById("idSelYear_From")){ return false; }
    	
        //最小年・最大年のチェック
        if (!cfValidateYearRange_ById("idSelYear_From")){ return false; }
    	
        //日付の妥当性チェック
        if (!cfValidateIsDate_ById("idSelYear_From","idSelMonth_From","idSelDay_From")) {return false;}
    <%End If %>
    
    <%If apintFcMode = G_CON_FC_MODE_SER Then %>
        //ザーログイン時は選択企業CD
        $("#hidKigyoCd").val($("#idKigyoSelector" ).val());
    <%Else %>
        //ザーログイン時以外はログイン企業CD
        $("#hidKigyoCd").val( "<%= aplngLogonKigyoCd%>" );
    <%End If %>
    
    $("#hidTenpoCd").val("<%= aplngTenpoCd%>");
    <%If apstrWkComType = CON_TENPO Then %>
        //店舗ログイン時は0
        $("#hidTenpoIdx").val(0);
    <%Else %>
        //店舗ログイン時以外は選択店舗INDEX
        $("#hidTenpoIdx").val($("#idTenpoSelector" ).val());
    <%End If %>
    $("#selShiiresaki").val($("#idShiiresakiSelector" ).val());
    $("#hidBumonCd").val($("#idBumonSelector" ).val());
    $("#hidYear").val($("#idSelYear_From").val());
    $("#hidMonth").val($("#idSelMonth_From").val());
    $("#hidDay").val($("#idSelDay_From").val());
    $("#hidPhase").val(3);

	// 仕入伝票画面へ遷移
    frmInsert.submit();
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 by 森川
'************************************************************************
%>
function asMeisaiSearch() {

	//-- 仕入日
	var xShiireDate_From = $("#idSelYear_From").val() + "/" + $("#idSelMonth_From").val() + "/" + $("#idSelDay_From").val();
	var xShiireDate_To = $("#idSelYear_To").val() + "/" + $("#idSelMonth_To").val() + "/" + $("#idSelDay_To").val();

	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行

    var xDenpyoValues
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

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
	      strLogName            : "<% = apstrLogName %>"
        , intWorkCreateFlg      : 1
        , strKitenDay		    : $("#idSelect_Common_KitenDay").val()
        , intFcMode             : "<% = apintFcMode %>"
        , intShiireDate_Kikan   : $("input[name=rdoKikan]:checked").val()
		, strShiireDate_From    : xShiireDate_From
		, strShiireDate_To      : xShiireDate_To
		, lngKigyo              : $("#idKigyoSelector" ).val()
		, intTenpo              : $("#idTenpoSelector" ).val()
		, intBumon              : $("#idBumonSelector" ).val()
		, strBumonNm            : afAjaxSearch_EscapeSJIS($("#idBumonSelector option:selected" ).text())
		, lngShiireSaki         : $("#idShiiresakiSelector" ).val()
		, strShiireSakiNm       : afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector option:selected" ).text())
		, intHaiso              : $("#idHaisouPatternSelector" ).val()
		, strHaisoNm            : afAjaxSearch_EscapeSJIS($("#idHaisouPatternSelector option:selected" ).text())
		, intKingaku            : $("input[name=rdoKingaku]:checked").val()
        , intDenpyoFlg          : $("input[name=rdoDenpyoNum]:checked").val()
        , lngDenpyoNo_From      : $("#idDenpyoNo_From" ).val()
        , lngDenpyoNo_To        : $("#idDenpyoNo_To" ).val()
        , strDenpyoNo           : xDenpyoValues
        , intSoftoMeritUseFlg   : $("#hidSoftoMeritUseFlg").val()
        <%If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        , intHacchushoKenNohinshoNoKubun      : $("input[name=rdoHacchushoKenNohinshoNo]:checked").val()
        , lngHacchushoKenNohinshoNo_From      : $("#idHacchushoKenNohinshoNo_From" ).val()
        , strHacchushoKenNohinshoNo           : xHacchushoKenNohinshoValues
        <% End If %>
		, intTekiyo             : $("input[name=rdoTekiyo]:checked").val()
		, intBiko               : $("input[name=rdoBiko]:checked").val()
		, intHacchu             : $("input[name=rdoHacchu]:checked").val()
		, intDenpyo             : $("input[name=rdoDenpyo]:checked").val()
		, intKingakuFlg         : $("#hidKingakuFlg" ).val()
		, intTekiyoFlg          : $("#hidTekiyoFlg" ).val()
		, intBikoFlg            : $("#hidBikoFlg" ).val()
		, intBikoWordKubun      : $("input[name=rdoBikoShiteiMethod]:checked").val()
        <%If cfEqDeviceType(G_CON_DEVICE_PC) And ( apintBikoFlg = 1 Or apintSoftoMerit_UseFlg = 1 ) Then %>
		, strBikoWord           : afAjaxSearch_EscapeSJIS($("#txtBiko" ).val())
        <%End If%>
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
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev 16.8.23  No.16_034 レスポンス改善対応 by 森川
'************************************************************************
%>
function afPageMove(vObj) {

	//-- 現在のページセット
	var xDispPage = $("#selPage").val();
    //-- ページ遷移方向
    var xPageHoukou = 0;
    //-- 検索開始レコード位置
    var xRcdNumber = 0;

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
		xDispPage = 1;						//-- 先頭ページ
		break;
	}
	
	// ajaxWait画像を表示
	afAjaxWaitShow();

	// Ajax実行

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strSysDate            : "<% = apstrSysDate %>"
        , intWorkCreateFlg      : 0
        , strWorkCreateDate     : $("#hidWorkCreateDate").val()
        , strKitenDay		    : $("#hidKitenDay").val()
        , intFcMode             : "<% = apintFcMode %>"
        , intShiireDate_Kikan   : $("#hidShiireDate_Kikan").val()
		, strShiireDate_From    : $("#hidShiireDate_From").val()
		, strShiireDate_To      : $("#hidShiireDate_To").val()
		, lngKigyo              : $("#hidKigyo" ).val()
		, intTenpo              : $("#hidTenpo" ).val()
		, intBumon              : $("#hidBumon" ).val()
		, strBumonNm            : afAjaxSearch_EscapeSJIS($("#hidBumonNm" ).val())
		, lngShiireSaki         : $("#hidShiiresaki" ).val()
		, strShiireSakiNm       : afAjaxSearch_EscapeSJIS($("#hidShiiresakiNm").val())
		, intHaiso              : $("#hidHaiso" ).val()
		, strHaisoNm            : afAjaxSearch_EscapeSJIS($("#hidHaisoNm" ).val())
		, intKingaku            : $("#hidKingaku").val()
        , intDenpyoFlg          : $("#hidDenpyoFlg" ).val()
        , lngDenpyoNo_From      : $("#hidDenpyoBango_From" ).val()
        , lngDenpyoNo_To        : $("#hidDenpyoBango_To" ).val()
        , strDenpyoNo           : $("#hidDenpyoBango").val()
        , intSoftoMeritUseFlg   : $("#hidSoftoMeritUseFlg").val()
        , intHacchushoKenNohinshoNoKubun      : $("#hidHacchushoKenNohinshoNoKubun").val()
        , lngHacchushoKenNohinshoNo_From      : $("#hidHacchushoKenNohinshoNo_From" ).val()
        , strHacchushoKenNohinshoNo           : $("#hidHacchushoKenNohinshoNo" ).val()
		, intTekiyo             : $("#hidTekiyo").val()
		, intBiko               : $("#hidBiko").val()
		, intHacchu             : $("#hidHacchu").val()
		, intDenpyo             : $("#hidDenpyo").val()
		, intKingakuFlg         : $("#hidKingakuKbn").val()
		, intTekiyoFlg          : $("#hidTekiyoKbn").val()
		, intBikoFlg            : $("#hidBikoKbn").val()
        , intBikoWordKubun      : $("#hidBikoWordKubun").val()
		, strBikoWord           : $("#hidBikoWord" ).val()
        , lngDispPage			: xDispPage
        , lngMeisaiDispCnt		: $("#selMeisaiDispCnt" ).val()
        , intPageHoukou		    : xPageHoukou
        , intRcdNumber		    : xRcdNumber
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
'*  JS関数名    : asMeisaiDisplay
'*  機能概要    : divMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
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
                ,url        : "../tsf040/meisai_ajax_search.asp"
                ,data       : vDataMap
                ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                    switch (responseText) {
                        case 'err':	// エラー
                            afShowMessage("<%= MSG_ERR057%>");
                            break;
                        case 'timeout':	// タイムアウト
                            afShowMessage("<%= MSG_ERR001%>");
                            break;
                        case 'data_none':	// 検索データ無し
                            afShowMessage("<%= MSG_INF007%>");
                            break;
                        default:	// 正常終了
                            // 明細Divを表示化
                            $("#divMeisai").show();
                            break;
                    }
	            }
                ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                    // ajaxエラー
                    afShowMessage("<%= MSG_ERR057%>");
                    <%If apblnConst_DebugMode Then%>
                    // エラー内容をHTML表示
                    $("#divMeisai").html(responseText);
                    $("#divMeisai").show();
                    <%End If%>
	            }
                ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                    // 検索条件入力部非表示化
                    asSetKensakuDisplay(0);
                    // ajaxWait画面非表示化
                    afAjaxWaitHide();
	            }
            });

}

<%
'************************************************************************
'*	JS関数名    : asDenpyoSearch
'*	機能概要    : 伝票検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asDenpyoSearch() {

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
        , strKitenDay		    : $("#idSelect_Common_KitenDay").val()
        , intFcMode             : "<% = apintFcMode %>"
		, lngKigyo              : $("#idKigyoSelector" ).val()
        , lngDenpyoNo_From      : $("#idDenpyoNo_From" ).val()
        , intShoriMode          : 1
	}
	
	asDebugShowMap(xDataMap);
	csAspitLoad({
	    selector   : "#divDenpyo"
        ,name       : "asDenpyoSearch"
        ,url        : "../tsf040/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    //Close処理
                    asCloseDenpyou();
                    afShowMessage("<%= MSG_ERR057%>");
                    $("#divKensaku").hide();
                    break;
                case 'timeout':	// タイムアウト
                    asCloseDenpyou();
                    afShowMessage("<%= MSG_ERR001%>");
                    $("#divKensaku").hide();
                    break;
                case 'data_none':	// 検索データ無し
                    alert("対象伝票がありません。再度検索してください。");
                    //Close処理
                    asCloseDenpyou();
                    $("#idDenpyoNo_From").focus();
                    break;
                default:	// 正常終了
                    // 仕入伝票画面をポップアップ表示
                    $("#hidDenpyoNo").val($("#idDenpyoNo_From" ).val());
                    <%If apintFcMode = G_CON_FC_MODE_SER Then %>
                    //ザーログイン時
                        $("#hidKigyoCdL").val($("#idKigyoSelector" ).val());
                    <%Else%>
                    //ザーログイン時以外
                        $("#hidKigyoCdL").val("<%= aplngLogonKigyoCd%>");
                    <%End If %>
                    $("#hidPhaseL").val(0);
	
                    <%If Not cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then%>
                    //Androidスマホ以外は伝票検索後にwindow.openする
                        <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
                        //PC端末
                            winShiireDenpyo = window.open('','winShiireDenpyo','Width=1200,Height=800,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes');
                        <%Else %>
                        //PC以外端末(タブレットで縦表示だとタブではなくポップアップで表示されるためオプション指定なし)
                            winShiireDenpyo = window.open('','winShiireDenpyo','');
                        <%End If %>
                    <%End If %>

                    frmDenpyoNoLink.submit();
                    break;
            }
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divDenpyo").html(responseText);
            $("#divDenpyo").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            $("#divDenpyo").hide();
            $("#divDenpyo").html("");
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
        });

}

// ====================================================
// 機能概要: 明細の伝票番号ﾘﾝｸ押下時、設定画面表示
// ====================================================
function asjSubmit(jDenpyoNo,jKigyoCD){
	
	$("#hidDenpyoNo").val(jDenpyoNo);
	$("#hidKigyoCdL").val(jKigyoCD);
	$("#hidPhaseL").val(0);
	
	// 仕入伝票画面をポップアップ表示
    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //PC端末
    	winShiireDenpyo = window.open('','winShiireDenpyo','Width=1200,Height=800,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes');
    <%Else %>
    //PC以外端末(タブレットで縦表示だとタブではなくポップアップで表示されるためオプション指定なし)
    	winShiireDenpyo = window.open('','winShiireDenpyo','');
    <%End If %>
	frmDenpyoNoLink.submit();
}

//伝票WindowClose
function asCloseDenpyou(){

	if (winShiireDenpyo != null){
		if (winShiireDenpyo.closed == false){
			winShiireDenpyo.close();
		}
	}
}



<%
'************************************************************************
'*  JS関数名    : asMeisaiDisplay_ST
'*  機能概要    : divMeisaiの再表示（ｽﾏｰﾄﾌｫﾝ・ﾀﾌﾞﾚｯﾄ用ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'************************************************************************
%>
function asMeisaiDisplay_ST(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	//検索部非表示
	$("#divKensaku").hide();

    // Ajax実行

	asDebugShowMap(vDataMap);
	csAspitLoad({
	    selector   : "#divMeisai"
        ,name       : "asMeisaiDisplay_ST"
        ,url        : "../tsf040/meisai_ajax_search.asp"
        ,data       : vDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch (responseText) {
                case 'err':	// エラー
                    //ヘッダ生成
                    $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
                    $("#iddivCommand").html('');
                    csAspitLoad({
                        selector   : "#iddivCommand"
                        ,name       : "asMeisaiDisplay_ST"
                        ,url        : "../tsf040/ajax_multidevice.asp"
                        ,data       : {
                                       Phase               : <%= P_CON_PHASE_COMMAND2 %>
                                      }
                        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                        }
                        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                        }
                        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                        }
                    });

                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'timeout': // タイムアウト
                    //ヘッダ生成
                    $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
                    $("#iddivCommand").html('');
                    csAspitLoad({
                        selector   : "#iddivCommand"
                        ,name       : "asMeisaiDisplay_ST"
                        ,url        : "../tsf040/ajax_multidevice.asp"
                        ,data       : {
                                       Phase               : <%= P_CON_PHASE_COMMAND2 %>
                                      }
                        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                        }
                        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                        }
                        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                        }
                    });
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':	// 検索データ無し
                    //ヘッダ生成
                    $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
                    $("#iddivCommand").html('');
                    csAspitLoad({
                        selector   : "#iddivCommand"
                        ,name       : "asMeisaiDisplay_ST"
                        ,url        : "../tsf040/ajax_multidevice.asp"
                        ,data       : {
                                       Phase               : <%= P_CON_PHASE_COMMAND2 %>
                                      }
                        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                        }
                        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                        }
                        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                        }
                    });
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                default:	// 正常終了
                    //ヘッダ生成
                    $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
                    $("#iddivCommand").html('');
                    csAspitLoad({
                        selector   : "#iddivCommand"
                        ,name       : "asMeisaiDisplay_ST"
                        ,url        : "../tsf040/ajax_multidevice.asp"
                        ,data       : {
                                       Phase               : <%= P_CON_PHASE_COMMAND3 %>
                                      ,ShinkiBtnFlg        : $("#hidShinkiBtnFlg").val()
                                      }
                        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                        }
                        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                        }
                        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                        }
                    });
                    // 明細Divを表示化
                    $("#divMeisai").show();
                    break;
            }
	    }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            //ヘッダ生成
            $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
            $("#iddivCommand").html('');
            csAspitLoad({
                selector   : "#iddivCommand"
                ,name       : "asMeisaiDisplay_ST"
                ,url        : "../tsf040/ajax_multidevice.asp"
                ,data       : {
                               Phase               : <%= P_CON_PHASE_COMMAND2 %>
                              }
                ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                }
                ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                }
                ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                }
            });
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
	    }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // 一番上にScrollTopさせる
            $(window).scrollTop(0);
            // ajaxWait画面非表示化
            afAjaxWaitHide();
	    }
    });

}

// ====================================================
// 機能概要: 新規登録ボタン押下で仕入伝票画面へ遷移
// ====================================================
function afClickNewDenpyo(){
	
    if ($("#idSelect_Common_Mode").val() == <%=G_CON_FC_MODE_SER %>){
		if ($("#hidKigyo").val()=="0"){
			alert('新規登録時は、検索画面に戻り企業名(E)を選択して下さい。');
			return false;
		}
    }
	
    //仕入伝票画面へ遷移
    asInsertDispMove();
}


// ====================================================
// 機能概要: ｽﾏｰﾄﾌｫﾝの明細ボタン表示押下処理
// ====================================================
function disabledSwitch(vIdx){

	// 既に開いている食材詳細を閉じる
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
    var xstrTargetFolder = "ts";
    var xstrFixURL = "../../../food/";
    var xstrDefault = "default.asp";
    var xstrStartKubun = "hidSenniProgramID=tsf040";

    location.href = xstrFixURL + xstrTargetFolder + "/" + vstrTargetPG + "/" + xstrDefault + "?" + xstrStartKubun;
}

// -->
</script>
<%
End Sub
%>
