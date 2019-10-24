<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.1.5   データ出力処理追加 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
	'共通JavaScript文をロード
	Call cfTextFormatNumber	
	Call cfTextChgNumToStr
	Call cfFmtPoint
	Call csRoundNumber
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	'店舗ログイン時以外
	If apstrWkComType <> CON_TENPO Then
	    '店舗セレクトボックスを利用
	    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	    '店舗検索レイヤーを利用
	    Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	    '業態セレクトボックスを利用
	    Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
	    '業態検索レイヤーを利用
	    Call csIncludeGyotaiSearchHeader_Param(False, apblnConst_DebugMode)
	    '地区セレクトボックスを利用
	    Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
	    '地区検索レイヤーを利用
	    Call csIncludeChikuSearchHeader_Param(False, apblnConst_DebugMode)
    End If

    '部門セレクトボックスを利用
    Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
    '仕入先セレクトボックスを利用
    Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
    '配送パターンセレクトボックスを利用
    Call csIncludeShiiresakiHaisouPatternSelectHeader_Param("idHaisouPatternSelector", apblnConst_DebugMode)

	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

var xRetFlg
var winShiireDenpyo
var apAjaxFlag = false;

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){

    //ﾒﾆｭｰに戻るボタン押下
    $("#imgBackToMenu").removeAttr("onclick");  //共通関数でセットされるonclickを削除
	$("#imgBackToMenu").click(function () {
        if(confirm('<%= Replace(MSG_COMF001, "{0}", P_CON_TITLE_BROWSER) %>')==false) {
		    return;
        }
	    //検品指定済み明細チェック
        if(afCheckKenpinShitei() == false){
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
	    //検品指定済み明細チェック
        if(afCheckKenpinShitei() == false){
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
				csSetCookie("rdoHyojiKubun",$("input[name=rdoHyojiKubun]:checked").val());
				csSetCookie("rdoSuryoKubun",$("input[name=rdoSuryoKubun]:checked").val());
				// 検索実行
				asMeisaiSearch(1);
				break;

			case "imgCmdKenpin":	// 『検品処理』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 検品指定件数が０件の場合、処理終了
	            if(afCountCheckBox() == 0 && $("#hidKenpinTaishoCnt").val() == 0){
		            alert("1件以上検品指定をチェックしてください");
		            break;
                }

                //検品処理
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
        	        winShiireDenpyo = window.open('','winShiireDenpyo','Width=1200,Height=800,toolbar=no,menubar=no,scrollbars=yes,status=no,location=no,resizable=yes');
				<%End If %>

				// 伝票検索実行
				asDenpyoSearch();
				break;
			case "imgCmdData":	// 『データ出力』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				//データ出力処理
				asDataOutput();		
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

	//伝票番号のラジオボタン変更時処理
	$("input[name=rdoDenpyoNum]").click(asChangeDenpyoNumMethod);

	if($("#hidSoftMeritFlg").val()  == <% cwStr(P_CON_SOFT_MERIT_FLG_ON) %>) {
        <%' 発注書兼納品書No.ラジオボタン変更時処理'%>
        $("input[name=rdoHacchushoNum]").change(asChangeHacchushoNumShiteiMethod);
	    <%' 表示方法ラジオボタン変更時処理'%>
    	$("input[name=rdoHyojiKubun]").change(asChangeHyojiKubunMethod);
    }

    <%' 業態、地区セレクト⇒店舗セレクトの連動処理（親が２つの場合は共通処理での連動不可のため個別実装）%>
    <%If apstrWkComType <> CON_TENPO Then%>
        <%' 業態セレクト変更⇒店舗セレクト再描画 %>
        $("#idGyotaiSelector").live("change", function(){asLoadTenpoSelect(false);})
	    <%' 地区セレクト変更⇒店舗セレクト再描画 %>
        $("#idChikuSelector").live("change", function(){asLoadTenpoSelect(false);})
    <%End If%>

    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //PC端末
	    // コマンドボタンの表示制御
	    $("img[name=imgCmdSearch]").css("display", "block");
	    $("img[name=imgCmdKenpin]").css("display", "block");
	    $("img[name=imgCmdData]").css("display", "block");
	    $("img[name=imgNouhinMeisaisho]").css("display", "block");
	    // コマンド部の横幅調整
	    csSetCommandWidth();
    	
        //検索条件入力部表示化
	    asSetKensakuDisplay(0);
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
    		
		    // 検索実行
		    asMeisaiSearch(1);
        });

    <%End If %>
	
	// divJyoken内要素の表示制御
	asReset(false);

    <%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
        // 検索実行
        asMeisaiSearch(0);
    <%End If %>

})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asLoadTenpoSelect
'*	機能概要    : 店舗セレクトの再描画処理
'*	引数        : isRetry：リトライフラグ
'*	備考        : 無し
'*  更新履歴　  : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
%>
var apTenpoSelectLoadingFlag = false;
function asLoadTenpoSelect(isRetry) {
    <%' 店舗セレクトの２重描画指示を防ぐ（リトライ時はフラグを無視） %>
    if ((isRetry == false) && apTenpoSelectLoadingFlag) {return;}
    apTenpoSelectLoadingFlag = true;

    <%' 業態、地区の両方のセレクトボックスの描画が終わってる場合のみ店舗セレクトボックスの描画を許可する（業態、地区セレクトが未描画の場合は少し待つ） %>
    if ($("#idGyotaiSelector").children('option').length == 0 || $("#idChikuSelector").children('option').length == 0) {
        setTimeout(function(){asLoadTenpoSelect(true);}, 200);
        return;
    }

    <%' 店舗セレクトの描画を実施 %>
    cfLoadSelect_idTenpoSelector();

    apTenpoSelectLoadingFlag = false;
}

<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'*              : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************
%>
function asReset(vResetFlg) {
    
    if (vResetFlg) {
	    //入力リセット押下時
		frmKensaku.reset();
        <%If apstrWkComType <> CON_TENPO Then %>
        <%' 店舗セレクト再描画 %>
        asLoadTenpoSelect(false);
        <%End If %>
        $("#idShiiresakiSelector").change();
	}

    afGetYoubi();

	<%' Cookie値で初期化 %>
	var xValue;

	<%' 表示件数 %>
	xValue = asGetCookieWithDefault("selKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	$("#idSelKensu").val(xValue);
    <%' 表示方法'%>
    xValue = asGetCookieWithDefault("rdoHyojiKubun", "<%= P_CON_HYOJI_KUBUN_HACCHUSHO_TANI %>");
    $("#rdoHyojiKubun_" + xValue).attr("checked",true);
    <%' 数量表示'%>
    xValue = asGetCookieWithDefault("rdoSuryoKubun", "<%= P_CON_SURYO_KUBUN_TANKA_TANI %>");
    $("#rdoSuryoKubun_" + xValue).attr("checked",true);

	//伝票番号のラジオボタン変更時処理
    asChangeDenpyoNumMethod();

    if($("#hidSoftMeritFlg").val() == <% cwStr(P_CON_SOFT_MERIT_FLG_ON) %>) {
        <%' 発注書兼納品書No.ラジオボタン変更時処理'%>
        asChangeHacchushoNumShiteiMethod();
        <%' 表示方法ラジオボタン変更時処理'%>
        asChangeHyojiKubunMethod();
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
'*	引数        : vFlg 0:検索実行 2:伝票表示
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function asCheckInput(vFlg){

    var xDenpyoNo
    var xTempArray
    
    //---------------------------------------------------
    //仕入年月日(年月日が全て空白の場合は指定なしの為チェックしない)
    //---------------------------------------------------
    if($("#idSelYear").val() != "" || $("#idSelMonth").val() != "" || $("#idSelDay").val() != ""){
        if (vFlg == 0){
	        //全角文字から半角文字へ変換
	        cfConvertToHankaku_ById("idSelYear");
        	
	        //数値チェック
	        if (!cfValidateIsNumeric_ById("idSelYear")){ return false; }
        	
	        //最小年・最大年のチェック
	        if (!cfValidateYearRange_ById("idSelYear")){ return false; }
        	
	        //日付の妥当性チェック
	        if (!cfValidateIsDate_ById("idSelYear","idSelMonth","idSelDay")) {return false;}
        }
    }
    if ($("#hidSoftMeritFlg").val() == <% cwStr(P_CON_SOFT_MERIT_FLG_ON) %>) {
        //---------------------------------------------------
        //備考チェック
        //---------------------------------------------------
        //不正文字チェック
        cfValidateSQL_ById("idBiko");

        //桁数チェック
        if(!cfValidateZenkakuLength_ById("idBiko", 100)) {
            return false;
        }

        //---------------------------------------------------
        //発注書兼納品書No.チェック
        //---------------------------------------------------
        var xHacchushoNumShiteiMethod = $("input[name=rdoHacchushoNum]:checked").val();
        switch (xHacchushoNumShiteiMethod) {
            case "<% cwStr(P_CON_HACCHUSHO_NUM_SITEI) %>":
                //値指定
                //全角文字から半角文字へ変換
                cfConvertToHankaku_ById("idHacchushoNum");
        	
                //数値チェック
                if (!cfValidateIsNumeric_ById("idHacchushoNum")){ return false; }
                break;
            case "<% cwStr(P_CON_HACCHUSHO_NUM_MULTI) %>":
                //複数指定
                //全角文字から半角文字へ変換
                cfConvertToHankaku_ById("idHacchushoNumList");

                var xHacchushoNumCsv = $("#idHacchushoNumList").val();
                xHacchushoNumCsv = xHacchushoNumCsv.replace(/\r\n/g, ",");
                xHacchushoNumCsv = xHacchushoNumCsv.replace(/\r/g, ",");
                xHacchushoNumCsv = xHacchushoNumCsv.replace(/\n/g, ",");
                xHacchushoNumCsv = xHacchushoNumCsv.replace(/,,/g, ",");	
                $("#idHacchushoNumListChk").val(xHacchushoNumCsv.replace(/,/g,""));
                var xHacchushoNum = xHacchushoNumCsv.split(",");
                xHacchushoNum = $.grep(xHacchushoNum, function(e){return e !== "";});
                //数値チェック
                if (!cfValidateIsNumeric_ById("idHacchushoNumListChk")){ return false; }
                
                for (var xIdx = 0; xIdx < xHacchushoNum.length ; xIdx++) {
                    if (xHacchushoNum[xIdx].length > 12) {
                        alert("発注書兼納品書番号は半角12文字で入力してください。");
                        csFocus($("#idHacchushoNumList"));
                        return false;
                    }
                }

                break;
        }

    } else {
        //---------------------------------------------------
        //伝票番号(検索実行・伝票表示の場合のみ)
        //---------------------------------------------------
        if (vFlg == 0 || vFlg == 2){
            if (vFlg == 2){
                //伝票表示の場合
                if ($("#idDenpyoNo_From").val() == ""){
                    //必須チェック
                    alert("伝票番号を入力してください。");
                    $("#idDenpyoNo_From").focus();
                    return false;
                }
                //全角文字から半角文字へ変換
                cfConvertToHankaku_ById("idDenpyoNo_From");

                //数値チェック
                if (cfValidateIsCode_ById("idDenpyoNo_From",1)==false){return false;}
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
    }

}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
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
'*	JS関数名    : afGetYoubi
'*	機能概要    : 仕入年月日の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubi() {
    cfSetWeekdayName_ById("idSelYear", "idSelMonth", "idSelDay","idYoubi")
}

<%
'************************************************************************
'*	JS関数名    : afShiteinashi
'*	機能概要    : 仕入年月日を空白にする
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
%>
function afShiteinashi() {
    $("#idSelYear").val("");
    $("#idSelMonth").val("");
    $("#idSelDay").val("");
    afGetYoubi();
}

<%
'************************************************************************
'*	JS関数名    : asChangeDenpyoNumMethod
'*	機能概要    : 伝票番号の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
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
'*	JS関数名    : asChangeHyojiKubunMethod
'*	機能概要    : 表示方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発  by 末永
'************************************************************************
%>
function asChangeHyojiKubunMethod() {
    var xHyojiKubunMethod = $("input[name=rdoHyojiKubun]:checked").val();

    switch (xHyojiKubunMethod) {
	
        //【発注書兼納品書No.単位】
        case "<%= P_CON_HYOJI_KUBUN_HACCHUSHO_TANI %>":

            $("input[name=rdoSuryoKubun]").prop("disabled", true);
            break;
		
        //【明細単位】
        case "<%= P_CON_HYOJI_KUBUN_MEISAI_TANI %>": 

            $("input[name=rdoSuryoKubun]").prop("disabled", false);
            break;
    }

}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : vInitFlg(0:初期表示 1:検索実行)
'*	備考        : 無し
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
%>
function asMeisaiSearch(vInitFlg) {

    var xShiireDate
    var xChkIzenflg
    var xDenpyoValues
    var xHacchushoNumCsv
    var xBikou

    //検索実行時は検品指定にチェックがあるか判定
	if(vInitFlg == 1){
	    if(afCountCheckBox() != 0 || ($("#hidKenpinTaishoCnt").val() != 0 && $("#hidKenpinTaishoCnt").val() != undefined)){
		    if (confirm("検品指定されているデータがありますが、キャンセルしてよろしいですか？")==false) {
			    return false;
		    }
        }
	}
	
	//-- 仕入年月日(日付指定なしの場合は"0/0/0"を設定)
    if($("#idSelYear").val() == "" || $("#idSelMonth").val() == "" || $("#idSelDay").val() == ""){
	    xShiireDate = "0/0/0"
    }else{
        xShiireDate = $("#idSelYear").val() + "/" + $("#idSelMonth").val() + "/" + $("#idSelDay").val();
    }
    
    //"以前を含む"チェック
	if($("#idchkIzen").attr("checked")){
	    xChkIzenflg = 1
	}else{
	    xChkIzenflg = 0
	}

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

    if ($("input[name=rdoHacchushoNum]:checked").val() == <%=P_CON_HACCHUSHO_NUM_MULTI %>) {
        xHacchushoNumCsv = $("#idHacchushoNumList").val();
        xHacchushoNumCsv = xHacchushoNumCsv.replace(/\r\n/g, ",");
        xHacchushoNumCsv = xHacchushoNumCsv.replace(/\r/g, ",");
        xHacchushoNumCsv = xHacchushoNumCsv.replace(/\n/g, ",");
        xHacchushoNumCsv = xHacchushoNumCsv.replace(",,", ",");	
    }else{
        xHacchushoNumCsv = "";
    }

    if ($("#hidSoftMeritFlg").val()  == <% cwStr(P_CON_SOFT_MERIT_FLG_ON) %> && $("#idBiko").val() != "") {
        xBikou = afAjaxSearch_EscapeSJIS($("#idBiko").val());
    }else{
        xBikou = "";
    }

    if (vInitFlg == 0 && "<% = apintJidouKensakuFlg %>"  == "<% = P_CON_JIDOU_KENSAKU_FLG_OFF%>" && "<% = apstrWkComType %>" == "<% = CON_HONBU %>") {
        // 自動検索を行わない
        asSetKensakuDisplay(1);
        $("img[name=imgCmdKenpin]").css("display", "none");
        return true;
    }else{
        //ajaxWait画像を表示
        afAjaxWaitShow()
    }

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	if(vInitFlg == 0){
	    //初期表示
	    var xDataMap = {
		      strLogName            : "<% = apstrLogName %>"
            , strKitenDay		    : $("#idSelect_Common_KitenDay").val()
            , intFcMode             : "<% = apintFcMode %>"
            , intShukka             : $("input[name=rdoShukka]:checked").val()
		    , intDenpyo             : $("input[name=rdoDenpyo]:checked").val()
		    , strShiireDate         : xShiireDate
		    , IntIzenflg            : xChkIzenflg
		    , intGyotai             : 0
		    , intChiku              : 0
		    , intTenpo              : 0
		    , intBumon              : 0
		    , lngShiireSaki         : 0
		    , intHaiso              : -999
            , intDenpyoFlg          : $("input[name=rdoDenpyoNum]:checked").val()
            , lngDenpyoNo_From      : $("#idDenpyoNo_From" ).val()
            , lngDenpyoNo_To        : $("#idDenpyoNo_To" ).val()
            , strDenpyoNo           : xDenpyoValues
		    , intTekiyo             : $("input[name=rdoTekiyo]:checked").val()
		    , intBiko               : $("input[name=rdoBiko]:checked").val()
		    , intHacchu             : $("input[name=rdoHacchu]:checked").val()
		    , intTekiyoFlg          : $("#hidTekiyoFlg" ).val()
		    , intBikoFlg            : $("#hidBikoFlg" ).val()
            , lngDispPage			: 1
            , lngMeisaiDispCnt		: $("#idSelKensu" ).val()
            , intShoriMode          : 0
		    , intDataButtonFlg		:"<% = apintDataButtonFlg %>"  
            , lngSoftMeritFlg       : $("#hidSoftMeritFlg").val()
            , lngHacchushoNum       : $("#idHacchushoNum").val()
            , strHacchushoNumCsv    : xHacchushoNumCsv
            , lngHacchushoNumKubun  : $("input[name=rdoHacchushoNum]:checked").val()
            , lngBikoKubun          : $("input[name=rdoBikoKubun]:checked").val()
            , strBiko               : xBikou
            , lngHyojiKubun         : $("input[name=rdoHyojiKubun]:checked").val()
            , lngSuryoKubun         : $("input[name=rdoSuryoKubun]:checked").val()
	    }
    }else{
	    //検索実行
	    var xDataMap = {
		      strLogName            : "<% = apstrLogName %>"
            , strKitenDay		    : $("#idSelect_Common_KitenDay").val()
            , intFcMode             : "<% = apintFcMode %>"
            , intShukka             : $("input[name=rdoShukka]:checked").val()
		    , intDenpyo             : $("input[name=rdoDenpyo]:checked").val()
		    , strShiireDate         : xShiireDate
		    , IntIzenflg            : xChkIzenflg
		    , intGyotai             : $("#idGyotaiSelector" ).val()
		    , strGyotaiNm           : afAjaxSearch_EscapeSJIS($("#idGyotaiSelector option:selected" ).text())
		    , intChiku              : $("#idChikuSelector" ).val()
		    , strChikuNm            : afAjaxSearch_EscapeSJIS($("#idChikuSelector option:selected" ).text())
		    , intTenpo              : $("#idTenpoSelector" ).val()
		    , intBumon              : $("#idBumonSelector" ).val()
		    , strBumonNm            : afAjaxSearch_EscapeSJIS($("#idBumonSelector option:selected" ).text())
		    , lngShiireSaki         : $("#idShiiresakiSelector" ).val()
		    , strShiireSakiNm       : afAjaxSearch_EscapeSJIS($("#idShiiresakiSelector option:selected" ).text())
		    , intHaiso              : $("#idHaisouPatternSelector" ).val()
		    , strHaisoNm            : afAjaxSearch_EscapeSJIS($("#idHaisouPatternSelector option:selected" ).text())
            , intDenpyoFlg          : $("input[name=rdoDenpyoNum]:checked").val()
            , lngDenpyoNo_From      : $("#idDenpyoNo_From" ).val()
            , lngDenpyoNo_To        : $("#idDenpyoNo_To" ).val()
            , strDenpyoNo           : xDenpyoValues
		    , intTekiyo             : $("input[name=rdoTekiyo]:checked").val()
		    , intBiko               : $("input[name=rdoBiko]:checked").val()
		    , intHacchu             : $("input[name=rdoHacchu]:checked").val()
		    , intTekiyoFlg          : $("#hidTekiyoFlg" ).val()
		    , intBikoFlg            : $("#hidBikoFlg" ).val()
            , lngDispPage			: 1
            , lngMeisaiDispCnt		: $("#idSelKensu" ).val()
            , intShoriMode          : 0
		    , intDataButtonFlg		:"<% = apintDataButtonFlg %>"     
            , lngSoftMeritFlg       : $("#hidSoftMeritFlg").val()
            , lngHacchushoNum       : $("#idHacchushoNum").val()
            , strHacchushoNumCsv    : xHacchushoNumCsv
            , lngHacchushoNumKubun  : $("input[name=rdoHacchushoNum]:checked").val()
            , lngBikoKubun          : $("input[name=rdoBikoKubun]:checked").val()
            , strBiko               : xBikou
            , lngHyojiKubun         : $("input[name=rdoHyojiKubun]:checked").val()
            , lngSuryoKubun         : $("input[name=rdoSuryoKubun]:checked").val()            
	    }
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
'*  更新履歴    : Rev 14.1.6 新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev.17.4.27  No.17_013 タイムアウト・内部エラー改善  by 西野
'*              : Rev.17.8.21 【保守対応】発注差異で絞込時の金額誤り、検品指定時のページ遷移と検品処理において選択した明細が一部無視される不具合対応 （ソフメリ時）（help-1395）by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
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
    var xBikou = "";
    var xIdx;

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
	case "imgSelectAll":
        xPageHoukou = 1;
		xRcdNumber = $("#selMeisaiDispCnt").val() * (xDispPage - 2);
		xShoriMode = 3;
		break;
	case "imgSelectAllCancel":
        xPageHoukou = 1;
		xRcdNumber = $("#selMeisaiDispCnt").val() * (xDispPage - 2);
		xShoriMode = 2;
		break;
	case "idCmdKenpin":
		xDispPage = 1;						//-- 先頭ページ
		xShoriMode = 4;
		break;
	case "hidRcdNumber":    //仕入伝票画面で検品処理後
        xPageHoukou = 1;
		xRcdNumber = $("#selMeisaiDispCnt").val() * (xDispPage - 2);
		xShoriMode = 6;
		break;
	}
	
	var xChkDenpyoNo    = new Array();   //検品指定されている伝票番号
	var xDispDenpyoNo   = new Array();   //画面に表示されている伝票番号
	var xDispNohinshoNo = new Array();   //画面に表示されている発注書兼納品書番号
	var xChkGyoNo = new Array();        //検品指定されている伝票番号の行番号
	var xDispGyoNo = new Array();       //画面に表示されている伝票番号の行番号

	var xKenpinChk = new Array();
	var xHacchuSuryo = new Array();
    var xShiireSuryo = new Array();
    var xShiireKingaku = new Array();
    var xTenpoShiireKingaku = new Array();
    var xTeikyoJikanCd = new Array();
    var xJisshibi = new Array();
    var xShokushuName = new Array();
    var xRyoriName = new Array();
    var xDenpyoNum = new Array();
    var xGyoNum = new Array();


    if ($("#hidSoftMeritFlg").val()  == '<% cwStr(P_CON_SOFT_MERIT_FLG_ON) %>' ) {
        if ($("#hidHyojiKubun").val() == '<% cwStr(P_CON_HYOJI_KUBUN_MEISAI_TANI) %>') {

            if ($("#hidBikoText").val() != "" || $("#hidBikoText").val() != undefined) {
                xBikou = afAjaxSearch_EscapeSJIS($("#hidBikoText").val());
            }

            for (var xIdx = 0; xIdx < $("#hidMeisaiCount").val() ; xIdx++) {
                //-【仕入数量】-----------------------------------------
                //空の時は"0.000"をセット
                if($("#txtShiireSuryo_" + xIdx).val() == ""){
                    $("#txtShiireSuryo_" + xIdx).val("0");
                    $("#hidShiireSuryo_" + xIdx).val("0.000");
                }
                //チェックボックスのON/OFFチェック
                if ($("#idchkKenpin_" + xIdx).attr("checked") == true) {
                    if ($("#hidHacchubi_" + xIdx).val() == "") {
                        if ($("#hidSuryoKubun").val() == '<% cwStr(P_CON_SURYO_KUBUN_HACCHU_TANI) %>') {
                            <%'発注数量チェック'%>
                            <%'数値チェック'%>
                            var $xHacchu = $("#hidHacchuSuryo_" + xIdx);
                            if (!cfValidateIsNumeric2_jQueryObj($xHacchu, 7, 3)) {
                                $xHacchu = $("#txtHacchuSuryo_" + xIdx);
                                csFocus($xHacchu);
                                return false;
                            }
                            <% '負数チェック(伝票区分が1の場合のみ)' %>
                            if ($("#hidDenpyoKbn_" + xIdx).val() == "1") {
                                if (!cfValidateMinus_jQueryObj($xHacchu)) {
                                    $xHacchu = $("#txtHacchuSuryo_" + xIdx);
                                    csFocus($xHacchu);
                                    return false;
                                }
                            }
                        } else {
                            <%'仕入数量チェック'%>
                            <%'数値チェック'%>
                            var $xSuryo = $("#hidShiireSuryo_" + xIdx);
                            if (!cfValidateIsNumeric2_jQueryObj($xSuryo, 7, 3)) {
                                $xSuryo = $("#txtShiireSuryo_" + xIdx);
                                csFocus($xSuryo);
                                return false;
                            }
                            <% '負数チェック(伝票区分が1の場合のみ)' %>
                            if ($("#hidDenpyoKbn_" + xIdx).val() == "1") {
                                if (!cfValidateMinus_jQueryObj($xSuryo)) {
                                    $xSuryo = $("#txtShiireSuryo_" + xIdx);
                                    csFocus($xSuryo);
                                    return false;
                                }
                            }
                        }
                        <%'食種名チェック'%>
                        <%'食種SQLチェック'%>
                        var $xShokushuName = $("#txtShokushu_" + xIdx);
                        if ($xShokushuName.val() != "") {
                            cfValidateSQL_jQueryObj($xShokushuName);	
                        }
                        <%'食種文字数チェック'%>
                        if (!cfValidateZenkakuLength_jQueryObj($xShokushuName,30)) {
                            csFocus($xShokushuName);
                            return false;
                        }

                        <%'料理名チェック'%>
                        <%'料理名SQLチェック'%>
                        var $xRyoriName = $("#txtRyori_" + xIdx);
                        if ($xRyoriName.val() != "") {
                            cfValidateSQL_jQueryObj($xRyoriName);	
                        }
                        <%'料理名文字数チェック'%>
                        if (!cfValidateZenkakuLength_jQueryObj($xRyoriName,60)) {
                            csFocus($xRyoriName);
                            return false;
                        }
                    }


                    xChkDenpyoNo.push($("#idchkKenpin_" + xIdx).val());
                    xChkGyoNo.push($("#hidGyoNum_" + xIdx).val());
                }
                xDispDenpyoNo.push($("#idchkKenpin_" + xIdx).val());
                xDispGyoNo.push($("#hidGyoNum_" + xIdx).val());

                <%'検品選択チェック'%>
                if ($("#idchkKenpin_" + xIdx).attr("checked") == true) {
                    xKenpinChk.push(1);
                } else {
                    xKenpinChk.push(0);
                }

    
                <%'発注数量'%>
                xHacchuSuryo.push($("#hidHacchuSuryo_" + xIdx).val());
                <%'仕入数量'%>
                xShiireSuryo.push($("#hidShiireSuryo_" + xIdx).val());
                <%'仕入金額'%>
                xShiireKingaku.push($("#hidShiireKingaku_" + xIdx).val());
                <%'店舗仕入金額'%>
                xTenpoShiireKingaku.push($("#hidTenpoShiireKingaku_" + xIdx).val());
                <%'提供時間CD'%>
                xTeikyoJikanCd.push($("#selTeikyoJikanCd_" + xIdx).val());
                <%'実施日'%>
                xJisshibi.push($("#hidJisshibi_" + xIdx).val());
                <%'食種名'%>
                xShokushuName.push($("#txtShokushu_" + xIdx).val());
                <%'料理名'%>
                xRyoriName.push($("#txtRyori_" + xIdx).val());
                <%'伝票番号'%>
                xDenpyoNum.push($("#hidDenpyoNum_" + xIdx).val());
                <%'行番号'%>
                xGyoNum.push($("#hidGyoNum_" + xIdx).val());
            }
        } else {
            xIdx = 0;
            for (var xIdx = 0; xIdx < $("#hidMeisaiCount").val() ; xIdx++) {
                if ($("#idchkKenpin_" + xIdx).attr("checked") == true){
                    xChkDenpyoNo.push($("#idchkKenpin_" + xIdx).val());
                    xChkGyoNo.push($("#hidGyoNum_" + xIdx).val());
                    if ($("#hidHyojiKubun").val() == '<% cwStr(P_CON_HYOJI_KUBUN_HACCHUSHO_TANI) %>') {
                        xDenpyoNum.push($("#hidDenpyoNum_" + xIdx).val());
                        
                    }
                }
                xDispNohinshoNo.push($("#idchkKenpin_" + xIdx).val());
                xDispDenpyoNo.push($("#hidDenpyoNum_" + xIdx).val());
                xDispGyoNo.push($("#hidGyoNum_" + xIdx).val());

            }
        }
    } else {
        //チェックボックスのON/OFFチェック
        $("input[name='chkKenpin']").each(function(){
            if ($(this).attr("checked") == true){
                xChkDenpyoNo.push($(this).val());
            }
            xDispDenpyoNo.push($(this).val());
        });
    
        //非活性ボタンチェック
        $("input[name='hidKenpin']").each(function(){
            xDispDenpyoNo.push($(this).val());
        });
        
    }

	// ajaxWait画像を表示
	afAjaxWaitShow();

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName            : "<% = apstrLogName %>"
		, strSysDate            : $("#hidSysDate").val()
        , strKitenDay		    : $("#hidKitenDay").val()
        , intFcMode             : "<% = apintFcMode %>"
        , intShukka             : $("#hidShukka" ).val()
		, intDenpyo             : $("#hidDenpyo" ).val()
		, strShiireDate         : $("#hidShiireDate").val()
		, IntIzenflg            : $("#hidIzenflg" ).val()
		, intGyotai             : $("#hidGyotai" ).val()
		, strGyotaiNm           : afAjaxSearch_EscapeSJIS($("#hidGyotaiNm" ).val())
		, intChiku              : $("#hidChiku" ).val()
		, strChikuNm            : afAjaxSearch_EscapeSJIS($("#hidChikuNm").val())
		, intTenpo              : $("#hidTenpo" ).val()
		, intBumon              : $("#hidBumon" ).val()
		, strBumonNm            : afAjaxSearch_EscapeSJIS($("#hidBumonNm" ).val())
		, lngShiireSaki         : $("#hidShiiresaki" ).val()
		, strShiireSakiNm       : afAjaxSearch_EscapeSJIS($("#hidShiiresakiNm").val())
		, intHaiso              : $("#hidHaiso" ).val()
		, strHaisoNm            : afAjaxSearch_EscapeSJIS($("#hidHaisoNm" ).val())
        , intDenpyoFlg          : $("#hidDenpyoFlg" ).val()
        , lngDenpyoNo_From      : $("#hidDenpyoBango_From" ).val()
        , lngDenpyoNo_To        : $("#hidDenpyoBango_To" ).val()
        , strDenpyoNo           : $("#hidDenpyoBango").val()
		, intTekiyo             : $("#hidTekiyo").val()
		, intBiko               : $("#hidBiko").val()
		, intHacchu             : $("#hidHacchu").val()
		, intTekiyoFlg          : $("#hidTekiyoKbn").val()
		, intBikoFlg            : $("#hidBikoKbn").val()
        , lngDispPage			: xDispPage
        , lngMeisaiDispCnt		: $("#selMeisaiDispCnt" ).val()
        , intPageHoukou		    : xPageHoukou
        , intRcdNumber		    : xRcdNumber
        , intShoriMode          : xShoriMode
        , strChkDenpyoNo        : xChkDenpyoNo.join(",")
        , strDispDenpyoNo       : xDispDenpyoNo.join(",")
        , strDispNohinshoNo     : xDispNohinshoNo.join(",")
        , lngSoftMeritFlg       : $("#hidSoftMeritFlg").val()
        , lngHacchushoNum       : $("#hidHacchushoNum").val()
        , lngBikoKubun          : $("#hidBikoKubun").val()
        , strBiko               : xBikou
        , lngHyojiKubun         : $("#hidHyojiKubun").val()
        , lngSuryoKubun         : $("#hidSuryoKubun").val()
        , lngMeisaiCnt          : $("#hidMeisaiCount").val()
        , strKenpinChk          : xKenpinChk.join(",")
        , strHacchuSuryo        : xHacchuSuryo.join(",")
        , strShiireSuryo        : xShiireSuryo.join(",")
        , strShiireKingaku      : xShiireKingaku.join(",")
        , strTenpoShiireKingaku : xTenpoShiireKingaku.join(",")
        , strTeikyoJikanCd      : xTeikyoJikanCd.join(",")
        , strJisshibi           : xJisshibi.join(",")
        , strShokushuName       : afAjaxSearch_EscapeSJIS(xShokushuName.join(","))
        , strRyoriName          : afAjaxSearch_EscapeSJIS(xRyoriName.join(","))
        , strDenpyoNum          : xDenpyoNum.join(",")
        , strGyoNum             : xGyoNum.join(",")
        , strChkGyoNo           : xChkGyoNo.join(",")
        , strDispGyoNo          : xDispGyoNo.join(",")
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
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
%>
function asMeisaiDisplay(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiDisplay"
        ,url        : "../tsf030/meisai_ajax_search.asp"
        ,data       : vDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            $("img[name=imgCmdKenpin]").css("display", "none");
            switch (responseText) {
            case 'err': // エラー
                afShowMessage("<%= MSG_ERR057%>");
                break;
            case 'err_retry': // エラー(リトライ可)
                afShowMessage("<%= MSG_ERR001%>");
                break;
            case 'data_none':   // 検索データ無し
                afShowMessage("<%= MSG_INF007%>");
                break;
            case 'count_over':  // 検品件数オーバー
                afShowMessage("処理対象件数が多すぎます<br>条件を絞り込んで対象件数を減らして処理を行ってください");
                break;
            case 'insert_count_over':  // 登録件数オーバー
                afShowMessage("表示件数が、" + <% = P_CON_MAX_MEISAI_DATA_NUM %> + "件を超えました。<br>条件を絞って検索からやり直してください。");
                break;
            default:    // 正常終了
                if ($("#hidIsanFlg").val() == "1") {
                    var xIsanHacchushoListCsv = $("#hidIsanHacchushoList").val();
                    var xIsanDenpyoListCsv = $("#hidIsanDenpyoList").val();

                    var xIsanHacchushoList = xIsanHacchushoListCsv.split(",");
                    var xIsanDenpyoList = xIsanDenpyoListCsv.split(",");
                    var xStrMessage = "違算が発生している為確定することができない伝票が存在します。<br>金額を確認してください。<br>";
                    for (xIdx = 0; xIdx < xIsanDenpyoList.length; xIdx++) {
                        xStrMessage = xStrMessage + "発注書兼納品書番号：" + xIsanHacchushoList[xIdx] + "　";
                        xStrMessage = xStrMessage + "伝票番号：" + xIsanDenpyoList[xIdx] + "<br>";
                    }
                    afShowMessage(xStrMessage);
                }
                // 明細Divを表示化
                $("#divMeisai").show();
                $("img[name=imgCmdKenpin]").css("display", "block");
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            $("img[name=imgCmdKenpin]").css("display", "none");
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
            
            if($("#hidSoftMeritFlg").val()  == <% cwStr(P_CON_SOFT_MERIT_FLG_OFF) %>) {
                //検品対象件数から画面表示されている検品指定件数を除く(各ボタン押下時のチェックのため)
                var xCnt = $("#hidKenpinTaishoCnt").val();
                $("#hidKenpinTaishoCnt").val(xCnt - afCountCheckBox());
            }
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
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
%>
function asDenpyoSearch() {

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName        : "<% = apstrLogName %>"
        , strKitenDay       : $("#idSelect_Common_KitenDay").val()
        , intFcMode         : "<% = apintFcMode %>"
        , lngDenpyoNo_From  : $("#idDenpyoNo_From" ).val()
        , intShoriMode      : 5
	}
	
    csAspitLoad({
         selector   : "#divDenpyo"
        ,name       : "asDenpyoSearch"
        ,url        : "../tsf030/meisai_ajax_search.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            $("#divDenpyo").hide();
            switch (responseText) {
            case 'err': // エラー
                //Close処理
                asCloseDenpyou();
                afShowMessage("<%= MSG_ERR057%>");
                break;
            case 'err_retry': // エラー(リトライ可)
                //Close処理
                asCloseDenpyou();
                afShowMessage("<%= MSG_ERR001%>");
                break;
            case 'data_none':   // 検索データ無し
                alert("対象伝票がありません。再度検索してください。");
                //Close処理
                asCloseDenpyou();
                $("#idDenpyoNo_From").focus();
                break;
            default:    // 正常終了
                // 仕入伝票画面をポップアップ表示
                $("#hidDenpyoNo").val($("#idDenpyoNo_From" ).val());
                $("#hidKigyoCdL").val("<%= aplngLogonKigyoCd%>");
                $("#hidPhaseL").val(1);
                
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
            $("#divDenpyo").hide();
            //Close処理
            asCloseDenpyou();
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divDenpyo").html(responseText);
            $("#divDenpyo").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            $("#divDenpyo").html("");
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*	JS関数名    : asDataOutput
'*	機能概要    : データ出力実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 15.1.6   新規作成 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
%>
var apstrCreateDate;
function asDataOutput () {
	apAjaxFlag = false;
	// ajaxWait画像を表示
	afAjaxWaitShow()

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません

    var xDataMap = {
         strLogName   : "<% = apstrLogName %>"
        ,intPatternCd : $("#hidPatternCd").val()
    };
    csAspitLoad({
         selector   : "#idDataOutputLayerMeisai"
        ,name       : "asDataOutput"
        ,url        : "../tsf030/data_output_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            if (responseText == "other") {
                alert("同店舗でデータ出力処理が行われています。\n時間をおいて処理を実行して下さい。");
            } else if (responseText == "error_retry") {
                alert("<%= Replace(MSG_ERR001, "<br>", "\n") %>");
            } else if (responseText == "error") {
                alert("<%= Replace(MSG_ERR057, "<br>", "\n") %>");
            } else {
                <%' レイヤーを表示 '%>
                afShowLayer("idDataOutputLayer");
                var xReloadShoriId = $("#hidDataOutputLayer_ReloadShoriId").val();
                apstrCreateDate = $("#hidCreateDate").val();
                if (xReloadShoriId != "0") {
                    <%' 5秒後にリロード '%>
                    setTimeout(function(){asjCheckDownloadProcess();}, 5000);
                }
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            alert("<%= Replace(MSG_ERR057, "<br>", "\n") %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            if (window.console) {
                window.console.log(responseText);
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asjCheckDownloadProcess
'*  機能概要    : ダウンロード処理進行のチェック
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
%>
function asjCheckDownloadProcess() {
	<%'Ajax処理中の場合処理を行わない%>
	if (apAjaxFlag) {
		return;
	}
	apAjaxFlag = true;
	var xDataMap = {
		 strSessionID		: "<% = Session.SessionId %>"
		,strCreateDate		: apstrCreateDate
	}
	<%'Ajax処理実行  timeoutの設定は3分%>
    csAspitAjaxJSON({
         name       : "asjCheckDownloadProcess"
        ,url        : "../tsf030/download_Check_Ajax.asp"
        ,timeoutmsec: 180000 //3 minute wait for download progress
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.status < 100) {
                <%'処理中 %>
                <%' 5秒後にリロード '%>
                setTimeout(function(){asjCheckDownloadProcess();}, 5000);
            } else {
                <%'処理終了 %>
                $("#status_0").hide();
                $("#status_" + json.status).show();
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            $("#status_0").hide();
            if (textStatus == "timeout") {
                <%'タイムアウト %>
                $("#status_8888").show();
            } else {
                <%'通信失敗 %>
                $("#status_999").show();
                <%  If apblnConst_DebugMode Then %>
                alert(jqXHR.responseText.substring(jqXHR.responseText.length - 1000));
                <%  End If %>
            }
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            apAjaxFlag = false;
        }
    });
}

// ====================================================
// 機能概要: 明細の伝票番号ﾘﾝｸ押下時、設定画面表示
// ====================================================
function asjSubmit(jDenpyoNo){
	//Close処理
	asCloseDenpyou();
	
	$("#hidDenpyoNo").val(jDenpyoNo);
	$("#hidKigyoCdL").val("<%= aplngLogonKigyoCd%>");
	$("#hidPhaseL").val(1);
	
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
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
%>
function asMeisaiDisplay_ST(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	//検索部非表示
	$("#divKensaku").hide();
	
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiDisplay_ST"
        ,url        : "../tsf030/meisai_ajax_search.asp"
        ,data       : vDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            // 一番上にScrollTopさせる
            $(window).scrollTop(0);
            switch (responseText) {
            case 'err':         // エラー
            case 'err_retry':   // エラー(リトライ可)
            case 'data_none':   // 検索データ無し
            case 'count_over':  // 検品件数オーバー
            case 'insert_count_over': //表示件数オーバー
                //ヘッダ生成
                $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
                $("#iddivCommand").html("");
                csAspitLoad({
                     selector   : "#iddivCommand"
                    ,name       : "asMeisaiDisplay_ST:success"
                    ,url        : "../tsf030/ajax_multidevice.asp"
                    ,data       : {Phase : <%= P_CON_PHASE_COMMAND2 %>}
                    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                }); //Ajax後処理無し
                switch (responseText) {
                case 'err':         // エラー
                    afShowMessage("<%= MSG_ERR057%>");
                    break;
                case 'err_retry':   // エラー(リトライ可)
                    afShowMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':   // 検索データ無し
                    afShowMessage("<%= MSG_INF007%>");
                    break;
                case 'count_over':  // 検品件数オーバー
                    afShowMessage("処理対象件数が多すぎます<br>条件を絞り込んで対象件数を減らして処理を行ってください");
                    break;
                case 'insert_count_over':  // 表示件数オーバー
                    afShowMessage("表示件数が、" + <% = P_CON_MAX_MEISAI_DATA_NUM %> + "件を超えました。<br>条件を絞って検索からやり直してください。");
                    break;
                }
                break;
            default:    // 正常終了
                //ヘッダ生成
                $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
                $("#iddivCommand").html("");
                csAspitLoad({
                     selector   : "#iddivCommand"
                    ,name       : "asMeisaiDisplay_ST:success"
                    ,url        : "../tsf030/ajax_multidevice.asp"
                    ,data       : {Phase : <%= P_CON_PHASE_COMMAND3 %>, intDataButtonFlg : "<% = apintDataButtonFlg %>"}
                    ,procid     : "<% cwStr(SESSION("PROCID")) %>"
                }); //Ajax後処理無し
                // 明細Divを表示化
                $("#divMeisai").show();
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 一番上にScrollTopさせる
            $(window).scrollTop(0);
            //ヘッダ生成
            $("#wrapper").css("padding-top", "<%=apstrPaddin_Top %>");
            $("#iddivCommand").html("");
            csAspitLoad({
                 selector   : "#iddivCommand"
                ,name       : "asMeisaiDisplay_ST:error"
                ,url        : "../tsf030/ajax_multidevice.asp"
                ,data       : {Phase : <%= P_CON_PHASE_COMMAND2 %>}
                ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            }); //Ajax後処理無し
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            //検品対象件数から画面表示されている検品指定件数を除く(各ボタン押下時のチェックのため)
            var xCnt = $("#hidKenpinTaishoCnt").val();
            $("#hidKenpinTaishoCnt").val(xCnt - afCountCheckBox());
            
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });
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
            if($(this).attr("disabled") == false) {
                jCount++;
            }
        }
    });

    return(jCount);
}

// ====================================================
// 機能概要: //検品指定済み明細チェック
// ====================================================
function afCheckKenpinShitei(){

    if(afCountCheckBox() != 0 || ($("#hidKenpinTaishoCnt").val() != 0 && $("#hidKenpinTaishoCnt").val() != undefined)){
	    if (confirm("検品指定されているデータがありますが、キャンセルしてよろしいですか？")==false) {
		    return false;
	    }
    }
    
    return true;
}

// ====================================================
// 機能概要: 全選択・全選択解除ボタン押下時処理
// ====================================================
function asChgAllChk(vObj){

    var xMsg;
    
	if (vObj.id == "imgSelectAll"){
		jMsg = "全明細を検品指定選択しますが、よろしいですか？"
	}else{
		jMsg = "全明細を検品指定選択解除しますが、よろしいですか？"
	}
	
	if (confirm(jMsg) == false){
	    return false;
	}

    afPageMove(vObj);
}

// ====================================================
// 機能概要: 検品ボタン押下時処理(ｽﾏﾎ・タブレット用)
// ====================================================
function asExeKenpin(vObj){

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);
	
	// 検品指定件数が０件の場合、処理終了
    if(afCountCheckBox() == 0 && $("#hidKenpinTaishoCnt").val() == 0){
        alert("1件以上検品指定をチェックしてください");
        return false;
    }

    //検品処理
    afPageMove(vObj);
}

// ====================================================
// 機能概要: 仕入伝票画面で検品処理後の画面リロード
// ====================================================
function asSubmit(){

    if($("#hidRcdNumber").val() != undefined){
        var xObj = document.getElementById("hidRcdNumber");

        //ページ遷移処理
        afPageMove(xObj);
    }

}

<%
'************************************************************************
'*  JS関数名    : asExeDataOutput
'*  機能概要    : データ出力押下処理(スマホ・タブレット用)
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*  更新履歴    : Rev 15.1.6   新規作成 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'************************************************************************
%>
function asExeDataOutput(){

	// 一番上にScrollTopさせる
	$(window).scrollTop(0);

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません

	var xDataMap = {strLogName : "<% = apstrLogName %>", intPatternCd : $("#hidPatternCd").val()}
    csAspitLoad({
         selector   : "#divResult"
        ,name       : "asExeDataOutput"
        ,url        : "../tsf030/data_output_ajax_multidevice.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#download_Check_Status").val()) {
                case "100":
                    alert("データ出力が完了しました。");
                    break;
                case "800":
                    alert("FTP送信に失敗しました。\n再送信を自動で行いますので、しばらくお待ち下さい。");
                    break;
                case "996":
                    alert("同店舗でデータ出力処理が行われています。\n時間をおいて処理を実行して下さい。");
                    break;
                case "997":
                    alert("出力件数が多すぎます。\n絞込条件を再入力してください。")
                    break;
                case "998":
                    alert("対象データは存在しませんでした。")
                    break;
                case "<%= G_CON_RESULT_CODE_NG_RETRY_POSSIBLE%>":
                    alert("<%= Replace(MSG_ERR001, "<br>", "\n") %>");
                    break;
                case "999":
                    alert("<%= Replace(MSG_ERR057, "<br>", "\n") %>");
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            alert("<%= Replace(MSG_ERR057, "<br>", "\n") %>");
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            if (window.console) {
                window.console.log(responseText);
            }
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });
}


<%'▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼計算処理▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<%
'************************************************************************
'*  JS関数名    : asCalculate
'*  機能概要    : 数量変更時計算処理
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function asCalculate(vIdx) {
    //format
    if(afShiireQuantityBlur(vIdx)){
        var ShiireQuantity	= $("input[name=hidShiireSuryo]").eq(vIdx).val();       //仕入数量
        var ShiireTanka 	= $("input[name=hidTanka]").eq(vIdx).val();       //仕入単価
        var ShiireTenpoTanka= $("input[name=hidTenpoTanka]").eq(vIdx).val();  //店舗仕入単価

        var GokeiKingaku = $("#hidGoukeiKingaku").val() - $("input[name=hidShiireKingaku]").eq(vIdx).val();    //総合計金額 - 変更前明細金額
        var xIdx = $("#hidSubHeaderIdx_" + vIdx).val();
        var SubHeaderGokeiKingaku = $("#hidSubHeaderGoukeiKingaku_" + xIdx).val() - $("input[name=hidShiireKingaku]").eq(vIdx).val();

        var TenpoGokeiKingaku = $("#hidGoukeiKingaku").val() - $("input[name=hidTenpoShiireKingaku]").eq(vIdx).val();    //店舗総合計金額 - 変更前店舗明細金額
        var xIdx = $("#hidSubHeaderIdx_" + vIdx).val();
        var SubHeaderTenpoGokeiKingaku = $("#hidSubHeaderTenpoGoukeiKingaku_" + xIdx).val() - $("input[name=hidTenpoShiireKingaku]").eq(vIdx).val();

        //【金額】計算
        afMeisaiKingakuKeisan(ShiireQuantity, ShiireTanka,vIdx);
        //【店舗金額】計算
        afMeisaiTenpoKingakuKeisan(ShiireQuantity,ShiireTenpoTanka,vIdx);

        //発注書兼納品書番号単位の合計金額を更新

        <% If  apstrWkComType <> CON_TENPO Then%>
        if ($("#hidSubHeaderTenpoKubun_" + xIdx).val() == "1") {
            $("#hidSubHeaderTenpoGoukeiKingaku_" + xIdx).val(SubHeaderTenpoGokeiKingaku + parseFloat($("input[name=hidTenpoShiireKingaku]").eq(vIdx).val()));
            $("#spanSubHeaderTenpoGoukeiKingaku_" + xIdx).html("店舗合計金額：" + cfChgNumToStr($("#hidSubHeaderTenpoGoukeiKingaku_" + xIdx).val(),1));
        }
        $("#hidSubHeaderGoukeiKingaku_" + xIdx).val(SubHeaderGokeiKingaku + parseFloat($("input[name=hidShiireKingaku]").eq(vIdx).val()));
        $("#spanSubHeaderGoukeiKingaku_" + xIdx).html("合計金額：" + cfChgNumToStr($("#hidSubHeaderGoukeiKingaku_" + xIdx).val(),1));
        $("#hidGoukeiKingaku").val(GokeiKingaku + parseFloat($("input[name=hidShiireKingaku]").eq(vIdx).val()));
        <% Else %>
        $("#hidSubHeaderTenpoGoukeiKingaku_" + xIdx).val(SubHeaderTenpoGokeiKingaku + parseFloat($("input[name=hidTenpoShiireKingaku]").eq(vIdx).val()));
        $("#spanSubHeaderTenpoGoukeiKingaku_" + xIdx).html("合計金額：" + cfChgNumToStr($("#hidSubHeaderTenpoGoukeiKingaku_" + xIdx).val(),1));
        $("#hidSubHeaderGoukeiKingaku_" + xIdx).val(SubHeaderTenpoGokeiKingaku + parseFloat($("input[name=hidShiireKingaku]").eq(vIdx).val()));
        $("#hidGoukeiKingaku").val(TenpoGokeiKingaku + parseFloat($("input[name=hidTenpoShiireKingaku]").eq(vIdx).val()));
        <% End If%>

        //金額の総合計を更新
        
        $("#spanGoukeiKingaku").html(cfChgNumToStr($("#hidGoukeiKingaku").val(),1));
    }
}

<%
'************************************************************************
'*	JS関数名    : afShiireQuantityBlur
'*	機能概要    : 仕入数量変換処理
'*	引数        : xIdx:Index
'*	備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function afShiireQuantityBlur(vIdx) {

    if ($("#hidSuryoKubun").val() == '<% cwStr(P_CON_SURYO_KUBUN_HACCHU_TANI) %>') {
        var HacchuQuantity = $("input[name=txtHacchuSuryo]").eq(vIdx).val();

        //「,」カンマを削除
        HacchuQuantity = new String(HacchuQuantity).replace(/,/g, "");

        //【発注数量】テキストボックスにセット
        $("input[name=txtHacchuSuryo]").eq(vIdx).val(HacchuQuantity);

        //--カンマ処理、小数3桁表示---------
        if(cfTextFormatNumber(frmMeisai.txtHacchuSuryo[vIdx],7,3,1) == false || HacchuQuantity == ""){
            $("input[name=hidHacchuSuryo]").eq(vIdx).val(HacchuQuantity);
            return false;}
	
        //テキストボックスの値を取得
        var HacchuQuantity = $("input[name=txtHacchuSuryo]").eq(vIdx).val()

        //「,」カンマを削除
        HacchuQuantity = new String(HacchuQuantity).replace(/,/g, "");

        $("input[name=hidHacchuSuryo]").eq(vIdx).val(parseFloat(HacchuQuantity));

        $("input[name=hidShiireSuryo]").eq(vIdx).val($("input[name=hidHacchuSuryo]").eq(vIdx).val() * $("input[name=hidSuryo]").eq(vIdx).val());
        

        cfTextFormatNumber(frmMeisai.hidShiireSuryo[vIdx],7,3,1)
    
        $("#spanShiireSuryo_" + vIdx).html($("input[name=hidShiireSuryo]").eq(vIdx).val());

        var ShiireQuantity = $("input[name=hidShiireSuryo]").eq(vIdx).val()

        //「,」カンマを削除
        ShiireQuantity = new String(ShiireQuantity).replace(/,/g, "");
        $("input[name=hidShiireSuryo]").eq(vIdx).val(parseFloat(ShiireQuantity));
    } else {


        //テキストボックスの値取得
        var ShiireQuantity = $("input[name=txtShiireSuryo]").eq(vIdx).val()

        //「,」カンマを削除
        ShiireQuantity = new String(ShiireQuantity).replace(/,/g, "");
	
        //【仕入数量】テキストボックスにセット
        $("input[name=txtShiireSuryo]").eq(vIdx).val(ShiireQuantity)
	
        //--カンマ処理、小数3桁表示---------
        if(cfTextFormatNumber(frmMeisai.txtShiireSuryo[vIdx],7,3,1) == false || ShiireQuantity == ""){
            $("input[name=hidShiireSuryo]").eq(vIdx).val(ShiireQuantity);
            return false;}
	
        //テキストボックスの値を取得
        var ShiireQuantity = $("input[name=txtShiireSuryo]").eq(vIdx).val()

        //「,」カンマを削除
        ShiireQuantity = new String(ShiireQuantity).replace(/,/g, "");

        $("input[name=hidShiireSuryo]").eq(vIdx).val(parseFloat(ShiireQuantity));
    }
    return true;
}


<%
'************************************************************************
'*	JS関数名    : afMeisaiKingakuKeisan
'*	機能概要    : 明細部金額計算処理
'*	引数        : vShiireQuantity:仕入数量、vShiireTanka:仕入単価、vIdx:Index
'*	備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function afMeisaiKingakuKeisan(vShiireQuantity, vShiireTanka,vIdx) {

    //【金額】
    var ShiireMoney = parseFloat(vShiireQuantity) * parseFloat(vShiireTanka);
    if ($("#hidDenpyoKbn_" + vIdx).val() == "1") {
        ShiireMoney = -1 * ShiireMoney;
    }
    ShiireMoney = afRounding(ShiireMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
    //【金額】隠し項目にセット
    $("input[name=hidShiireKingaku]").eq(vIdx).val(parseFloat(ShiireMoney));
	
    //【金額】表示
    ShiireMoney = cfChgNumToStr(ShiireMoney,1);	//３桁区切り
    $("span[name=spanKingaku]").eq(vIdx).text(ShiireMoney);

}

<%
'************************************************************************
'*	JS関数名    : afMeisaiTenpoKingakuKeisan
'*	機能概要    : 明細部店舗金額計算処理
'*	引数        : vShiireQuantity:仕入数量、vTenpoTanka:店舗単価、vIdx:Index
'*	備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function afMeisaiTenpoKingakuKeisan(vShiireQuantity,vTenpoTanka,vIdx) {
    if (($("input[name=hidFCKbn]").val() == "1" && $("input[name=hidTenpoFlg]").val() == "1" )|| $("input[name=hidTenpoFlg]").val() != "1"){

        //【店舗金額】
        var TenpoMoney = parseFloat(vShiireQuantity) * parseFloat(vTenpoTanka);
        if ($("#hidDenpyoKbn_" + vIdx).val() == "1") {
            TenpoMoney = -1 * TenpoMoney;
        }
        TenpoMoney = afRounding(TenpoMoney,Number($("input[name=hidGoukeiKubun]").val()),Number($("input[name=hidGoukeiKeta]").val()));
		
        //【店舗金額】隠し項目にセット
        $("input[name=hidTenpoShiireKingaku]").eq(vIdx).val(parseFloat(TenpoMoney));
		
        //【店舗金額】表示
        TenpoMoney = cfChgNumToStr(TenpoMoney,1);	//３桁区切り
        $("span[name=spanTenpoKingaku]").eq(vIdx).text(TenpoMoney);	

    }
}



<%'▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲計算処理▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲▲
'************************************************************************
'*	JS関数名    : afRounding
'*	機能概要    : 数値の丸め処理(マイナス考慮)
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function afRounding(xcurNumber,xintPtn,xintKeta){
    var xFugo   //符号
    var xResult
	
    if (xcurNumber>=0){
        xFugo=1;
    }else{
        xFugo=-1;
        xcurNumber=xcurNumber*(-1);
    }
    //丸め処理
    xResult = csRoundNumber(xcurNumber,xintPtn,xintKeta);
    if (xFugo!=1){xResult=xResult*(-1);}
	
    return(xResult)
}

function afGetIdx(xIdx){
    $("#hidIdx").val(xIdx);
}

<%
'************************************************************************
'*	JS関数名    : afGetJisshibi
'*	機能概要    : 実績日取得処理
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function afGetJisshibi() {
    var xYear;
    var xMonth;
    var xDay;
    
    xYear = $("#idSelYear_" + $("#hidIdx").val()).val();
    xMonth = "0" + $("#idSelMonth_" + $("#hidIdx").val()).val();
    xDay = "0" + $("#idSelDay_" + $("#hidIdx").val()).val();
    $("#txtJisshibi_" + $("#hidIdx").val()).html(xMonth.substring(1,3) + "/" + xDay.substring(1,3));
    $("#hidJisshibi_" + $("#hidIdx").val()).val(xYear + "/" + xMonth.substring(1,3) + "/" + xDay.substring(1,3));
}

<%'
'************************************************************************
'*  JS関数名    : asChangeHacchushoNumShiteiMethod
'*  機能概要    : 発注書兼納品書番号・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'************************************************************************
%>
function asChangeHacchushoNumShiteiMethod() {
    var xHacchushoNumShiteiMethod = $("input[name=rdoHacchushoNum]:checked").val();
    switch (xHacchushoNumShiteiMethod) {
        case "<% cwStr(P_CON_HACCHUSHO_NUM_SITEI) %>":
            //値指定
            $("#idHacchushoNumList").prop("disabled", true).addClass("txtDisabled");
            $("#idHacchushoNum").prop("disabled", false).removeClass("txtDisabled");

            $("#idHacchushoNumList").hide();
            $("#idHacchushoNum").show();
            break;
        case "<% cwStr(P_CON_HACCHUSHO_NUM_MULTI) %>":
            //複数指定
            $("#idHacchushoNum").prop("disabled", true).addClass("txtDisabled");
            $("#idHacchushoNumList").prop("disabled", false).removeClass("txtDisabled");

            $("#idHacchushoNum").hide();
            $("#idHacchushoNumList").show();
            break;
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
    var xstrStartKubun = "hidSenniProgramID=tsf030";

    location.href = xstrFixURL + xstrTargetFolder + "/" + vstrTargetPG + "/" + xstrDefault + "?" + xstrStartKubun;
}

// -->
</script>
<%
End Sub
%>
