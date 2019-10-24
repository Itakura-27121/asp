<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector",apblnConst_DebugMode)
	'企業検索レイヤーを使用
	Call csIncludeKigyoSearchHeader_Shiiresaki(False,apblnConst_DebugMode)
	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Shiiresaki("idDaibunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Shiiresaki("idChubunruiSelector", apblnConst_DebugMode)
	'配送パターンセレクトボックスを利用
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("idHaisouPatternSelector", apblnConst_DebugMode)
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
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
								
				// 更新確認
				if (afKakunin() == false) {break;};				
	
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
                // クッキー保存
				asjGetCookie();
				
				// 検索実行
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#sel_MaxCount option:selected").val());
				$("#hidPlayMode").val(0);
				$("#hidWkFlg").val(true);
				$("#hidWkUpdateFlg").val(false);
				asMeisaiSearch();
				break;
			
			case "imgCmdDownload":	// 『ダウンロード』（コマンド）
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 更新確認
				if (afKakunin() == false) {break;};
                
                // 一番上にScrollTopさせる
				$(window).scrollTop(0);
                // クッキー保存
				asjGetCookie();
				
				// DL検索実行
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#selMaxCount option:selected").val());
				$("#hidPlayMode").val(1);
				$("#hidWkFlg").val(true);
				$("#hidWkUpdateFlg").val(false);
				asMeisaiSearch();			
				break;
				
			case "imgCmdUpload":	    // 『アップロード』（コマンド）
			    // 更新確認
				if (afKakunin() == false) {break;};
                asUpload(0);
				break;
			
			case "imgCmdUpdateHistory": // 『アップロード履歴』（コマンド）
			    // 更新確認
				if (afKakunin() == false) {break;};
				asUploadHistoryDirect();
				break;
						
			case "imgCmdInsert":	// 『新規登録』（コマンド）
			    // 更新確認
				if (afKakunin() == false) {break;};
			    asSinkiSubmit();
				break;
				
            case "imgCmdKoumoku":	// 『表示項目設定(画面)』（コマンド）
                // 更新確認
				if (afKakunin() == false) {break;};
				$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_KOUMOKU%>" );
				$("#hidWkDate").val($("#hidWkCreateDate").val());
				frmReload.submit();
				break;
			
			case "imgCmdKoumoku_DL":	// 『表示項目設定(DL)』（コマンド）
			    // 更新確認
				if (afKakunin() == false) {break;};
			    frmReload.hidShoriMode.value = <%= P_CON_SHORI_MODE_KOUMOKU_DL%>;
				frmReload.submit();
				break;
					
		    case "imgCmdOverwrite":	// 『企業情報上書更新』（コマンド）
				if(!confirm("企業側の情報(単価等)で業者側の情報(単価等)を上書き更新しますがよろしいですか？")){ break;}
				// 一括更新処理実行
				asMeisaiUpdate(0);
				break;
				
		    case "imgCmdUpdate":	// 『更新』（コマンド）
		        // 入力チェック
		        if(!afCheck()){break;}
				if(!confirm("更新します、よろしいですか？")){ break;}
				asMeisaiUpdate(1);
				break;
		    case "imgCmdConfirm":   // 『設定状況確認』（コマンド）
		        <% If aplngRequest_StartMode = P_CON_START_MODE_SENNI_TMFK20 Then %>
		            location.href = "../../../food/tm_order/tmfk20/default.asp";
		        <% Else %>
                    asPopupFunction("TMFK20");
		        <% End If %>
		        break;
		    case "imgCmdEndDaySettei":  //『取扱終了設定』（コマンド）
		        <% If aplngRequest_StartMode = P_CON_START_MODE_SENNI_TMFK00 Then %>
		            location.href = "../../../food/tm_order/tmfk00/default.asp";
		        <% Else %>
                    asPopupFunction("TMFK00");
		        <% End If %>
		        break;
			case "imgFirstPage":    // 先頭ページに戻る
				$("#hidPageHoukou").val(0);
				$("#hidMaxCount").val($("#selKensu").val());
				$("#hidWkFlg").val(false);
				$("#hidWkUpdateFlg").val(true);
				asMeisaiSearch();
				break;

		    case "imgPrevPage":     // 前ページに戻る		        
		        $("#hidPageHoukou").val(2);
		        $("#hidMaxCount").val($("#selKensu").val());
		        $("#hidWkFlg").val(false);
				$("#hidWkUpdateFlg").val(true);		       
		        asMeisaiSearch();
				break;

			case "imgNextPage":     // 次ページに進む
			    $("#hidPageHoukou").val(1);
			    $("#hidMaxCount").val($("#selKensu").val());
			    $("#hidWkFlg").val(false);
				$("#hidWkUpdateFlg").val(true);
				asMeisaiSearch();
				break;
		    
		    case "imgLastPage":     // 最終ページに進む			
				$("#hidRcdNum").val(($("#hidMaxPage").val()-2) * $('#selKensu').val());
                $("#hidPageHoukou").val(1);
                $("#hidMaxCount").val($('#selKensu').val());
                $("#hidWkFlg").val(false);
				$("#hidWkUpdateFlg").val(true);
                asMeisaiSearch();
				break;
		    
		    case "imgAllCheck":     // 全選択
		        asAllCheck(0);
		        break
		        
		    case "imgNoAllCheck":   // 全選択解除
		        asAllCheck(1);
		        break;
		        
		    case "imgReset":        //入力リセット
		        asReset();
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");		
	})
	
	// コマンドボタンの表示制御
	if(<%= apintMeisai_Button %> == <%= P_CON_BUTTON_SHOW %>){
        $("img[name=imgCmdOverwrite]").css("display", "block");      
	}
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");
	$("img[name=imgCmdKoumoku]").css("display", "block");
	$("img[name=imgCmdKoumoku_DL]").css("display", "block");
	$("img[name=imgCmdDownload]").css("display", "block");
	$("img[name=imgCmdUpload]").css("display", "block");
	$("img[name=imgCmdUpdateHistory]").css("display", "block");
	$("img[name=imgCmdEndDaySettei]").css("display", "block");
	$("img[name=imgCmdConfirm]").css("display", "block");
	    
    // コマンド部の横幅調整
	csSetCommandWidth();
	
	// 初期表示
	asReset();
	
	//◆企業食材コード・ラジオボタン変更時の処理
	$("input[name=rdoSyokuzaiCode]").live("change", function(){
	    asChangeRange();
	})
	
	//◆ページ切替時
	$("#selPage").live("change", function(){
	    asPageChange(this.value);
	})
	
	//◆件数切替時
	$("#selKensu").live("change", function(){
	    asKensuChange();
	})
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	Javascript関数名: afKakunin
'*	機能概要		: 更新確認
'*	引数			: なし
'*	戻り値			: True/False
'*  更新履歴        : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function afKakunin() {   
    var xNum = 0;

    // 現画面のチェック数取得
    for(var i=0; i<$("#hidChkCnt").val(); i++){
        if($("#idChkKakunin_"+i).attr("checked") == true){
            xNum = xNum + 1;
        }
    }
    
    // ワーク全体の確認チェック数 - 現画面表示時のチェック数 - 現画面のチェック数 > 0 
    // OR 現在の明細にチェック有り ならば確認
    if(($("#hidChkCntAll_ON").val() - $("#hidChkCnt_ON").val() - xNum > 0 ) || ( xNum != 0 )){
        if(!confirm("設定が更新されていません、よろしいですか？")){
            return false;
        }else{
            return true;
        }
    }
}

<%
'************************************************************************
'*	Javascript関数名: asSinkiSubmit
'*	機能概要		: 『新規登録』押下
'*	引数			: なし
'*  更新履歴         Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asSinkiSubmit() {

	if (apWindowTMF490 != null && !apWindowTMF490.closed) {
		apWindowTMF490.close();
	}
	apWindowTMF490
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowRegistTMF490"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
	frmOpenTMF490_Sinki.hidStartMode.value = 2;
	frmOpenTMF490_Sinki.submit();
}

<%
'************************************************************************
'*	Javascript関数名: asOpenStatus
'*	機能概要		: ステータスレイヤー表示
'*	引数			: vstr   ステータス内容
'*  更新履歴        : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asOpenStatus(vstr) {
    $('#idStatusView').html(vstr);
    afShowLayer('idStatusLayer');
}

<%
'************************************************************************
'*	Javascript関数名: afCheck
'*	機能概要		: 更新押下時のチェック確認
'*	引数			: 無し
'*  戻り値          : true/false
'*  更新履歴        : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function afCheck() { 
    var xNum = 0;

    // 現画面のチェック数取得
    for(var i=0; i<$("#hidChkCnt").val(); i++){
        if($("#idChkKakunin_"+i).attr("checked") == true){
            xNum = xNum + 1;
        }
    }
    
    // ワーク全体の確認チェック数 - 現画面表示時のチェック数 - 現画面のチェック数 > 0 
    // OR 現在の明細にチェック有り でなければエラーメッセージ
    if(($("#hidChkCntAll_ON").val() - $("#hidChkCnt_ON").val() - xNum > 0 ) || ( xNum != 0 )){
        return true;
    }else{
        alert("更新対象を選択してください。");
        return false;
    }    
}

<%
'************************************************************************
'*	Javascript関数名: asReset
'*	機能概要		: 初期値に戻すﾎﾞﾀﾝ（ｸｯｷｰ反映）
'*	引数			: なし
'*  更新履歴        : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asReset() {
    var xValue;

	frmJyoken.reset();
    
    // 表示件数
    xValue = asGetCookieWithDefault("sel_MaxCount", "<%= P_CON_MEISAI_MAX_COUNT_DEFAULT %>");
    $("#sel_MaxCount").val(xValue);
    
    // 業者コード範囲指定
    xValue = asGetCookieWithDefault("rdoSyokuzaiCode", "<%= P_CON_RAD_GYOSHARANGE_DEFAULT %>");
    $("input[name=rdoSyokuzaiCode]").val([xValue]);
    
    // 取扱食材
    xValue = asGetCookieWithDefault("rdoToriatsukaiShokuzai", "<%= P_CON_RAD_TORIATUKAI_DEFAULT %>");
    $("input[name=rdoToriatsukaiShokuzai]").val([xValue]);
    
    afGetYoubi();
    asChangeRange();
    
    //企業セレクトの"選択無し"を選択（連動したセレクトの中身が変わらない為）
    document.getElementById("idKigyoSelector").fireEvent("onclick");
                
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asCheckInput(){
	var xFoodCd         // ﾏﾙﾁ食材コード
	var xFoodCd_Arr     // ﾏﾙﾁ食材コード配列
	
	//■業者食材コード（不正文字チェック,桁数チェック,大小比較）
	//--『複数指定』の場合
	if ($("input[name=rdoSyokuzaiCode]:checked").val() == <%= P_CON_SEARCH_KUBUN_CODE_MULTI %>) {
	    
	    // SQL文字チェック
		cfValidateSQL_ById('txtSyokuzaiCode');
		// 全角⇒半角
        cfConvertToHankaku_ById('txtSyokuzaiCode');
        
		// 改行ごとに配列化して各要素に対してチェックを行う
		xFoodCd =  $("#txtSyokuzaiCode").val();
		xFoodCd = xFoodCd.replace(/\r\n/g, ",");
		xFoodCd = xFoodCd.replace(/\r/g, ",");
		xFoodCd = xFoodCd.replace(/\n/g, ",");
		xFoodCd = xFoodCd.replace(",,", ",");	
        xFoodCd_Arr = xFoodCd.split(",");

		for (var i in xFoodCd_Arr) {
			if (xFoodCd_Arr[i] != "") {
				$("#hidSyokuzaiCodeMulti").val($.trim(xFoodCd_Arr[i]));
                
                // 桁数チェック
				if (!cfValidateLength_ById("hidSyokuzaiCodeMulti",13)) {
					$("#txtSyokuzaiCode").focus();
					return false;
				}
				
				// 英数値チェック
				if (!cfValidateIsSyokuzaiCd_ById('hidSyokuzaiCodeMulti','食材コード',true)){
					$("#txtSyokuzaiCode").focus();
					return false;
				}
			} else {
				xFoodCd_Arr.splice(i, 1);
			}
		}
		if (xFoodCd_Arr.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			$("#txtSyokuzaiCode").focus();
			return false;
		}	
	} else {
	//--『複数指定』以外の場合
	    // SQL文字チェック
		cfValidateSQL_ById('txtSyokuzaiCode_From');
		// 全角⇒半角
        cfConvertToHankaku_ById('txtSyokuzaiCode_From');
        // 桁数チェック
		if (!cfValidateLength_ById("txtSyokuzaiCode_From",13)) {
			$("#txtSyokuzaiCode_From").focus();
			return false;
		}
		// 英数値チェック
		if (!(cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_From','食材コードFrom',true))){
			return false;
		}
	    //--『範囲指定』以外の場合
		if ($("input[name=rdoSyokuzaiCode]:checked").val() == <%= P_CON_SEARCH_KUBUN_CODE_RANGE %>) {
		    // SQL文字チェック
            cfValidateSQL_ById('txtSyokuzaiCode_To');
            // 全角⇒半角
            cfConvertToHankaku_ById('txtSyokuzaiCode_To');
            // 桁数チェック
            if (!cfValidateLength_ById("txtSyokuzaiCode_To",13)) {
				$("#txtSyokuzaiCode_To").focus();
				return false;
			}
			// 英数値チェック
			if (!(cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_To','食材コードTo',true))){
				return false;
			}
			// 大小比較
			if (!(afValidateValCompare_ById('txtSyokuzaiCode_From', 'txtSyokuzaiCode_To'))) {
				return false;
			}	
		}
	}
	
	//■企業食材名称（不正文字チェック、桁数チェック）
	cfValidateSQL_ById('txtSyokuzaiName');
	if (cfValidateZenkakuLength_ById('txtSyokuzaiName', '50')==false){
		return false;
	}
	
	//■対象期間、妥当性・NULLチェック    
    <% If apstrComType = CON_ASPIT Then %>   
    //--管理者ﾛｸﾞｲﾝの場合
    if (($("#Taisyo_Year").val().replace(/\s+/g, "") == "" && $("#Taisyo_Month").val() == "99" && $("#Taisyo_Day").val() == "99") == false){
        if ($("#Taisyo_Year").val().replace(/\s+/g, "") == "" || $("#Taisyo_Month").val() == "99" || $("#Taisyo_Day").val() == "99"){
            alert('対象期間の値が正しくありません。');
            if($("#Taisyo_Year").val().replace(/\s+/g, "") == ""){$("#Taisyo_Year").focus();}
            else if($("#Taisyo_Month").val() == "99"){$("#Taisyo_Month").focus();}
            else if($("#Taisyo_Day").val() == "99"){$("#Taisyo_Day").focus();}
            return false;
        }
        //--妥当性チェック
        if (!cfValidateIsDate_ById("Taisyo_Year", "Taisyo_Month", "Taisyo_Day")) {
            return false;
        } 	
    }
    <% Else %>
    if (($("#Taisyo_Year").val() == "9999" && $("#Taisyo_Month").val() == "99" && $("#Taisyo_Day").val() == "99") == false){
        if ($("#Taisyo_Year").val() == "9999" || $("#Taisyo_Month").val() == "99" || $("#Taisyo_Day").val() == "99"){
            alert('対象期間の値が正しくありません。');
            if($("#Taisyo_Year").val() == "9999"){$("#Taisyo_Year").focus();}
            else if($("#Taisyo_Month").val() == "99"){$("#Taisyo_Month").focus();}
            else if($("#Taisyo_Day").val() == "99"){$("#Taisyo_Day").focus();}
            return false;
        }
        //--妥当性チェック
        if (!cfValidateIsDate_ById("Taisyo_Year", "Taisyo_Month", "Taisyo_Day")) {
            return false;
        } 	
    }    
    <% End If %>         
}
//機能概要 文字大小比較チェック
function afValidateValCompare_ById(xId1,xId2) {
	return afValidateValCompare_jQueryObj($("#"+xId1), $("#"+xId2))
}
function afValidateValCompare(xObj1,xObj2) {
	return afValidateValCompare_jQueryObj($(xObj1), $(xObj2))
}
function afValidateValCompare_jQueryObj($Obj1, $Obj2) {

	var xValue1=$Obj1.val();
	var xValue2=$Obj2.val();
	if (xValue1!="" && xValue2!=""){
		if (xValue1 > xValue2){
			alert("範囲指定が誤っています");
			csFocus($Obj1);
			return false;
		}
	}
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asjGetCookie
'*	機能概要		: クッキー保存
'*	引数			: なし
'*  更新履歴        : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asjGetCookie() {
	csSetCookie("sel_MaxCount", $("#sel_MaxCount").val());                                        　//表示件数[sel]
	csSetCookie("rdoSyokuzaiCode", $("input[name=rdoSyokuzaiCode]:checked").val());                 //業者コード範囲指定[rdo]
	csSetCookie("rdoToriatsukaiShokuzai", $("input[name=rdoToriatsukaiShokuzai]:checked").val());   //取扱食材[rdo]
}

<%
'************************************************************************
'*	JS関数名    : asPageChange
'*	機能概要    : ページ直接指定時の検索前処理
'*	引数        : xPage    変更後のページ
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asPageChange(xPage){
    $("#hidRcdNum").val((xPage-2) * $('#selKensu').val());
    $("#hidPageHoukou").val(1);
    $("#hidMaxCount").val($('#selKensu').val());
    $("#hidWkFlg").val(false);
	$("#hidWkUpdateFlg").val(true);
    asMeisaiSearch();
}
<%
'************************************************************************
'*	JS関数名    : asKensuChange
'*	機能概要    : 件数切替時処理
'*	引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asKensuChange(){
    $("#hidPageHoukou").val(0);
    $("#hidMaxCount").val($('#selKensu').val());
    $("#hidWkFlg").val(false);
	$("#hidWkUpdateFlg").val(true);
    asMeisaiSearch();
}

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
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
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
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
'*	JS関数名    : afGetYoubi
'*	機能概要    : 曜日の取得
'*	引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi(){
		cfSetWeekdayName_ById("Taisyo_Year","Taisyo_Month","Taisyo_Day","Taisyo_Youbi");
}

<%
'************************************************************************
'*	JS関数名    : asChangeRange
'*	機能概要    : 企業食材コードの指定方法の変更時処理
'*	引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asChangeRange() {
	var xRange = $("input[name=rdoSyokuzaiCode]:checked").val();
	
	switch (xRange) {
	//【値指定】【前方一致】
	case "<%= P_CON_SEARCH_KUBUN_CODE_SINGLE %>":
	case "<%= P_CON_SEARCH_KUBUN_CODE_FORWARD %>":
		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');
        $("#txtSyokuzaiCode").val('');
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【範囲指定】
	case "<%= P_CON_SEARCH_KUBUN_CODE_RANGE %>": 
		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');
        $("#txtSyokuzaiCode").val('');
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_SEARCH_KUBUN_CODE_MULTI %>": 
		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_From").val('');
		$("#txtSyokuzaiCode_To").val('');
		$("#txtSyokuzaiCode_From").hide();
		$("#txtSyokuzaiCode").show();
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : asAllCheck
'*	機能概要    : 全選択　or　全解除
'*	引数        : vMode 0;全選択  1:全解除
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asAllCheck(vMode) {
    for(var i=0; i<$("#hidChkCnt").val(); i++){
        if(vMode == 0){
            $("#idChkKakunin_"+i).attr("checked", true);
        }
        else{
            $("#idChkKakunin_"+i).attr("checked", false);
        }
    }
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : なし
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asMeisaiSearch(vMode) {
    var xFood_From
    var xStrCsv = "";
    var xStrCsvChk = "";
    var xDayFlg
    
	// 明細Divをクリア
	$("#divMeisai").hide()	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// 食材コード取得
    if($("input[name=rdoSyokuzaiCode]:checked").val() == <%= P_CON_SEARCH_KUBUN_CODE_MULTI %>){
		//--複数選択時
		xFood_From = $("#txtSyokuzaiCode").val();
		xFood_From = xFood_From.replace(/\r\n/g, ",");
		xFood_From = xFood_From.replace(/\r/g, ",");
		xFood_From = xFood_From.replace(/\n/g, ",");
		xFood_From = xFood_From.replace(",,", ",");
	}else{
		//--複数選択以外
		xFood_From = $("#txtSyokuzaiCode_From").val()
	}
    
    // ページ切替時に明細の確認項目を取得
    if($("#hidWkUpdateFlg").val() == "true"){
        // 更新対象がなければ処理を抜ける
        for(var i=0; i<$("#hidChkCnt").val(); i++){
            xStrCsv = xStrCsv + "," + $("#idChkKakunin_"+i).val();  
            if($("#idChkKakunin_"+i).attr("checked") == true){
                xStrCsvChk = xStrCsvChk + ",1";
            }else{
                xStrCsvChk = xStrCsvChk + ",0" ;
            }            
        }
        xStrCsv = xStrCsv.slice(1);
        xStrCsvChk = xStrCsvChk.slice(1);
    }
    
    //対象期間の存在チェック
    <% If apstrComType = CON_ASPIT Then %>
        //管理者の場合        
        if(($("#Taisyo_Year").val().replace(/\s+/g, "") == "" && $("#Taisyo_Month").val() == "99" && $("#Taisyo_Day").val() == "99") == true){
            xDayFlg = 0;    //存在せず
        }else{
            xDayFlg = 1;    //存在する
        }
    <% Else %>
        if(($("#Taisyo_Year").val() == "9999" && $("#Taisyo_Month").val() == "99" && $("#Taisyo_Day").val() == "99") == true){
            xDayFlg = 0;    //存在せず
        }else{
            xDayFlg = 1;    //存在する
        }
    <% End If %>
    
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
		  strLogName             : "<%= apstrLogName %>"
		, strDateTime            : "<%= apstrDateTime %>"
		, intMaxCount            : $("#hidMaxCount").val()
		, blnUnmatch             : $("#chkShokuzai_TannkaUnMatch").attr("checked")                                 // 単価ｱﾝﾏｯﾁ
		, blnUnCheak             : $("#chkShokuzai_UnChecked").attr("checked")                                     // 未確認
		, blnApproved            : $("#chkShokuzai_Approved").attr("checked")                                      // 承認済み
		, blnUnApproved          : $("#chkShokuzai_UnApproved").attr("checked")                                    // 未承認
		, blnRejected            : $("#chkShokuzai_Rejected").attr("checked")                                      // 却下
		, blnPending             : $("#chkShokuzai_Pending").attr("checked")                                       // 却下保留
		, blnTannkaFree          : $("#chkShokuzai_TannkaFree").attr("checked")                                    // 単価0円
		, lngKigyo               : $("#idKigyoSelector").val()                                                     // 企業CD
		, lngDaibunrui           : $("#idDaibunruiSelector").val()                                                 // 大分類CD
		, lngChubunnrui          : $("#idChubunruiSelector").val()                                                 // 中分類CD
		, strKigyo               : afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected").text())           // 企業名
		, strDaibunrui           : afAjaxSearch_EscapeSJIS($("#idDaibunruiSelector option:selected").text())       // 大分類名
		, strChubunnrui          : afAjaxSearch_EscapeSJIS($("#idChubunruiSelector option:selected").text())       // 中分類名
		, strFoodCd_From         : xFood_From                                                                      // 業者食材CD(FROM)
		, strFoodCd_To           : $("#txtSyokuzaiCode_To").val()                                                  // 業者食材CD(TO)
		, intFoodCd_Range        : $("input[name=rdoSyokuzaiCode]:checked").val()                                  // 業者食材CD指定範囲区分
		, strFoodName            : afAjaxSearch_EscapeSJIS($("#txtSyokuzaiName").val())                            // 業者食材名称
		, lngHaisou              : $("#idHaisouPatternSelector").val()                                             // 配送ﾊﾟﾀｰﾝCD
		, strHaisou              : afAjaxSearch_EscapeSJIS($("#idHaisouPatternSelector option:selected").text())   // 配送ﾊﾟﾀｰﾝ名称
		, intTaisyo_Year         : $("#Taisyo_Year" ).val()                                                        // 対象期間（年）
		, intTaisyo_Month        : $("#Taisyo_Month" ).val()                                                     　// 対象期間（月）
		, intTaisyo_Day          : $("#Taisyo_Day" ).val()                                                         // 対象期間（日）
		, strTaisyo_Youbi        : afAjaxSearch_EscapeSJIS($("#Taisyo_Youbi").text())                              // 対象期間（曜日）
		, intToriatsukaiShokuzai : $("input[name=rdoToriatsukaiShokuzai]:checked").val()                           // 業者食材CD指定範囲区分
		, intPageHoukou          : $("#hidPageHoukou").val()                                                       // ページ方向
		, lngRcdNum              : $("#hidRcdNum").val()                                                           // レコード数
		, intMode                : $("#hidPlayMode").val()                                                         // 処理ﾓｰﾄﾞ（検索orダウンロード)
		, strWkFlg               : $("#hidWkFlg").val()                                                            // ワーク作成ﾌﾗｸﾞ（検索時のみ）
		, strWkUpdateFlg         : $("#hidWkUpdateFlg").val()                                                      // ワーク更新ﾌﾗｸﾞ（ページ切替時のみ）
		, strSyokuzaiID          : xStrCsv                                                                         //食材ID（カンマ区切り）
		, strONOFF               : xStrCsvChk                                                                      //チェック状況
		, intDayFlg              : xDayFlg                                                                         //日時存在フラグ
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf490/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {

	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	$("#hidShowMeisai").val(0);
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			// 検索実行時（明細表示）
		    if($("#hidPlayMode").val() == 0){
		        afShowMessage("<%= MSG_INF007%>");
			}
			else{
    		//ダウンロード
	    		afShowMessage("ダウンロードデータはありませんでした。");
		    }
			break;
	    case "ok":  //ダウンロードファイル生成完了
	        $("[name=hidSelectKigyo]").val($("#idKigyoSelector").val());
	        frmShokuzaiDownload.submit();
			break;
		default:	// 検索正常終了
			//確認ﾁｪｯｸﾎﾞｯｸｽが一つでもあれば更新ﾎﾞﾀﾝ表示
			if($("#hidChkCntAll").val() != 0 ){
			    $("img[name=imgCmdUpdate]").css("display", "block");
			}
			else{
			    $("img[name=imgCmdUpdate]").css("display", "none");
			}
			
			if($("#hidChkCnt").val() != 0 ){
			    $("img[name=imgAllCheck]").css("display", "block");
			    $("img[name=imgNoAllCheck]").css("display", "block");
			}
			else{
			    $("img[name=imgAllCheck]").css("display", "none");
			    $("img[name=imgNoAllCheck]").css("display", "none");
			}
			// 明細表示中
		    $("#hidShowMeisai").val(1);
		    
			// 明細Divを表示化
			$("#divMeisai").show();
			
			// 画面サイズ調整
		    asScrollTables();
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

<%
'************************************************************************
'*	JS関数名    : asMeisaiUpdate
'*	機能概要    : 更新処理(ajax)
'*	引数        : vMode 0: 一括ボタン　1:更新ボタン
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asMeisaiUpdate(vMode) {   
    var xStrCsv = "";
    var xStrCsvChk = "";
    
    // 表示明細のワーク更新用の値取得
    if(vMode == 1){
        // 更新対象がなければ処理を抜ける
        for(var i=0; i<$("#hidChkCnt").val(); i++){
            xStrCsv = xStrCsv + "," + $("#idChkKakunin_"+i).val();  
            if($("#idChkKakunin_"+i).attr("checked") == true){
                xStrCsvChk = xStrCsvChk + ",1";
                $("#hidUpdateFlg").val(1);
            }else{
                xStrCsvChk = xStrCsvChk + ",0" ;
            }
        }
        xStrCsv = xStrCsv.slice(1);
        xStrCsvChk = xStrCsvChk.slice(1);        
    }
       
	// 明細Divをクリア
	$("#divMeisai").hide()	
	// ajaxWait画像を表示
	afAjaxWaitShow()
    
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	var xDataMap = {
	        strLogName   : "<%= apstrLogName %>"
	       ,strDateTime  : "<%= apstrDateTime %>"
		   ,intMode      : vMode       //0:一括上書きモード 1:明細指定部上書きモード
		   ,agSyokuzaiID : xStrCsv     //食材ID（カンマ区切り）
		   ,agONOFF      : xStrCsvChk  //チェック状況
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf490/meisai_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiUpdate_CallBack(text, status);}
		);
}
function asMeisaiUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	$("#hidShowMeisai").val(0);
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR041%>");
			break;
		case 'data_none':	// 更新データ無し
			afShowMessage("<%= MSG_ERR039%>");
			break;
	    case 'success'  :	// 更新正常終了
			afShowMessage("<%= MSG_INF003%>");
			break;
		default:	// 更新正常終了(メッセージ無し)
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
	// 更新ボタン非表示
	$("img[name=imgCmdUpdate]").css("display", "none");
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asUpload
'*	機能概要    : ｱｯﾌﾟﾛｰﾄﾞ履歴検索処理(ajax)
'*	引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asUpload(xPhase) {
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
		
	$("#idUploadLayer").load
		(  "../tmf490/uploadhistory_ajax_search.asp"
		 , {  hidPhase    	: xPhase
		    , hidLogName	: "<%=apstrLogName%>"
			, hidSyoriMode 	: 0
		   }
         , function(text, status) {asUpload_CallBack(text, status);}
        );
}
function asUpload_CallBack(text, status) {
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
				afShowLayer("idUploadFrame");
				break;
		}
	} else {
		// ajaxエラー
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
'*	JS関数名    : asUploadHistoryDirect
'*	機能概要    : ｱｯﾌﾟﾛｰﾄﾞ履歴検索処理(ajax)
'*	引数        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asUploadHistoryDirect() {
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayer").load
		(  "../tmf490/uploadhistory_ajax_search.asp"
		 , {  hidPhase    	: 1
		    , hidLogName	: "<%=apstrLogName%>"
			,hidSyoriMode 	: 1
		   }
         , function(text, status) {asUploadHistory_CallBack(text, status);}
        );
}
function asUploadHistory() {

	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#idUploadHistoryLayer").load
		(  "../tmf490/uploadhistory_ajax_search.asp"
		 , {  hidPhase    	: 1
		    , hidLogName	: "<%=apstrLogName%>"
			, hidSyoriMode 	: 1
			, intSyoriId	: $("#intSyoriId").val()
			, strSyoriTime 	: $("#strSyoriTime").val()
		   }
         , function(text, status) {asUploadHistory_CallBack(text, status);}
        );
}
function asUploadHistory_CallBack(text, status) {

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
				afShowLayer("idUploadHistoryFrame");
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
'*	JS関数名    : asScrollTables
'*	機能概要    : 明細表示時、スクロール部リサイズ
'*	引数        : xWkFlg     ワーク作成フラグ
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
function asScrollTables() {
  var xWidth = $(window).width();
  if(xWidth-$("#divMeisai_Header").offset().left-30 <= 0 ){
        $("#divMeisai_Header").width(30);
  }else{
        $("#divMeisai_Header").width(xWidth-$("#divMeisai_Header").offset().left-5);
  }
}

<%
'************************************************************************
'*	JS関数名    : window.onresize
'*	機能概要    : 画面サイズ変更時、スクロール部調整
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.26 新規作成 by 原田
'************************************************************************
%>
window.onresize=function(){
    if($("#hidShowMeisai").val() == 1){
        var xWidth = $(window).width();
        $("#divMeisai_Header").width(xWidth-$("#divMeisai_Header").offset().left-5);
    }
};

// -->
</script>
<%
End Sub
%>