<!-- FoodSetLayer_pop_js.asp -->

<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_FoodSetLayer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_FoodSetLayer() 
'*  機能概要    : 食材選択レイヤーのJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************ 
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
		    case "imgSearch":   //検索ボタン		        
		        // 入力検索条件をチェック
				if (afCheckInput_P() == false) { break; };
				
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				//クッキー保存
				asjSetCookie_P();
				
				$("#hidFirstSearchFlg").val(0);
				asFoodSearch(<%= P_CON_PAGE_FIRST %>);
				break;
							
			case "imgClear":    //リセットボタン
				asInit_P();
				break;
				
		    case "imgFirstPage_P": // 先頭ページに戻る
		        $("#hidFirstSearchFlg").val(1);
				asFoodSearch(<%= P_CON_PAGE_FIRST %>);
				break;

			case "imgPrevPage_P": // 前ページに戻る
			    $("#hidFirstSearchFlg").val(1);
				asFoodSearch(<%= P_CON_PAGE_PREV %>);
				break;

			case "imgNextPage_P": // 次ページに進む
			    $("#hidFirstSearchFlg").val(1);
				asFoodSearch(<%= P_CON_PAGE_NEXT %>);
				break;
		    
		    case "imgLastPage_P": // 最終ページに進む
		        $("#hidFirstSearchFlg").val(1);
				var xMaxPage = $("input[name=hidMaxpage_P]").val() - 1;
				var xHyojiKensu = $("input[name=hidHyojiKensu_P]").val();
				var xRcdNumber = xHyojiKensu * xMaxPage - xHyojiKensu
				$("input[name=hidRcdNumber_P]").val(xRcdNumber);
				asFoodSearch(<%= P_CON_PAGE_NEXT %>);
				break;  
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    	
	// コマンド部の横幅調整
	csSetCommandWidth();
    
    <%' 食材コードのラジオボタン変更時処理 %>
	$("input[name=rdoFoodRange_P]").click(asChangeFoodCodeShiteiMethod_P);
		
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	Javascript関数名: asjSetCookie
'*	機能概要		: クッキー保存
'*	引数			: なし
'*	備考			:
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*  更新履歴    : Rev 15.2.20  在庫棚卸取扱区分追加 by 酒匂
'************************************************************************
%>
function asjSetCookie_P() {
	csSetCookie("selList_P", $("#selList_P").val());                                    //表示件数[sel]
	csSetCookie("rdoFoodRange_P", $("input[name=rdoFoodRange_P]:checked").val());		//食材コード[rdo]
	csSetCookie("rdoFoodNm_P", $("input[name=rdoFoodNm_P]:checked").val());		        //食材名称[rdo]
	csSetCookie("rdoFoodUse_P", $("input[name=rdoFoodUse_P]:checked").val());           //発注仕入取扱区分[rdo]
	<% If apblnGyomuShowFlg = true Then %> 
	    csSetCookie("rdoFoodUseZaiko_P", $("input[name=rdoFoodUseZaiko_P]:checked").val());           //在庫棚卸取扱区分[rdo]
	<% End If %>
	csSetCookie("rdoStatus_P", $("input[name=rdoStatus_P]:checked").val());             //登録状況[rdo]
	
	//仕入先ﾛｸﾞｲﾝ時
    <% If apstrComType = CON_SIIRE Then %> 
        csSetCookie("rdoUnapproved_P", $("input[name=rdoUnapproved_P]:checked").val());  //企業未承認[rdo]
    <% End If %>	
}

<%
'************************************************************************
'*	JS関数名    : asInit_P
'*	機能概要    : 初期値設定
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*  更新履歴    : Rev 15.2.20  在庫棚卸取扱区分追加 by 酒匂
'************************************************************************
%>
function asInit_P() {
    
    frmFoodSet.reset();
    
    //●Cookie値を設定
	var xValue;
	// 表示件数
	xValue = asGetCookieWithDefault_P("selList_P", "<%= P_CON_MAX_COUNT_DEFAULT_P %>");
    $("#selList_P").val(xValue);
	
	// 食材コード
	xValue = asGetCookieWithDefault_P("rdoFoodRange_P", "<% = P_CON_RAD_FOODCD_DEFAULT_P %>");
	$("input[name=rdoFoodRange_P]").val([xValue]);
	asChangeFoodCodeShiteiMethod_P();
	
	// 食材名称
	xValue = asGetCookieWithDefault_P("rdoFoodNm_P", "<% = P_CON_RAD_FOODNM_DEFAULT_P %>");
	$("input[name=rdoFoodNm_P]").val([xValue]);

	// 発注仕入取扱区分
	xValue = asGetCookieWithDefault_P("rdoFoodUse_P", "<% = P_CON_RAD_FOODUSE_DEFAULT_P %>");
	$("input[name=rdoFoodUse_P]").val([xValue]);

	// 在庫棚卸取扱区分
	<% If apblnGyomuShowFlg = true Then %> 
	   	xValue = asGetCookieWithDefault_P("rdoFoodUseZaiko_P", "<% = P_CON_RAD_FOODUSE_DEFAULT_P %>");
	    $("input[name=rdoFoodUseZaiko_P]").val([xValue]);
	<% End If %>
	
	// 登録状況
	xValue = asGetCookieWithDefault_P("rdoStatus_P", "<% = P_CON_RAD_STATUS_DEFAULT_P %>");
	$("input[name=rdoStatus_P]").val([xValue]);
	
	// 企業未承認(仕入先ﾛｸﾞｲﾝ時)
    <% If apstrComType = CON_SIIRE Then %> 
        xValue = asGetCookieWithDefault_P("rdoUnapproved_P", "<% = P_CON_RAD_UNAPPROVED_DEFAULT_P %>");
	    $("input[name=rdoUnapproved_P]").val([xValue]);
    <% End If %>	

    
    afGetYoubi_U();
}
function asGetCookieWithDefault_P(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	Javascript関数名: asView_P
'*	機能概要		: 単一食材/複数食材の表示処理
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asView_P() {
    if($("input[name=rdoMethod]:checked").val() == <%=P_CON_METHOD_SINGLE %>){
    	$("#imgCheck").hide();
    	$("#imgAllCheck").hide();
    	$("#imgNoAllCheck").hide();
    }
    else{
        $("#imgCheck").show();
        $("#imgAllCheck").show();
        $("#imgNoAllCheck").show();
    }   
}

<%
'************************************************************************
'*	Javascript関数名: asClearLastUpdateDate
'*	機能概要		: 最終更新日クリア
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asClearLastUpdateDate() {
    $("#idLastUpdateYear").val("0");
    $("#idLastUpdateMonth").val("0");
    $("#idLastUpdateDay").val("0");
    $("#idLastUpdateYoubi").text("　　");
    
    <% If apstrComType_sub = CON_ASPIT Then %>
        $("#idLastUpdateYear").val("");
    <% End If %>
}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_U
'*	機能概要		: 曜日名表示(最終更新日)
'*	引数			: なし
'*	備考			:
'*  更新履歴        : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function afGetYoubi_U() {
	cfSetWeekdayName_ById("idLastUpdateYear","idLastUpdateMonth","idLastUpdateDay","idLastUpdateYoubi");
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeFoodCodeShiteiMethod_P
'*	機能概要    : 食材コード・指定方法の変更時処理(ポップアップレイヤー用）
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asChangeFoodCodeShiteiMethod_P() {
	var xMenuCodeShiteiMethod = $("input[name=rdoFoodRange_P]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_FOODRANGE_VALUE %>":
	case "<%= P_CON_FOODRANGE_FRONTMATCH %>":

		$("#idFoodCode_P_To").attr("disabled", "disabled");
		$("#idFoodCode_P_To").addClass("txtDisabled");
		$("#idFoodCode_P_To").val('');
        $("#idFoodCode_P_Multi").val('');
	
		$("#idFoodCode_P_From").show();
		$("#idFoodCode_P_Multi").hide();
		
		
		break;
		
	//【範囲指定】
	case "<%= P_CON_FOODRANGE_FANGE %>": 

		$("#idFoodCode_P_To").removeAttr("disabled");
		$("#idFoodCode_P_To").removeClass("txtDisabled");
		$("#idFoodCode_P_To").val('');
        $("#idFoodCode_P_Multi").val('');
        
		$("#idFoodCode_P_From").show();
		$("#idFoodCode_P_Multi").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_FOODRANGE_MULTI %>": 

		$("#idFoodCode_P_To").attr("disabled", "disabled");
		$("#idFoodCode_P_To").addClass("txtDisabled");
		$("#idFoodCode_P_From").val('');
		$("#idFoodCode_P_To").val('');

		$("#idFoodCode_P_From").hide();
		$("#idFoodCode_P_Multi").show();
		
		break;
	}
}

<%
'***********************************************************************
'*	JS関数名    : asMeisaiAllCheck_sub
'*	機能概要    : 明細のチェックボックスを全てON　or 全てOFF
'*	引数        : vFlg(true:全選択　false:全選択解除）
'*	備考        : 無し
'*  更新履歴    : Rev 14.2.6 新規作成 by 原田
'************************************************************************
%>
function asMeisaiAllCheck_sub(vFlg){
    if(vFlg == true){
        $("input[name=chkCheck]").attr("checked", true);
    }else{
        $("input[name=chkCheck]").attr("checked", false);
    }
}

<%
'************************************************************************
'*	JS関数名    : asSetFood
'*	機能概要    : 
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asSetFood(xCd, xName){
    $("#idFoodName").html(xCd + " ： " + xName);
    $("#hidSelectFoodCD").val(xCd);
    $("#hidSelectFoodNM").val(xName);
    $("#hidSelectFoodCDSub").val(xCd);
    $("#hidSelectFoodNMSub").val(xName);

    cfClosePopup();
}

<%
'************************************************************************
'*	JS関数名    : asSetFood2
'*	機能概要    : 
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asSetFood2(){
    var xChkFoodCd;
	var xChkFoodNm;
    var xChkFoodFlg;
    var xArrChkFoodCd;
    var xArrChkFoodNm;
    var rows;
    var xTmpCd;
    var xTmpNm;
    var xIdx
    var xCd = ""
    var xNm = ""
    var xNameSub = ""
    var xCntCD = 0
    var xCntNM = 0
    var xNameCD = ""
    var xNameNM = ""
    var xCnt = 0
    
    var xCode1
    var xCode2
    var xName1
    var xName2
    xChkFoodCd = "";
	xChkFoodNm = "";

    // ページ遷移時に選択したﾁｪｯｸﾎﾞｯｸｽvalue値を取得
    xChkFoodCd = $("#hidSelectFoodCD_Sub").val();
    xChkFoodNm = $("#hidSelectFoodNM_Sub").val();        
    
	for(i = 0;i < idFoodSearchArea_MeisaiTable_C.rows.length-1;i++) {			
        xTmpCd = $("#hidFoodCd_" + i).val();
        xTmpNm = $("#hidFoodName_" + i).val();
        
		xChkFoodFlg = 0

		if(xChkFoodCd == "") {			    
			if($("#chkCheck_" + i).attr("checked")) {
			//チェックあり
				xChkFoodCd = xTmpCd;
				xChkFoodNm = xTmpNm;
			}
		} else {			
			xArrChkFoodCd = xChkFoodCd.split(",");			   
			//同じ食材CDがないかチェック
			for(j = 0;j < xArrChkFoodCd.length;j++) {
				//同じ食材CDあり
				if (xArrChkFoodCd[j] == xTmpCd) {
					if ($("#chkCheck_" + i).attr("checked")==false) {
					//チェックなし						
						//チェックが外した場合は食材CDを削除
						xChkFoodCd = xChkFoodCd.replace(xTmpCd,"");
						xChkFoodNm = xChkFoodNm.replace(xTmpNm,"");
						
						//「,,」⇒「,」
						xChkFoodCd = xChkFoodCd.replace(",,",",");
						xChkFoodNm = xChkFoodNm.replace(",,",",");
						
						//先頭に「,」がある場合は削除
						if (xChkFoodCd.substring(0,1) == ",") {
							xChkFoodCd = xChkFoodCd.substring(1);
							xChkFoodNm = xChkFoodNm.substring(1);
						}

						//後方に「,」がある場合は削除
						if (xChkFoodCd.substring(xChkFoodCd.length - 1) == ",") {
							xChkFoodCd = xChkFoodCd.substring(0,xChkFoodCd.length - 1);
							xChkFoodNm = xChkFoodNm.substring(0,xChkFoodNm.length - 1);
						}
					}
				
					xChkFoodFlg = 1;
					break;
				}			
			}
			
			if (xChkFoodFlg == 0) {
						
				if ($("#chkCheck_" + i).attr("checked")) {
				//チェックあり
					xChkFoodCd = xChkFoodCd + "," + xTmpCd;
					xChkFoodNm = xChkFoodNm + "," + xTmpNm;
				}					
			}				
		}
	}
	
	xArrChkFoodCd = xChkFoodCd.split(",");	
	xArrChkFoodNm = xChkFoodNm.split(",");	
	
	for(xIdx=0; xIdx<xArrChkFoodCd.length; xIdx++){
       
        //食材コードをカンマ区切りでhiddenに格納
        xCd = xArrChkFoodCd[xIdx]
        xNM = xArrChkFoodNm[xIdx]
        
        //1回目
        if(xIdx == 0){
            xCode1 = xCd;
            xName1 = xNM;            
        }
        //2回目
        if(xIdx == 1){            
            xCode2 = xCd;
            xName2 = xNM;            
        }
        xCnt += 1;
    }
    
    if(xCnt==1){
        xNameCD  = xCode1
        xNameNM  = xName1
        xNameSub = xCode1 +" ： "+ xName1;
    }
    if(xCnt==2){    
        xNameCD  = xCode1 +" ,  "+ xCode2;
        xNameNM  = xName1 +" ,  "+ xName2;
        xNameSub = xCode1 +" ： "+ xName1 +" ,  "+ xCode2 +" ： "+ xName2;
    }    
    if(xCnt>2){    
        xNameCD  = xCode1 +" ,  "+ xCode2 +"　他" + (xCnt - 2) + "件";
        xNameNM  = xName1 +" ,  "+ xName2 +"　他" + (xCnt - 2) + "件";
        xNameSub = xCode1 +" ： "+ xName1 +" ,  "+ xCode2 +" ： "+ xName2 +"　他" + (xCnt - 2) + "件";
    }
        
    // チェックが一つもなければアラートを出して終了
    if (xChkFoodCd == ""){
        alert("食材を選択してください。");
        return;
        //xChkFoodCd = ""
        //xChkFoodNm = ""
        //xNameCD    = ""
        //xNameNM    = ""
        //xNameSub   = ""
    }
	$("#hidSelectFoodCD").val(xChkFoodCd);  //選択食材コード
    $("#hidSelectFoodNM").val(xChkFoodNm);  //選択食材名称
    $("#hidSelectFoodCDSub").val(xNameCD);  //選択食材コード（2件以上略）
    $("#hidSelectFoodNMSub").val(xNameNM);　//選択食材名称（2件以上略）    
    $("#idFoodName").html(xNameSub);        //選択食材コード：選択食材名称
    cfClosePopup();
}

<%
'************************************************************************
'*	JS関数名    : afCheckInput_P
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function afCheckInput_P(){    
   
	//■複数指定
    if ($("input[name=rdoFoodRange_P]:checked").val() == <%= P_CON_FOODRANGE_MULTI %>) {
	    //--SQLチェック
        cfValidateSQL_ById('idFoodCode_P_Multi');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('idFoodCode_P_Multi');
	
		// 改行ごとに配列化して各要素に対してチェックを行う
		var xFoodF =  $("#idFoodCode_P_Multi").val()		
		xFoodF = xFoodF.replace(/\r\n/g, ",");
		xFoodF = xFoodF.replace(/\r/g, ",");
		xFoodF = xFoodF.replace(/\n/g, ",");
		xFoodF = xFoodF.replace(",,", ",");	
		
		var xTempArray = xFoodF.split(",");
		
		for (var i in xTempArray) {
			if (xTempArray[i] != "") {
			    $("#hidFoodCodeTmp").val( $.trim(xTempArray[i]) );
                
                //SQL文字チェック
			    cfValidateSQL_ById('hidFoodCodeTmp');
			    
			    //--全角⇒半角
                cfConvertToHankaku_ById('hidFoodCodeTmp');
			    
				// 桁数チェック
				if (!cfValidateLength_ById("hidFoodCodeTmp",13)) {
					$("#idFoodCode_P_Multi").focus();
					return false;
				}
				// 英数値チェック
				if (!cfValidateIsSyokuzaiCd_ById('hidFoodCodeTmp','食材コード',true)){
				    $("#idFoodCode_P_Multi").focus();
					return false;
				}
				
			} else {
				xTempArray.splice(i, 1);
			}
		}
		if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			$("#idFoodCode_P_Multi").focus();
			return false;
		}		
	} else {
	//■複数指定以外
	    //--SQLチェック
        cfValidateSQL_ById('idFoodCode_P_From');
        
	    //--全角⇒半角
        cfConvertToHankaku_ById('idFoodCode_P_From');    
        
        //--食材コードチェック
        if (!(cfValidateIsSyokuzaiCd_ById('idFoodCode_P_From','食材コードFrom',true))){
			return false;
		}
		
	    //--桁数チェック
	    if (!cfValidateLength_ById("idFoodCode_P_From", '13')) {
		    return false;
	    }

		if ($("input[name=rdoFoodRange_P]:checked").val() == <%= P_CON_FOODRANGE_FANGE %>) {
		    //--SQL文字チェックTo
            cfValidateSQL_ById('idFoodCode_P_To');
            
            //--全角⇒半角
            cfConvertToHankaku_ById('idFoodCode_P_To');
			
			//--食材コードチェック
            if (!(cfValidateIsSyokuzaiCd_ById('idFoodCode_P_To','食材コードTo',true))){
			return false;
		    }
		
			//--桁数チェック
	        if (!cfValidateLength_ById("idFoodCode_P_To", '13')) {
		        return false;
	        }
	 
		    //--大小比較
			if (!(cfValidateNumCompare_ById('idFoodCode_P_From', 'idFoodCode_P_To'))) {
				return false;
			}	
		}
	}
	
    //●食材名
    //--SQL文字チェック
    cfValidateSQL_ById('idFoodName_P');
    
    //--桁数チェック
	if (cfValidateZenkakuLength_ById('idFoodName_P', '50')==false){
		return false;
	}
	
	//--全角⇒半角
    cfConvertToHankaku_ById('idLastUpdateYear');
    
    //--妥当性チェック
	if (($("#idLastUpdateYear").val() != "0") && ($("#idLastUpdateYear").val() != "") || $("#idLastUpdateMonth").val() != "0" || $("#idLastUpdateDay").val() != "0") {
	    if (!cfValidateIsDate_ById("idLastUpdateYear", "idLastUpdateMonth", "idLastUpdateDay")) {
	        if($("#idLastUpdateYear").val() == "0" || $("#idLastUpdateYear").val() == ""){ $("#idLastUpdateYear").focus(); }
            else if($("#idLastUpdateMonth").val() == "0"){ $("#idLastUpdateMonth").focus(); }
            else if($("#idLastUpdateDay").val() == "0"){ $("#idLastUpdateDay").focus(); }
		    return false;
	    }
    }
    //--未来日チェック
    var xDate	= new Date($("#idLastUpdateYear").val(), $("#idLastUpdateMonth").val() -1, $("#idLastUpdateDay").val())
    var xNow	= new Date()
    if (xNow < xDate){
	    alert(cfReplaceMessage(MSG_ERR009_1, "最終更新日"));
	    $("#idLastUpdateYear").focus();
	    return false;
    }
    
    //●最終更新日（管理者）
    <% If apstrComType_sub = CON_ASPIT Then %>    
    //--範囲チェック
    if ($("#idLastUpdateYear").val() != ""){
        if (!cfValidateYearRange_ById("idLastUpdateYear")){ 
            return false; 
        }
    }
    <% End If %>
    
	return　true;
}

<%
'************************************************************************
'*	JS関数名    : asFoodSearch
'*	機能概要    : 食材検索実行(ajax)
'*	引数        : vPage :ページ方向
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'*  更新履歴    : Rev 15.2.20  在庫棚卸取扱区分追加 by 酒匂
'************************************************************************
%>
function asFoodSearch(vPage) { 
    var xDataMap
    var xShokuzaiCd_From    //食材コードFrom(カンマ区切り）
    
    var xChkFoodCd;
	var xChkFoodNm;
    var xChkFoodFlg;
    var xArrChkFoodCd;
    var rows;
    var xTmpCd;
    var xTmpNm;
    var xintStatus;
    
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    
    //食材コード取得
    var xTempArray
    if($("input[name=rdoFoodRange_P]:checked").val() == <%= P_CON_FOODRANGE_MULTI %>){
		// 複数選択時
		xShokuzaiCd_From = $("#idFoodCode_P_Multi").val();
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
		xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
		xTempArray = xShokuzaiCd_From.split(",");
		for (var i in xTempArray) {
		    if (xTempArray[i] != "") {
			} else {
				xTempArray.splice(i, 1);
			}
		}
		xShokuzaiCd_From = xTempArray.join(",");
	}else{
		// 複数選択以外
		xShokuzaiCd_From = $("#idFoodCode_P_From" ).val()
	}
		
	//----------------------------------------------------------------------------------------------------------------
	// 検索用値を取得(初回検索時のみ)
	// 現在ページでの選択状態のﾁｪｯｸﾎﾞｯｸｽvalue値を取得して、hiddenへ追加(初回検索時以外)
	if($("#hidFirstSearchFlg").val() == 1) {
	    // ページ遷移時に選択したﾁｪｯｸﾎﾞｯｸｽvalue値を取得
	    xChkFoodCd = $("#hidSelectFoodCD_Sub").val();
	    xChkFoodNm = $("#hidSelectFoodNM_Sub").val();	
		for(i = 0;i < idFoodSearchArea_MeisaiTable_C.rows.length-1;i++) {			
	        xTmpCd = $("#hidFoodCd_" + i).val();
	        xTmpNm = $("#hidFoodName_" + i).val();
	        
			xChkFoodFlg = 0
	
			if(xChkFoodCd == "") {			    
				if($("#chkCheck_" + i).attr("checked")) {
				//チェックあり
					xChkFoodCd = xTmpCd;
					xChkFoodNm = xTmpNm;
				}
			} else {			
				xArrChkFoodCd = xChkFoodCd.split(",");			   
				//同じ食材CDがないかチェック
				for(j = 0;j < xArrChkFoodCd.length;j++) {
					//同じ食材CDあり
					if (xArrChkFoodCd[j] == xTmpCd) {
						if ($("#chkCheck_" + i).attr("checked")==false) {
						//チェックなし						
							//チェックが外した場合は食材CDを削除
							xChkFoodCd = xChkFoodCd.replace(xTmpCd,"");
							xChkFoodNm = xChkFoodNm.replace(xTmpNm,"");
							
							//「,,」⇒「,」
							xChkFoodCd = xChkFoodCd.replace(",,",",");
							xChkFoodNm = xChkFoodNm.replace(",,",",");
							
							//先頭に「,」がある場合は削除
							if (xChkFoodCd.substring(0,1) == ",") {
								xChkFoodCd = xChkFoodCd.substring(1);
								xChkFoodNm = xChkFoodNm.substring(1);
							}

							//後方に「,」がある場合は削除
							if (xChkFoodCd.substring(xChkFoodCd.length - 1) == ",") {
								xChkFoodCd = xChkFoodCd.substring(0,xChkFoodCd.length - 1);
								xChkFoodNm = xChkFoodNm.substring(0,xChkFoodNm.length - 1);
							}
						}
					
						xChkFoodFlg = 1;
						break;
					}			
				}
				
				if (xChkFoodFlg == 0) {
							
					if ($("#chkCheck_" + i).attr("checked")) {
					//チェックあり
						xChkFoodCd = xChkFoodCd + "," + xTmpCd;
						xChkFoodNm = xChkFoodNm + "," + xTmpNm;
					}					
				}				
			}
		}	
	}else{
		xChkFoodCd = "";
		xChkFoodNm = "";		
	}
    
	$("#hidSelectFoodCD_Sub").val(xChkFoodCd);
    $("#hidSelectFoodNM_Sub").val(xChkFoodNm);  
	//----------------------------------------------------------------------------------------------------------------
	
	//登録状況がM_在庫ｺﾝﾄﾛｰﾙなしOr仕入ログイン時の場合 かつ 「未設定」選択時は「発注未設定」扱いにする
    if("<%= apblnGyomuShowFlg %>" == "False" && $("input[name=rdoStatus_P]:checked").val() == <%= P_CON_STATUS_NONE %>){
        xintStatus = "<%= P_CON_STATUS_ORDER_NO %>"
    }else{
        xintStatus = $("input[name=rdoStatus_P]:checked").val()
    }
    
   	xDataMap = {
   	      strLogName            : "<% = apstrLogName %>"
   	    , intMethod             : $("input[name=rdoMethod]:checked").val()          //登録方法
   	    , lngSelectKigyoCd      : $("#idKigyoSelector").val()                       //選択企業コード
   	    , intDaibunruiCd        : $("#idDaiBunruiSelector").val()                   //大分類コード
        , strFoodCd_From        : xShokuzaiCd_From                                  //食材コードFrom
        , strFoodCd_To          : $("#idFoodCode_P_To").val()                       //食材コードTo
        , intFoodCodeRange      : $("input[name=rdoFoodRange_P]:checked").val()     //食材コード検索範囲
        , strFoodName           : afAjaxSearch_EscapeSJIS($("#idFoodName_P").val()) //食材名称
        , intFoodNameRange      : $("input[name=rdoFoodNm_P]:checked").val()        //食材名称検索範囲
        , intFoodUse            : $("input[name=rdoFoodUse_P]:checked").val()       //発注仕入取扱区分
        <% If apblnGyomuShowFlg = true Then %>
        , intFoodUseZaiko       : $("input[name=rdoFoodUseZaiko_P]:checked").val()  //在庫棚卸取扱区分
        <% End If %>
        , intUnapproved         : $("input[name=rdoUnapproved_P]:checked").val()    //企業未承認
        , intLastUpdateYear     : $("#idLastUpdateYear").val()                      //最終更新日（年）
        , intLastUpdateMonth    : $("#idLastUpdateMonth").val()                     //最終更新日（月）
        , intLastUpdateDay      : $("#idLastUpdateDay").val()                       //最終更新日（日）
        , intStatus             : xintStatus                                        //登録状況
        , intPage               : vPage                                             //ページ方向
        , intListCnt            : $("#selList_P").val()                             //表示件数
        , intRcdNumber          : $("input[name=hidRcdNumber_P]").val()             //開始レコード位置
        , hidChkFoodCd          : xChkFoodCd
        , blnShowFlg            : "<%= apblnGyomuShowFlg %>"    // 登録状況の項目表示ﾌﾗｸﾞ（全項目表示="True" それ以外="False")
	}
	//asDebugShowMap(xDataMap)

	$("#divFoodList").load
		(  "FoodSet_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asFoodSearch_CallBack(text, status);}
		);
}

<%
'************************************************************************
'*	JS関数名    : asFoodSearch_CallBack
'*	機能概要    : コールバック(明細)
'*	引数        : text
'*	　　        : status
'*	備考        : 無し
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
%>
function asFoodSearch_CallBack(text, status) {
	
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// 明細Divを表示化
		$("#divFoodList").show();
		//単一食材/複数食材の表示処理
		asView_P();
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<% If apblnConst_DebugMode Then %>
		    // エラー内容をHTML表示
		    $("#divFoodList").html(text);
		    $("#divFoodList").show();
		<% End If %>
	}
	
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

// -->
</script>
<%  
End Sub
%>
