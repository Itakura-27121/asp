<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateSelectBox()
    '営業所セレクトを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", apblnConst_DebugMode)
	'企業セレクトを使用
	Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", apblnConst_DebugMode)
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Shiiresaki("idTenpoSelector", apblnConst_DebugMode)
	'配送パターンセレクトボックスを利用
	Call csIncludeHaisoPatternSelectHeader_Shiiresaki("idHaisouSelector", apblnConst_DebugMode)

	'営業所検索レイヤーを利用
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
	'企業検索レイヤーを利用
	Call csIncludeKigyoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Shiiresaki(True, apblnConst_DebugMode)
end Sub


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*  更新履歴    : Rev 14.04.09 1or6週間ずらすボタン追加 by 佐藤
'*              : Rev 21.12.23 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応（s-1103） by 吉村
'*  　　　　    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	Call asCreateSelectBox()
%>

<script type="text/javascript">
<!--
var P_CON_CONFIRM_MSG  = "今設定されようとした内容は更新されませんが、よろしいですか？\n更新する場合はキャンセルし「更新」ボタンを押してください。";			
var P_CON_CONFIRM_MSG2 = "今設定されようとした内容は登録されませんが、よろしいですか？\n登録する場合はキャンセルし「設定」ボタンを押してください。";			

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){

    afGetYoubiFrom();

	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("img.img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$("img.img_button").attr("disabled", "true");

		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
		    case "idJuchuCloseImg":
		        $("#idMeisaiTestLayerMeisai").html("");
		        cfClosePopupSecond();
		        break;
		    case "idShimeCloseImg":
		        $("#idMeisaiTestLayerMeisai").html("");
		        cfClosePopupSecond();
		        break;
		    case "idQjitsuCloseImg":
		        $("#idMeisaiTestLayerMeisai").html("");
		        cfClosePopupSecond();
		        break;
		    case "nameImgCmdMeisaiReset":    //meisai_検索部リセット
		        asMeisaiReset();
		        break;
		    case "nameImgCmdKensakuReset":
		        asKensakuReset();  //kensaku_JuchuDate_検索部リセット
		        break;
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				if (!asMeisaiCheck()){
				    break;
				}
				$("#idhidInterval").val("0")
				asMeisaiSearch();
				break;
			case "imgCmdInsert":	// 『新規登録』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				asOpenPopupMeisaiTestLayer();
				break;
		    case "Kensaku":         //  『レイヤーでの検索実行』
		        $(window).scrollTop(0);
		        if (!asKensakuCheck()){
				    break;
				}
		        afAjaxWaitShow()
		        asToggleKensaku();
		        break;
		    case "imgBackUrl":  //『戻る』（コマンド)
				frmBackUrl.submit();
				break;
		    case "img_Return":
		        $(window).scrollTop(0);
		        $("#idLayer1").css("display", "block");
		        $("#idLayer2").css("display", "none");
		        $("#idLayer2").html("");
		        break;
		    case "nameUpdateKensakuImg":        //更新ボタン押下時
		        
                //14.04.09 add
                //警告確認用フラグ
		        $("#hidSInputMeisaiModify").val('true');

                //22.12.13 add

                //画面表示の納品日のフォーマットを作成
		        xStrNohinbi = $("#idSendNohinBi").val();
		        xTestNohinbiList = xStrNohinbi.split('/');
		        xNohinbiFormat = "";
		        xNohinbiFormat += xTestNohinbiList[0];
		        xNohinbiFormat += "年";
		        xNohinbiFormat += xTestNohinbiList[1];
		        xNohinbiFormat += "月";
		        xNohinbiFormat += xTestNohinbiList[2];
		        xNohinbiFormat += "日";
		        xNohinbiFormat += "(" + $("#idSendNohinBiWeekDay").val() + ")";

		        var xArrayTenpoJuchubi = [];
		        //受注日(店舗)
		        $(".cell_field_TE + .ZEN_T").each(function(i, o){
		            xArrayTenpoJuchubi.push($(o).text());
		        });

		        var xArrayTenpoTime = [];
		        var xArrayIdTenpo = [];
                //締時間(店舗)
		        $(".cell_field_TE + .ZEN_S").each(function(i, o){
		            xArrayTenpoTime.push($(o).text());
		            xArrayIdTenpo.push($(o).attr("id"));
		        });

		        var xArrayKigyoJuchubi = [];
		        //受注日(企業)
		        $(".cell_field_KI + .ZEN_T").not(".cell_field_TE").each(function(i, o){
		            if($(o).css("display") != "none"){
		                xArrayKigyoJuchubi.push($(o).text());
		            }
		        });

		        var xArrayKigyoTime = [];
		        var xArrayIdKigyo = [];
		        //締時間(企業)
		        $(".cell_field_KI + .ZEN_S").not(".cell_field_TE").each(function(i, o){
		            if($(o).css("display") != "none"){
		                xArrayKigyoTime.push($(o).text());
		                xArrayIdKigyo.push($(o).attr("id"));
		            }
		        });

		        var xArrayZenEigyoJuchubi = [];
		        //受注日(全営業所)
		        $(".cell_field_ZEN + .ZEN_T").not(".cell_field_TE").each(function(i, o){
		            if($(o).css("display") != "none"){
		                xArrayZenEigyoJuchubi.push($(o).text());
		            }
		        });

		        var xArrayZenEigyoTime = [];
		        var xArrayIdZenEigyo = [];
		        //締時間(全営業所)
		        $(".cell_field_ZEN + .ZEN_S").not(".cell_field_TE").each(function(i, o){
		            if($(o).css("display") != "none"){
		                xArrayZenEigyoTime.push($(o).text());
		                xArrayIdZenEigyo.push($(o).attr("id"));
		            }
		        });

		        var xArrayEigyoJuchubi = [];
		        //受注日(営業所検索の全選択)
		        $(".cell_field_EI + .ZEN_T").not(".cell_field_TE").each(function(i, o){
		            if($(o).css("display") != "none"){
		                xArrayEigyoJuchubi.push($(o).text());
		            }
		        });

		        var xArrayEigyoTime = [];
		        var xArrayIdEigyo = [];
		        //締時間(営業所検索の全選択)
		        $(".cell_field_EI + .ZEN_S").not(".cell_field_TE").each(function(i, o){
		            if($(o).css("display") != "none"){
		                xArrayEigyoTime.push($(o).text());
		                xArrayIdEigyo.push($(o).attr("id"));
		            }
		        });

                //アラート表示可否
		        var xIsAlert = false;
		        var xListEmptyID = [];

		        //「24:00～28:00」の締時間照らし合わせ用
		        var xStrShimejikanList = [];  
		        xStrShimejikanList = ['24:00（00:00）','24:30（00:30）','25:00（00:00）','25:30（01:30）', '26:00（02:00）',
                    '26:30（02:30）','27:00（03:00）','27:30（03:30）','28:00（04:00）'];

                //店舗選択の締時間超過チェック
		        xArrayTenpoJuchubi.forEach(function(elem, index) {
		            if (elem = xNohinbiFormat) {
		                if (xStrShimejikanList.indexOf(xArrayTenpoTime[index]) > -1) {
		                    xIsAlert = true;
		                } else if (xArrayTenpoTime[index] == "") {
		                    xListEmptyID.push(xArrayIdTenpo[index]);
		                }
		            }
		        });

		        //企業選択の締時間超過チェック
		        xArrayKigyoJuchubi.forEach(function(elem, index) {
		            if (elem = xNohinbiFormat) {
		                if (xStrShimejikanList.indexOf(xArrayKigyoTime[index]) > -1) {
		                    xIsAlert = true;
		                } else if (xArrayKigyoTime[index] == "") {
		                    xListEmptyID.push(xArrayIdKigyo[index]);
		                }
		            }
		        });

		        //全営業所選択の締時間超過チェック
		        xArrayZenEigyoJuchubi.forEach(function(elem, index) {
		            if (elem = xNohinbiFormat) {
		                if (xStrShimejikanList.indexOf(xArrayZenEigyoTime[index]) > -1) {
		                    xIsAlert = true;
		                } else if (xArrayZenEigyoTime[index] == "") {
		                    xListEmptyID.push(xArrayIdZenEigyo[index]);
		                }
		            }
		        });

		        //営業所検索で全選択の場合の締時間超過チェック
		        xArrayEigyoJuchubi.forEach(function(value, index) {
		            if (value = xNohinbiFormat) {
		                if (xStrShimejikanList.indexOf(xArrayEigyoTime[index]) > -1) {
		                    xIsAlert = true;
		                } else if (xArrayEigyoTime[index] == "") {
		                    xListEmptyID.push(xArrayIdEigyo[index]);
		                }
		            }
		        });

                //「-」区切りで格納する一時的な配列
		        var xStrDataList = [];
                //営業所CD
		        var xEigyoshoCD = "";
                //企業CD
		        var xKigyoCD = "";
                //店舗CD
		        var xTenpoCD = "";
		        //納品日の曜日
		        var xNohinbiYoubi = "";

		        if (xListEmptyID.length > 0) {
		            xListEmptyID.forEach(function(value, index) {
		                xStrDataList = value.split("-");
		                xEigyoshoCD += xStrDataList[1] + ",";
		                xKigyoCD += xStrDataList[2] + ",";
		                xTenpoCD += xStrDataList[3] + ",";
		            });
		            xEigyoshoCD = xEigyoshoCD.slice(0, -1);
		            xKigyoCD = xKigyoCD.slice(0, -1);
		            xTenpoCD = xTenpoCD.slice(0, -1);
		        }

		        switch($("#idSendNohinBiWeekDay").val()) {
		            case "日":
		                xNohinbiYoubi = 1;
		                break;
		            case "月":
		                xNohinbiYoubi = 2;
		                break;
		            case "火":
		                xNohinbiYoubi = 3;
		                break;
		            case "水":
		                xNohinbiYoubi = 4;
		                break;
		            case "木":
		                xNohinbiYoubi = 5;
		                break;
		            case "金":
		                xNohinbiYoubi = 6;
		                break;
		            case "土":
		                xNohinbiYoubi = 7;
		                break;
		            default:
		        }

		        //アラート文章作成
		        xStrNohinbi = cfDateAdd("d",1,xStrNohinbi).replace(" 00:00:00", "");
		        xStrDayList = xStrNohinbi.split("/");
		        xStrAlert = "締時間が日付を跨いでいるため、受注日が納品日の翌日("
		        xStrAlert += xStrDayList[0];
		        xStrAlert += "年";
		        xStrAlert += xStrDayList[1];
		        xStrAlert += "月";
		        xStrAlert += xStrDayList[2];
		        xStrAlert += "日)となります。設定を見直してください。";

		        if (xIsAlert == true) {
		            alert(xStrAlert);
		            break;
		        }
		    
		        var res = confirm("更新します。よろしいですか？");
		        if(res == true){
		            afKensakuUpdate(xEigyoshoCD,xKigyoCD,xTenpoCD,xNohinbiYoubi);
		            if ($("#hidExistShimejikan").val() == "1") {
		                alert(xStrAlert);
		                break;
		            }
		        }
		        break;
		    
		    /* ★★★------------------ FROM  ------------------★★★*/    
		    case "imgBefore6":    //
		        $("#idhidInterval").val("-6");
		        asMeisaiSearch();
		        break;
		    case "imgBefore1":    //
		        $("#idhidInterval").val("-1");
		        asMeisaiSearch();
		        break;
		    case "imgAfter1":    //
		        $("#idhidInterval").val("1");
		        asMeisaiSearch();
		        break;
		    case "imgAfter6":    //
		        $("#idhidInterval").val("6");
		        asMeisaiSearch();
		        break;
		    /* ★★★------------------ TO  ------------------★★★*/    
	
		}
		
		// 全画像ボタンのDisabled解除
		$("img.img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgCmdInsert]").css("display", "block");
	$("img[name=imgCmdRedirectHaisoPattern]").css("display", "block");
	
	<%If apstrBackUrl <> "" Then %>
        $("img[name=imgBackUrl]").css("display", "block");
    <%End If %>
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//レイヤーでの閉じるボタン実行時
	$("#idLayerClose").live("click",function(){
    //検索条件のIDが表示か非表示かどうかで確認メッセージの出力を判定
        if($("#divAjaxKensaku").html() == ""){
            //
        }else if(0 < $("#idLayer1").size() && document.getElementById('idLayer1').style.display == 'none'){
            if ($("#hidSInputMeisaiModify").val() == 'true') {
                if (!confirm(P_CON_CONFIRM_MSG)) {
		            return false;
	            }            
            }	        
	        
        }else if (0 < $("#idLayer3").size() && document.getElementById('idLayer3').style.display == 'none'){   
            if ($("#hidSInputMeisaiModify").val() == 'true') {
                if (!confirm(P_CON_CONFIRM_MSG)) {
		            return false;
	            }            
            }
        }
        funcOriginal();
        $("#idMeisaiTestLayerMeisai").html("");
	});
	
	$("[name='rdoSetting_Ajax']").live("click",function(){
	    if ( this.value == "1" ){
	        $("#idLabelDate").text("納品日");
	    }else{
	        $("#idLabelDate").text("受注日");
	    }
	});
	
	//設定ボタンクリック時
	$("[id^='idBtKubun']").live("click",function(){
	    var xId = $(this).attr("id");
	    var xName = $(this).attr("name");
	    
	    if(xName == "SettingPushOn"){
	        afAjaxWaitShow();
	        $(window).scrollTop(0);
	        asOpenPopupMeisaiTestLayerAndKensaku(xId.substr(10));
	        afAjaxWaitHide();
	    }
	});
	
	//カレンダー日付クリック時
	$("[id^='calLinkID']").live("click",function(){
	    var xId = $(this).attr("id");
	    var yId = xId.substr(9);
	    var xYear = $("#calSetID"+yId+"-year").val();
	    var xMonth = $("#calSetID"+yId+"-month").val();
	    var xDay = $("#calSetID"+yId+"-day").val();
	    $(window).scrollTop(0);
	    asOpenPopupMeisaiTestLayerFromCal(xYear,xMonth,xDay);
	    
	});
	
	//****************************************
 	//閉じる前にアラート(レイヤー１段目)
 	<%' cfClosePopupに割り込み %>
 	var funcOriginal = cfClosePopup;
	cfClosePopup = function() {
        //検索条件のIDが表示か非表示かどうかで確認メッセージの出力を判定
        if($("#divAjaxKensaku").html() == ""){
            //
        }else if(0 < $("#idLayer1").size() && document.getElementById('idLayer1').style.display == 'none'){        
            if ($("#hidSInputMeisaiModify").val() == 'true') {
                if (!confirm(P_CON_CONFIRM_MSG)) {
		            return false;
	            }            
            }

        }else if (0 < $("#idLayer3").size() && document.getElementById('idLayer3').style.display == 'none'){   
            if ($("#hidSInputMeisaiModify").val() == 'true') {
	            if (!confirm(P_CON_CONFIRM_MSG)) {
		            return false;
	            }            
            }
        }
	    funcOriginal();
	}

 	//閉じる前にアラート(レイヤー２段目)
 	<%' cfClosePopupSecondに割り込み %>
 	var funcOriginalSecond = cfClosePopupSecond;
	cfClosePopupSecond = function() {
	    if(0 < $("#idLayer1").size() && document.getElementById('idLayer1').style.display == 'none'){
            if (!confirm(P_CON_CONFIRM_MSG2)) {
		        return false;
	        }
        }else if (0 < $("#idLayer3").size() && document.getElementById('idLayer3').style.display == 'none'){   
	        if (!confirm(P_CON_CONFIRM_MSG2)) {
		        return false;
	        }
        }
	    funcOriginalSecond();
	}
	
	//２段レイヤーの設定ボタン押下時は確認メッセージ回避
	$("#idKensakuQjitsuSettingImg").live("click",function(){
	    if(asAjaxQjitsuCheck()==true){
	        var xId = $("#idKensakuQjitsu-TempID").val().split("-");
	        var res = false;
	        
	        if(xId[1]=="0" && xId[2]=="0" && xId[3]=="0"){
	            res = confirm("指定された日付の全営業所・全企業の受注が受けられなくなります。\n よろしいですか？");
	        }else if(xId[1]=="0" && xId[2]!="0" && xId[3]=="0"){
	            res = confirm("今選択した営業所以外の全営業所の受注が\n受けられなくなりますが、よろしいですか？");
	        }else if(xId[1]!="0" && xId[2]=="0" && xId[3]=="0"){
	            res = confirm("全企業の受注が受けられなくなりますが、\n よろしいですか？");
	        }else{
	            res = true;
	        }
	        
	        if(res == true){
	            asSetQJitsu();
	            funcOriginalSecond();
	        }
	
	    }
        
	});
	$("#idKensakuJuchuDateSettingImg").live("click",function(){
	    if(asAjaxJuchuDateCheck()==true){
	        var xId = $("#idKensakuJuchuDate-TempID").val().split("-");
	        var res = false;
	        
	        if(xId[1]=="0" && xId[2]=="0" && xId[3]=="0"){
	            res = confirm("全営業所全企業の受注を受けることになりますが、\n よろしいですか？");
	        }else if(xId[1]=="0" && xId[2]!="0" && xId[3]=="0"){
	            res = confirm("全営業所の受注を受けることになりますが、\n よろしいですか？");
	        }else if(xId[1]!="0" && xId[2]=="0" && xId[3]=="0"){
	            res = confirm("全企業の受注を受けることになりますが、\n よろしいですか？");
	        }else{
	            res = true;
	        }
	        
	        if(res == true){
	            asSetJuchuDate();
	            funcOriginalSecond();
	        }
	    }  
        
	});
	$("#idKensakuShimeTimeSettingImg").live("click",function(){
	    if(asAjaxShimeTimeCheck()==true){
	
	        asSetShimeTime();
	        funcOriginalSecond();
	    }
        
	});
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


function asSetLayerDisplay(vObj){

//休日・配送・締時間ボタンクリック時
    
    //id格納
    var xId = vObj.id;
    var xIdArray = xId.split("-");
    
    //hidden項目に格納(設定ボタン時に利用できるようにする)
    $("#idKensakuShimeTime-TempID").val(xId);
    $("#idKensakuJuchuDate-TempID").val(xId);
    $("#idKensakuQjitsu-TempID").val(xId);
    
    var res = false;
    //配列に分解
    
    //14.04.09 add
    //警告確認用フラグ
    $("#hidSInputMeisaiModify").val('true');
    
    var yId = xIdArray[0] + "-" +  xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4];
    
    //企業配下変更用
    var xKigyoID = xIdArray[0] + "-" + xIdArray[1] + "-" + xIdArray[2];
    //営業所配下変更用
    var xEigyoID = xIdArray[0] + "-" + xIdArray[1];
    //全企業配下変更用
    var xAllKigyoID = xIdArray[0];
    //hasClassで利用するClass
    var xClassName = asGetClassName(xIdArray[5]);
    //休日なら追加配送がclassを持っているかどうか
    var xHaveClassBool = asHaveClassBool(xIdArray);
    
    //表示区分
    var xHyojiKubun = Number($("#idHyojiKubun").val());
    var xSetteiKubun = Number($("#idSetteiKubun").val());
    
    var xMessage1 = "";
    var xMessage2 = "";
    
    var xFromHaisoFlag;

    //すでに登録がある場合に表示
    if( $("#"+xId).hasClass(xClassName)){
        if(xSetteiKubun == 2){
            if(Number(xIdArray[5]) == 4 || Number(xIdArray[5]) == 5 || Number(xIdArray[5]) == 6){    
                xFromHaisoFlag = $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4]+"-FromHaisoFlag").val();
                
            }else if(Number(xIdArray[5]) == 1 || Number(xIdArray[5]) == 2 || Number(xIdArray[5]) == 3){

                xFromHaisoFlag = $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-0-"+xIdArray[4]+"-FromHaisoFlag").val();
                
            }else if(Number(xIdArray[5]) == 10 || Number(xIdArray[5]) == 11 || Number(xIdArray[5]) == 12){

                xFromHaisoFlag = $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-0-0-"+xIdArray[4]+"-FromHaisoFlag").val();
                
            }else if(Number(xIdArray[5]) == 16 || Number(xIdArray[5]) == 17 || Number(xIdArray[5]) == 18){
                
                xFromHaisoFlag = $("#"+xIdArray[0]+"Update-0-0-0-"+xIdArray[4]+"-FromHaisoFlag").val();

            }
            
            if(Number(xFromHaisoFlag) == 1){
                return;
            }
        }
        if(xIdArray[5] == "1" || xIdArray[5] == "4" || xIdArray[5] == "10" || xIdArray[5] == "16"){
            res = confirm("休日設定を解除します。よろしいですか？");
        }else if(xIdArray[5] == "2" || xIdArray[5] == "5" || xIdArray[5] == "11" || xIdArray[5] == "17"){
            res = confirm("配送設定を解除します。よろしいですか？");
        }else{
            res = confirm("締時間設定を解除します。よろしいですか？");
        }

    }else{
        res = "notHaveClass";
    }
    
    if(res == false){
        //解除せず終了
        return;
    }
    
    var _xParentClassArray;
    var _xParentClass = "";
    var _xUnderClassArray;
    var _xUnderClass = ""
    
    if(res == true){
        //登録を解除する
        var xSrc = asToggleImage(xId);
        $("#"+xId).removeClass(xClassName).addClass("class_kensaku_G").attr("src",xSrc);


        if(Number(xIdArray[5]) == 4 || Number(xIdArray[5]) == 5 || Number(xIdArray[5]) == 6){
        
            _xParentClassArray = $(vObj).parent("td").attr("class").split(" ");
            for(var i = 0; i < _xParentClassArray.length; i++){
                if(_xParentClassArray[i].slice(0, 2) == "td" ){
                    _xParentClass = _xParentClassArray[i];
                }
            }
            _xParentClass = $.trim(_xParentClass);
            $("."+_xParentClass).removeClass("cell_field_TE"); 　//背景色
            
            $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4]+"-DataSendFlag").val(2);    //登録をするか判定するフラグ
            
        }else if(Number(xIdArray[5]) == 1 || Number(xIdArray[5]) == 2 || Number(xIdArray[5]) == 3){
        
            //上位・下位データ存在ﾁｪｯｸに利用
            if(Number($("#idSendEigyoshoCD").val()) == 0){
                $("#hidZenEigyoKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("無");
            }else{
                $("#hidKakuEigyoKakuKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("無");
            }
            
            _xParentClassArray = $(vObj).parent("td").attr("class").split(" ");
            for(var i = 0; i < _xParentClassArray.length; i++){
                if(_xParentClassArray[i].slice(0, 2) == "td" ){
                    _xParentClass = _xParentClassArray[i];
                }
            }
            _xParentClass = $.trim(_xParentClass);
            //
            //全営業所の場合,配下も解除
            //
            _xUnderClassArray = _xParentClass.split("-");
            if(Number(_xUnderClassArray[1]) == 0){
                if(Number($("#idSendEigyoshoCD").val()) == 0){
                    
                    if( Number($("."+_xParentClass).not("[value='2']").next().next().next().next().next().next().next().next().next("td:first").val()) == 2 ){
                        $("."+_xParentClass).not("[value='2'],[value='4']").removeClass("cell_field_KI"); 　//背景色
                    }else{
                        $("."+_xParentClass).not("[value='2']").removeClass("cell_field_KI"); 　//背景色
                    }
                }else{
                    $("."+_xParentClass).removeClass("cell_field_KI"); 　//背景色
                }
                //全営業所を分離
                if(Number($("#idSendEigyoshoCD").val()) == 0){
                    $("[name^='idKensaku-'][name*='-"+_xUnderClassArray[2]+"-']").not("[value='2']").removeClass("cell_field_KI");
                }else{
                    $("[name^='td-'][name$='-"+_xUnderClassArray[2]+"-0']").not("[value='2']").removeClass("cell_field_KI");
                    $("[name^='idKensaku-'][name*='-"+_xUnderClassArray[2]+"-']").not("[value='2']").removeClass("cell_field_KI");
                }
            }else{
                $("."+_xParentClass).removeClass("cell_field_KI"); 　//背景色
            }
            
            $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-0-"+xIdArray[4]+"-DataSendFlag").val(2);    //登録をするか判定するフラグ
        }else if(Number(xIdArray[5]) == 10 || Number(xIdArray[5]) == 11 || Number(xIdArray[5]) == 12){
        
            //上位・下位データ存在ﾁｪｯｸに利用(営業所<>0)
            if(Number($("#idSendEigyoshoCD").val()) != 0){
                $("#hidKakuEigyoZenKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("無");
            }
        
            _xParentClassArray = $(vObj).parent("td").attr("class").split(" ");
            for(var i = 0; i < _xParentClassArray.length; i++){
                if(_xParentClassArray[i].slice(0, 2) == "td" ){
                    _xParentClass = _xParentClassArray[i];
                }
            }
            _xParentClass = $.trim(_xParentClass);
            $("."+_xParentClass).removeClass("cell_field_EI"); 　//背景色

            $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-0-0-"+xIdArray[4]+"-DataSendFlag").val(2);    //登録をするか判定するフラグ
            
        }else if(Number(xIdArray[5]) == 16 || Number(xIdArray[5]) == 17 || Number(xIdArray[5]) == 18){
        
            _xParentClassArray = $(vObj).parent("td").attr("class").split(" ");
            for(var i = 0; i < _xParentClassArray.length; i++){
                if(_xParentClassArray[i].slice(0, 2) == "td" ){
                    _xParentClass = _xParentClassArray[i];
                }
            }
            _xParentClass = $.trim(_xParentClass);
            
            _xUnderClassArray = _xParentClass.split("-");
            
            if(Number(_xUnderClassArray[1]) == 0){
                if(Number($("#idSendEigyoshoCD").val()) == 0){
                    $("."+_xParentClass).not("[value='5']").removeClass("cell_field_ZEN"); 　//背景色
                }else{
                    $("."+_xParentClass).removeClass("cell_field_ZEN"); 　//背景色
                    $("[name^='td-'][name$='-0-0']").not("[value='5']").removeClass("cell_field_ZEN");
                }
            }else{
                $("."+_xParentClass).removeClass("cell_field_ZEN"); 　//背景色
            }
            
     
            $("#"+xIdArray[0]+"Update-0-0-0-"+xIdArray[4]+"-DataSendFlag").val(2);    //登録をするか判定するフラグ

        }
        
        $("#idSet1").css("display","none");
        $("#idSet2").css("display","none");
    }
    
    if (res == true){
    
        switch(Number(xIdArray[5])){
            /*休日・追加配送*/
            //企業配下
            case 1:
            case 2:
            //営業所配下
            case 10:
            case 11:
            //全営業所配下
            case 16:
            case 17:
            /*締時間*/
            case 3:
            case 12:
            case 18:
                                   
                var yId;
                var xUpKigyo_Q;
                var xUpKigyo_T;
                var xUpKigyo_S;
                var xUpEigyo_Q;
                var xUpEigyo_T;
                var xUpEigyo_S;
                var xUpZen_Q;
                var xUpZen_T;
                var xUpZen_S;
                var _target;
                
                
                xUpEigyo_Q = $("#"+xEigyoID+"-0-0-99999999-13");
                xUpZen_Q   = $("#"+xAllKigyoID+"-0-0-0-99999999-19");
                
                xUpEigyo_T = $("#"+xEigyoID+"-0-0-99999999-14");
                xUpZen_T   = $("#"+xAllKigyoID+"-0-0-0-99999999-20");
                
                xUpEigyo_S = $("#"+xEigyoID+"-0-0-99999999-15");
                xUpZen_S   = $("#"+xAllKigyoID+"-0-0-0-99999999-21");
                
                //企業
                if(Number(xIdArray[5]) == 1 || Number(xIdArray[5]) == 2 || Number(xIdArray[5]) == 3){     

                    var xTime = (new Date()).getTime();
                    var xEndTime = 0;
                    var xTimeLabel = "";
                    var xTenpoIdTemp = $("#"+yId+"-TenpoTextID").val();
                    var xHontai;
                    var zIdArray;
                    var zId;
                    var zLabel = "";
                    var zNum = "";
                    var zAddClass = "";

                    var xTenpoId;
                    
                    //店舗表示有のとき
                    if(xHyojiKubun == 1){
                        
                        //全営業所かどうか
                        if(Number(xIdArray[1]) == 0){
                            xTenpoId = "#idSettingAll td[name^='idKensaku-'][name*='-"+xIdArray[2]+"-'][name$='-7']";
                            var _xParentClass;
                            _xParentClass = $("#"+xId).parent("td").attr("class");
                            _xParentClass = $.trim(_xParentClass);
                            
                            _xUnderClassArray = _xParentClass.split("-");
                            if(Number(_xUnderClassArray[1]) == 0){
                                if(Number($("#idSendEigyoshoCD").val()) == 0){
                                    //全営業所のみを分離
                                }else{
                                    $("[name^='td-'][name$='-"+_xUnderClassArray[2]+"-0']").not("[value='2']").removeClass("cell_field_KI");
                                }
                            }
                        
                        }else{
                            xTenpoId = "#idSettingAll td[name^='"+xTenpoIdTemp+"-'][name$='-7']";
                        }
                        
                        $(xTenpoId).filter(function (index) {
                            xHontai = $(this);
                            //alert("デバッグ用:"+xUpEigyo_Q.val());   
                            zIdArray = xHontai.attr("id").split("-");
                            zId = zIdArray[0] + "-" +  zIdArray[1] + "-" + zIdArray[2] + "-" + zIdArray[3] + "-" + zIdArray[4];
                            //全営業所のときのみ稼動(各営業所企業データは削除しない)
                            if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 2){
                                //スルー
                            
                            //全営業所のときのみ稼動(各営業所全企業データは削除しない)
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 3){
                                //各営業所全企業+全営業所企業のときは背景色を営業所に変更
                                var _KigyoUpdateFlag = $("[name='"+ $("#"+zId+"-KigyoTextID").val() + "-22']:eq("+index+")").val();
                                if (_KigyoUpdateFlag == 4){
                                    $("[name='td-0-"+zIdArray[2]+"-0']:eq("+index+")").addClass("cell_field_EI");
                                }
                            
                            //全営業所のときのみ稼動(全企業全営業所データがあるときのみ更新する)
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xUpZen_Q.val()) == 5 && Number(xHontai.val()) != 1){
                                zLabel = xUpZen_Q.text();
                                zNum = 5;
                                zAddClass = "cell_field_ZEN";
                                _target = $("#"+zId+"-8");
                                _target.text(xUpZen_T.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                                _target = $("#"+zId+"-9");
                                _target.text(xUpZen_S.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                            //全営業所のときのみ稼動(全営業所企業データのとき)
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 4){
                                
                                zLabel = "";
                                zNum = 0;
                                zAddClass = "";
                                _target = $("#"+zId+"-8");
                                _target.text("").val(zNum).removeClass("cell_field_KI");
                                _target = $("#"+zId+"-9");
                                _target.text("").val(zNum).removeClass("cell_field_KI");
                            
                            //************ここから各営業*************
                            }else if(Number(xUpEigyo_Q.val()) == 3 && Number(xHontai.val()) != 1){
                                zLabel = xUpEigyo_Q.text();
                                zNum = 3;
                                zAddClass = "cell_field_EI";
                                _target = $("#"+zId+"-8");
                                _target.text(xUpEigyo_T.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_EI");
                                _target = $("#"+zId+"-9");
                                _target.text(xUpEigyo_S.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_EI");
                            }else if(Number(xUpZen_Q.val()) == 4 && Number(xHontai.val()) != 1){
                                zLabel = xUpZen_Q.text();
                                zNum = 4;
                                zAddClass = "cell_field_ZEN";
                                _target = $("#"+zId+"-8");
                                _target.text(xUpZen_T.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                                _target = $("#"+zId+"-9");
                                _target.text(xUpZen_S.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                            //上位営業所(各営業所全企業)データが無いとき
                            }else if(Number(xUpEigyo_Q.val()) == 0 && Number(xHontai.val()) != 1){
                                zLabel = "";
                                zNum = 0;
                                zAddClass = "";
                                _target = $("#"+zId+"-8");
                                _target.text("").val(0).removeClass("cell_field_KI");
                                _target = $("#"+zId+"-9");
                                _target.text("").val(0).removeClass("cell_field_KI");
                            //店舗があるとき(全営業所ではないとき)
                            }else if(Number(xUpEigyo_Q.val()) != 0 && Number(xHontai.val()) == 1){
                                //背景色だけ削除する
                                _target = $("#"+zId+"-7");
                                _target.removeClass("cell_field_KI");
                                _target = $("#"+zId+"-8");
                                _target.removeClass("cell_field_KI");
                                _target = $("#"+zId+"-9");
                                _target.removeClass("cell_field_KI");
                            }
                            //全営業所のときを分離
                            if(Number($("#idSendEigyoshoCD").val()) == 0 && (Number(xHontai.val()) == 1 || Number(xHontai.val()) == 2 || Number(xHontai.val()) == 3 )){
                                return false;
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0){
                                return true;
                            }else if(Number($("#idSendEigyoshoCD").val()) != 0){
                                return Number(xHontai.val()) != 1;
                            }
                        }).text(zLabel).val(zNum).removeClass("cell_field_KI").addClass(zAddClass);
                        
                        
                        //表示区分=1のときのみ実施
                        if(Number(xUpEigyo_Q.val()) == 3){
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-22").text(xUpEigyo_Q.text()).val(3).removeClass("cell_field_KI").addClass("cell_field_EI");
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-23").text(xUpEigyo_T.text()).val(3).removeClass("cell_field_KI").addClass("cell_field_EI");
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-24").text(xUpEigyo_S.text()).val(3).removeClass("cell_field_KI").addClass("cell_field_EI");
                        }else if(Number(xUpZen_Q.val()) == 4){
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-22").text(xUpZen_Q.text()).val(4).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-23").text(xUpZen_T.text()).val(4).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-24").text(xUpZen_S.text()).val(4).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                        }else{
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-22").text("").val(0).removeClass("cell_field_KI");
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-23").text("").val(0).removeClass("cell_field_KI");
                            $("#"+xKigyoID+"-0-"+xIdArray[4]+"-24").text("").val(0).removeClass("cell_field_KI");
                        }
                        
                    }
                    if(xHyojiKubun == 2){               
                        
                        //全営業所かどうか
                        if(Number(xIdArray[1]) == 0){
                            xTenpoId = "#idSettingAll td[name^='idKensaku-'][name*='-"+xIdArray[2]+"-'][name$='-22']";
                        }else{
                            xTenpoId = "#idSettingAll td[name='"+xIdArray[0]+"-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4]+"-22']";
                        }
                        
                        $(xTenpoId).filter(function (index) {
                            
                            xHontai = $(this);
                            
                            zIdArray = xHontai.attr("id").split("-");
                            zId = zIdArray[0] + "-" +  zIdArray[1] + "-" + zIdArray[2] + "-" + zIdArray[3] + "-" + zIdArray[4];

                            //全営業所のときのみ稼動(各営業所企業データは削除しない)
                            if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 2){
                                //スルー
                            
                            //全営業所のときのみ稼動(各営業所全企業データは削除しない)
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 3){
                                //各営業所全企業+全営業所企業のときは背景色を営業所に変更
                                var _KigyoUpdateFlag = xHontai.val();
                                if (_KigyoUpdateFlag == 3){
                                    $("[name='td-0-"+zIdArray[2]+"-0']:eq("+index+")").addClass("cell_field_EI");
                                }
                            //全営業所のときのみ稼動(全企業全営業所データがあるときのみ更新する)
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xUpZen_Q.val()) == 5){
                                zLabel = xUpZen_Q.text();
                                zNum = 5;
                                zAddClass = "cell_field_ZEN";
                                _target = $("#"+zId+"-23");
                                _target.text(xUpZen_T.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                                _target = $("#"+zId+"-24");
                                _target.text(xUpZen_S.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                                
                                //営業所名の背景色を削除する
                                xHontai.prev().prev().removeClass("cell_field_KI");
                            
                            //全営業所のときのみ稼動(上位データ/下位データが存在しないとき)
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xUpZen_Q.val()) == 0){
                                zLabel = "";
                                zNum = 0;
                                zAddClass = "";
                                $("#"+zId+"-23").text(zLabel).val(zNum).removeClass("cell_field_KI");
                                $("#"+zId+"-24").text(zLabel).val(zNum).removeClass("cell_field_KI");
                                
                                //営業所名の背景色を削除する
                                xHontai.prev().prev().removeClass("cell_field_KI");

                            //************ここから各営業*************
                            }else if(Number(xUpEigyo_Q.val()) == 3){
                                zLabel = xUpEigyo_Q.text();
                                zNum = 3;
                                zAddClass = "cell_field_EI";
                                _target = $("#"+zId+"-23");
                                _target.text(xUpEigyo_T.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_EI");
                                _target = $("#"+zId+"-24");
                                _target.text(xUpEigyo_S.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_EI");
                            }else if(Number(xUpZen_Q.val()) == 4){
                                zLabel = xUpZen_Q.text();
                                zNum = 4;
                                zAddClass = "cell_field_ZEN";
                                _target = $("#"+zId+"-23");
                                _target.text(xUpZen_T.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                                _target = $("#"+zId+"-24");
                                _target.text(xUpZen_S.text()).val(zNum).removeClass("cell_field_KI").addClass("cell_field_ZEN");
                            }else if(Number(xHontai.val()) == 0 || Number(xHontai.val()) == 2){
                                zLabel = "";
                                zNum = 0;
                                zAddClass = "";
                                $("#"+zId+"-23").text(zLabel).val(zNum).removeClass("cell_field_KI");
                                $("#"+zId+"-24").text(zLabel).val(zNum).removeClass("cell_field_KI");
                            }else if(Number(xUpEigyo_Q.val()) == 0){
                                zLabel = "";
                                zNum = 0;
                                zAddClass = "";
                                $("#"+zId+"-23").text(zLabel).val(zNum).removeClass("cell_field_KI");
                                $("#"+zId+"-24").text(zLabel).val(zNum).removeClass("cell_field_KI");
                            }
                            
                            //全営業所のときを分離
                            if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 3){
                                //営業所全企業が設定されているとき
                                return false;
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 4){
                                return true;
                            }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xHontai.val()) == 5){
                                return true;                                                    
                            }else if(Number($("#idSendEigyoshoCD").val()) != 0){
                                //表示区分=2では企業データがあるとき(初期値=1,変更値=2)
                                if(Number(xHontai.val()) == 1 || Number(xHontai.val()) == 2){
                                    return true;
                                }else{
                                    return false;
                                }
       
                            }
                        }).text(zLabel).val(zNum).removeClass("cell_field_KI").addClass(zAddClass);
                    }
                    

                    if(Number(xIdArray[5]) == 1){
                        $("#hidKIGYO_K").val(Number($("#hidKIGYO_K").val()) -1 );//企業存在フラグ(休日)
                    }
                    if(Number(xIdArray[5]) == 2){
                        $("#hidKIGYO_T").val(Number($("#hidKIGYO_T").val()) -1 );//企業存在フラグ(追加配送)
                    }
                }
                
                //営業所
                if(Number(xIdArray[5]) == 10 || Number(xIdArray[5]) == 11 || Number(xIdArray[5]) == 12){
                    var xTimeLabel = "";
                    var xHontai;
                    
                    var zLabel = "";
                    var zNum = "";
                    var zAddClass = "";
                    
                    
                    //店舗データ
                    if(xHyojiKubun == 1){
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-7']").filter(function (index) {
                            
                            xHontai = $(this);
                            zIdArray = xHontai.attr("id").split("-");
                            zId = zIdArray[0] + "-" +  zIdArray[1] + "-" + zIdArray[2] + "-" + zIdArray[3] + "-" + zIdArray[4];
                            
                            //営業所企業データがあるとき
                            if(Number(xHontai.val()) == 2 || Number(xHontai.val()) == 1 ){
                                //2-27追加
                                $("#"+zId+"-7").removeClass("cell_field_EI");
                                $("#"+zId+"-8").removeClass("cell_field_EI");
                                $("#"+zId+"-9").removeClass("cell_field_EI");
                            //上位データが無いとき(営業所企業データ解除時)
                            }else if(Number(xHontai.val()) == 0 || Number(xHontai.val()) == 3){
                                zLabel = "";
                                zNum = 0;
                                zAddClass = "";
                                $("#"+zId+"-7").text(zLabel).val(zNum).removeClass("cell_field_EI");
                                $("#"+zId+"-8").text(zLabel).val(zNum).removeClass("cell_field_EI");
                                $("#"+zId+"-9").text(zLabel).val(zNum).removeClass("cell_field_EI");
                            }else{
                                zLabel = xHontai.text();
                                zNum = 1;
                                zAddClass = "cell_field_TE";
                                $("#"+zId+"-7").text(zLabel).val(zNum).removeClass("cell_field_EI").addClass(zAddClass);
                            }
                            
                            return true;
                        });
                        
                    }
                    //企業データ
                    
                    if(xHyojiKubun == 2){
                    
                        var xEigyoTempId;
                    
                        xEigyoTempId = "#idSettingAll td[name^='"+xEigyoID+"-'][name$='-22']";
                        
                        $(xEigyoTempId).filter(function (index) {
                            xHontai = $(this);
                            zIdArray = xHontai.attr("id").split("-");
                            zId = zIdArray[0] + "-" +  zIdArray[1] + "-" + zIdArray[2] + "-" + zIdArray[3] + "-" + zIdArray[4];

                            if(Number(xHontai.val()) == 2 || Number(xHontai.val()) == 1 ){
                                //背景色は取り除く
                                $("#"+zId+"-23").removeClass("cell_field_EI");
                                $("#"+zId+"-24").removeClass("cell_field_EI");
                                $(this).removeClass("cell_field_EI");
                            }else if(Number(xHontai.val()) == 0 || Number(xHontai.val()) == 3){
                                zLabel = "";
                                zNum = 0;
                                zAddClass = "";
                                $("#"+zId+"-23").text(zLabel).val(zNum).removeClass("cell_field_EI");
                                $("#"+zId+"-24").text(zLabel).val(zNum).removeClass("cell_field_EI");
                            }
  
                            return Number(xHontai.val()) == 0 || Number(xHontai.val()) == 3
                        }).text(zLabel).val(zNum).removeClass("cell_field_EI").addClass(zAddClass);
                    }

                    if(Number(xUpZen_Q.val()) == 4){
                        $("#"+xEigyoID+"-0-0-"+xIdArray[4]+"-13").text(xUpZen_Q.text()).val(4).removeClass("cell_field_EI").addClass("cell_field_ZEN");
                        $("#"+xEigyoID+"-0-0-"+xIdArray[4]+"-14").text(xUpZen_T.text()).val(4).removeClass("cell_field_EI").addClass("cell_field_ZEN");
                        $("#"+xEigyoID+"-0-0-"+xIdArray[4]+"-15").text(xUpZen_S.text()).val(4).removeClass("cell_field_EI").addClass("cell_field_ZEN");
                    }else{
                        $("#"+xEigyoID+"-0-0-"+xIdArray[4]+"-13").text("").val(0).removeClass("cell_field_EI");
                        $("#"+xEigyoID+"-0-0-"+xIdArray[4]+"-14").text("").val(0).removeClass("cell_field_EI");
                        $("#"+xEigyoID+"-0-0-"+xIdArray[4]+"-15").text("").val(0).removeClass("cell_field_EI");
                    }
                    
                    //全営業所かどうか
                    if(Number($("#idSendEigyoshoCD").val()) != 0){
                        if(Number(xIdArray[5]) == 10){
                            $("#hidEIGYOSHO_K").val(0);//営業所存在フラグ(休日)
                        }
                        if(Number(xIdArray[5]) == 11){
                            $("#hidEIGYOSHO_T").val(0);//営業所フラグ(追加配送)
                        }
                    }
                
                }
                
                
                //全営業所全企業
                if(Number(xIdArray[5]) == 16 || Number(xIdArray[5]) == 17 || Number(xIdArray[5]) == 18){
                
                    var xTime = (new Date()).getTime();
                    var xEndTime = 0;
                    var xTimeLabel = "";
                
                    $("#idSettingAll td.ZEN_Q").filter(function (index) {
                        xHontai = $(this);
                        xHontai.removeClass("cell_field_ZEN");
                        return Number(xHontai.val()) == 5
                    }).text("").val(0);
                    
                    
                    $("#idSettingAll td.ZEN_T").filter(function (index) {
                        xHontai = $(this);
                        xHontai.removeClass("cell_field_ZEN");
                        return Number(xHontai.val()) == 5
                    }).text("").val(0);
                    
                    $("#idSettingAll td.ZEN_S").filter(function (index) {
                        xHontai = $(this);
                        xHontai.removeClass("cell_field_ZEN");
                        return Number(xHontai.val()) == 5 
                    }).text("").val(0);
                    
                    xTimeLabel = xTimeLabel + "-" +  String( xTime - (new Date()).getTime() );
                    
                    $("#hidZEN").val("");
                    
                    /*
                        上位項目は存在しない
                    */
                
                }

                break;
            default:
            
                var xUpKigyo_Q;
                var xUpKigyo_T;
                var xUpKigyo_S;
                var xUpEigyo_Q;
                var xUpEigyo_T;
                var xUpEigyo_S;
                var xUpZen_Q;
                var xUpZen_T;
                var xUpZen_S;
                
                xUpEigyo_Q = $("#"+ $("#"+yId+"-EigyoTextID").val() + "-13");
                xUpZen_Q   = $("#"+ $("#"+yId+"-ZenKigyoTextID").val() + "-19");
                xUpKigyo_Q = $("#"+ $("#"+yId+"-KigyoTextID").val() + "-22");
                xUpEigyo_T = $("#"+ $("#"+yId+"-EigyoTextID").val() + "-14");
                xUpZen_T   = $("#"+ $("#"+yId+"-ZenKigyoTextID").val() + "-20");
                xUpKigyo_T = $("#"+ $("#"+yId+"-KigyoTextID").val() + "-23");
                xUpEigyo_S = $("#"+ $("#"+yId+"-EigyoTextID").val() + "-15");
                xUpZen_S   = $("#"+ $("#"+yId+"-ZenKigyoTextID").val() + "-21");
                xUpKigyo_S = $("#"+ $("#"+yId+"-KigyoTextID").val() + "-24");
                
                //(各営業所企業)
                xUpKakuKigyo_Q = $("#"+yId+"-25");
                xUpKakuKigyo_T = $("#"+yId+"-26");
                xUpKakuKigyo_S = $("#"+yId+"-27");
                

                xUpKakuEigyo_Q = $("#"+yId+"-28");
                xUpKakuEigyo_T = $("#"+yId+"-29");
                xUpKakuEigyo_S = $("#"+yId+"-30");
                
                
                
                /*
                    上位項目が存在する場合はセットする
                */
                
                //全営業所のみコードを分離(各営業所企業データがあるとき)
                if(Number($("#idSendEigyoshoCD").val()) == 0 && xUpKakuKigyo_Q.text() != ""){ //Number($("#"+xId).parent().prev().val()) == 2){
                    $("#"+yId+"-7").text(xUpKakuKigyo_Q.text()).val(2).removeClass("cell_field_TE").addClass("cell_field_KI");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text(xUpKakuKigyo_T.text()).val(2).removeClass("cell_field_TE").addClass("cell_field_KI");
                    }
                    $("#"+yId+"-9").text(xUpKakuKigyo_S.text()).val(2).removeClass("cell_field_TE").addClass("cell_field_KI");
                //全営業所のみコードを分離(各営業所全企業データがあるとき)
                }else if(Number($("#idSendEigyoshoCD").val()) == 0 && xUpKakuEigyo_Q.text() != ""){
                    $("#"+yId+"-7").text(xUpKakuEigyo_Q.text()).val(3).removeClass("cell_field_TE").addClass("cell_field_EI");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text(xUpKakuEigyo_T.text()).val(3).removeClass("cell_field_TE").addClass("cell_field_EI");
                    }
                    $("#"+yId+"-9").text(xUpKakuEigyo_S.text()).val(3).removeClass("cell_field_TE").addClass("cell_field_EI");

                }else if(Number($("#idSendEigyoshoCD").val()) == 0 && (Number($("#"+xId).parent().prev().val()) == 0 && $("#"+xId).parent().prev().hasClass("cell_field_KI")== true) ){
                //全営業所のみコード分離(下位データがなく、全営業所企業データがあるとき(javascriptにより登録あり))
                    $("#"+yId+"-7").text(xUpKigyo_Q.text()).val(4);
                    $("#"+yId+"-7").removeClass("cell_field_TE").addClass("cell_field_KI");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text(xUpKigyo_T.text()).val(4).removeClass("cell_field_TE").addClass("cell_field_KI");
                    }
                    $("#"+yId+"-9").text(xUpKigyo_S.text()).val(4).removeClass("cell_field_TE").addClass("cell_field_KI");
                }else if(Number($("#idSendEigyoshoCD").val()) == 0 && (Number($("#"+xId).parent().prev().val()) == 4 && $("#"+xId).parent().prev().hasClass("cell_field_KI")== true) ){
                //全営業所のみコード分離(下位データがなく、全営業所企業データがあるとき(初期登録あり))
                    $("#"+yId+"-7").text(xUpKigyo_Q.text()).val(4);
                    $("#"+yId+"-7").removeClass("cell_field_TE").addClass("cell_field_KI");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text(xUpKigyo_T.text()).val(4).removeClass("cell_field_TE").addClass("cell_field_KI");
                    }
                    $("#"+yId+"-9").text(xUpKigyo_S.text()).val(4).removeClass("cell_field_TE").addClass("cell_field_KI");
                //全営業所のみコード分離(全営業所全企業データがあるとき)
                }else if(Number($("#idSendEigyoshoCD").val()) == 0 && Number(xUpZen_Q.val()) == 5){
                    $("#"+yId+"-7").text(xUpZen_Q.text()).val(5).removeClass("cell_field_TE").addClass("cell_field_ZEN");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text(xUpZen_T.text()).val(5).removeClass("cell_field_TE").addClass("cell_field_ZEN");
                    }
                    $("#"+yId+"-9").text(xUpZen_S.text()).val(5).removeClass("cell_field_TE").addClass("cell_field_ZEN");
                
                }else if(Number($("#idSendEigyoshoCD").val()) == 0 && (Number($("#"+xId).parent().prev().val()) == 0 && $("#"+xId).parent().prev().hasClass("cell_field_KI")== false) ){
                //全営業所のみコード分離
                    $("#"+yId+"-7").text("").val(0).removeClass("cell_field_TE");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text("").val(0).removeClass("cell_field_TE");
                    }
                    $("#"+yId+"-9").text("").val(0).removeClass("cell_field_TE");
                }else if(Number(xUpKigyo_Q.val()) == 2){
                    $("#"+yId+"-7").text(xUpKigyo_Q.text()).val(2);
                    $("#"+yId+"-7").removeClass("cell_field_TE").addClass("cell_field_KI");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text(xUpKigyo_T.text()).val(2).removeClass("cell_field_TE").addClass("cell_field_KI");
                    }
                    $("#"+yId+"-9").text(xUpKigyo_S.text()).val(2).removeClass("cell_field_TE").addClass("cell_field_KI");
                }else if(Number(xUpEigyo_Q.val()) == 3){
                    $("#"+yId+"-7").text(xUpEigyo_Q.text()).val(3).removeClass("cell_field_TE").addClass("cell_field_EI");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text(xUpEigyo_T.text()).val(3).removeClass("cell_field_TE").addClass("cell_field_EI");
                    }
                    $("#"+yId+"-9").text(xUpEigyo_S.text()).val(3).removeClass("cell_field_TE").addClass("cell_field_EI");
                //各営業所選択時は全営業所全企業は表示しない
                }else if(Number(xUpZen_Q.val()) == 5){
                    //全営業所全企業背景色が不要ということでコメント化
                    //$("#"+yId+"-7").text(xUpZen_Q.text()).val(5).removeClass("cell_field_TE").addClass("cell_field_ZEN");
                    //if(Number(xIdArray[5]) != 6){
                    //    $("#"+yId+"-8").text(xUpZen_T.text()).val(5).removeClass("cell_field_TE").addClass("cell_field_ZEN");
                    //}
                    //$("#"+yId+"-9").text(xUpZen_S.text()).val(5).removeClass("cell_field_TE").addClass("cell_field_ZEN");
                    $("#"+yId+"-7").text("").val(0).removeClass("cell_field_TE");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text("").val(0).removeClass("cell_field_TE");
                    }
                    $("#"+yId+"-9").text("").val(0).removeClass("cell_field_TE");
                }else{
                    $("#"+yId+"-7").text("").val(0).removeClass("cell_field_TE").removeClass("cell_field_KI");
                    if(Number(xIdArray[5]) != 6){
                        $("#"+yId+"-8").text("").val(0).removeClass("cell_field_TE").removeClass("cell_field_KI");
                    }
                    $("#"+yId+"-9").text("").val(0).removeClass("cell_field_TE").removeClass("cell_field_KI");
                }
                
                break;           
        }
    }else{
        //休日なら配送が・配送なら休日が登録してあるかどうか
        if(xHaveClassBool){
            
            if(xIdArray[1] == "0"){
                //全営業所
                xMessage1 = "今選択した営業所以外の全営業所の受注が\n受けられなくなりますが、よろしいですか？";
                xMessage2 = "全営業所の受注を受けることになりますが、\n よろしいですか？";
                if(xIdArray[2] == "0" && xIdArray[3] == "0"){
                    //全営業所
                    xMessage1 = "指定された日付の全営業所・全企業の受注が受けられなくなります。\n よろしいですか？";
                    xMessage2 = "全営業所全企業の受注を受けることになりますが、\n よろしいですか？";
                }
            }else{
                xMessage1 = "全企業の受注が受けられなくなりますが、\n よろしいですか？";
                xMessage2 = "全企業の受注を受けることになりますが、\n よろしいですか？";
            }
            
            if ( xClassName == "class_kensaku_S"){
                
                afAjaxWaitShow();
                //締時間初期化
                $("#idKensakuShimeTime").val("emptyData");
                
                //ascheckShimeTime(xIdArray,9)
                var xLocateLeft = $("#idMeisaiTestLayer").offset().left;
                cfOpenPopupSecond("idSet2",$(window).scrollTop()+100,xLocateLeft+50);
                afAjaxWaitHide();

            }else{
                //休日ボタン押下時

                if(xIdArray[5] == "1" || xIdArray[5] == "4" || xIdArray[5] == "10" || xIdArray[5] == "16"){
                    
                    ascheckShimeTime(xIdArray,0,xMessage1);
                    
                    
                //追加配送ボタン押下時
                }else if(xIdArray[5] == "2" || xIdArray[5] == "5" || xIdArray[5] == "11" || xIdArray[5] == "17"){
                    
                    ascheckShimeTime(xIdArray,1,xMessage2);
                    
                }
            }
        
        }else{
            if ( xClassName == "class_kensaku_K" ){
                alert("追加配送の設定を解除してから登録ください。");
                afAjaxWaitHide();
            }else if ( xClassName == "class_kensaku_T" ){
                alert("休日の設定を解除してから登録ください。");
                afAjaxWaitHide();
            }
        }   
    }
}


//休日なら配送が・配送なら休日が登録されているかどうか
function asHaveClassBool(xIdArray){
    
    var yId = xIdArray[0] + "-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4];
    var xHaveClassBool = false;
    switch (Number(xIdArray[5])) {
        case 1:     //企業・店舗
            if (!$("#"+yId+"-2").hasClass("class_kensaku_T")){
                xHaveClassBool = true;
            }
            break;
        case 2:
            if (!$("#"+yId+"-1").hasClass("class_kensaku_K")){
                xHaveClassBool = true;
            }
            break;
        case 3:
            if (!$("#"+yId+"-3").hasClass("class_kensaku_S")){
                xHaveClassBool = true;
            }
            break;
        case 4:
            if (!$("#"+yId+"-5").hasClass("class_kensaku_T")){
                xHaveClassBool = true;
            }
            break;
        case 5:
            if (!$("#"+yId+"-4").hasClass("class_kensaku_K")){
                xHaveClassBool = true;
            }
            break;
        case 6:
            if (!$("#"+yId+"-6").hasClass("class_kensaku_S")){
                xHaveClassBool = true;
            }
            break;  
        case 10:    //営業所
            if (!$("#"+yId+"-11").hasClass("class_kensaku_T")){
                xHaveClassBool = true;
            }
            break; 
        case 11:
            if (!$("#"+yId+"-10").hasClass("class_kensaku_K")){
                xHaveClassBool = true;
            }
            break;
        case 12:
            if (!$("#"+yId+"-12").hasClass("class_kensaku_S")){
                xHaveClassBool = true;
            }
            break;
        case 16:    //営業所
            if (!$("#"+yId+"-17").hasClass("class_kensaku_T")){
                xHaveClassBool = true;
            }
            break; 
        case 17:
            if (!$("#"+yId+"-16").hasClass("class_kensaku_K")){
                xHaveClassBool = true;
            }
            break;
        case 18:
            if (!$("#"+yId+"-18").hasClass("class_kensaku_S")){
                xHaveClassBool = true;
            }
            break;  
    }
    
    return xHaveClassBool;

}

//番号によるclass名の取得関数
function asGetClassName(xSetNumber){
    var xClassName;
    switch (Number(xSetNumber)) {
        case 1:
        case 4:
        case 10:
        case 16:
            xClassName = "class_kensaku_K";
            break;
        case 2:
        case 5:
        case 11:
        case 17:
            xClassName = "class_kensaku_T";
            break;
        case 3:
        case 6:
        case 12:
        case 18:
            xClassName = "class_kensaku_S";
            break;
    }
    return xClassName;
}

//受注日欄
function asSetJuchuDate(){
    var xId = $("#idKensakuJuchuDate-TempID").val();
    asToggleClass(xId)
}

//締時間欄
function asSetShimeTime(){
    var xId = $("#idKensakuShimeTime-TempID").val();
    asToggleClass(xId)
}

//休日欄
function asSetQJitsu(){

    var xId = $("#idKensakuQjitsu-TempID").val();
    asToggleClass(xId)
}

//Toogleなsrcを返す関数
function asToggleImage(xId) {
    var xSrc = $("#"+xId).attr("src");
    var xFileName = xSrc.substring(xSrc.lastIndexOf("/") + 1);
    var retSrc = $("#idImg_" + xFileName.slice(0, -4)).attr("src");
    return retSrc;
}


//休日登録日数取得
function asGetDateNum(xTail){

    var xDateNum = 1;
    var xNouhinDate = $("#idSendNohinBi").val();
 
    var xNouhinDateArray = xNouhinDate.split("/");
    var xNouhinYear = xNouhinDateArray[0];  <%' (例) 2013 %>
    var xNouhinMonth = xNouhinDateArray[1]; <%' (例) 06 %>
    var xNouhinDay = xNouhinDateArray[2];   <%' (例) 09 %>

    if(Number(xTail) == 1 || Number(xTail) == 4 || Number(xTail) == 10 || Number(xTail) == 16){
        <%'日数ﾁｪｯｸ(最大10日間) %>
	    var xMaxQDAYS = Number("<%=P_QDAYS_MAX %>");    //１０日間
	    var xFromDay = new Date(xNouhinYear, Number(xNouhinMonth)-1, xNouhinDay);
	    var xToDay   = new Date($("#idSelKensakuYearFrom_QjitsuAjax").val(), Number($("#idSelKensakuMonthFrom_QjitsuAjax").val())-1, $("#idSelKensakuDayFrom_QjitsuAjax").val());
	    var xDateNum     = (xToDay.getTime()-xFromDay.getTime())/(1000*60*60*24);
        xDateNum = xDateNum + 1;    //同じ日が0になる→1へ
        return xDateNum;
    }else{
        return 1;   //休日以外は1日ずつ
    }

}

//ボタン色・テーブル表示変更
function asToggleClass(xId){

    var xSrc = asToggleImage(xId);  //画像変更(src取得)

    var xIdArray = xId.split("-");
    
    var xDateNum = asGetDateNum(xIdArray[5]);   //休日設定のみ日数を取得(他は1が入る)
    
    var yId = xIdArray[0] + "-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4];
    var xId_Part = xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4];
    var xUpdateFlag = xIdArray[0] + "Update-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-UpdateFlag";
    
    //企業配下変更用
    var xKigyoID = xIdArray[0] + "-" + xIdArray[1] + "-" + xIdArray[2];
    //営業所配下変更用
    var xEigyoID = xIdArray[0] + "-" + xIdArray[1];
    //全企業配下変更用
    var xAllKigyoID = xIdArray[0];
    
    var x01Id = xIdArray[0] + "-" + xIdArray[1] + "-" + xIdArray[2] + "-0-" + xIdArray[4] ;
    
    //表示区分
    var xHyojiKubun = Number($("#idHyojiKubun").val());
    
    var xQJitsuflag = 0;
    
    var xSetteiKubun = Number($("#idSetteiKubun").val());
    
    
    var xQKubun = "";
    var xQKubunLabel = "";
    var xTempID;
    var xTempNumber = [
            [7,8,9],
            [13,14,15],
            [19,20,21]
    ];
   
    var xKensakuFlag = 0;
    var xKigyoHaikaFlag = 0;
    var _xParentClass = "";
    var _xUnderClassArray;
    
    switch (Number(xIdArray[5])) {
        case 1:     //企業・店舗
            if (!$("#"+yId+"-2").hasClass("class_kensaku_T")){
                $("#"+xId).toggleClass("class_kensaku_K").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                $("#"+xIdArray[0]+"-"+xIdArray[1]+"-"+xIdArray[2]+"-0-"+xIdArray[4]+"-DateNumKigyo").val(xDateNum); 　//休日日数
                
                _xParentClassArray = $("#"+xId).parent("td").attr("class").split(" ");
                for(var i = 0; i < _xParentClassArray.length; i++){
                    if(_xParentClassArray[i].slice(0, 2) == "td" ){
                        _xParentClass = _xParentClassArray[i];
                    }
                }

                _xParentClass = $.trim(_xParentClass);
                //全営業所の場合,配下も解除
                //
                _xUnderClassArray = _xParentClass.split("-");
                if(Number(_xUnderClassArray[1]) == 0){
                    if(Number($("#idSendEigyoshoCD").val()) == 0){
                        $("."+_xParentClass).not("[value='2'],[value='3']").addClass("cell_field_KI"); 　//背景色
                    }else{
                        $("."+_xParentClass).addClass("cell_field_KI"); 　//背景色
                        $("[name^='td-'][name$='-"+_xUnderClassArray[2]+"-0']").not("[value='2']").addClass("cell_field_KI");
                        $("[name^='idKensaku-'][name*='-"+_xUnderClassArray[2]+"-']").not("[value='2']");//.addClass("cell_field_KI");
                    }
                }else{
                    $("."+_xParentClass).addClass("cell_field_KI"); 　//背景色
                }
                
            }
            xKensakuFlag = 1;
            xKigyoHaikaFlag = 1;
            xQJitsuflag = 1;
            break;
        case 2:
            if (!$("#"+yId+"-1").hasClass("class_kensaku_K")){
                $("#"+xId).toggleClass("class_kensaku_T").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                
                _xParentClassArray = $("#"+xId).parent("td").attr("class").split(" ");
                for(var i = 0; i < _xParentClassArray.length; i++){
                    if(_xParentClassArray[i].slice(0, 2) == "td" ){
                        _xParentClass = _xParentClassArray[i];
                    }
                }
                _xParentClass = $.trim(_xParentClass);
                
                _xUnderClassArray = _xParentClass.split("-");
                if(Number(_xUnderClassArray[1]) == 0){
                    if(Number($("#idSendEigyoshoCD").val()) == 0){
                        $("."+_xParentClass).not("[value='2'],[value='3']").addClass("cell_field_KI"); 　//背景色
                    }else{
                        $("."+_xParentClass).addClass("cell_field_KI"); 　//背景色
                        $("[name^='td-'][name$='-"+_xUnderClassArray[2]+"-0']").not("[value='2']").addClass("cell_field_KI");
                        $("[name^='idKensaku-'][name*='-"+_xUnderClassArray[2]+"-']").not("[value='2']");//.addClass("cell_field_KI");
                    }
                }else{
                    $("."+_xParentClass).addClass("cell_field_KI"); 　//背景色
                }
                
            }
            xKensakuFlag = 1;
            xKigyoHaikaFlag = 2;
            break;
        case 3:
            $("#"+xId).toggleClass("class_kensaku_S").toggleClass("class_kensaku_G").attr("src",xSrc);
            
            $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
            
            _xParentClassArray = $("#"+xId).parent("td").attr("class").split(" ");
            for(var i = 0; i < _xParentClassArray.length; i++){
                if(_xParentClassArray[i].slice(0, 2) == "td" ){
                    _xParentClass = _xParentClassArray[i];
                }
            }
            _xParentClass = $.trim(_xParentClass);
            
            _xUnderClassArray = _xParentClass.split("-");
            if(Number(_xUnderClassArray[1]) == 0){
                if(Number($("#idSendEigyoshoCD").val()) == 0){
                    $("."+_xParentClass).not("[value='2'],[value='3']").addClass("cell_field_KI"); 　//背景色
                }else{
                    $("."+_xParentClass).addClass("cell_field_KI"); 　//背景色
                    $("[name^='td-'][name$='-"+_xUnderClassArray[2]+"-0']").not("[value='2']").addClass("cell_field_KI");
                    $("[name^='idKensaku-'][name*='-"+_xUnderClassArray[2]+"-']").not("[value='2']");//.addClass("cell_field_KI");
                }
            }else{
                $("."+_xParentClass).addClass("cell_field_KI"); 　//背景色
            }

            
            xKensakuFlag = 1;
            xKigyoHaikaFlag = 3;
            break;
        case 4:
            if (!$("#"+yId+"-5").hasClass("class_kensaku_T")){
                $("#"+xId).toggleClass("class_kensaku_K").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                $("#"+yId+"-DateNumTenpo").val(xDateNum);   //休日日数
                
                _xParentClass = $("#"+xId).parent("td").attr("class");
                _xParentClass = $.trim(_xParentClass);
                $("."+_xParentClass).addClass("cell_field_TE"); 　//背景色
                
            }
            xKensakuFlag = 1;
            xQJitsuflag = 1;
            break;
        case 5:
            if (!$("#"+yId+"-4").hasClass("class_kensaku_K")){
                $("#"+xId).toggleClass("class_kensaku_T").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                
                _xParentClass = $("#"+xId).parent("td").attr("class");
                _xParentClass = $.trim(_xParentClass);
                $("."+_xParentClass).addClass("cell_field_TE"); 　//背景色
                
            }
            xKensakuFlag = 1;
            break;
        case 6:
            $("#"+xId).toggleClass("class_kensaku_S").toggleClass("class_kensaku_G").attr("src",xSrc);
            xKensakuFlag = 1;
            
            $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
            
            _xParentClass = $("#"+xId).parent("td").attr("class");
            _xParentClass = $.trim(_xParentClass);
            $("."+_xParentClass).addClass("cell_field_TE"); 　//背景色
            
            break;  
        case 10:    //営業所
            if (!$("#"+yId+"-11").hasClass("class_kensaku_T")){
                $("#"+xId).toggleClass("class_kensaku_K").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-0-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                $("#"+xIdArray[0]+"-"+xIdArray[1]+"-0-0-"+xIdArray[4]+"-DateNumEigyo").val(xDateNum); 　//休日日数
                
                _xParentClass = $("#"+xId).parent("td").attr("class");
                _xParentClass = $.trim(_xParentClass);
                $("."+_xParentClass+":eq(0)").addClass("cell_field_EI"); 　//背景色
                
            }
            xKensakuFlag = 2;
            xKigyoHaikaFlag = 10;
            xQJitsuflag = 1;
            break; 
        case 11:
            if (!$("#"+yId+"-10").hasClass("class_kensaku_K")){
                $("#"+xId).toggleClass("class_kensaku_T").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-0-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                
                _xParentClass = $("#"+xId).parent("td").attr("class");
                _xParentClass = $.trim(_xParentClass);
                $("."+_xParentClass+":eq(0)").addClass("cell_field_EI"); 　//背景色
                
            }
            xKensakuFlag = 2;
            xKigyoHaikaFlag = 11;
            break;
        case 12:
            $("#"+xId).toggleClass("class_kensaku_S").toggleClass("class_kensaku_G").attr("src",xSrc);
            
            $("#"+xIdArray[0]+"Update-"+xIdArray[1]+"-0-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
            
            _xParentClass = $("#"+xId).parent("td").attr("class");
            _xParentClass = $.trim(_xParentClass);
            $("."+_xParentClass+":eq(0)").addClass("cell_field_EI"); 　//背景色
            
            xKensakuFlag = 2;
            xKigyoHaikaFlag = 12;
            break;
        case 16:    //全企業
            if (!$("#"+yId+"-17").hasClass("class_kensaku_T")){
                $("#"+xId).toggleClass("class_kensaku_K").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-0-0-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                $("#"+xIdArray[0]+"-0-0-0-"+xIdArray[4]+"-DateNumZenKigyo").val(xDateNum); 　//休日日数
                
                _xParentClass = $("#"+xId).parent("td").attr("class");
                _xParentClass = $.trim(_xParentClass);
                
                _xUnderClassArray = _xParentClass.split("-");
                if(Number(_xUnderClassArray[1]) == 0){
                    if(Number($("#idSendEigyoshoCD").val()) == 0){
                        $("."+_xParentClass+":eq(0)").addClass("cell_field_ZEN"); 　//背景色
                        $("#"+xId).parent().addClass("cell_field_ZEN"); 　//背景色
                    }else{
                        $("."+_xParentClass).addClass("cell_field_ZEN"); 　//背景色
                        $("[name^='td-'][name$='-0-0']").not("[value='4']").addClass("cell_field_ZEN");
                    }
                }else{
                    $("."+_xParentClass).addClass("cell_field_ZEN"); 　//背景色
                }
                              
            }
            xKensakuFlag = 3;
            xKigyoHaikaFlag = 16;
            xQJitsuflag = 1;
            break; 
        case 17:    //全企業
            if (!$("#"+yId+"-16").hasClass("class_kensaku_K")){
                $("#"+xId).toggleClass("class_kensaku_T").toggleClass("class_kensaku_G").attr("src",xSrc);
                
                $("#"+xIdArray[0]+"Update-0-0-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
                
                
                _xParentClass = $("#"+xId).parent("td").attr("class");
                _xParentClass = $.trim(_xParentClass);
                
                _xUnderClassArray = _xParentClass.split("-");
                if(Number(_xUnderClassArray[1]) == 0){
                    if(Number($("#idSendEigyoshoCD").val()) == 0){
                        $("."+_xParentClass+":eq(0)").addClass("cell_field_ZEN"); 　//背景色
                        $("#"+xId).parent().addClass("cell_field_ZEN"); 　//背景色
                    }else{
                        $("."+_xParentClass).addClass("cell_field_ZEN"); 　//背景色
                        $("[name^='td-'][name$='-0-0']").not("[value='4']").addClass("cell_field_ZEN");
                    }
                }else{
                    $("."+_xParentClass).addClass("cell_field_ZEN"); 　//背景色
                }
                
                
            }
            xKensakuFlag = 3;
            xKigyoHaikaFlag = 17;
            break;
        case 18:    //全企業
            $("#"+xId).toggleClass("class_kensaku_S").toggleClass("class_kensaku_G").attr("src",xSrc);
            
            $("#"+xIdArray[0]+"Update-0-0-0-"+xIdArray[4]+"-DataSendFlag").val(1);    //登録をするか判定するフラグ
            
            
            _xParentClass = $("#"+xId).parent("td").attr("class");
            _xParentClass = $.trim(_xParentClass);
            
            _xUnderClassArray = _xParentClass.split("-");
            if(Number(_xUnderClassArray[1]) == 0){
                if(Number($("#idSendEigyoshoCD").val()) == 0){
                    $("."+_xParentClass+":eq(0)").addClass("cell_field_ZEN"); 　//背景色
                    $("#"+xId).parent().addClass("cell_field_ZEN"); 　//背景色
                }else{
                    $("."+_xParentClass).addClass("cell_field_ZEN"); 　//背景色
                    $("[name^='td-'][name$='-0-0']").not("[value='4']").addClass("cell_field_ZEN");
                }
            }else{
                $("."+_xParentClass).addClass("cell_field_ZEN"); 　//背景色
            }
            
            xKensakuFlag = 3;
            xKigyoHaikaFlag = 18;
            break;  
    }
    
    if( $("#"+xId).hasClass("class_kensaku_K") ){
        xQKubunLabel = "休日"
        xQKubun = 1;
    }else if( $("#"+xId).hasClass("class_kensaku_T") ){
        xQKubunLabel = "追加配送";
        xQKubun = 2;
    }else if( $("#"+xId).hasClass("class_kensaku_S") ){
        xQKubunLabel = "締時間";
        xQKubun = 3;
    }
    
    //休日区分更新処理
    switch(xKigyoHaikaFlag){
        //企業配下
        case 1:
        case 2:
        case 3:
        //営業所配下
        case 10:
        case 11:
        case 12:
        //全営業所配下
        case 16:
        case 17:
        case 18:
        
            if(Number(xIdArray[5]) == 1 || Number(xIdArray[5]) == 2 || Number(xIdArray[5]) == 3){
                //上位・下位データ存在ﾁｪｯｸに利用
                if(Number($("#idSendEigyoshoCD").val()) == 0){
                    if(Number(xIdArray[5]) == 1){
                        $("#hidZenEigyoKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("休日");
                    }else if(Number(xIdArray[5]) == 2){
                        $("#hidZenEigyoKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("追加配送");
                    }else{
                        $("#hidZenEigyoKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("締時間");
                    }
                }else{
                    if(Number(xIdArray[5]) == 1){
                        $("#hidKakuEigyoKakuKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("休日");
                    }else if(Number(xIdArray[5]) == 2){
                        $("#hidKakuEigyoKakuKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("追加配送");
                    }else{
                        $("#hidKakuEigyoKakuKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("締時間");
                    }
                    
                }
            }else if(Number(xIdArray[5]) == 10 || Number(xIdArray[5]) == 11 || Number(xIdArray[5]) == 12){
                //上位・下位データ存在ﾁｪｯｸに利用(営業所<>0)
                if(Number($("#idSendEigyoshoCD").val()) != 0){
                    if(Number(xIdArray[5]) == 10){
                        $("#hidKakuEigyoZenKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("休日");
                    }else if(Number(xIdArray[5]) == 11){
                        $("#hidKakuEigyoZenKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("追加配送");
                    }else{
                        $("#hidKakuEigyoZenKigyo-"+xIdArray[1]+"-"+xIdArray[2]).val("締時間");
                    }
                }
                
            }else if(Number(xIdArray[5]) == 16 || Number(xIdArray[5]) == 17 || Number(xIdArray[5]) == 18){
            
            }
            
            if(xSetteiKubun == 1){
                var xxJuchuDate = $("#idSelKensakuYearFrom_JuchuAjax").val()+"年"+$("#idSelKensakuMonthFrom_JuchuAjax option:selected").val()+"月"+$("#idSelKensakuDayFrom_JuchuAjax option:selected").val()+"日"+$("#idSelKensakuYoubiFrom_JuchuAjax").text();
                var xxShimeTime = $("#idKensakuJuchuDate option:selected").text();
            }else{
                var xxJuchuDate = $("#idSelKensakuYearFrom_JuchuAjax").val()+"年"+$("#idSelKensakuMonthFrom_JuchuAjax option:selected").val()+"月"+$("#idSelKensakuDayFrom_JuchuAjax option:selected").val()+"日"+$("#idSelKensakuYoubiFrom_JuchuAjax").text();
                var xxShimeTime = $("#idKensakuShimeTime option:selected").text();
            }
            
            //企業
            if(xKensakuFlag == 1){
           
                var xTime = (new Date()).getTime();
                var xEndTime = 0;
                var xTimeLabel = "";
                var xTenpoIdTemp = $("#"+yId+"-TenpoTextID").val();
                var yUpdateFlag;
                var xIdArrayTemp;
                var xHontai;
                var xTenpoId;
                var zNum;
                
                if(xHyojiKubun == 1){
                    //店舗データ
                    
                    //全営業所かどうか
                    if( Number($("#idSendEigyoshoCD").val()) == 0){
                        xTenpoId = "#idSettingAll td[name^='idKensaku-'][name*='-"+xIdArray[2]+"-'][name$='-7']";
                    }else{
                        xTenpoId = "#idSettingAll td[name^='"+xTenpoIdTemp+"-'][name$='-7']";
                    }
                    
                    $(xTenpoId).filter(function (index) {
                        xHontai = $(this);
                        zIdArray = xHontai.attr("id").split("-");
                        zId = zIdArray[0] + "-" +  zIdArray[1] + "-" + zIdArray[2] + "-" + zIdArray[3] + "-" + zIdArray[4];
                        //全営業所
                        if( Number($("#idSendEigyoshoCD").val()) == 0){
                            //データ無しのときor全営業所全企業のとき
                            if( Number(xHontai.val()) == 0 || Number(xHontai.val()) == 5){
                                if(xQJitsuflag == 0){
                                    $("#"+zId+"-8").text(xxJuchuDate).val(4).addClass("cell_field_KI");
                                    $("#"+zId+"-9").text(xxShimeTime).val(4).addClass("cell_field_KI");
                                }else{
                                    $("#"+zId+"-8").text("").val(4).addClass("cell_field_KI");
                                    $("#"+zId+"-9").text("").val(4).addClass("cell_field_KI");
                                }
                            }
                            zNum = 4;
                            
                        }else{
                        //営業所
                            if( (xHontai.text() == "" || Number(xHontai.val()) >= 2) ){
                                if(xQJitsuflag == 0){
                                    $("#"+zId+"-8").text(xxJuchuDate).val(2).addClass("cell_field_KI");
                                    $("#"+zId+"-9").text(xxShimeTime).val(2).addClass("cell_field_KI");
                                }else{
                                    $("#"+zId+"-8").text("").val(2).addClass("cell_field_KI");
                                    $("#"+zId+"-9").text("").val(2).addClass("cell_field_KI");
                                }
                            }
                            zNum = 2;
                        }
                        //全営業所選択時を分離
                        if( Number($("#idSendEigyoshoCD").val()) == 0 && (Number(xHontai.val()) == 0 || Number(xHontai.val()) == 5) ){
                            return true;
                        }else if(Number($("#idSendEigyoshoCD").val()) == 0){
                            return false;
                        }else if(Number($("#idSendEigyoshoCD").val()) != 0){
                            return xHontai.text() == "" || Number(xHontai.val()) >= 2;
                        }
                    }).text(xQKubunLabel).val(zNum).addClass("cell_field_KI");
                    
                    
                    //QKubunを修正する
                    //全営業所選択時を分離
                    if( Number($("#idSendEigyoshoCD").val()) == 0){
                        $("#"+x01Id+"-22").text(xQKubunLabel).val(4).addClass("cell_field_KI");
                        if(xQJitsuflag == 0 ){
                            $("#"+x01Id+"-23").text(xxJuchuDate).val(4).addClass("cell_field_KI");
                            $("#"+x01Id+"-24").text(xxShimeTime).val(4).addClass("cell_field_KI");
                        }else{
                            $("#"+x01Id+"-23").text("").val(4).addClass("cell_field_KI");
                            $("#"+x01Id+"-24").text("").val(4).addClass("cell_field_KI");
                        }
                    }else{
                        $("#"+x01Id+"-22").text(xQKubunLabel).val(2).addClass("cell_field_KI");
                        if(xQJitsuflag == 0 ){
                            $("#"+x01Id+"-23").text(xxJuchuDate).val(2).addClass("cell_field_KI");
                            $("#"+x01Id+"-24").text(xxShimeTime).val(2).addClass("cell_field_KI");
                        }else{
                            $("#"+x01Id+"-23").text("").val(2).addClass("cell_field_KI");
                            $("#"+x01Id+"-24").text("").val(2).addClass("cell_field_KI");
                        }
                    }
                  
                    
                }
                
                if(xHyojiKubun == 2){
                    //店舗データ
                    //全営業所かどうか
                    if( Number($("#idSendEigyoshoCD").val()) == 0){
                        xTenpoId = "#idSettingAll td[name^='idKensaku-'][name*='-"+xIdArray[2]+"-'][name$='-22']";
                    }else{
                        xTenpoId = "#idSettingAll td[name='"+xIdArray[0]+"-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4]+"-22']";
                    }
                    $(xTenpoId).filter(function (index) {
                        xHontai = $(this);
                        zIdArray = xHontai.attr("id").split("-");
                        zId = zIdArray[0] + "-" +  zIdArray[1] + "-" + zIdArray[2] + "-" + zIdArray[3] + "-" + zIdArray[4];
                        if( Number($("#idSendEigyoshoCD").val()) == 0){
                            if(Number(xHontai.val()) == 0 || Number(xHontai.val()) == 5){
                                if(xQJitsuflag == 0){
                                    $("#"+zId+"-23").text(xxJuchuDate).val(4).addClass("cell_field_KI");
                                    $("#"+zId+"-24").text(xxShimeTime).val(4).addClass("cell_field_KI");
                                }else{
                                    $("#"+zId+"-23").text("").val(4).addClass("cell_field_KI");
                                    $("#"+zId+"-24").text("").val(4).addClass("cell_field_KI");
                                }
                            }
                            zNum = 4;
                        }else{
                            if( (Number(xHontai.val()) == 0 || Number(xHontai.val()) == 3 || Number(xHontai.val()) == 5) ){
                                if(xQJitsuflag == 0){
                                    $("#"+zId+"-23").text(xxJuchuDate).val(2).addClass("cell_field_KI");
                                    $("#"+zId+"-24").text(xxShimeTime).val(2).addClass("cell_field_KI");
                                }else{
                                    $("#"+zId+"-23").text("").val(2).addClass("cell_field_KI");
                                    $("#"+zId+"-24").text("").val(2).addClass("cell_field_KI");
                                }
                            }
                            zNum = 2;
                        }
                        //全営業所選択時を分離
                        if( Number($("#idSendEigyoshoCD").val()) == 0 && (Number(xHontai.val()) == 0 || Number(xHontai.val()) == 5) ){
                            return true;
                        }else if(Number($("#idSendEigyoshoCD").val()) == 0){
                            return false;
                        }else if(Number($("#idSendEigyoshoCD").val()) != 0){
                            return Number(xHontai.val()) == 0 || Number(xHontai.val()) == 3 || Number(xHontai.val()) == 5;
                        }
                    }).text(xQKubunLabel).val(zNum).addClass("cell_field_KI");
                    
                }
                
                
                if(Number(xIdArray[5]) == 1){
                    $("#hidKIGYO_K").val(Number($("#hidKIGYO_K").val()) +1 );//企業存在フラグ(休日)
                }
                if(Number(xIdArray[5]) == 2){
                    $("#hidKIGYO_T").val(Number($("#hidKIGYO_T").val()) +1 );//企業存在フラグ(追加配送)
                }
            }
            
            //営業所
            if(xKensakuFlag == 2){
            
                var xTime = (new Date()).getTime();
                var xEndTime = 0;
                var xTimeLabel = "";
                var xTenpoIdTemp = $("#"+yId+"-TenpoTextID").val();
                var yUpdateFlag;
                var xIdArrayTemp;
                var xHontai;
                
                
                //店舗データ(全営業所は存在しない)
                if(xHyojiKubun == 1){
                    $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-7']").filter(function (index) {
                        xHontai = $(this);
                        return (Number(xHontai.val()) == 0 || Number(xHontai.val()) >= 3); 
                    }).text(xQKubunLabel).val(3).addClass("cell_field_EI").removeClass("cell_field_KI");
                    
                    
                    if(xQJitsuflag == 0){
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-8']").filter(function (index) {
                            xHontai = $(this);
                            return (Number(xHontai.val()) == 0 || Number(xHontai.val()) >= 3); 
                        }).text(xxJuchuDate).val(3).addClass("cell_field_EI").removeClass("cell_field_KI");
                        
                        xTimeLabel = xTimeLabel + "-" +  String( xTime - (new Date()).getTime() );
                        
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-9']").filter(function (index) {
                            xHontai = $(this);
                            return (Number(xHontai.val()) == 0 || Number(xHontai.val()) >= 3); 
                        }).text(xxShimeTime).val(3).addClass("cell_field_EI").removeClass("cell_field_KI");
                    }else{
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-8']").filter(function (index) {
                            xHontai = $(this);
                            return (Number(xHontai.val()) == 0 || Number(xHontai.val()) >= 3); 
                        }).text("").val(3).addClass("cell_field_EI").removeClass("cell_field_KI");
                        
                        xTimeLabel = xTimeLabel + "-" +  String( xTime - (new Date()).getTime() );
                        
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-9']").filter(function (index) {
                            xHontai = $(this);
                            return (Number(xHontai.val()) == 0 || Number(xHontai.val()) >= 3); 
                        }).text("").val(3).addClass("cell_field_EI").removeClass("cell_field_KI");
                    }
                }

                //企業データ
                //各営業所のときのみ実行される
                if(xHyojiKubun == 2){
                    $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-22']").filter(function (index) {
                        xHontai = $(this);
                        return xHontai.val() == 0 || Number(xHontai.val()) >= 3; 
                    }).text(xQKubunLabel).val(3).addClass("cell_field_EI");
                    
                    if(xQJitsuflag == 0){
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-23']").filter(function (index) {
                            xHontai = $(this);
                            return xHontai.val() == 0 || Number(xHontai.val()) >= 3; 
                        }).text(xxJuchuDate).val(3).addClass("cell_field_EI");

                        
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-24']").filter(function (index) {
                            xHontai = $(this);
                            return xHontai.val() == 0 || Number(xHontai.val()) >= 3; 
                        }).text(xxShimeTime).val(3).addClass("cell_field_EI");
                    }else{
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-23']").filter(function (index) {
                            xHontai = $(this);
                            return xHontai.val() == 0 || Number(xHontai.val()) >= 3; 
                        }).text("").val(3).addClass("cell_field_EI");

                        
                        $("#idSettingAll td[name^='"+xEigyoID+"-'][name$='-24']").filter(function (index) {
                            xHontai = $(this);
                            return xHontai.val() == 0 || Number(xHontai.val()) >= 3; 
                        }).text("").val(3).addClass("cell_field_EI");
                    }
                }
                
                
                //各営業所の設定欄に出力する          
                $("#"+yId+"-13").text(xQKubunLabel).val(3).addClass("cell_field_EI");
                if(xQJitsuflag == 0){
                    $("#"+yId+"-14").text(xxJuchuDate).val(3).addClass("cell_field_EI");
                    $("#"+yId+"-15").text(xxShimeTime).val(3).addClass("cell_field_EI");
                }else{
                    $("#"+yId+"-14").text("").val(3).addClass("cell_field_EI");
                    $("#"+yId+"-15").text("").val(3).addClass("cell_field_EI");
                }
                
                //全営業所かどうか
                if(Number($("#idSendEigyoshoCD").val()) != 0){
                    if(Number(xIdArray[5]) == 10){
                        $("#hidEIGYOSHO_K").val(1);//営業所存在フラグ(休日)
                    }
                    if(Number(xIdArray[5]) == 11){
                        $("#hidEIGYOSHO_T").val(1);//営業所フラグ(追加配送)
                    }
                }
            
            }
            
            
            //全営業所全企業
            if(xKensakuFlag == 3){
            
            
                $("#idSettingAll td.ZEN_Q").filter(function (index) {
                    xHontai = $(this);
                    xHontai.addClass("cell_field_ZEN"); //全てにおいてaddする
                    if(Number(xHontai.val()) != 5 && Number(xHontai.val()) != 0){
                        return false;
                    }else{
                        return true;
                    }
                }).text(xQKubunLabel).val(5);
                
                if(xQJitsuflag == 0){
                    $("#idSettingAll td.ZEN_T").filter(function (index) {
                        xHontai = $(this);
                        xHontai.addClass("cell_field_ZEN"); //全てにおいてaddする
                        if(Number(xHontai.val()) != 5 && Number(xHontai.val()) != 0){
                            return false;
                        }else{
                            return true;
                        }
                    }).text(xxJuchuDate).val(5);
                    
                    $("#idSettingAll td.ZEN_S").filter(function (index) {
                        xHontai = $(this);
                        xHontai.addClass("cell_field_ZEN"); //全てにおいてaddする
                        if(Number(xHontai.val()) != 5 && Number(xHontai.val()) != 0){
                            return false;
                        }else{
                            return true;
                        }
                    }).text(xxShimeTime).val(5);
                }else{
                    $("#idSettingAll td.ZEN_T").filter(function (index) {
                        xHontai = $(this);
                        xHontai.addClass("cell_field_ZEN"); //全てにおいてaddする
                        if(Number(xHontai.val()) != 5 && Number(xHontai.val()) != 0){
                            return false;
                        }else{
                            return true;
                        }
                    }).text("").val(5);
                    
                    $("#idSettingAll td.ZEN_S").filter(function (index) {
                        xHontai = $(this);
                        xHontai.addClass("cell_field_ZEN"); //全てにおいてaddする
                        if(Number(xHontai.val()) != 5 && Number(xHontai.val()) != 0){
                            return false;
                        }else{
                            return true;
                        }
                        
                    }).text("").val(5);
                }
                
                if(Number(xIdArray[5]) == 16){
                    $("#hidZEN").val("休日");
                }else if(Number(xIdArray[5]) == 17){
                    $("#hidZEN").val("追加配送");
                }
            
            }
            
            break;
        //店舗
        default:
            $("#"+yId+"-7").text(xQKubunLabel).val(1).addClass("cell_field_TE");
            if(xSetteiKubun == 1){
                var xxJuchuDate = $("#idSelKensakuYearFrom_JuchuAjax").val()+"年"+$("#idSelKensakuMonthFrom_JuchuAjax option:selected").val()+"月"+$("#idSelKensakuDayFrom_JuchuAjax option:selected").val()+"日"+$("#idSelKensakuYoubiFrom_JuchuAjax").text();
                var xxShimeTime = $("#idKensakuJuchuDate option:selected").text();
            }else{
                var xxJuchuDate = $("#idSelKensakuYearFrom_JuchuAjax").val()+"年"+$("#idSelKensakuMonthFrom_JuchuAjax option:selected").val()+"月"+$("#idSelKensakuDayFrom_JuchuAjax option:selected").val()+"日"+$("#idSelKensakuYoubiFrom_JuchuAjax").text();
                //こっち
                var xxShimeTime = $("#idKensakuShimeTime option:selected").text();
            }
            
            if(xQJitsuflag == 0){
                $("#"+yId+"-8").text(xxJuchuDate).val(1).addClass("cell_field_TE");
                $("#"+yId+"-9").text(xxShimeTime).val(1).addClass("cell_field_TE");
            }else{
                $("#"+yId+"-8").text("").val(1).addClass("cell_field_TE");
                $("#"+yId+"-9").text("").val(1).addClass("cell_field_TE");
            }
            break;
    }
        
     $("#idSet1").css("display","none");
     $("#idSet2").css("display","none");

}

<%
'************************************************************************
'*	JS関数名    : asToggleKensaku
'*	機能概要    : 
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.11.21 新規作成 by minenaga
'************************************************************************
 %>
//Ajax先での検索時に実行
function asToggleKensaku(){
	// Ajax実行
	var xEigyoshoCD = "";
	var xTenpoCD = "";
	var xKigyoName = "";
	xEigyoshoCD = $("#idEigyoshoSelector_Ajax").val().join(",");
	xTenpoCD = $("#idTenpoSelector_Ajax").val().join(",");
	
	if($("#idKigyoSelector_Ajax").val() == 0){
	    xKigyoName = "全企業";
	}else{
	    xKigyoName = $("#idKigyoSelector_Ajax option:selected").text();
	}
	
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xSetting      : $("input[name='rdoSetting_Ajax']:checked").val()
		, xYear         : $("#idSelKensakuYearFrom_Ajax").val()
		, xMonth        : $("#idSelKensakuMonthFrom_Ajax").val()
		, xDay          : $("#idSelKensakuDayFrom_Ajax").val()
		, xEigyoshoCD   : xEigyoshoCD
		, xEigyoshoName : afAjaxSearch_EscapeSJIS($("#idEigyoshoSelector_Ajax option:selected").map(function(){return $(this).text();}).get().join(','))
		, xKigyoCD      : $("#idKigyoSelector_Ajax").val()
		, xKigyoName    : afAjaxSearch_EscapeSJIS(xKigyoName)
		, xTenpoCD      : xTenpoCD
		, xTenpoName    : afAjaxSearch_EscapeSJIS($("#idTenpoSelector_Ajax option:selected").map(function(){return $(this).text();}).get().join(','))
		, xHaisoCD      : $("#idHaisouSelector_Ajax").val()
		, xHaisoName    : afAjaxSearch_EscapeSJIS($("#idHaisouSelector_Ajax option:selected").text())
		, xHyojiKubun   : $("input[name='rdoKubun_Ajax']:checked").val()
		, xNowtime      : "<% = apstrSysDateTime %>"
	}
	asDebugShowMap(xDataMap)
	$("#idLayer2").load
		(  "../tmf880/meisai_ajax_kensaku.asp"
		  , xDataMap
		  , function(text, status) {
		        asToggleKensaku_CallBack(text, status);}
		);
}
function asToggleKensaku_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		$("#idLayer1").css("display", "none");
		$("#idLayer2").css("display", "block");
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


//meisai_検索部リセット
function asMeisaiReset(){
	frmKensaku.reset();
    $("#idEigyoshoSelector").val(0);
    $("#idKigyoSelector").change();
    afGetYoubiFrom();

}

//kensaku_検索部リセット
function asKensakuReset(){

    frmLayer.reset();
    $("#idEigyoshoSelector_Ajax").val(0);
    $("#idKigyoSelector_Ajax").change();
    afGetYoubiFrom_Ajax();

}


//kensaku_受注設定チェック
function asAjaxJuchuDateCheck(){

    var xNouhinDate = $("#idSendNohinBi").val();
 
    var xNouhinDateArray = xNouhinDate.split("/");
    var xNouhinYear = xNouhinDateArray[0];  <%' (例) 2013 %>
    var xNouhinMonth = xNouhinDateArray[1]; <%' (例) 06 %>
    var xNouhinDay = xNouhinDateArray[2];   <%' (例) 09 %>
    
    // 日付妥当性チェック
    if (!cfValidateIsDate_ById("idSelKensakuYearFrom_JuchuAjax","idSelKensakuMonthFrom_JuchuAjax","idSelKensakuDayFrom_JuchuAjax")){
        return false;
    }
	
    <%'過去日チェック(日付>受注日→エラー) %>
    if(!afCheckKakobiById("idSelKensakuYearFrom_JuchuAjax","idSelKensakuMonthFrom_JuchuAjax","idSelKensakuDayFrom_JuchuAjax")){
        return false;
    }
	
    <%'日付大小チェック(納品日<受注日→エラー) %>
    if (!cfValidateDateCompare_ByVal($("#idSelKensakuYearFrom_JuchuAjax").val(), $("#idSelKensakuMonthFrom_JuchuAjax").val(), $("#idSelKensakuDayFrom_JuchuAjax").val(),xNouhinYear, xNouhinMonth, xNouhinDay)){
        alert('納品日を過ぎています');
        $("#idSelKensakuYearFrom_JuchuAjax").focus();
        return false;
    }

	<%'締時間・変更チェック %>
	if(asCheckExistShimeTime() == false){
	    return false;
	}
	
	return true;
}

//kensaku_締時間設定チェック
function asAjaxShimeTimeCheck(){

    <%'締時間・必須チェック %>
	if ($("#idKensakuShimeTime").val() == "emptyData" ) {
	    alert("締時間を設定してください");
	    $("#idKensakuShimeTime").focus();
		return false;
	}
	
	return true;
}

//kensaku_休日設定ﾁｪｯｸ
function asAjaxQjitsuCheck(){

    var xNouhinDate = $("#idSendNohinBi").val();
 
    var xNouhinDateArray = xNouhinDate.split("/");
    var xNouhinYear = xNouhinDateArray[0];  <%' (例) 2013 %>
    var xNouhinMonth = xNouhinDateArray[1]; <%' (例) 06 %>
    var xNouhinDay = xNouhinDateArray[2];   <%' (例) 09 %>
    
    // 日付妥当性チェック
	if (!cfValidateIsDate_ById("idSelKensakuYearFrom_QjitsuAjax","idSelKensakuMonthFrom_QjitsuAjax","idSelKensakuDayFrom_QjitsuAjax")){
	    $("#idSelKensakuYearFrom_QjitsuAjax").focus();
	    return false;
	}
	
	<%'過去日チェック(日付>受注日→エラー) %>
	if(!afCheckKakobiById("idSelKensakuYearFrom_QjitsuAjax","idSelKensakuMonthFrom_QjitsuAjax","idSelKensakuDayFrom_QjitsuAjax")){
	    $("#idSelKensakuYearFrom_QjitsuAjax").focus();
	    return false;
	}
	
	<%'日数ﾁｪｯｸ(最大10日間) %>
	
	var xMaxQDAYS = Number("<%=P_QDAYS_MAX %>");    //１０日間
	var xFromDay = new Date(xNouhinYear, Number(xNouhinMonth)-1, xNouhinDay);
	var xToDay   = new Date($("#idSelKensakuYearFrom_QjitsuAjax").val(), Number($("#idSelKensakuMonthFrom_QjitsuAjax").val())-1, $("#idSelKensakuDayFrom_QjitsuAjax").val());
	var diff     = (xToDay.getTime()-xFromDay.getTime())/(1000*60*60*24);
	
	if(diff > xMaxQDAYS){
	    alert("10日以内で設定してください");
	    $("#idSelKensakuYearFrom_QjitsuAjax").focus();
	    return false;
	}
	
	//<%'日付大小チェック(納品日>休日→エラー) %>
	if (!cfValidateDateCompare_ByVal(xNouhinYear, xNouhinMonth, xNouhinDay,$("#idSelKensakuYearFrom_QjitsuAjax").val(), $("#idSelKensakuMonthFrom_QjitsuAjax").val(), $("#idSelKensakuDayFrom_QjitsuAjax").val())){
		alert('日付の範囲指定が誤っています');
		$("#idSelKensakuYearFrom_QjitsuAjax").focus();
		return false;
	}
	
	return true;

}

//meisai_検索部チェック
function asMeisaiCheck(){

    // 日付妥当性チェック
	if (!cfValidateIsDate_ById("idSelKensakuYearFrom","idSelKensakuMonthFrom","idSelKensakuDayFrom")){
	    $("#idSelKensakuYearFrom").focus();
	    return false;
	}
	
	//営業所必須チェック
	if($("#idEigyoshoSelector").val() === null || $("#idEigyoshoSelector").val().length == 0){
	    alert("営業所名を選択してください");
	    $("#idEigyoshoSelector").val(0);
	    $("#idEigyoshoSelector").focus();
	    return false;
	}
	
	
	//店舗必須チェック
	if($("#idTenpoSelector").val() === null || $("#idTenpoSelector").val().length == 0){
	    alert("店舗名を選択してください");
	    $("#idTenpoSelector").val(0);
	    $("#idTenpoSelector").focus();
	    return false;
	}
	
	return true;

}


//kensaku_検索部チェック
function asKensakuCheck(){

    if (!afCheckKakobiById('idSelKensakuYearFrom_Ajax','idSelKensakuMonthFrom_Ajax','idSelKensakuDayFrom_Ajax')){
        $("#idSelKensakuYearFrom_Ajax").focus();
        return false;
    }
    

    //日付妥当性チェック
	if (!cfValidateIsDate_ById("idSelKensakuYearFrom_Ajax","idSelKensakuMonthFrom_Ajax","idSelKensakuDayFrom_Ajax")){
	    $("#idSelKensakuYearFrom_Ajax").focus();
	    return false;
	}
	
	//営業所必須チェック
	if($("#idEigyoshoSelector_Ajax").val() === null || $("#idEigyoshoSelector_Ajax").val().length == 0){
	    alert("営業所名を選択してください");
	    $("#idEigyoshoSelector_Ajax").focus();
	    $("#idEigyoshoSelector_Ajax").val(0);
	    return false;
	}
	
	var xEigyoTandokuCheck = true;
		
	//営業所(全営業所単独)チェック
	if($("#idEigyoshoSelector_Ajax").val().length >= 2){
	    $("#idEigyoshoSelector_Ajax option:selected").each(function(){
		    if( Number($(this).val() == 0)){
		        xEigyoTandokuCheck = false;
		    }
	    });
	    if(xEigyoTandokuCheck == false){
	        alert("営業所を複数指定する際は全営業所は選択することができません");
		    $("#idEigyoshoSelector_Ajax").focus();
	        return false;
	    }
	}
	
	//全営業所+ (全企業 or 全店舗)ﾁｪｯｸ
	var xEigyoSelectCheck = true;
	var xTenpoSelectCheck = true;
	var xKigyoSelectCheck = true;
	
	$("#idEigyoshoSelector_Ajax option:selected").each(function(){
        if( Number($(this).val() == 0)){
            xEigyoTandokuCheck = false;
        }
    });
    
    $("#idTenpoSelector_Ajax option:selected").each(function(){
        if( Number($(this).val() == 0)){
            xTenpoSelectCheck = false;
        }
    });
    
    if(Number($("#idKigyoSelector_Ajax").val()) == 0){
        xKigyoSelectCheck = false;
    }
    
    if(xEigyoTandokuCheck == false && (xKigyoSelectCheck == true || xTenpoSelectCheck == true)){
        if(Number($("[name='rdoKubun_Ajax']:checked").val()) == 3){
            alert("全営業所選択時は、「企業名または店舗名」を指定することができません");
            return false;
        }
    }

	//店舗必須チェック
	if($("#idTenpoSelector_Ajax").val() === null || $("#idTenpoSelector_Ajax").val().length == 0){
	    alert("店舗名を選択してください");
	    $("#idTenpoSelector_Ajax").focus();
	    $("#idTenpoSelector_Ajax").val(0);
	    return false;
	}
	
	return true;

}

//過去日チェック
//  引数の年月日<=本日 の場合true
function afCheckKakobiById(xIdYear, xIdMonth, xIdDay) {

	var xNow	= new Date();
    var year = xNow.getFullYear();
    var month = xNow.getMonth() + 1;
    var day = xNow.getDate();

    if ( month < 10 ) {
　　    month = '0' + month;
    }
    if ( day < 10 ) {
　　    day = '0' + day;
    }
	var yy		= String(year);
	var mm		= String(month);
	var dd		= String(day);

	if (!cfValidateDateCompare_ByVal(yy, mm, dd, $("#"+xIdYear).val(), $("#"+xIdMonth).val(), $("#"+xIdDay).val())){
		alert('過去の日付は入力できません');
		$("#"+xIdYear).focus();
		return false;
	}
	return true;
}


//日付整形
function afToLocaleString( date )
{
    return [
        date.getFullYear(),
        date.getMonth() + 1,
        date.getDate()
        ].join( '/' );
}


//kensaku
// 開始日の曜日取得
function afGetYoubiFrom_JuchuAjax() {
	cfSetWeekdayName_ById("idSelKensakuYearFrom_JuchuAjax", "idSelKensakuMonthFrom_JuchuAjax", "idSelKensakuDayFrom_JuchuAjax","idSelKensakuYoubiFrom_JuchuAjax")
}

//search
// 開始日の曜日取得
function afGetYoubiFrom_Ajax() {
	cfSetWeekdayName_ById("idSelKensakuYearFrom_Ajax", "idSelKensakuMonthFrom_Ajax", "idSelKensakuDayFrom_Ajax","idSelKensakuYoubiFrom_Ajax")
}

//kensaku
// 開始日の曜日取得
function afGetYoubiFrom_QjitsuAjax(){
    cfSetWeekdayName_ById("idSelKensakuYearFrom_QjitsuAjax", "idSelKensakuMonthFrom_QjitsuAjax", "idSelKensakuDayFrom_QjitsuAjax","idSelKensakuYoubiFrom_QjitsuAjax")
}

//meisai
// 開始日の曜日取得
function afGetYoubiFrom() {
	cfSetWeekdayName_ById("idSelKensakuYearFrom", "idSelKensakuMonthFrom", "idSelKensakuDayFrom","idSelKensakuYoubiFrom")
}

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asCheckInput(){
	
	<%'テキスト入力・必須チェック %>
	if (!cfValidateIsBlank_ById("txtTest", "テキスト入力")) {
		return false;
	}
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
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
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}


<%
'************************************************************************
'*	JS関数名    : asCheckUpdate
'*	機能概要    : 更新可能かチェックを行う
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
function asCheckUpdate(xIdArray, flag){

    var _EigyoCD = xIdArray[1];
    var _KigyoCD = xIdArray[2];
    var _TenpoCD = xIdArray[3];
    var _Date    = xIdArray[4];
    var _Shurui  = xIdArray[5];
    
    var _QubunID ="";
    var _ShimeID ="";
    
    if (_TenpoCD != "0"){
        return true;
    }
    
    var _baseID = "idKensakuUpdate-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-base";
    var _flag = $("#"+_baseID).val();
    
    if (_flag == "kigyoFlag"){
        _QubunID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-22";
        _ShimeID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-24";
    }else if(_flag == "zenkigyoFlag"){
        _QubunID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-19";
        _ShimeID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-21";
    }else if (_flag == "eigyoFlag"){
        _QubunID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-13";
        _ShimeID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-15";
    }else{
        _QubunID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-7";
        _ShimeID     = "idKensaku-" + xIdArray[1] + "-" + xIdArray[2] + "-" + xIdArray[3] + "-" + xIdArray[4] + "-9";
    }
    
    if(flag == 0){
        if ( $("#"+_QubunID).text() == "休日" ){
            return false;
        }else{
            return true;
        }
    }else if(flag == 1){
        if ( $("#"+_QubunID).text() == "追加配送" ){
            return false;
        }else{
            return true;
        }
    }else if(flag == 9){
        if ( $("#"+_ShimeID).text() != "" ){
            return false;
        }else{
            return true;
        }
    }
    

}

<%
'************************************************************************
'*	JS関数名    : ascheckShimeTime
'*	機能概要    : 既存データがある場合にselectboxに表示を行う
'*	引数        : ID , flag(0:休日, 1:追加配送, 9:締時間)
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
function ascheckShimeTime(xIdArray, flag, xMessage){

    var _EigyoCD = xIdArray[1];
    var _KigyoCD = xIdArray[2];
    var _TenpoCD = xIdArray[3];
    
    if(Number(_TenpoCD) != 0){
        if(xIdArray[5] == "1" || xIdArray[5] == "4" || xIdArray[5] == "10" || xIdArray[5] == "16"){
            var xLocateLeft = $("#idMeisaiTestLayer").offset().left;
            var xNohinbi = $("#idSendNohinBi").val();
            var xYear  = Number(xNohinbi.substr(0,4));
            var xNextYear = xYear + 1;
            var xMonth = xNohinbi.substr(5,2);
            var xDay   = xNohinbi.substr(8,2);
            var xNohinbiWeekDay = $("#idSendNohinBiWeekDay").val();
            $("#idQjitsuNohinbi").text(xYear+"年"+xMonth+"月"+xDay+"日（"+xNohinbiWeekDay+"）　～");
            //納品日～+1年まで
            $("#idSelKensakuYearFrom_QjitsuAjax").children().remove();
            $("#idSelKensakuYearFrom_QjitsuAjax").append($("<option value='"+xYear+"'>"+xYear+"</option>"));
            $("#idSelKensakuYearFrom_QjitsuAjax").append($("<option value='"+xNextYear+"'>"+xNextYear+"</option>"));
            $("#idSelKensakuMonthFrom_QjitsuAjax").val(xMonth);
            $("#idSelKensakuDayFrom_QjitsuAjax").val(xDay);
            
            afGetYoubiFrom_QjitsuAjax();
            cfOpenPopupSecond("idSet3",$(window).scrollTop()+100,xLocateLeft+50);
        }
        if(xIdArray[5] == "2" || xIdArray[5] == "5" || xIdArray[5] == "11" || xIdArray[5] == "17"){
            var xLocateLeft = $("#idMeisaiTestLayer").offset().left;
            //締時間初期化
            $("#idKensakuJuchuDate").val("emptyData");
            $("#idhidUpdatedShimeTime").val("emptyData");
            
            //受注日初期化(システム日付)
            xYear  = Number("<%=apstrSysDate%>".substr(0,4));
            xNextYear = xYear + 1;
            xNextYear2 = xNextYear + 1;
            xMonth = "<%=apstrSysDate%>".substr(5,2);
            xDay   = "<%=apstrSysDate%>".substr(8,2);
            
            //システム日付～+2年まで
            $("#idSelKensakuYearFrom_JuchuAjax").children().remove();
            $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xYear+"'>"+xYear+"</option>"));
            $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xNextYear+"'>"+xNextYear+"</option>"));
            $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xNextYear2+"'>"+xNextYear2+"</option>"));
            $("#idSelKensakuMonthFrom_JuchuAjax").val(xMonth);
            $("#idSelKensakuDayFrom_JuchuAjax").val(xDay);
            afGetYoubiFrom_JuchuAjax();
            cfOpenPopupSecond("idSet1",$(window).scrollTop()+100,xLocateLeft+50);

        }
        afAjaxWaitHide();
        
    }else{
        var _Date    = xIdArray[4];
        var _Nohinbi = $("#idSendNohinBi").val();
        var _JuchuDate = "";
        var _Haiso   = $("#idKensakuHaisoPatternCD").val();
        var _QubunID = "";
        var _QubunVal;
        
        var xYear  = "";
        var xNextYear = "";
        var xNextYear2 = "";
        var xMonth = "";
        var xDay   = "";
        var xReturn = false;
        
        if($("#idSet1").is(":visible")){
            xYear = $("#idSelKensakuYearFrom_JuchuAjax").val();
            xMonth = $("#idSelKensakuMonthFrom_JuchuAjax").val();
            xDay = $("#idSelKensakuDayFrom_JuchuAjax").val();
            _JuchuDate = xYear + "/" + xMonth + "/" + xDay;
        }else{
            xYear  = "<%=apstrSysDate%>".substr(0,4);
            xMonth = "<%=apstrSysDate%>".substr(5,2);
            xDay   = "<%=apstrSysDate%>".substr(8,2);
            _JuchuDate = _JuchuDate = xYear + "/" + xMonth + "/" + xDay;
        }
        
	    // Ajax実行
	    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	    // ⇒英数字のみの項目をエスケープするべきではありません
	    var xDataMap = {
		      strLogName    : "<% = apstrLogName %>"
		    , xEigyoshoCD   : _EigyoCD
		    , xKigyoCD      : _KigyoCD
		    , xTenpoCD      : _TenpoCD
		    , xHaisoCD      : _Haiso
		    , xNohinBi      : _Nohinbi
		    , xJuchuDate    : _JuchuDate
		    , xQKubun       : flag
		    , xFlag         : flag
		    , xIDTail       : xIdArray[5]
		    , xNowtime      : "<% = apstrSysDateTime %>"
	    }
	    asDebugShowMap(xDataMap)
	    $.ajax({
	        type: "POST",
	        async: false,
	        url: "../tmf880/meisai_ajax_kensaku_data_check.asp",
	        data: xDataMap
        }).success(function(data) {
            afAjaxWaitHide();
            var datas = data.split(",");
            
            var xhidZenEigyoKigyo = "";
            var xhidKakuEigyoZenKigyo = "";
            var xhidKakuEigyoKakuKigyo = ""
            
            var xhidZenEigyoKigyoArray;
            var xhidKakuEigyoZenKigyoArray;
            var xhidKakuEigyoKakuKigyoArray;
            
            var _stopFlag = 0;
            
            //【全営業所全企業】が設定されているとき(全て×)
            if( (xIdArray[5] == "1" || xIdArray[5] == "10") && $("#hidZEN").val() == "休日"){
                xReturn = true;
                _stopFlag = 1;
            }
            if( (xIdArray[5] == "2" || xIdArray[5] == "11") && $("#hidZEN").val() == "追加配送"){
                xReturn = true;
                _stopFlag = 1;
            }           
            
            //上位・下位データ存在ﾁｪｯｸ
                 
            //全営業所企業が設定されているとき(各営業所の異なる企業のみ○)
            $("[name='hidZenEigyoKigyo']").each(function(){
                if(_stopFlag == 1){
                    return false;
                }
                xReturn = true;
                xhidZenEigyoKigyoArray = $(this).attr("id").split("-");
                xhidZenEigyoKigyo = $(this).val();

                //休日設定あり&&企業設定時
                if(xhidZenEigyoKigyo == "休日" && (xIdArray[5] == "1" || xIdArray[5] == "10")){
                    //異なる企業のとき○
                    if(xhidZenEigyoKigyoArray[2] != xIdArray[2]){
                        //企業CD<>0
                        if(xIdArray[2] != "0"){
                            xReturn = false;
                        }
                    }
                }else if(xhidZenEigyoKigyo == "追加配送" && (xIdArray[5] == "2" || xIdArray[5] == "11")){
                    //異なる企業のとき○
                    if(xhidZenEigyoKigyoArray[2] != xIdArray[2]){
                        //企業CD<>0
                        if(xIdArray[2] != "0"){
                            xReturn = false;
                        }
                    }
                }else{
                    xReturn = false;
                }
                
                //全営業所全企業ボタン押下時
                if(xhidZenEigyoKigyo == "休日" && xIdArray[5] == "16"){
                    xReturn = true;
                }
                
                if(xhidZenEigyoKigyo == "追加配送" && xIdArray[5] == "17"){
                    xReturn = true;
                }
                
                if(xReturn == true){
                    _stopFlag = 1;
                    return false;
                }else{
                    return true;
                } 
            });
            
            //各営業所全企業が設定されているとき(異なる営業所の各企業のみ○)
            $("[name='hidKakuEigyoZenKigyo']").each(function(){
                if(_stopFlag == 1){
                    return false;
                }
                xReturn = true;
                xhidKakuEigyoZenKigyoArray = $(this).attr("id").split("-");
                xhidKakuEigyoZenKigyo = $(this).val();
                //休日設定あり&&企業設定時
                if(xhidKakuEigyoZenKigyo == "休日" && (xIdArray[5] == "1")){
                    //異なる営業所のとき○
                    
                    //全営業所時は常にNG
                    if(Number($("#idSendEigyoshoCD").val()) == 0){
                        xReturn = true;
                    
                    }else if(xhidKakuEigyoZenKigyoArray[1] != xIdArray[1]){
                        //企業CD<>0
                        if(xIdArray[2] != "0"){
                            xReturn = false;
                        }
                    }
                }else if(xhidKakuEigyoZenKigyo == "追加配送" && (xIdArray[5] == "2")){
                    //異なる営業所のとき○
                    //全営業所時は常にNG
                    if(Number($("#idSendEigyoshoCD").val()) == 0){
                        xReturn = true;
                    
                    }else if(xhidKakuEigyoZenKigyoArray[1] != xIdArray[1]){
                        //企業CD<>0
                        if(xIdArray[2] != "0"){
                            xReturn = false;
                        }
                    }
                }else{
                    xReturn = false;
                }
                
                //全営業所全企業ボタン押下時
                if(xhidKakuEigyoZenKigyo == "休日" && xIdArray[5] == "16"){
                    xReturn = true;
                }
                
                if(xhidKakuEigyoZenKigyo == "追加配送" && xIdArray[5] == "17"){
                    xReturn = true;
                }
                
                if(xReturn == true){
                    _stopFlag = 1;
                    return false;
                }else{
                    return true;
                } 
            });
            
            
            //各営業所企業が設定されているとき(全営業所異なる企業○/異なる営業所全企業○)
            $("[name='hidKakuEigyoKakuKigyo']").each(function(){
                
               if(_stopFlag == 1){
                    return false;
                }
                xReturn = true;
                xhidKakuEigyoKakuKigyoArray = $(this).attr("id").split("-");
                xhidKakuEigyoKakuKigyo = $(this).val();
                
                //休日設定あり&&企業設定時
                if(xhidKakuEigyoKakuKigyo == "休日" && (xIdArray[5] == "1" || xIdArray[5] == "10")){
                    //異なる営業所・企業=0のとき○
                    if(xhidKakuEigyoKakuKigyoArray[1] != xIdArray[1] && xIdArray[2] == "0"){
                        xReturn = false;
                    }
                    //同じ営業所・企業が異なるとき(営業所<>0)○
                    if(xhidKakuEigyoKakuKigyoArray[1] == xIdArray[1] && xhidKakuEigyoKakuKigyoArray[2] != xIdArray[2] && xIdArray[2] != "0"){
                        xReturn = false;
                    }
                    //営業所=0・異なる企業のとき
                    if(xhidKakuEigyoKakuKigyoArray[2] != xIdArray[2] && xIdArray[1] == "0"){
                        xReturn = false;
                    }
                    //全営業所選択時以外のとき(複数選択対応)
                    if(Number($("#idSendEigyoshoCD").val()) != 0){
                        //異なる営業所のとき○
                        if(xhidKakuEigyoKakuKigyoArray[1] != xIdArray[1]){
                            xReturn = false;
                        }
                    }
                }else if(xhidKakuEigyoKakuKigyo == "追加配送" && (xIdArray[5] == "2" || xIdArray[5] == "11")){
                    //異なる営業所・企業=0のとき○
                    if(xhidKakuEigyoKakuKigyoArray[1] != xIdArray[1] && xIdArray[2] == "0"){
                        xReturn = false;
                    }
                    //同じ営業所・企業が異なるとき(営業所<>0)○
                    if(xhidKakuEigyoKakuKigyoArray[1] == xIdArray[1] && xhidKakuEigyoKakuKigyoArray[2] != xIdArray[2] && xIdArray[2] != "0"){
                        xReturn = false;
                    }
                    //営業所=0・異なる企業のとき
                    if(xhidKakuEigyoKakuKigyoArray[2] != xIdArray[2] && xIdArray[1] == "0"){
                        xReturn = false;
                    }
                    //全営業所選択時以外のとき(複数選択対応)
                    if(Number($("#idSendEigyoshoCD").val()) != 0){
                        //異なる営業所のとき○
                        if(xhidKakuEigyoKakuKigyoArray[1] != xIdArray[1]){
                            xReturn = false;
                        }
                    }
                }else{
                    xReturn = false;
                }
                
                //全営業所全企業ボタン押下時
                if(xhidKakuEigyoKakuKigyo == "休日" && xIdArray[5] == "16"){
                    xReturn = true;
                }
                
                if(xhidKakuEigyoKakuKigyo == "追加配送" && xIdArray[5] == "17"){
                    xReturn = true;
                }
                
                if(xReturn == true){
                    _stopFlag = 1;
                    return false;
                }else{
                    return true;
                } 
            });
            
            if(xReturn == false){
            
	            //締時間初期化
	            $("#idKensakuJuchuDate").val("emptyData");
                if(datas[1] == "99:99"){
                    $("#idhidUpdatedShimeTime").val("emptyData");
                }else{
                    $("#idhidUpdatedShimeTime").val(datas[1]);
                }
                
                //受注日初期化(システム日付)
                xYear  = Number("<%=apstrSysDate%>".substr(0,4));
                xNextYear = xYear + 1;
                xNextYear2 = xNextYear + 1;
                xMonth = "<%=apstrSysDate%>".substr(5,2);
                xDay   = "<%=apstrSysDate%>".substr(8,2);
                
                //システム日付～+2年まで
                $("#idSelKensakuYearFrom_JuchuAjax").children().remove();
                $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xYear+"'>"+xYear+"</option>"));
                $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xNextYear+"'>"+xNextYear+"</option>"));
                $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xNextYear2+"'>"+xNextYear2+"</option>"));
                $("#idSelKensakuMonthFrom_JuchuAjax").val(xMonth);
                $("#idSelKensakuDayFrom_JuchuAjax").val(xDay);
            }
            
            if(xIdArray[5] == "1" || xIdArray[5] == "4" || xIdArray[5] == "10" || xIdArray[5] == "16"){
                if (xReturn == true){
                    alert("各営業所または全営業所で登録済みです");
                }else{
                    if(xIdArray[1]=="0" && xIdArray[2]=="0" && xIdArray[3]=="0"){
	                    var xQres = confirm(xMessage);
	                }else if(xIdArray[1]=="0" && xIdArray[2]!="0" && xIdArray[3]=="0"){
	                    var xQres = confirm(xMessage);
	                }else if(xIdArray[1]!="0" && xIdArray[2]=="0" && xIdArray[3]=="0"){
	                    var xQres = confirm(xMessage);
	                }else{
	                    var xQres = true;
	                }
                    if(xQres == false){
                        return false;
                    }
                    afAjaxWaitShow();
                   
                    var xLocateLeft = $("#idMeisaiTestLayer").offset().left;
                    var xNohinbi = $("#idSendNohinBi").val();
                    var xYear  = Number(xNohinbi.substr(0,4));
                    var xNextYear = xYear + 1;
                    var xMonth = xNohinbi.substr(5,2);
                    var xDay   = xNohinbi.substr(8,2);
                    var xNohinbiWeekDay = $("#idSendNohinBiWeekDay").val();
                    $("#idQjitsuNohinbi").text(xYear+"年"+xMonth+"月"+xDay+"日（"+xNohinbiWeekDay+"）　～");
                    //納品日～+1年まで
                    $("#idSelKensakuYearFrom_QjitsuAjax").children().remove();
                    $("#idSelKensakuYearFrom_QjitsuAjax").append($("<option value='"+xYear+"'>"+xYear+"</option>"));
                    $("#idSelKensakuYearFrom_QjitsuAjax").append($("<option value='"+xNextYear+"'>"+xNextYear+"</option>"));
                    $("#idSelKensakuMonthFrom_QjitsuAjax").val(xMonth);
                    $("#idSelKensakuDayFrom_QjitsuAjax").val(xDay);
                    
                    afGetYoubiFrom_QjitsuAjax();
                    cfOpenPopupSecond("idSet3",$(window).scrollTop()+100,xLocateLeft+50);
                }
            }
            if(xIdArray[5] == "2" || xIdArray[5] == "5" || xIdArray[5] == "11" || xIdArray[5] == "17"){
                if (xReturn == true){
                    alert("各営業所または全営業所で登録済みです");
                }else{
                    
                    if(xIdArray[1]=="0" && xIdArray[2]=="0" && xIdArray[3]=="0"){
	                    var xTres = confirm(xMessage);
	                }else if(xIdArray[1]=="0" && xIdArray[2]!="0" && xIdArray[3]=="0"){
	                    var xTres = confirm(xMessage);
	                }else if(xIdArray[1]!="0" && xIdArray[2]=="0" && xIdArray[3]=="0"){
	                    var xTres = confirm(xMessage);
	                }else{
	                    var xTres = true;
	                }
        	        
                    
                    if(xTres == false){
                        return false;
                    }
                    afAjaxWaitShow();
                    
                    //締時間初期化
	                $("#idKensakuJuchuDate").val("emptyData");
                    if(datas[1] == "99:99"){
                        $("#idhidUpdatedShimeTime").val("emptyData");
                    }else{
                        $("#idhidUpdatedShimeTime").val(datas[1]);
                    }
                    
                    //受注日初期化(システム日付)
                    xYear  = Number("<%=apstrSysDate%>".substr(0,4));
                    xNextYear = xYear + 1;
                    xNextYear2 = xNextYear + 1;
                    xMonth = "<%=apstrSysDate%>".substr(5,2);
                    xDay   = "<%=apstrSysDate%>".substr(8,2);
                    
                    //システム日付～+2年まで
                    $("#idSelKensakuYearFrom_JuchuAjax").children().remove();
                    $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xYear+"'>"+xYear+"</option>"));
                    $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xNextYear+"'>"+xNextYear+"</option>"));
                    $("#idSelKensakuYearFrom_JuchuAjax").append($("<option value='"+xNextYear2+"'>"+xNextYear2+"</option>"));
                    $("#idSelKensakuMonthFrom_JuchuAjax").val(xMonth);
                    $("#idSelKensakuDayFrom_JuchuAjax").val(xDay);
                    
                    var xLocateLeft = $("#idMeisaiTestLayer").offset().left;
                    afGetYoubiFrom_JuchuAjax();
                    cfOpenPopupSecond("idSet1",$(window).scrollTop()+100,xLocateLeft+50);
                 }

            }
            afAjaxWaitHide();
        }).error(function(data){
            afAjaxWaitHide();
        });
    
    }
}


<%
'************************************************************************
'*	JS関数名    : asGetShimeTime
'*	機能概要    : 既存データを取得する
'*	引数        : ID , 締時間
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
function asGetShimeTime(){

    var xIdx = $("#idKensakuJuchuDate-TempID").val();
    var xIdArray = xIdx.split("-");
    var _EigyoCD = xIdArray[1];
    var _KigyoCD = xIdArray[2];
    var _TenpoCD = xIdArray[3];
    
    var _Date    = xIdArray[4];
    var _Nohinbi = $("#idSendNohinBi").val();
    var _JuchuDate = "";
    var _Haiso   = $("#idKensakuHaisoPatternCD").val();
    var _QubunID = "";
    var _QubunVal;
    
    var xYear  = "";
    var xNextYear = "";
    var xNextYear2 = "";
    var xMonth = "";
    var xDay   = "";
    var xReturn = false;
    
    xYear = $("#idSelKensakuYearFrom_JuchuAjax").val();
    xMonth = $("#idSelKensakuMonthFrom_JuchuAjax").val();
    xDay = $("#idSelKensakuDayFrom_JuchuAjax").val();
    _JuchuDate = xYear + "/" + xMonth + "/" + xDay;
    
    // Ajax実行
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
    // ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {
	      strLogName    : "<% = apstrLogName %>"
	    , xEigyoshoCD   : _EigyoCD
	    , xKigyoCD      : _KigyoCD
	    , xTenpoCD      : _TenpoCD
	    , xHaisoCD      : _Haiso
	    , xNohinBi      : _Nohinbi
	    , xJuchuDate    : _JuchuDate
	    , xQKubun       : 1
	    , xFlag         : 1
	    , xIDTail       : xIdArray[5]
	    , xNowtime      : "<% = apstrSysDateTime %>"
    }
    asDebugShowMap(xDataMap)
    $.ajax({
        type: "POST",
        async: false,
        url: "../tmf880/meisai_ajax_kensaku_data_check.asp",
        data: xDataMap
    }).success(function(data) {
        afAjaxWaitHide();
        var datas = data.split(",");
        if(Number(datas[0]) == 1){
            //締時間初期化
            if(datas[1] == "99:99"){
                $("#idhidUpdatedShimeTime").val("emptyData");
            }else{
                $("#idhidUpdatedShimeTime").val(datas[1]);
            }
        }else{
            $("#idhidUpdatedShimeTime").val("emptyData");
        }

        $("#hidShimejikan1").val(datas[2]);
        $("#hidShimejikan2").val(datas[3]);
        $("#hidShimejikan3").val(datas[4]);
        $("#hidShimejikan4").val(datas[5]);
        $("#hidShimejikan5").val(datas[6]);
        $("#hidShimejikan6").val(datas[7]);
        $("#hidShimejikan7").val(datas[8]);

        //console.log($("#hidShimejikan1").val());

        afAjaxWaitHide();
    }).error(function(data){
        afAjaxWaitHide();
    });
}

function asCheckExistShimeTime(){

    //締時間初期化
    var xYear = "";
    var xMonth = "";
    var xDay = "";
    var xShimetime = "";
    
    xYear  = $("#idSelKensakuYearFrom_JuchuAjax").val();
    xMonth = $("#idSelKensakuMonthFrom_JuchuAjax").val();
    xDay   = $("#idSelKensakuDayFrom_JuchuAjax").val();
    xShimetime = $("#idKensakuJuchuDate").val();

    asGetShimeTime();

    var xhidShimeTime = $("#idhidUpdatedShimeTime").val();
    
    if(xhidShimeTime == "emptyData"){
    
    
    }else if($("#idKensakuJuchuDate").val() != xhidShimeTime && $("#idKensakuJuchuDate").val() != "emptyData"){
        var res = confirm("締時間が変更されますが、よろしいですか？");
        if(res == true){
        }else{
            $("#idKensakuJuchuDate").focus();
            return false;
        }
    }
}


<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
//検索時に実行
function asMeisaiSearch() {
	var xCalYMD = ""

	var xEigyoSelector = $("#idEigyoshoSelector");
	var xTenpoSelector = $("#idTenpoSelector");
	var xEigyoshoCD = "";
	var xEigyoshoName = "";
	var xTenpoCD = ""
	var xTenpoName = ""
	
	var xKigyoCD = "";
	var xKigyoName = "";
	var xHaisoCD = "";
    var xHaisoName = "";


    if ($("#idhidInterval").val() == "0") {
    //検索実行(検索条件の値を引き継ぐ)
        xCalYMD = $("#idSelKensakuYearFrom").val() + "/" + $("#idSelKensakuMonthFrom").val() + "/" + $("#idSelKensakuDayFrom").val()

	    xEigyoshoCD = xEigyoSelector.val().join(",");

	    xEigyoshoName = $("#idEigyoshoSelector option:selected").map(function(index, el) {
            return $(el).text();
        }).get().join(",");
        
        xTenpoCD = xTenpoSelector.val().join(",");

	    xTenpoName = $("#idTenpoSelector option:selected").map(function(index, el) {
            return $(el).text();
        }).get().join(",");

        xKigyoCD        = $("#idKigyoSelector").val();
        if(xKigyoCD == 0){
            //入力リセット後に選択無しのままだと名称が引き継げないので設定
            xKigyoName  = "選択無し";
        }else{
            xKigyoName  = $("#idKigyoSelector option:selected").text();
        }
            
        xHaisoCD        = $("#idHaisouSelector option:selected").val();
        xHaisoName      = $("#idHaisouSelector option:selected").text();
        
    }else{
    //更新時、何週間後 or 何週間前(検索実行時の値を引き継ぐ)
        xCalYMD = $("#idhidCalYMD").val();
        
        xEigyoshoCD     = $("#idSearchEigyoshoCD").val();
        xEigyoshoName   = $("#idSearchEigyoshoName").val();
        
        xTenpoCD        = $("#idSearchTenpoCD").val();
        xTenpoName      = $("#idSearchTenpoName").val();
        
        xKigyoCD        = $("#idSearchKigyoCD").val();
        xKigyoName      = $("#idSearchKigyoName").val();
        
        xHaisoCD        = $("#idSearchHaisoCD").val();
        xHaisoName      = $("#idSearchHaisoName").val();
    }
    
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").css("display", "none");
    
	// ajaxWait画像を表示
	//alert('【tmf880】ajax処理中のWait画像を表示します');
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xYear         : $("#idSelKensakuYearFrom").val()
		, xMonth        : $("#idSelKensakuMonthFrom").val()
		, xDay          : $("#idSelKensakuDayFrom").val()
		, xEigyoshoCD   : xEigyoshoCD
		, xEigyoshoName : afAjaxSearch_EscapeSJIS(xEigyoshoName)
		, xKigyoCD      : xKigyoCD
		, xKigyoName    : afAjaxSearch_EscapeSJIS(xKigyoName)
		, xTenpoCD      : xTenpoCD
		, xTenpoName    : afAjaxSearch_EscapeSJIS(xTenpoName)
		, xHaisoCD      : xHaisoCD
		, xHaisoName    : afAjaxSearch_EscapeSJIS(xHaisoName)
		, xNowtime      : "<% = apstrSysDateTime %>"
		, xInterval     :  $("#idhidInterval").val()
		, xCalYMD       :  xCalYMD
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmf880/meisai_ajax_search.asp"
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
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			<%'Rev 13.11.21 IEでの読込み時にtableのCSSがうまくいかないので %>
			//$("#divMeisai #idDispCalender td").css("width","110px");
			
			<%'Rev 13.11.21 カレンダー内に休日区分を出力する %>
			//配列でidを取得する
			var ids = $("[id^='idQKubun']").map(function(index, el){return $(el).attr("id");}).get();
			var changedID;
			var changedShimeID;
			var changedText;
			var xMonth;
			var xDay;
			var xId;
			for (var i = 0; i < ids.length; i++) {
			    xId = ids[i].split("-");
                changedID = "calSetID" + xId[4]+"-"+xId[5];   //例: calSetID20141122-1
                if(xId[6] != "9999/99/99"){
                    xMonth =  xId[6].substr(5, 2);
                    xDay   =  xId[6].substr(8, 2);
                    changedShimeID = "calSetID" + xId[6].replace(/[\/]/g, "") + "-9";
                }
                if(xId[5] == "0"){
                    $("#" + changedID).text("休日設定あり");
                    $("#" + changedID).addClass("calSetClassQ");
                }else if(xId[5] == "1"){
                    $("#" + changedID).text("配送設定あり");
                    $("#" + changedID).addClass("calSetClassH");
                    if(xId[6] != "9999/99/99" && xId[7] != "99:99"){
                        $("#" + changedShimeID).text("締時間設定あり");
                        $("#" + changedShimeID).addClass("calSetClassS");
                    }
                }else if(xId[5] == "9"){
                    $("#" + changedID).text("締時間設定あり");
                    $("#" + changedID).addClass("calSetClassS");
                }
            }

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
		// 検索条件入力部非表示化
	    asSetKensakuDisplay(0);
	}
	// ajaxWait画面非表示化
	asSetKensakuDisplay(0);
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : asOpenPopupMeisaiTestLayer
'*	機能概要    : 新規登録(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
//新規登録時に実行
function asOpenPopupMeisaiTestLayer() {
	// 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();

	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xYear         : "<% = Year(apstrSysDateTime) %>"
		, xMonth        : "<% = Month(apstrSysDateTime) %>"
		, xDay          : "<% = Day(apstrSysDateTime) %>"
		, xEigyoshoCD   : 0
		, xEigyoshoName : afAjaxSearch_EscapeSJIS("選択無し")
		, xKigyoCD      : 0
		, xKigyoName    : afAjaxSearch_EscapeSJIS("選択無し")
		, xTenpoCD      : 0
		, xTenpoName    : afAjaxSearch_EscapeSJIS("選択無し")
		, xHaisoCD      : 0
		, xHaisoName    : afAjaxSearch_EscapeSJIS("選択無し")
		, xNowtime      : "<% = apstrSysDateTime %>"
	}
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmf880/meisai_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupMeisaiTestLayer_CallBack(text, status);}
		);
}
function asOpenPopupMeisaiTestLayer_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		
		afShowLayer("idMeisaiTestLayer");
		afGetYoubiFrom_Ajax();
		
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
'*	JS関数名    : asOpenPopupMeisaiTestLayerFromCal
'*	機能概要    : 新規登録(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
//カレンダー日付クリック時に実行
function asOpenPopupMeisaiTestLayerFromCal(xYear,xMonth,xDay) {
	// 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xYear         : xYear
		, xMonth        : xMonth
		, xDay          : xDay
		, xEigyoshoCD   : $("#idSearchEigyoshoCD").val()
		, xEigyoshoName : afAjaxSearch_EscapeSJIS($("#idSearchEigyoshoName").val())
		, xKigyoCD      : $("#idSearchKigyoCD").val()
		, xKigyoName    : afAjaxSearch_EscapeSJIS($("#idSearchKigyoName").val())
		, xTenpoCD      : $("#idSearchTenpoCD").val()
		, xTenpoName    : afAjaxSearch_EscapeSJIS($("#idSearchTenpoName").val())
		, xHaisoCD      : $("#idSearchHaisoCD").val()
		, xHaisoName    : afAjaxSearch_EscapeSJIS($("#idSearchHaisoName").val())
		, xNowtime      : "<% = apstrSysDateTime %>"
		, xFromCal      : 1
	}
	asDebugShowMap(xDataMap)
	
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmf880/meisai_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {
		    asOpenPopupMeisaiTestLayer_CallBack(text, status);
		    }
		);
}

<%
'************************************************************************
'*	JS関数名    : asOpenPopupMeisaiTestLayerAndKensaku
'*	機能概要    : 新規登録(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
//設定ボタンから実行
function asOpenPopupMeisaiTestLayerAndKensaku(xUseID) {
    // Ajax実行
    // 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xIdArray = xUseID.split("-");
	var xId = xIdArray[0]+"-"+xIdArray[1]+"-"+xIdArray[2]+"-"+xIdArray[3]+"-"+xIdArray[4];
	var xQKubun = "";
	
	//店舗CD '企業CD(8桁)店舗CD(4桁)
	var xTenpoCD = ""
	xTenpoCD = ('00000000' + $("#idKigyoCD-"+xId).val()).slice(-8) + ('0000' + $("#idTenpoCD-"+xId).val()).slice(-4);
	
	//ラジオボタンでの値
	switch (Number(xIdArray[4])) {
        case 0:
            xQKubun = 1;
            break;
        case 1:
            xQKubun = 1;
            break;
        case 9:
            xQKubun = 2;
            break;
    }
    
    var _tenpoName = "";
    
    if($("#idTenpoName-"+xId).val() == ""){
        _tenpoName = "選択無し";
    }else{
        _tenpoName = $("#idTenpoName-"+xId).val();
    }
    
	
	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xSetting      : xQKubun
		, xYear         : $("#idNohinbi-"+xId).val().substr(0,4)
		, xMonth        : $("#idNohinbi-"+xId).val().substr(5,2)
		, xDay          : $("#idNohinbi-"+xId).val().substr(8,2)
		, xEigyoshoCD   : $("#idEigyoshoCD-"+xId).val()
		, xEigyoshoName : afAjaxSearch_EscapeSJIS($("#idEigyoshoName-"+xId).val())
		, xKigyoCD      : $("#idKigyoCD-"+xId).val()
		, xKigyoName    : afAjaxSearch_EscapeSJIS($("#idKigyoName-"+xId).val())
		, xTenpoCD      : xTenpoCD
		, xTenpoName    : afAjaxSearch_EscapeSJIS(_tenpoName)
		, xHaisoCD      : $("#idHaisoCD-"+xId).val()
		, xHaisoName    : afAjaxSearch_EscapeSJIS($("#idHaisoName-"+xId).val())
		, xHyojiKubun   : $("#idKigyoTenpo-"+xId).val()
		, xNowtime      : "<% = apstrSysDateTime %>"
		, xFromSetting  : 1
	}
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmf880/meisai_ajax_kensaku.asp"
		  , xDataMap
		  , function(text, status) {
		        asToggleKensakuFromSettingBt_CallBack(text, status);
		    }
		);
}
<%
'************************************************************************
'*	JS関数名    : asOpenPopupMeisaiTestLayerAndKensaku
'*	機能概要    : 新規登録(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
%>
//設定ボタンから実行
function asOpenPopupMeisaiTestLayerAndKensaku_back(xId) {
	// 明細Divをクリア
	$("#idMeisaiTestLayerMeisai").html("");
	$("#idMeisaiTestLayer").hide();

	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xYear         : $("#idNohinbi-"+xId).val().substr(0,4)
		, xMonth        : $("#idNohinbi-"+xId).val().substr(5,2)
		, xDay          : $("#idNohinbi-"+xId).val().substr(8,2)
		, xEigyoshoCD   : $("#idEigyoshoCD-"+xId).val()
		, xEigyoshoName : afAjaxSearch_EscapeSJIS($("#idEigyoshoName-"+xId).val())
		, xKigyoCD      : $("#idKigyoCD-"+xId).val()
		, xKigyoName    : afAjaxSearch_EscapeSJIS($("#idKigyoName-"+xId).val())
		, xTenpoCD      : $("#idTenpoCD-"+xId).val()
		, xTenpoName    : afAjaxSearch_EscapeSJIS($("#idTenpoName-"+xId).val())
		, xHaisoCD      : $("#idHaisoCD-"+xId).val()
		, xHaisoName    : afAjaxSearch_EscapeSJIS($("#idHaisoName-"+xId).val())
		, xNowtime      : "<% = apstrSysDateTime %>"
	}
	asDebugShowMap(xDataMap)
	$("#idMeisaiTestLayerMeisai").load
		(  "../tmf880/meisai_layer_ajax.asp"
		  , xDataMap
		  , function(text, status) {asOpenPopupMeisaiTestLayerAndKensaku_CallBack(text, status, xId);}
		);
}
//設定ボタンから実行
function asOpenPopupMeisaiTestLayerAndKensaku_CallBack(text, status, xId) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		asToggleKensakuFromSettingBt(xId);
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
}

<%
'************************************************************************
'*	JS関数名    : asToggleKensakuFromSettingBt
'*	機能概要    : 新規登録(ajax)
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'************************************************************************
 %>
 //設定ボタンから実行(asOpenPopupMeisaiTestLayerAndKensaku()内で実行)
function asToggleKensakuFromSettingBt(xId){
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});

	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xSetting      : 1
		, xYear         : $("#idNohinbi-"+xId).val().substr(0,4)
		, xMonth        : $("#idNohinbi-"+xId).val().substr(5,2)
		, xDay          : $("#idNohinbi-"+xId).val().substr(8,2)
		, xEigyoshoCD   : $("#idEigyoshoCD-"+xId).val()
		, xEigyoshoName : afAjaxSearch_EscapeSJIS($("#idEigyoshoName-"+xId).val())
		, xKigyoCD      : $("#idKigyoCD-"+xId).val()
		, xKigyoName    : afAjaxSearch_EscapeSJIS($("#idKigyoName-"+xId).val())
		, xTenpoCD      : $("#idTenpoCD-"+xId).val()
		, xTenpoName    : afAjaxSearch_EscapeSJIS($("#idTenpoName-"+xId).val())
		, xHaisoCD      : $("#idHaisoCD-"+xId).val()
		, xHaisoName    : afAjaxSearch_EscapeSJIS($("#idHaisoName-"+xId).val())
		, xHyojiKubun   : 1
		, xNowtime      : "<% = apstrSysDateTime %>"
	}
	//asDebugShowMap(xDataMap)
	$("#idLayer2").load
		(  "../tmf880/meisai_ajax_kensaku.asp"
		  , xDataMap
		  , function(text, status) {
		        asToggleKensakuFromSettingBt_CallBack(text, status);}
		);
}

//設定ボタンから実行(asOpenPopupMeisaiTestLayerAndKensaku()内で実行)
function asToggleKensakuFromSettingBt_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		$("#idLayer1").css("display", "none");
		$("#idLayer2").css("display", "block");
		afShowLayer("idMeisaiTestLayer");
		//afGetYoubiFrom_Ajax();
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
	$("#idSettingDispTable").css("display","none");
	// ajaxWait画面非表示化
	afAjaxWaitHide();
    
}


<%
'************************************************************************
'*	JS関数名    : afKensakuUpdate
'*	機能概要    : データ更新処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.12.18 新規作成 by minenaga
'*  　　　　    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
 %>
//meisai_ajax_kensaku.asp 更新処理
function afKensakuUpdate(xRefEigyoshoCD,xRefKigyoCD,xRefTenpoCD,xRefNohinbiYoubi){

    //配列でidを取得する(idKensakuUpdate-***-base)
    
    var xSettiKubun = Number($("#idSetteiKubun").val());
    
    var xSendEigyoshoCD = Number($("#idSendEigyoshoCD").val());
    
    var xTime = (new Date()).getTime();
    var xEndTime = 0;
    var xTimeLabel = "";
    
    var xJuchuDate = "";
	var xShimeTime = "";
	var xEigyoshoCD = "";
	var xKigyoCD = "";
	var xTenpoCD = "";
	var xHaisoCD = "";
	var xQKubun = "";
	var xbase = "";
	var xDataSendFlag = "";
	var xFromHaisoFlag = "";
	
	//複数日数
	var xDateNum = "";
	
	var yIdQKubun = "";
	var yIdJuchuBi = "";
	var yIdShimeTime = "";
	
	//複数日数
	var yIdDateNum = "";
    
	$("#idSettingAll [id^='idKensakuUpdate-'][id$='-DataSendFlag']").filter(function(index){
	        var _flag = $(this).val();
	        return _flag == 1 || _flag == 2 ;
	    }).map(function(index, el){
	        
	        var _id = $(el);
	        var _sendflag = _id.val();
	        var yIdArray = _id.attr("id").split("-");
	        var baseUpdate_id = yIdArray[0] + "-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4];
	        var res = new Array();
	        
	        var flag = $("#"+baseUpdate_id+"-base").val();
	        if (flag == "kigyoFlag"){
	            yIdQKubun     = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-22";
	            yIdJuchuBi    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-23";
	            yIdShimeTime  = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-24";
	            yIdDateNum    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-DateNumKigyo";
	        }else if(flag == "zenkigyoFlag"){
	            yIdQKubun     = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-19";
	            yIdJuchuBi    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-20";
	            yIdShimeTime  = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-21";
	            yIdDateNum    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-DateNumZenKigyo";
	        }else if (flag == "eigyoFlag"){
	            yIdQKubun     = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-13";
	            yIdJuchuBi    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-14";
	            yIdShimeTime  = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-15";
	            yIdDateNum    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-DateNumEigyo";
	        }else{
	            yIdQKubun     = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-7";
	            yIdJuchuBi    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-8";
	            yIdShimeTime  = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-9";
	            yIdDateNum    = "idKensaku-" + yIdArray[1] + "-" + yIdArray[2] + "-" + yIdArray[3] + "-" + yIdArray[4] + "-DateNumTenpo";
	        }
	        
	        if(xSendEigyoshoCD == -1){
	            <%'営業所扱い%>
	            xEigyoshoCD = xEigyoshoCD + "," + $("#"+baseUpdate_id+"-EigyoshoCD").val();
	        }else{
	            <%'全営業所扱い%>
	            xEigyoshoCD = xEigyoshoCD + ",0";
	        }
	        xKigyoCD = xKigyoCD + "," + $("#"+baseUpdate_id+"-KigyoCD").val();
	        xTenpoCD = xTenpoCD + "," + $("#"+baseUpdate_id+"-TenpoCD").val();
	        
	        
	        var _xJuchuDate = $("#"+yIdJuchuBi).text();
	        var _xShimeTime = $("#"+yIdShimeTime).text();
	        var _xQKubun    = $("#"+yIdQKubun).text();
	        
	        var _xDateNum   = $("#"+yIdDateNum).val();
	        
	        xDateNum = xDateNum + "," + _xDateNum;
	        
	        <%' 締時間を04:00表示に変換 %>
	        switch (_xShimeTime) {
                case "24:00（00:00）":
                    _xShimeTime = "00:00";
                    break;
                case "24:30（00:30）":
                    _xShimeTime = "00:30";
                    break;
                case "25:00（01:00）":
                    _xShimeTime = "01:00";
                    break;
                case "25:30（01:30）":
                    _xShimeTime = "01:30";
                    break;
                case "26:00（02:00）":
                    _xShimeTime = "02:00";
                    break;
                case "26:30（02:30）":
                    _xShimeTime = "02:30";
                    break;
                case "27:00（03:00）":
                    _xShimeTime = "03:00";
                    break;
                case "27:30（03:30）":
                    _xShimeTime = "03:30";
                    break;
                case "28:00（04:00）":
                    _xShimeTime = "04:00";
                    break;
                default : _xShimeTime = _xShimeTime; break;
            }
	        
	        if (_xJuchuDate != "" && _sendflag == 1) {
	            xJuchuDate = xJuchuDate + "," + _xJuchuDate.replace("年","/").replace("月","/").replace("日","").replace(/\([^\)]*\)/,"");
	        }else if(_sendflag == 2){
	            xJuchuDate = xJuchuDate + "," + yIdArray[4].substr(0,4) + "/" + yIdArray[4].substr(4,2) + "/" + yIdArray[4].substr(6,2);
	        }else{
	            xJuchuDate = xJuchuDate + "," + "9999/99/99";
	        }
	        
	        if(_xShimeTime != ""){
	            xShimeTime = xShimeTime + "," + _xShimeTime;
	        }else{
	            xShimeTime = xShimeTime + "," + "99:99";
	        }
	        
	        if(_xQKubun == ""){
	            <%'締時間画面のときは削除は12にする%>
	            if(xSettiKubun == 2){
                    xQKubun = xQKubun + ",12";
                }else{
                    xQKubun = xQKubun + ",5";
                }
            }else if(_xQKubun == "休日"){
                xQKubun = xQKubun + ",0";
            }else if(_xQKubun == "追加配送"){
                xQKubun = xQKubun + ",1";
            }else if(_xQKubun == "締時間"){
                xQKubun = xQKubun + ",9";
            }

	        xDataSendFlag = xDataSendFlag + "," + $("#"+baseUpdate_id+"-DataSendFlag").val();
	        xFromHaisoFlag = xFromHaisoFlag + "," + $("#"+baseUpdate_id+"-FromHaisoFlag").val();
	        
	        return true;
	    });
	
	xTimeLabel = xTimeLabel + "-" +  String( xTime - (new Date()).getTime() );
	
	//先頭の「,」を削除
	xEigyoshoCD = xEigyoshoCD.substr(1);
    xKigyoCD = xKigyoCD.substr(1);
    xTenpoCD = xTenpoCD.substr(1);
    xJuchuDate = xJuchuDate.substr(1);
    xShimeTime = xShimeTime.substr(1);
    xQKubun = xQKubun.substr(1);
    xDataSendFlag = xDataSendFlag.substr(1);
    xFromHaisoFlag = xFromHaisoFlag.substr(1);
    xDateNum   = xDateNum.substr(1);
	
    // Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
    // ⇒英数字のみの項目をエスケープするべきではありません

	var xDataMap = {
		  strLogName    : "<% = apstrLogName %>"
		, xEigyoshoCD   : xEigyoshoCD
		, xKigyoCD      : xKigyoCD
		, xTenpoCD      : xTenpoCD
		, xHaisoCD      : $("#idKensakuHaisoPatternCD").val()
		, xJuchuDate    : xJuchuDate
		, xShimeTime    : xShimeTime
		, xQKubun       : xQKubun
		, xNohinBi      : $("#idSendNohinBi").val()
		,xDataSendFlag  : xDataSendFlag
		,xFromHaisoFlag : xFromHaisoFlag
		,xDateNum       : xDateNum
		//, xSettingID    : xSettingID
		, xNowtime      : "<% = apstrSysDateTime %>"
        ,xRefEigyoshoCD : xRefEigyoshoCD
        ,xRefKigyoCD    : xRefKigyoCD
        ,xRefTenpoCD    : xRefTenpoCD
        ,xNohinbiYoubi  : xRefNohinbiYoubi
	}

	$.ajax({
	    type: "POST",
	    async: false,
	    url: "../tmf880/meisai_ajax_kensaku_crud.asp",
	    data: xDataMap
	}).success(function(data) {
	    if (data === "1") {
	        $("#hidExistShimejikan").val(data);
	    }
	}).error(function(data){
	    afAjaxWaitHide();
	});

	asDebugShowMap(xDataMap)

	if ($("#hidExistShimejikan").val() === "0") {
	    $("#idLayer3").load
            (  "../tmf880/meisai_ajax_kensaku_crud.asp"
            , xDataMap
            , function(text, status) {
                afKensakuUpdate_CallBack(text, status);}
                );
	}
}

//設定ボタンから実行(asOpenPopupMeisaiTestLayerAndKensaku()内で実行)
function afKensakuUpdate_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		// レイヤーを表示
		$(window).scrollTop(0);
	    if($("#idhidInterval").val() == ""){
	        //検索実行を行わずに新規登録処理を行った場合(検索条件で検索処理)
		    $("#idhidInterval").val("0")
        }else{
	        //検索実行を行った後に新規登録処理を行った場合(検索実行時の引継値で検索処理)
		    $("#idhidInterval").val("9")
		}
		//再検索
		asMeisaiSearch();
		$("#divAjaxKensaku").css("display", "none");
		$("#divAjaxKensaku").html("");
		afShowLayer("idMeisaiTestLayer");
		$("#idLayer3").css("display", "block");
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

// -->
</script>
<%
End Sub
%>
