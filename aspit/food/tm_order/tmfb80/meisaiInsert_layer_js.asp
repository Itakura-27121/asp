<!-- meisaiInsert_layer_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_MeisaiInsert_Layer()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_MeisaiInsert_Layer()
'*  機能概要    : 新規登録レイヤのJavaScriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*  　　　　    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
	
	'--------------------------------------------------
	' 新規登録レイヤJS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apstrWkComType <> CON_TENPO Then
	    '配送部門名セレクトボックスを利用
	    Call csIncludeTenpoSelectHeader_Param("idHaisoBumonSelectorLayer", apblnConst_DebugMode)
    End If

    '地区名セレクトボックスを利用
    Call csIncludeChikuSelectHeader_Param("idChikuSelectorLayer", apblnConst_DebugMode)
    '店舗名セレクトボックスを利用
    Call csIncludeTenpoSelectHeader_Param("idTenpoSelectorLayer", apblnConst_DebugMode)
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apInsertParameter;
var apInsertMeisaiParameter;
var apUpdateParameter;
var apGetShimejikanParameter;
var apTaishoKikanIns;   //検索条件の納品日or発注日
var apHaisoHacchubi;    //追加配送設定の発注日
var apKyujituShitei;    //休日設定の休日設定期間

$(function(){
	<%'ParameterObj取得 '%>
	apInsertParameter = cfCreateParameterObj("frmInsertKensaku");
	apInsertMeisaiParameter = cfCreateParameterObj();
	apUpdateParameter = cfCreateParameterObj();
	apGetShimejikanParameter = cfCreateParameterObj();
	apTaishoKikanIns = cfCreateDateObj("dateTaishoKikanIns", "納品日", "", <%=P_CON_SYS_YEAR %>, <%=P_CON_MAX_YEAR %>, 100, 100 );
	apHaisoHacchubi = cfCreateDateObj("dateHacchubi", "発注日", "", <%=P_CON_MIN_YEAR %>, <%=P_CON_MAX_YEAR %>, 0, 0 );
	apKyujituShitei = cfCreateDateObj("dateKyujitu", "休日期間", "", <%=P_CON_MIN_YEAR %>, <%=P_CON_MAX_YEAR %>, 0, 0 );
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idInsertLayer img.img_button").click(function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		<%' レイヤメッセージDivを非表示 '%>
		$("#idMessageBlock_Insert").hide();
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgKensaku":	    //『検索』（コマンド）
				//入力検索条件を検証する
				if (!afValidateInput_Insert()) {
					break;
				}
				
				//検索実行
				asInsert_Search();
				break;
				
			case "nameImgClear":	//『クリア』（ボタン）
				if (confirm(MSG_COMF016)) {
					asInitialize_Insert(true);
				}
				break;
				
			case "imgUpdate":   

                //警告確認用フラグ
			    $("#hidInputMeisaiModify").val('true');
		    
		        var res = confirm("更新します。よろしいですか？");
		        if(res == true){
		            afKensakuUpdate();
		        }
		        break;

			case "imgTaishoKikan_CalenderIns":	// 『対象期間(新規登録)』（カレンダー）
				//ラジオボタンによりタイトル変更
				apTaishoKikanIns.name = $("#idDispNohinbi").html();
				apTaishoKikanIns.showCalendar();
				break;

		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
	});
	
	//カレンダーの設定(新規登録)
	$("#dateTaishoKikanIns_Y, #dateTaishoKikanIns_M, #dateTaishoKikanIns_D").change(apTaishoKikanIns.setWeekName);
	$("#dateHacchubi_Y, #dateHacchubi_M, #dateHacchubi_D").change(apHaisoHacchubi.setWeekName);
	$("#dateKyujitu_Y, #dateKyujitu_M, #dateKyujitu_D").change(apKyujituShitei.setWeekName);
	
	//設定ラジオボタン変更時処理
	$("input[name=rdoSettei]").click(asChangeSetteiMethod);

	<%'レイヤ表示初期化処理 '%>
	asInitialize_Insert(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : レイヤ表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {
	if (vResetFlg) {
		//フォームコンポーネントの初期化
		frmInsertKensaku.reset();

		//レイヤのセレクト共通部品は手動初期化
		//配送部門
		ag_idHaisoBumonSelectorLayer_SetValue = 0;
		ag_idHaisoBumonSelectorLayer_InitFlag = false;
		cfLoadSelect_idHaisoBumonSelectorLayer();
		//地区
		ag_idChikuSelectorLayer_SetValue = 0;
		ag_idChikuSelectorLayer_InitFlag = false;
		cfLoadSelect_idChikuSelectorLayer();
		//店舗
		ag_idTenpoSelectorLayer_SetValue = 0;
		ag_idTenpoSelectorLayer_InitFlag = false;
		cfLoadSelect_idTenpoSelectorLayer();
		//配送ﾊﾟﾀｰﾝ
		$("#idHaisoSelectorLayer").val(0);

	}
	
	//曜日表示処理
	apTaishoKikanIns.setWeekName();
	apHaisoHacchubi.setWeekName();
	apKyujituShitei.setWeekName();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(新規登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afValidateInput_Insert() {

	var $xKikanY = $("#dateTaishoKikanIns_Y");
	var $xKikanM = $("#dateTaishoKikanIns_M");
	var $xKikanD = $("#dateTaishoKikanIns_D");

    //日付妥当性チェック
	if (!cfValidateIsDate_jQueryObj($xKikanY, $xKikanM, $xKikanD)) {
		return false;
	}
	
	//過去日付チェック
	if (!afValidateNotPastDate_ByVal($xKikanY.val(), $xKikanM.val(), $xKikanD.val())){
		alert("過去の日付は入力できません");
		csFocus($xKikanY);
		return false;
	}

	var xValues;
	//地区名：必須チェック
	xValues = $("#idChikuSelectorLayer").val() || [];
	if (xValues.length == 0) {
		alert(cfReplaceMessage(MSG_ERR001, "地区名"));  //地区名を選択してください
		$("#idChikuSelectorLayer").focus();
		return false;
	}

	//店舗名：必須チェック
	xValues = $("#idTenpoSelectorLayer").val() || [];
	if (xValues.length == 0) {
		alert(cfReplaceMessage(MSG_ERR001, "店舗名"));  //店舗名を選択してください
		$("#idTenpoSelectorLayer").focus();
		return false;
	}

    //配送部門名と店舗名の同一チェック
	if (xValues.length == 1) {
	    //店舗名が単一選択の場合、配送部門名と同一の先は選択不可
	    <%If apstrWkComType = CON_TENPO Then %>
	        //店舗ログイン時はログイン店舗Indexと選択店舗Indexを比較
		    if (<%=xLoginHaisoBumonIdx %> == $("#idTenpoSelectorLayer").val()) {
		        alert("配送部門と同一の店舗は選択できません。");
    		    return false;
		    }
	    <%Else %>
	        //本部ログイン時は選択配送部門Indexと選択店舗Indexを比較
		    if ($("#idHaisoBumonSelectorLayer").val() == $("#idTenpoSelectorLayer").val()) {
		        alert("配送部門と同一の店舗は選択できません。");
    		    return false;
		    }
        <%End If %>
	}

	return true;
}

//過去日チェック
//  引数の年月日<=本日 の場合true
function afValidateNotPastDate_ByVal(xIdYear, xIdMonth, xIdDay) {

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

	if (!cfValidateDateCompare_ByVal(yy, mm, dd, xIdYear, xIdMonth, xIdDay)){
		return false;
	}

	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeSetteiMethod
'*	機能概要    : 設定ラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asChangeSetteiMethod() {
	var xSetteiMethod = $("input[name=rdoSettei]:checked").val();
	
	switch (xSetteiMethod) {
	
	//【配送】
	case "<%= P_CON_SETTEI_HAISO %>":

        $("#idDispNohinbi").html("納品日");
		break;
		
	//【締時間】
	case "<%= P_CON_SETTEI_SHIME %>": 

        $("#idDispNohinbi").html("発注日");
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_Search
'*  機能概要    : 検索処理（新規登録レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asInsert_Search() {

	//ajaxWait画像を表示
	afAjaxWaitShow()

    //地区名称取得
    var SelectedChikuName = $("#idChikuSelectorLayer option:selected" ).map(function() {
        return $(this).text();
    }).get().join(",");
    $("#idChikuNameLayer").val(SelectedChikuName);

    //店舗名称取得
    var SelectedTenpoName = $("#idTenpoSelectorLayer option:selected" ).map(function() {
        return $(this).text();
    }).get().join(",");
    $("#idTenpoNameLayer").val(SelectedTenpoName);

    //配送ﾊﾟﾀｰﾝ名称取得
    $("#idHaisoPatternNameLayer").val($("#idHaisoSelectorLayer option:selected" ).text());

	var xDataMap = apInsertParameter.getDataMap();

	asDebugShowMap(xDataMap, "asInsert_Insert");

	$("#divInsertMeisai").html("");

	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divInsertMeisai").load
		(  "../tmfb80/meisaiInsert_layer_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asInsert_Search_CallBack(text, status);}
		);
}


<%
'************************************************************************
'*	JS関数名    : asCheckExistOverShimeTime
'*	機能概要    : 当日かつ締時間が24:00～28:00であった場合はアラート用文章を返却
'*	引数        : 無し
'*　戻り値      : xStrAlert
'*	備考        : xStrAlertに文章が入っている場合はアラート表示となる
'*  更新履歴    : Rev 22.12.19 新規作成 by 村山
'************************************************************************
%>
function asCheckExistOverShimeTime(){

    var xIsAlert = false; //アラート表示フラグ
    var xStrAlert = ""; //返却用

    var xTenpoName = []; //店舗名
    var xTenpoJuchubi = []; //受注日
    var xHaisoTenpoShimeTime = []; //配送設定の締時間
    var xShimeTenpoShimeTime = []; //締時間設定の締時間

    var xErrorIdx = []; //該当店舗名記録用

    var xNohinbi = "";
    xNohinbi = $("#hidLayerShiteibi").val(); //YYYY/MM/DD形式の納品日

    //「24:00～28:00」の締時間照らし合わせ用
    var xStrShimejikanList = [];  
    xStrShimejikanList = ['24:00（00:00）','24:30（00:30）','25:00（00:00）','25:30（01:30）', '26:00（02:00）',
        '26:30（02:30）','27:00（03:00）','27:30（03:30）','28:00（04:00）'];

    //店舗名を取得
    $("#idSettingTable .TENPO_NAME").each(function(index, object){
        xTenpoName.push($(object).text().trim());
    });

    //受注日(発注日)を取得
    $("#idSettingTable .HACCHU_DATE").each(function(index, object){
        xTenpoJuchubi.push($(object).text().slice( 0, -3 ));
    });

    //締時間を取得
    $("#idSettingTable .SHIME_TIME").each(function(index, object){

        if ($("input[name='rdoSettei']:checked").val() === "0") {
            //配送検索
            if ($(object).text() === "" && $(object).hasClass("SHIMETIME_OVER") === true && afCheckSelectedShimeTime(object)) {
                xHaisoTenpoShimeTime.push("1");
            } else {
                xHaisoTenpoShimeTime.push($(object).text());
            }       
        } else {
            //締時間検索
            if (xStrShimejikanList.indexOf($(object).text()) > -1 && $(object).hasClass("SHIME_TOUJITSU") === true && afCheckSelectedShimeTime(object)) {
                xShimeTenpoShimeTime.push("2");
            } else {
                xShimeTenpoShimeTime.push($(object).text());
            }
        }
    });

    if ($("input[name='rdoSettei']:checked").val() === "0") {
        //アラート表示判断(配送設定)
        xHaisoTenpoShimeTime.forEach(function(value, index) {
            if ((xStrShimejikanList.indexOf(value) > -1 && xTenpoJuchubi[index] === xNohinbi) || (value === "1" && xTenpoJuchubi[index] === xNohinbi)) {
                xIsAlert = true;
                xErrorIdx.push(index); //アラート該当店舗
            }
        });
    } else {
        //アラート表示判断(締時間設定)
        xShimeTenpoShimeTime.forEach(function(value, index) {
            if (value === "2") {
                xIsAlert = true;
                xErrorIdx.push(index); //アラート該当店舗
            }
        });
    }


    if (xIsAlert === true) {
        //アラート用文章作成
        xNohinbi = cfDateAdd("d",1,xNohinbi).replace(" 00:00:00", "");
        var xListNohinbiAdd1Day = xNohinbi.split("/");
        var xIdx = 0;
        xTenpoName.forEach(function(value, index) {
            if (xErrorIdx.indexOf(index) > -1 && xIdx < 8) {
                xStrAlert += xTenpoName[index];
                xStrAlert += "\n";
                xIdx ++;
            }
        });
        xStrAlert += "の締時間が日付を跨いでいるため、受注日が納品日の翌日("
        xStrAlert += xListNohinbiAdd1Day[0];
        xStrAlert += "年";
        xStrAlert += xListNohinbiAdd1Day[1];
        xStrAlert += "月";
        xStrAlert += xListNohinbiAdd1Day[2];
        xStrAlert += "日)となります。設定を見直してください。";
    }
    return xStrAlert;

}

<%
'************************************************************************
'*	JS関数名    : afCheckSelectedShimeTime
'*	機能概要    : 明細上で締時間が選択済みのものであるかをチェックする
'*	引数        : vObject : 明細上で締時間の列のオブジェクト
'*	備考        : いずれかのクラスが付与されている状態であれば締時間が選択済みとなっている
'*  更新履歴    : Rev 22.12.19 新規作成 by 村山
'************************************************************************
%>
function afCheckSelectedShimeTime(vObject) {
    if ($(vObject).hasClass("cell_field_zen_chiku") || $(vObject).hasClass("cell_field_chiku") || $(vObject).hasClass("cell_field_Light_Yellow")) {
        return true;
    }
    return false;
}


<%'
'************************************************************************
'*  JS関数名    : asSetLayerDisplay
'*  機能概要    : WM_配送ｶﾚﾝﾀﾞ更新処理(画面リロ－ド処理)
'*  引数        : イベント起点オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function asSetLayerDisplay(vObj) {

    var xSettei_On_Off = "_1";  //0:解除処理　1:設定処理
    var xTaishoId;

    $("#hidInputMeisaiModify").val("true");

	switch (vObj.name) {
//***設定済みボタン
	case "Haiso_On":    //追加配送設定済みボタン押下

	    xTaishoId = vObj.id.slice(0, -2);   //Idから地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD_地区店舗区分を抽出

		if (!confirm("配送設定を解除します。よろしいですか？")) {
			return false;
		}
		xSettei_On_Off = "_0";
        $("#hidTaishoBtnID").val(vObj.id + xSettei_On_Off);
	    break;

	case "Kyujitu_On":  //休日設定済みボタン押下

	    xTaishoId = vObj.id.slice(0, -2);   //Idから地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD_地区店舗区分を抽出

		if (!confirm("休日設定を解除します。よろしいですか？")) {
			return false;
		}
		xSettei_On_Off = "_0";
        $("#hidTaishoBtnID").val(vObj.id + xSettei_On_Off);
	    break;
	
	case "Shimejikan_On":    //締時間設定済みボタン押下

	    xTaishoId = vObj.id.slice(0, -2);   //Idから地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD_地区店舗区分を抽出

		if (!confirm("締時間設定を解除します。よろしいですか？")) {
			return false;
		}
		xSettei_On_Off = "_0";
        $("#hidTaishoBtnID").val(vObj.id + xSettei_On_Off);
	    break;
	    
//***未設定ボタン
	case "Haiso_Off":   //追加配送未設定ボタン押下

	    xTaishoId = vObj.id.slice(0, -2);   //Idから地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD_地区店舗区分を抽出

		if ($("#" + xTaishoId + "_0").prop("name") == "Kyujitu_On") {
		    //休日設定がある場合は処理中断
			alert("休日の設定を解除してから登録ください。");
			return false;
		}
		
		//設定対象IDを設定レイヤーに渡す
		$("#idKensakuHacchuDate-TempID").val(vObj.id + xSettei_On_Off);

        //納品日を設定
		$("#hidHaisoShiteibi").val($("#hidLayerShiteibi").val());

		//追加配送設定レイヤーのセレクトを初期化
		$("#dateHacchubi_Y").val($("#hidDefaultSelYear").val());
		$("#dateHacchubi_M").val($("#hidDefaultSelMonth").val());
		$("#dateHacchubi_D").val($("#hidDefaultSelDay").val());
		$("#idKensakuHacchuShimejikan").val("");
		
    	apHaisoHacchubi.setWeekName();

		//追加配送設定レイヤーを表示
		afShowLayerSecond("idHacchubiSettei");
		return false;
	    break;
	    
	case "Kyujitu_Off": //休日未設定ボタン押下

	    xTaishoId = vObj.id.slice(0, -2);   //Idから地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD_地区店舗区分を抽出

		if ($("#" + xTaishoId + "_1").prop("name") == "Haiso_On") {
		    //追加配送設定がある場合は処理中断
			alert("追加配送の設定を解除してから登録ください。");
			return false;
		}
		
		//設定対象IDを設定レイヤーに渡す
		$("#idKensakuKyujitsu-TempID").val(vObj.id + xSettei_On_Off);

		//休日設定レイヤーを表示
		var xShiteibi = $("#hidLayerShiteibi").val();
		var xShiteibiText = $("#hidLayerShiteibiLbl").val() + "　　～　";
		var xYear = Number(xShiteibi.substr(0, 4));
		var xNextYear = xYear + 1;
		var xMonth = xShiteibi.substr(5, 2);
		var xDay = xShiteibi.substr(8, 2);
		
		//セレクトボックスの内容を設定(納品日を初期値)
		$("#hidKyujituShiteibi").val(xShiteibi);
		$("#idLblKyujitsuNohinbi").text(xShiteibiText);     //休日期間開始ラベル
		//休日期間終了日は納品日+1年なので表示ごとに初期化して再設定
        $("#dateKyujitu_Y").children().remove();
		$("#dateKyujitu_Y").append($("<option value='" + xYear + "'>" + xYear + "</option>"));
		$("#dateKyujitu_Y").append($("<option value='" + xNextYear + "'>" + xNextYear + "</option>"));
		$("#dateKyujitu_M").val(xMonth);
		$("#dateKyujitu_D").val(xDay);

    	apKyujituShitei.setWeekName();

		afShowLayerSecond("idKyujituSettei");
		return false;
	    break;
	    
	case "Shimejikan_Off":    //締時間未設定ボタン押下

	    xTaishoId = vObj.id.slice(0, -2);   //Idから地区CD_店舗CD_配送ﾊﾟﾀｰﾝCD_配送部門CD_地区店舗区分を抽出

		//設定対象IDを設定レイヤーに渡す
		$("#idKensakuShimeTime-TempID").val(vObj.id + xSettei_On_Off);

		//締時間設定レイヤーのセレクトを初期化
		$("#idKensakuShimeTime").val("");
		//締時間設定レイヤーを表示
		afShowLayerSecond("idShimejikanSettei");
		return false;
	    break;
	
//***各レイヤーの設定ボタン
	case "idKensakuHacchuDateSettingImg":   //発注日設定の設定ボタン押下
	
	    //追加配送設定チェック
	    if(asHaisoSetteiCheck() == false){
	        return false;
	    }

	    xTaishoId = $("#idKensakuHacchuDate-TempID").val()
	
	    //"_1_1"→追加配送を設定する
		xSettei_On_Off = "_1_1";
	
        $("#hidTaishoBtnID").val(xTaishoId + xSettei_On_Off);
        var xHacchubi = $("#dateHacchubi_Y").val() + "/" + $("#dateHacchubi_M").val() + "/" + $("#dateHacchubi_D").val();
        $("#hidSelKensakuHacchubi").val(xHacchubi);

        $("#hidInputMeisaiModify2").val("true");
        cfClosePopupSecond();
        break;

	case "idKensakuKyujitsuSettingImg":   //休日設定の設定ボタン押下
	
	    //休日設定日付チェック
	    if(asKyujituSetteiCheck() == false){
	        return false;
	    }
	
	    xTaishoId = $("#idKensakuKyujitsu-TempID").val()
	
	    //"_1_1"→休日を設定する
		xSettei_On_Off = "_0_1";
	
        $("#hidTaishoBtnID").val(xTaishoId + xSettei_On_Off);

        $("#hidInputMeisaiModify2").val("true");
        cfClosePopupSecond();
        break;

	case "idKensakuShimeTimeSettingImg":   //締時間設定の設定ボタン押下
	
        if($("#idKensakuShimeTime").val() == ""){
            alert("締時間を設定してください");
            $("#idKensakuShimeTime").focus();
            return false;
        }

	    xTaishoId = $("#idKensakuShimeTime-TempID").val()
	
	    //"_9_1"→締時間を設定する
		xSettei_On_Off = "_9_1";
	
        $("#hidTaishoBtnID").val(xTaishoId + xSettei_On_Off);

        $("#hidInputMeisaiModify2").val("true");
        cfClosePopupSecond();

        break;
	}

	//ajaxWait画像を表示
	afAjaxWaitShow()

	//パラメータ取得
	apInsertMeisaiParameter.initialize();

	apInsertMeisaiParameter.addFormDefById("hidLayerHaisoBumonCD");
	apInsertMeisaiParameter.addFormDefById("hidLayerHaisoBumonNm");
	apInsertMeisaiParameter.addFormDefById("hidLayerChikuCD");
	apInsertMeisaiParameter.addFormDefById("hidLayerChikuNm");
	apInsertMeisaiParameter.addFormDefById("hidLayerTenpoCD");
	apInsertMeisaiParameter.addFormDefById("hidLayerTenpoNm");
	apInsertMeisaiParameter.addFormDefById("hidLayerShiteibi");
	apInsertMeisaiParameter.addFormDefById("hidLayerHaisoPatternCD");
	apInsertMeisaiParameter.addFormDefById("hidLayerHaisoPatternNm");
	apInsertMeisaiParameter.addFormDefById("hidLayerSettei");
	apInsertMeisaiParameter.addFormDefById("hidLayerHyojiKbn");
	apInsertMeisaiParameter.addFormDefById("hidSenimotoflg");
	apInsertMeisaiParameter.addFormDefById("hidTaishoBtnID");
	apInsertMeisaiParameter.addFormDefById("strWorkCreateDate");
	switch (vObj.name) {
	case "idKensakuHacchuDateSettingImg":   //発注日設定の設定ボタン押下
	    //選択発注日と締時間を設定
	    apInsertMeisaiParameter.addFormDefById("hidSelKensakuHacchubi");
	    apInsertMeisaiParameter.addFormDefById("idKensakuHacchuShimejikan");
        break;

	case "idKensakuKyujitsuSettingImg":   //休日設定の設定ボタン押下
        //休日設定期間を設定
	    apInsertMeisaiParameter.addFormDefById("idKensakuKyujitsu-Kikan");
        break;

	case "idKensakuShimeTimeSettingImg":   //締時間設定の設定ボタン押下
        //締時間を設定
	    apInsertMeisaiParameter.addFormDefById("idKensakuShimeTime");
        break;
    }
    
	var xDataMap = apInsertMeisaiParameter.getDataMap();
	asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")

    //明細部分のみ再描画
	$("#divMeisaiHeader").html("");

	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divMeisaiHeader").load
		(  "../tmfb80/meisaiInsert_layer_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asInsert_Search_CallBack(text, status);}
		);

}

function asInsert_Search_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidLayerSearchResult").val() - 0) {
		case 0:
    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			break;

		case 1:
			// データ無し
    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			afShowMessageLayer("<%= MSG_INF007 %>");
			break;
		default:
			// エラー
    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			afShowMessageLayer("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessageLayer("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divInsertKensaku").html(text);
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : afShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afShowMessage_Insert(vMessage) {
	$("#spanMessage_Insert").html(vMessage);
	$("#idMessageBlock_Insert").show();
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : afDisplaySearchDiv
'*  機能概要    : 新規登録レイヤーの戻るボタン押下時処理
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
function afDisplaySearchDiv() {

    $(window).scrollTop(0);
    $("#hidInputMeisaiModify").val("false");
    $("#divInsertKensaku").css("display", "block");
    $("#divInsertMeisai").css("display", "none");
    $("#divInsertMeisai").html("");
    $("#idLayerMessageBlock").css("display", "none");
    $("#spanJyokenMessageLayer").html("");

}

//追加配送設定ﾁｪｯｸ
function asHaisoSetteiCheck(){

    var xNouhinDate = $("#hidHaisoShiteibi").val();

    var xNouhinDateArray = xNouhinDate.split("/");
    var xNouhinYear = xNouhinDateArray[0];  <%' (例) 2013 %>
    var xNouhinMonth = xNouhinDateArray[1]; <%' (例) 06 %>
    var xNouhinDay = xNouhinDateArray[2];   <%' (例) 09 %>

    // 日付妥当性チェック
	if (!cfValidateIsDate_ById("dateHacchubi_Y","dateHacchubi_M","dateHacchubi_D")){
	    $("#dateHacchubi_Y").focus();
	    return false;
	}
	
	//過去日付チェック(システム日付 > 発注日→エラー)
	if (!afValidateNotPastDate_ByVal($("#dateHacchubi_Y").val(), $("#dateHacchubi_M").val(), $("#dateHacchubi_D").val())){
		alert("過去の日付は入力できません");
	    $("#dateHacchubi_Y").focus();
		return false;
	}

	//日付大小チェック(納品日 < 発注日→エラー)
	if (!cfValidateDateCompare_ByVal($("#dateHacchubi_Y").val(), $("#dateHacchubi_M").val(), $("#dateHacchubi_D").val(), xNouhinYear, xNouhinMonth, xNouhinDay)){
		alert('納品日を過ぎています');
		$("#dateHacchubi_Y").focus();
		return false;
	}

	//締時間に設定がある場合、締時間変更チェック
	if($("#idKensakuHacchuShimejikan").val() != ""){
	    if(asCheckExistShimeTime() == false){
	        return false;
	    }
    }	

	return true;
    
}

<%
'************************************************************************
'*	JS関数名    : asCheckExistShimeTime
'*	機能概要    : 既存データを取得する
'*	引数        : ID , 締時間
'*	備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'************************************************************************
%>
//締時間・変更チェック
function asCheckExistShimeTime(){

    //追加配送設定で選択された締時間
    var xShimetime = $("#idKensakuHacchuShimejikan").val();

    asGetShimeTime();
    
    //選択発注日で検索した締時間
    var xhidShimeTime = $("#idhidUpdatedShimeTime").val();

    if(xhidShimeTime != "" && xShimetime != xhidShimeTime){
        if(confirm("締時間が変更されますが、よろしいですか？") == false){
            return false;
        }
    }
    
    return true;
}
//締時間取得処理
function asGetShimeTime(){

	//パラメータ取得
	apGetShimejikanParameter.initialize();

	apGetShimejikanParameter.addFormDefById("idKensakuHacchuDate-TempID");
	apGetShimejikanParameter.addFormDefById("dateHacchubi_Y");
	apGetShimejikanParameter.addFormDefById("dateHacchubi_M");
	apGetShimejikanParameter.addFormDefById("dateHacchubi_D");

	var xDataMap = apGetShimejikanParameter.getDataMap();
	asDebugShowMap(xDataMap, "apGetShimejikanParameter")

	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    $.ajax({
        type: "POST",
        async: false,
        url: "../tmfb80/meisaiInsert_layer_ajax_update.asp",
        data: xDataMap
    }).success(function(data) {
        var datas = data.split(",");
        if(Number(datas[0]) != <%=G_CON_RESULT_CODE_NG %>){
            //締時間初期化
            if(datas[1] == "99:99"){
                $("#idhidUpdatedShimeTime").val("");
            }else{
                $("#idhidUpdatedShimeTime").val(datas[1]);
            }
        }else{
            $("#idhidUpdatedShimeTime").val("");
        }
    }).error(function(data){
        afAjaxWaitHide();
    });

    return true;
}

//休日設定日付ﾁｪｯｸ
function asKyujituSetteiCheck(){

    var xNouhinDate = $("#hidKyujituShiteibi").val();
 
    var xNouhinDateArray = xNouhinDate.split("/");
    var xNouhinYear = xNouhinDateArray[0];  <%' (例) 2013 %>
    var xNouhinMonth = xNouhinDateArray[1]; <%' (例) 06 %>
    var xNouhinDay = xNouhinDateArray[2];   <%' (例) 09 %>
    
    // 日付妥当性チェック
	if (!cfValidateIsDate_ById("dateKyujitu_Y","dateKyujitu_M","dateKyujitu_D")){
	    $("#dateKyujitu_Y").focus();
	    return false;
	}
	
	//過去日付チェック(システム日付 > 休日指定日→エラー)
	if (!afValidateNotPastDate_ByVal($("#dateKyujitu_Y").val(), $("#dateKyujitu_M").val(), $("#dateKyujitu_D").val())){
		alert("過去の日付は入力できません");
	    $("#dateKyujitu_Y").focus();
		return false;
	}
	
	<%'日数ﾁｪｯｸ(最大10日間) %>
	
	var xMaxQDAYS = Number("<%=P_CON_KYUJITU_KIKAN_MAX %>");    //１０日間
	var xFromDay = new Date(xNouhinYear, Number(xNouhinMonth)-1, xNouhinDay);
	var xToDay   = new Date($("#dateKyujitu_Y").val(), Number($("#dateKyujitu_M").val())-1, $("#dateKyujitu_D").val());
	var diff     = (xToDay.getTime()-xFromDay.getTime())/(1000*60*60*24);

	if(diff > xMaxQDAYS){
	    alert("10日以内で設定してください");
	    $("#dateKyujitu_Y").focus();
	    return false;
	}
	
	//<%'日付大小チェック(納品日 > 休日→エラー) %>
	if (!cfValidateDateCompare_ByVal(xNouhinYear, xNouhinMonth, xNouhinDay,$("#dateKyujitu_Y").val(), $("#dateKyujitu_M").val(), $("#dateKyujitu_D").val())){
		alert('日付の範囲指定が誤っています');
		$("#dateKyujitu_Y").focus();
		return false;
	}
	
	//休日設定期間を設定
	$("#idKensakuKyujitsu-Kikan").val(diff);
	
	return true;

}

<%'
'************************************************************************
'*  JS関数名    : afKensakuUpdate
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*  　　　　    : Rev 22.12.19  No.339 配送締時間設定へのアラート機能追加 by 村山
'************************************************************************
%>
function afKensakuUpdate() {

    //当日かつ締時間が24:00～28:00の場合はアラートを表示して戻る
    if (asCheckExistOverShimeTime() !== "") {
        alert(asCheckExistOverShimeTime());
        return false
    }

    if(confirm("更新します。よろしいですか？") == false){
        return false;
    }

    //警告確認用フラグ
    $("#hidInputMeisaiModify").val('false');

	//ajaxWait画像を表示
	afAjaxWaitShow()

	//パラメータ取得
	apUpdateParameter.initialize();

	apUpdateParameter.addFormDefById("hidLayerSettei");
	apUpdateParameter.addFormDefById("hidLayerShiteibi");
	apUpdateParameter.addFormDefById("hidLayerHaisoBumonCD");
	apUpdateParameter.addFormDefById("hidLayerHaisoPatternCD");
	apUpdateParameter.addFormDefById("hidLayerHyojiKbn");
	apUpdateParameter.addFormDefById("strWorkCreateDate");

	var xDataMap = apUpdateParameter.getDataMap();
	asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")

	$("#divInsertMeisai").html("");

	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#divInsertMeisai").load
		(  "../tmfb80/meisaiInsert_layer_ajax_update.asp"
		  , xDataMap
		  , function(text, status) {asInsert_Update_CallBack(text, status);}
		);
}

function asInsert_Update_CallBack(text, status) {

	//セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	//処理結果確認
	if (status === "success") {
		switch ($("#hidUpdateSearchResult").val() - 0) {
		case 0:

	        if($("#idhidInterval").val() == ""){
	            //検索実行を行わずに新規登録処理を行った場合(検索条件で検索処理)
		        $("#idhidInterval").val("0")
            }else{
	            //検索実行を行った後に新規登録処理を行った場合(検索実行時の引継値で検索処理)
		        $("#idhidInterval").val("9")
		    }
		    //再検索
		    asMeisaiSearch();

    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			afShowMessageUpdate("更新が終了しました");
			break;

		default:
			// エラー
    		$("#divInsertKensaku").css("display", "none");
			$("#divInsertMeisai").css("display", "block");
			afShowMessageUpdate("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessageUpdate("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divInsertKensaku").html(text);
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
