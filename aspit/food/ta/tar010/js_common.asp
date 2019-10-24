<!-- js_common.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : js_common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'*                : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'************************************************************************
%>

<%
Sub asCreateJavascript()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_Command() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
'*            : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'************************************************************************
%>
<script Language="JavaScript">
<!--
var jhidShimeM   = '';
var jselTenpo    = '';

/***************
  Ajax実行処理
****************/
// 店舗検索処理
function asExecute(vFlg) {
try {
var jselTenpo = '';
var jselKanriKubun = '';
var jTaisho_Year = '';
var jTaisho_Month = '';
var jHizuke_StartY = '';
var jHizuke_StartM = '';
var jHizuke_StartD = '';
var jHizuke_EndY = '';
var jHizuke_EndM = '';
var jHizuke_EndD = '';
var hidPageCount = '';
var hidMeisaiselTenpo ='';
var hidMeisaiselKigyo ='';
var selStartD='';
var selEndD='';
var selStartM='';jselTenpo
var selEndM='';
var hidmobileflg='';
var hidBunsekiKingaku='';
var reducedtaxrateItemOutputFlg='';
    /* 引数の設定 */
	if (vFlg == '0'){
	// 検索ボタン押下時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
	} else if (vFlg == '1') {
	// プレビュー押下時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
	} else if (vFlg == '2') {
	// 次へ押下時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
		hidPageCount = document.frmKensaku.hidPageCount.value;
		hidMeisaiselTenpo =document.frmKensaku.hidMeisaiselTenpo.value;
		hidMeisaiselKigyo =document.frmKensaku.hidMeisaiselKigyo.value;
	} else if (vFlg == '3') {
	// 前へ押下時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
		hidPageCount = document.frmKensaku.hidPageCount.value;
		hidMeisaiselTenpo =document.frmKensaku.hidMeisaiselTenpo.value;
		hidMeisaiselKigyo =document.frmKensaku.hidMeisaiselKigyo.value;
	} else if (vFlg == '4') {
	// 店舗セレクト変更時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
		hidMeisaiselTenpo =document.frmKensaku.hidMeisaiselTenpo.value;
		hidMeisaiselKigyo =document.frmKensaku.hidMeisaiselKigyo.value;
	} else if (vFlg == '5') {
	// 全店舗押下時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
	} else if (vFlg == '6') {
	// 表示店舗押下時
	    jselTenpo = document.frmKensaku.hidMeisaiselTenpo.value;
		hidPageCount = document.frmKensaku.hidPageCount.value;
		hidMeisaiselTenpo =document.frmKensaku.hidMeisaiselTenpo.value;
		hidMeisaiselKigyo =document.frmKensaku.hidMeisaiselKigyo.value;
	} else if (vFlg == '7') {
	//画面遷移時
		hidPageCount = document.frmKensaku.hidPageCount.value;
		hidMeisaiselTenpo =document.frmKensaku.hidMeisaiselTenpo.value;
		hidMeisaiselKigyo =document.frmKensaku.hidMeisaiselKigyo.value;
		document.frmKensaku.hidPhase.value = "0";
		//vFlg = "0";
		//if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
	    //jselTenpo = document.frmKensaku.hidMeisaiselTenpo.value;
	    jselTenpo = document.frmKensaku.hidTenpoCd.value;
	}
} catch (e) {
	alert("パラメータ設定エラー:" + e);
	asSetMeisaiDis(1);	//明細表示 
	if (document.frmKensaku.hidmobileflg.value == 0) {
		asSetPreviewDis(1);	//ﾌﾟﾚﾋﾞｭｰ
		asSetPDFDis(1);		//PDF
	}
	return;
}
try {
	if (document.frmKensaku.selFromYear)   {selStartY = document.frmKensaku.selFromYear.value;}
	if (document.frmKensaku.selFromMonth)  {selStartM = document.frmKensaku.selFromMonth.value;}
 	if (document.frmKensaku.selFromDay)    {selStartD = document.frmKensaku.selFromDay.value;}
 	if (document.frmKensaku.hidmobileflg.value == 0) {
 	    if (document.frmKensaku.selToYear)     {
 	        if ($("input[name=rdoDateKikan]:checked").val() == '1') {
 	            selEndY = document.frmKensaku.selFromYear.value;
 	        } else {
 	            selEndY = document.frmKensaku.selToYear.value;		
 	        }
 	    }
 	    if (document.frmKensaku.selToMonth)    {
 	        if ($("input[name=rdoDateKikan]:checked").val() == '1') {
 	            selEndM = document.frmKensaku.selFromMonth.value;
 	        } else {
 	            selEndM = document.frmKensaku.selToMonth.value;
 	        }
 	    }
 	    if (document.frmKensaku.selToDay)      {
 	        if ($("input[name=rdoDateKikan]:checked").val() == '1') {
 	            selEndD = document.frmKensaku.selFromDay.value;
 	        } else {
 	            selEndD = document.frmKensaku.selToDay.value;
 	        }
 	    }		
 	    rdoJyoken	  = $("input[name=rdoDateJyoken]:checked").val();
 	    rdoKikan	  = $("input[name=rdoDateKikan]:checked").val();
 	    hidMeisaijun  = document.frmKensaku.hidMeisaijun.value;
 	    hidShuturyoku = $("input[name=rdoShuturyoku]:checked").val();
    } else {
		selEndY = document.frmKensaku.selFromYear.value;
		selEndM = document.frmKensaku.selFromMonth.value;
		selEndD = document.frmKensaku.selFromDay.value;
		rdoJyoken	  = document.frmKensaku.rdoHizuke.value;
		rdoKikan	  = document.frmKensaku.rdoKikan.value;
		hidMeisaijun  = document.frmKensaku.rdoMeisaijun.value;
		hidShuturyoku = document.frmKensaku.rdoShuturyoku.value;    
 	}
 	
    //軽減税率表示ﾌﾗｸﾞ設定 
 	if(document.frmKensaku.reducedtaxrateItemOutput.checked){
 	    reducedtaxrateItemOutputFlg = 1;
 	} else {
 	    reducedtaxrateItemOutputFlg = 0;
 	}
} catch (e) {
	alert("パラメータ解釈エラー:" + e);
	asSetMeisaiDis(1);	//明細表示 
	if (document.frmKensaku.hidmobileflg.value == 0) {
		asSetPreviewDis(1);	//ﾌﾟﾚﾋﾞｭｰ
		asSetPDFDis(1);		//PDF
	}
	return;
}
	if (vFlg == '0' || vFlg == '1' || vFlg == '5' || vFlg == '6' || vFlg == '7'){
		// Wait画像表示
		$("#Ajax_divWait").show();
    }
    
    // Ajax処理実行
	var xDataMap 
	var jWaitFlg = true;	//Wait画像表示ﾌﾗｸﾞ
    // Ajax処理実行
	if (vFlg == '0' || vFlg == '1' || vFlg == '2' || vFlg == '3' || vFlg == '4' || vFlg == '7') {

	    xDataMap = { 
	        hidSessionId	        : document.frmKensaku.hidSessionId.value
			, hidTenpoKbn		    : document.frmKensaku.hidTenpoKbn.value
			, selTenpo              : jselTenpo
			, selKigyoList		    : document.frmKensaku.hidKigyoCd.value
			, hidTenpoCd		    : document.frmKensaku.hidTenpoCd.value
 		    , hidPage			    : frmKensaku.hidPage.value
			, hidDate			    : document.frmKensaku.hidDate.value
			, hidTime			    : document.frmKensaku.hidTime.value
			, hidPhase			    : vFlg
			, Uriage			    : document.frmKensaku.hidRdoUriage.value
			, rdoJyoken			    : rdoJyoken
			, rdoKikan			    : rdoKikan
			, hidMeisaijun	        : hidMeisaijun
			, hidShuturyoku	        : hidShuturyoku
			, Taisho_Year		    : jTaisho_Year
			, Taisho_Month		    : jTaisho_Month
			, selHizuke_StartY	    : selStartY
			, selHizuke_StartM	    : selStartM
			, selHizuke_StartD	    : selStartD
			, selHizuke_EndY	    : selEndY
			, selHizuke_EndM	    : selEndM
			, selHizuke_EndD	    : selEndD
			, hidMeisaiselTenpo	    : hidMeisaiselTenpo
			, hidMeisaiselKigyo	    : hidMeisaiselKigyo
			, hidNow	            : document.frmKensaku.hidNow.value
			, hidHeader	            : document.frmKensaku.hidHeader.value
			, hidmobileflg	        : document.frmKensaku.hidmobileflg.value
 			, hidBunsekiKingaku	    : document.frmKensaku.hidBunsekiKingaku.value
 			, hidMasterStartDate    : document.frmKensaku.hidMasterStartDate.value
            , reducedtaxrateItemOutputFlg : reducedtaxrateItemOutputFlg
	    }

	    csAspitLoad({
	        selector    : "#divMeisai"
            ,name       : "asExecute"
            ,url        : "../tar010/crw.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                // 通信成功
                if ($("#divMeisai").html() == ''){
                    // 再読込
                    jWaitFlg = false;
                    setTimeout(function(){asExecute('2')},10000);	//10秒後に再検索
                }
                if (document.frmKensaku.hidmobileflg.value == '0' && vFlg != '1') {
                    asSetDetail(1);//詳細設計ボタン表示
                    if (vFlg != '7') {
                        //jsSetHiddenMeisai();
                    }
                }	
            }
            ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                if (status == "timeout") {
                    // ﾀｲﾑｱｳﾄ
                    asSetTimeOutHtml();
                    asSetDetail(0);
                } else {
                    // 通信失敗
                    alert("非同期通信に失敗しました");
                    asSetDetail(0);
                }
            }
            ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                if (jWaitFlg == true){
                    // Wait画像非表示
                    $("#Ajax_divWait").hide();
                    //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
                    asSetMeisaiDis(1);	//明細表示 
                    if (document.frmKensaku.hidmobileflg.value == 0) {
                        asSetPreviewDis(1);	//ﾌﾟﾚﾋﾞｭｰ
                        asSetPDFDis(1);		//PDF
                    }
                }
            }
	    });
    }else {
        //明細のデータ出力
        xDataMap = { 
            hidSessionId		: document.frmKensaku.hidSessionId.value
			, hidTenpoKbn		: document.frmKensaku.hidTenpoKbn.value
			, selTenpo          : jselTenpo
			, selKigyoList		: document.frmKensaku.hidKigyoCd.value
			, hidTenpoCd		: document.frmKensaku.hidTenpoCd.value
 		    , hidPage			: frmKensaku.hidPage.value
			, hidDate			: document.frmKensaku.hidDate.value
			, hidTime			: document.frmKensaku.hidTime.value
			, hidPhase			: vFlg
			, Uriage			: document.frmKensaku.hidRdoUriage.value
			, rdoJyoken			: rdoJyoken
			, rdoKikan			: rdoKikan
			, hidMeisaijun	    : hidMeisaijun
			, hidShuturyoku	    : hidShuturyoku
			, Taisho_Year		: jTaisho_Year
			, Taisho_Month		: jTaisho_Month
			, selHizuke_StartY	: selStartY
			, selHizuke_StartM	: selStartM
			, selHizuke_StartD	: selStartD
			, selHizuke_EndY	: selEndY
			, selHizuke_EndM	: selEndM
			, selHizuke_EndD	: selEndD
			, hidMeisaiselTenpo	: hidMeisaiselTenpo
			, hidMeisaiselKigyo	: hidMeisaiselKigyo
			, hidNow	        : document.frmKensaku.hidNow.value
			, hidHeader	        : document.frmKensaku.hidHeader.value
			, hidmobileflg	    : document.frmKensaku.hidmobileflg.value
 			, hidBunsekiKingaku	: document.frmKensaku.hidBunsekiKingaku.value
 			, hidMasterStartDate	: document.frmKensaku.hidMasterStartDate.value
            , reducedtaxrateItemOutputFlg : reducedtaxrateItemOutputFlg
        }

        csAspitLoad({
            selector    : "#divMeisai_PDF"
            ,name       : "asExecute"
            ,url        : "../tar010/crw.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                // 通信成功
                if ($("#divMeisai").html() == ''){
                    // 再読込
                    jWaitFlg = false;
                    setTimeout(function(){asExecute('2')},10000);	//10秒後に再検索
                }
                if (document.frmKensaku.hidmobileflg.value == '0' && vFlg != '1') {
                    asSetDetail(1);//詳細設計ボタン表示
                    if (vFlg != '7') {
                        //jsSetHiddenMeisai();
                    }
                }	
            }
            ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
                if (status == "timeout") {
                    // ﾀｲﾑｱｳﾄ
                    asSetTimeOutHtml();
                    asSetDetail(0);
                } else {
                    // 通信失敗
                    alert("非同期通信に失敗しました");
                    asSetDetail(0);
                }
            }
            ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
                if (jWaitFlg == true){
                    // Wait画像非表示
                    $("#Ajax_divWait").hide();
                    //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
                    asSetMeisaiDis(1);	//明細表示 
                    if (document.frmKensaku.hidmobileflg.value == 0) {
                        asSetPreviewDis(1);	//ﾌﾟﾚﾋﾞｭｰ
                        asSetPDFDis(1);		//PDF
                    }
                }
            }
        });
    }
}

//Cookie設定処理
function jsSetCookie() {
    kensakudata = new Array();
    var  backflg 
    var  count 
    var  jselTenpo
    kensakudata['TenpoCd']            = frmKensaku.hidTenpoCd.value;
    kensakudata['TenpoKbn']           = frmKensaku.hidTenpoKbn.value;
    kensakudata['rdoUriage']         = frmKensaku.hidRdoUriage.value;		        // 対象期間条件(単日/範囲)
    kensakudata['rdoDateJyoken']      = document.frmKensaku.hidrdoHizuke.value;
    kensakudata['rdoDateKikan']       = document.frmKensaku.hidrdoKikan.value;
    kensakudata['hidMasterStartDate'] = frmKensaku.hidMasterStartDate.value;
    kensakudata['hidSeniMot']         = frmKensaku.hidBackUrl.value;
    kensakudata['rdoMeisaijun']       = document.frmKensaku.hidMeisaijun.value;
    kensakudata['rdoShuturyoku']      = document.frmKensaku.hidShuturyoku.value;
    kensakudata['KigyoCd']            = frmKensaku.hidKigyoCd.value;
    kensakudata['hidTenpoCd']         = frmKensaku.hidTenpoCd.value;
    kensakudata['hidSessionId']       = frmKensaku.hidSessionId.value;
    kensakudata['hidMonth']           = frmKensaku.hidMonth.value;
    kensakudata['hidPhase']           = frmKensaku.hidPhase.value;
    kensakudata['hidPageCount']       = frmKensaku.hidPageCount.value;
    kensakudata['hidNow']             = frmKensaku.hidNow.value;
    kensakudata['MeisaiselTenpo']     = frmKensaku.hidMeisaiselTenpo.value;
    kensakudata['MeisaiselKigyo']     = frmKensaku.hidMeisaiselKigyo.value;
    kensakudata['hidSysYear']         = frmKensaku.hidSysYear.value;
    kensakudata['hidSysMonth']        = frmKensaku.hidSysMonth.value;
    kensakudata['hidSysDay']          = frmKensaku.hidSysDay.value;
    kensakudata['hidBackUrl']         = frmKensaku.hidBackUrl.value;
    kensakudata['hidSeniMot']           = frmKensaku.hidSeniMot.value;
    kensakudata['nextSearchExecuteFlg'] = frmKensaku.nextSearchExecuteFlg.value;
	kensakudata['selFromYear']      = document.frmKensaku.selFromYear.value;
	kensakudata['selToYear']        = document.frmKensaku.selToYear.value;   
	if ($("input[name=rdoDateJyoken]:checked").val() == '2' || $("input[name=rdoDateJyoken]:checked").val() == '3') {
		kensakudata['selFromMonth'] = document.frmKensaku.selFromMonth.value;
		kensakudata['selToMonth']   = document.frmKensaku.selToMonth.value;
	} else {
		kensakudata['selFromMonth'] = '1';
		kensakudata['selToMonth']   = '1';
	}
	if ($("input[name=rdoDateJyoken]:checked").val() == '3') {
		kensakudata['selFromDay'] = document.frmKensaku.selFromDay.value;
		kensakudata['selToDay']   = document.frmKensaku.selToDay.value;
	} else {
		kensakudata['selFromDay'] = '1';
		kensakudata['selToDay']   = '1';	
	}
	if(frmKensaku.reducedtaxrateItemOutput.checked == true) {
	    kensakudata['reducedtaxrateItemOutput'] = 1;
	} else {
	    kensakudata['reducedtaxrateItemOutput'] = 0;
	}
	
    backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value;

    csSetCookieDdown(kensakudata,backflg,count);

}

//timeout時のhtml表示
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class = "forMessage"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

/******************
  ﾎﾞﾀﾝ押下処理
*******************/
//検索開始
//ﾌﾟﾚﾋﾞｭｰ処理
function afPreview(vPhase)
{
   if (vPhase == '0' || vPhase == '1') {

		//店舗チェック
		if (afPreview_Chk() == false) {
			return false;
		}

		//日付チェック
		if (afTaisyoChk() == false) {
		    return false;
	    }    
    }
	//ﾎﾞﾀﾝの制御
	asSetMeisaiDis(0);		//明細表示
	asSetKensakuDisplay(0);	//出力条件変更

	//hidden値の設定
	document.frmKensaku.hidPhase.value = vPhase;
	document.frmKensaku.hidPage.value = csGetCookie('hidPage');
	document.frmKensaku.hidDate.value = csGetCookie('hidDate');
	document.frmKensaku.hidTime.value = csGetCookie('hidTime');
	if (vPhase == '0' || vPhase == '1' || vPhase == '5') {	
		var  jselTenpo
		jselTenpo = asGetMultipleValueMeisai(document.frmKensaku.selTenpo);
		document.frmKensaku.hidTenpoCd.value = jselTenpo; //検索店舗ID
		document.frmKensaku.hidKigyoCd.value = document.frmKensaku.selKigyoList.value; //検索店舗ID
	}
 		document.frmKensaku.hidFromYear.value       = document.frmKensaku.selFromYear.value;       //期間(年FROM)
		document.frmKensaku.hidToYear.value         = document.frmKensaku.selToYear.value;         //期間(年TO)		
		document.frmKensaku.hidFromMonth.value      = document.frmKensaku.selFromMonth.value;      //期間(月FROM)
		document.frmKensaku.hidToMonth.value        = document.frmKensaku.selToMonth.value;        //期間(月TO)			
		document.frmKensaku.hidFromDay.value        = document.frmKensaku.selFromDay.value;        //期間(日FROM)
		document.frmKensaku.hidToDay.value          = document.frmKensaku.selToDay.value;          //期間(年TO)
                document.frmKensaku.hidRdoUriage.value = $("input[name=rdoUriage]:checked").val();         //売上金額
		if (document.frmKensaku.hidmobileflg.value == 0) {		
			document.frmKensaku.hidrdoHizuke.value = $("input[name=rdoDateJyoken]:checked").val();//表示順
			document.frmKensaku.hidrdoKikan.value = $("input[name=rdoDateKikan]:checked").val();//日付
			document.frmKensaku.hidMeisaijun.value      = $("input[name=rdoMeisaijun]:checked").val();  //出力順
		}
		if ((frmKensaku.hidTenpoKbn.value == "0" && document.frmKensaku.hidmobileflg.value == 0) || document.frmKensaku.hidmobileflg.value == 1) { //店舗
			document.frmKensaku.hidShuturyoku.value     = document.frmKensaku.rdoShuturyoku.value;//明細出力内容	
		} else {	
			document.frmKensaku.hidShuturyoku.value     = $("input[name=rdoShuturyoku]:checked").val();//明細出力内容
		}
	if (vPhase == '2' || vPhase == '3' || vPhase == '4' || vPhase == '6') {
	    var index = document.frmMeisai.selMeisaiTenpo.selectedIndex;
	    if (vPhase == '2') {
			index = eval(index + 1);
	    }
	    if (vPhase == '3') {
			index = index - 1;
	    }
	    
	    if (document.frmKensaku.hidTenpoKbn.value == 1) {
			var str = document.frmMeisai.selMeisaiTenpo.options[index].value;
			document.frmKensaku.hidMeisaiselTenpo.value = str;
			var Tenpo = document.frmMeisai.elements["arrMeisaiTenpo[" + index + "]"].value;
			var Kigyo = document.frmMeisai.elements["arrMeisaiKigyo[" + index + "]"].value;
			document.frmKensaku.hidMeisaiselTenpo.value = Tenpo; //明細店舗CD
			document.frmKensaku.hidMeisaiselKigyo.value = Kigyo; //明細店舗CD
		} else {
			document.frmKensaku.hidMeisaiselTenpo.value = document.frmMeisai.selMeisaiTenpo.value;
			var Tenpo = document.frmMeisai.elements["arrMeisaiTenpo[0]"].value;
			var Kigyo = document.frmMeisai.elements["arrMeisaiKigyo[0]"].value;
			document.frmKensaku.hidMeisaiselTenpo.value = Tenpo; //明細店舗CD
			document.frmKensaku.hidMeisaiselKigyo.value = Kigyo; //明細店舗CD		
		}
    }
	if (vPhase != '0' && vPhase != '1' && vPhase != '7') {
		document.frmKensaku.hidPageCount.value = document.frmMeisai.hidPageCount.value
		document.frmKensaku.hidNow.value = document.frmMeisai.hidNow.value
		document.frmKensaku.hidHeader.value = document.frmMeisai.hidHeader.value
		document.frmKensaku.hidBunsekiKingaku.value = document.frmMeisai.hidBunsekiKingaku.value
	}
    if (document.frmKensaku.hidmobileflg.value == 0) {
		asSetPreviewDis(0);		//ﾌﾟﾚﾋﾞｭｰ
		asSetDetail(0);         //詳細分析
		asSetPDFDis(0);			//PDF
		document.frmKensaku.nextSearchExecuteFlg.value = "1";    
		//ｸｯｷｰ設定
		asjSetCookie();
		jsSetCookie();		
    }
	if (vPhase != '5' && vPhase != '6' && vPhase != '7') {
		//明細画面をｸﾘｱ
		$("#divMeisai").html('');
	}

	//検索開始
	asExecute(vPhase);
}

//出力条件変更ﾎﾞﾀﾝｸﾘｯｸ処理
function asChangeKensakuDisplay(){
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	}else{
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

/****************************
  ﾎﾞﾀﾝ表示・非表示処理
    vFlg → 0:非表示 / 1:表示
*****************************/
//明細ﾎﾞﾀﾝ
function asSetMeisaiDis(vFlg){
	if (vFlg == 0){
		document.getElementById('imgSearch').style.display = 'none';
	}else{
		document.getElementById('imgSearch').style.display = 'inline';
	}
}

//ﾌﾟﾚﾋﾞｭｰﾎﾞﾀﾝ
function asSetPreviewDis(vFlg){
	if (vFlg == 0){
		document.getElementById('imgPreview').style.display = 'none';
	}else{
		document.getElementById('imgPreview').style.display = 'inline';	
	}
}

//詳細分析ﾎﾞﾀﾝ
function asSetDetail(vFlg){
	if (vFlg == 0){
		document.getElementById('imgDetail').style.display = 'none';
	}else{
		document.getElementById('imgDetail').style.display = 'inline';	
	}
}

//PDF設定ﾎﾞﾀﾝ
function asSetPDFDis(vFlg){
	if (vFlg == 0){
		document.getElementById('imgPdfBase').style.display = 'none';
	}else{
		document.getElementById('imgPdfBase').style.display = 'inline';	
	}
}

//戻るﾎﾞﾀﾝ
function asSetPageBack(vFlg){
	if (vFlg == 0){
		document.getElementById('imgPageBack').style.display = 'none';
	}else{
		document.getElementById('imgPageBack').style.display = 'inline';	
	}
}


//検索部の表示･非表示設定
function asSetKensakuDisplay(vFlg){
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


/****************************
  画面の設定/制御/ﾁｪｯｸ処理
*****************************/
//multibox値設定関数
function asGetMultipleValue(vObject){
	var jLength = vObject.length;
	var jValueTxt = '';
	var jValueName ='';
	
	if (jLength > 0){
		var jFirst = true;
		for (var jIdx=0; jIdx < jLength; jIdx++) {
			if (vObject[jIdx].selected) {
				var tmpVal = vObject[jIdx].value;
				var tmpTxt = vObject[jIdx].text;
				if (tmpVal - 0 == 0) {
					//選択無しが一つでもあれば、0を返す
					return 0;
				}
				if (jFirst) {
					jFirst = false;
				} else {
					jValueTxt = jValueTxt + ",";
					jValueName = jValueName + ",";
				}
				jValueTxt = jValueTxt + tmpVal;
				jValueName = jValueName + tmpTxt;
			}
		}
	}else{
		jValueTxt = vObject.value;
	}
	return jValueTxt;
}


//Cookie保存
function asjSetCookie(){
	var apValue;
	
	//年月度のｸｯｷｰ保存
	if(frmKensaku.rdoDateJyoken[0].checked == true) {
		apValue = 1;
	} else if(frmKensaku.rdoDateJyoken[1].checked == true) {
		apValue = 2;
	} else {
		apValue = 3;	
	}
	csSetCookie("DefaultDateJyoken", apValue);

	//表示期間のｸｯｷｰ保存
	if(frmKensaku.rdoDateKikan[1].checked == true) {
		apValue = 1;
	} else {
		apValue = 2;
	}
	csSetCookie("DefaultDateKikan", apValue);

	//明細表示のｸｯｷｰ保存
	if(frmKensaku.rdoMeisaijun[0].checked == true) {
		apValue = 0;
	} else {
		apValue = 1;
	}
	csSetCookie("DefaultMeisaiHyouji", apValue);
	
	//出力内容のｸｯｷｰ保存
	if (document.frmKensaku.hidTenpoKbn.value == 1) {
		if(frmKensaku.rdoShuturyoku[0].checked == true) {
			apValue = 0;
		} else if(frmKensaku.rdoShuturyoku[1].checked == true) {
			apValue = 1;
		} else {
			apValue = 2;	
		}
	}	
	csSetCookie("DefaultHyoujiUriage", apValue);

	//売上金額のｸｯｷｰ保存
	csSetCookie("RdoUriage",$("input[name=rdoUriage]:checked").val());					// 売上金額

    //軽減税率表示のｸｯｷｰ保存
	if(frmKensaku.reducedtaxrateItemOutput.checked == true) {
	    apValue = 1;
	} else {
	    apValue = 0;
	}
	csSetCookie("DefaultReducedtaxrateItemOutput", apValue);

}

function asjSetValue() {
	var apValue;
	// 表示金額のCookie保存値を取得
	apValue = csGetCookie("DefaultDateJyoken");
	if(apValue == "") {
		apValue = 3;
	}
	if(apValue == 3) {
		// 日が選択されていた場合
		frmKensaku.rdoDateJyoken[0].checked = false;
		frmKensaku.rdoDateJyoken[1].checked = false;
		frmKensaku.rdoDateJyoken[2].checked = true;
	} else if (apValue == 2) {
		// 月が選択されていた場合
		frmKensaku.rdoDateJyoken[0].checked = false;
		frmKensaku.rdoDateJyoken[1].checked = true;
		frmKensaku.rdoDateJyoken[2].checked = false;
	} else {
		// 年が選択されていた場合
		frmKensaku.rdoDateJyoken[0].checked = true;
		frmKensaku.rdoDateJyoken[1].checked = false;
		frmKensaku.rdoDateJyoken[2].checked = false;
	}	
	
	// 対象期間のCookie保存値を取得
	apValue = csGetCookie("DefaultDateKikan");
	if(apValue == "") {
		apValue = 1;
	}

	frmKensaku.rdoDateKikan[0].checked = false;
	frmKensaku.rdoDateKikan[1].checked = false;
	if(apValue == 1) {
		// 単日指定が選択されていた場合
		frmKensaku.rdoDateKikan[0].checked = true;
		frmKensaku.rdoDateKikan[1].checked = true;
	} else {
		// 範囲指定が選択されていた場合
		frmKensaku.rdoDateKikan[0].checked = true;
	}

	// 明細表示のCookie保存値を取得
	apValue = csGetCookie("DefaultMeisaiHyouji");
	if(apValue == "") {
		apValue = 0;
	}

	frmKensaku.rdoMeisaijun[0].checked = false;
	frmKensaku.rdoMeisaijun[1].checked = false;
	if(apValue == 1) {
		// クレジット優先が選択されていた場合
		frmKensaku.rdoMeisaijun[1].checked = true;
	} else {
		// チケット優先が選択されていた場合
		frmKensaku.rdoMeisaijun[0].checked = true;
	}
	
	// 表示金額のCookie保存値を取得
	if (document.frmKensaku.hidTenpoKbn.value == 1) {
		apValue = csGetCookie("DefaultHyoujiUriage");
		if(apValue == "") {
			apValue = 2;
		}
		if(apValue == 0) {
			frmKensaku.rdoShuturyoku[0].checked = true;
			frmKensaku.rdoShuturyoku[1].checked = false;
			frmKensaku.rdoShuturyoku[2].checked = false;
		} else if (apValue == 1) {
			frmKensaku.rdoShuturyoku[0].checked = false;
			frmKensaku.rdoShuturyoku[1].checked = true;
			frmKensaku.rdoShuturyoku[2].checked = false;
		} else {
			frmKensaku.rdoShuturyoku[0].checked = false;
			frmKensaku.rdoShuturyoku[1].checked = false;
			frmKensaku.rdoShuturyoku[2].checked = true;
		}
	}
    // 明細表示のCookie保存値を取得
	apValue = csGetCookie("DefaultReducedtaxrateItemOutput");
	if(apValue == "") {
	    apValue = 1;
	}
	if(apValue == 1) {
	    frmKensaku.reducedtaxrateItemOutput.checked = true;
	} else{
	    frmKensaku.reducedtaxrateItemOutput.checked = false;	
	}

	// 対象期間の初期化
	cfInitDateSelect();	

	//検索条件
	jRdoVal = csGetCookie("RdoUriage");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoUriage[jRdoVal-1].checked = true;
	
}

//開始日 曜日ｾｯﾄ
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.selFromYear", _
					"document.frmKensaku.selFromMonth", _
					"document.frmKensaku.selFromDay","Youbi" %>
}

//終了日 曜日ｾｯﾄ
function afGetYoubi_End()
{
	<% csGetDayname "document.frmKensaku.selToYear", _
					"document.frmKensaku.selToMonth", _
					"document.frmKensaku.selToDay","YoubiTo" %>
}

//画面遷移に必要な条件を検索フレームへ保持
function asSetPage()
{
    //ページ遷移用に、ページ番号を検索画面に保持
	document.frmKensaku.hidPageCount.value = document.frmMeisai.hidPageCount.value
	document.frmKensaku.hidNow.value = document.frmMeisai.hidNow.value
	document.frmKensaku.hidHeader.value = document.frmMeisai.hidHeader.value
}

//店舗入力チェック
function afPreview_Chk()
{
	if (afTaisyoChk()==false){return false};
	if (document.frmKensaku.selTenpo.value==''){
		alert("店舗名を選択してください");
		return false;
	}
	return true;
}

//対象期間チェック
function afTaisyoChk()
{
<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>     //数値チェック

	var asintJokenFlg
	var asintKikanFlg
	var apstrChkDate;
	var apstrYF;
	var apstrYT;

	//年の入力チェック
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象期間(年)')){ return false; }
	
	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.selFromYear);
	
	//年の数値チェック
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象期間(年)')){ return false; }
	if ($("input[name=rdoDateKikan]:checked").val() == '2') {
		//年の入力チェック
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象期間(年)')){ return false; }
	
		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.selToYear);
	
		//年の数値チェック
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象期間(年)')){ return false; }
	}


    if (document.frmKensaku.hidmobileflg.value == '0') {
		asintJokenFlg	  = $("input[name=rdoDateJyoken]:checked").val();
		asintKikanFlg	  = $("input[name=rdoDateKikan]:checked").val();
    } else {
		asintJokenFlg	  = document.frmKensaku.rdoHizuke.value;
		asintKikanFlg	  = document.frmKensaku.rdoKikan.value;
    }
	
	if (csjCheckYear() == false) {return false;};
	
	switch (asintJokenFlg){
	//年
	case "1":
		if (asintKikanFlg == 2) {
			//対象年(From,To)大小比較チェック
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				alert("年の範囲指定が誤っています");
				return false;
			}

			break;
		}		
	//月	
	case "2":
	
		apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidSysMonth.value;
		if (asintKikanFlg == 2) {//範囲指定
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				alert("月の範囲指定が誤っています");
				return false;
			}
		
			//システム日付以降はエラー(TO)
//			if (apstrChkDate < frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
//				alert("今月度以降は入力できません");
//				return false;
//			}
		
			break;
		} else {//単日指定
			//システム日付以降はエラー(FROM)
//			if (apstrChkDate < frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value) {
//				alert("今月度以降は入力できません");
//				return false;
//			}
			break;
		}
				
	//日	
	case "3":
	    //対象年月日(From)妥当チェック
	    <% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		if (asintKikanFlg == 2) {//範囲指定
			//対象年月日(To)妥当チェック
			<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
				     
			//対象年月日(From,To)大小比較チェック
			<% csDatecompare "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay", _
						 "frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>	
		}		
		break;	
	}

}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xSysDate;
	var xTaisyoTo;
		
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}

	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}
    
	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	return true;
}

function jsSetHiddenMeisai() {
	    if (document.frmKensaku.hidTenpoKbn.value == 1) {
			if (document.frmMeisai.selMeisaiTenpo) {
				var index = document.frmMeisai.selMeisaiTenpo.selectedIndex;
				var str = document.frmMeisai.selMeisaiTenpo.options[index].value;
				document.frmKensaku.hidMeisaiselTenpo.value = str;
				var Tenpo = document.frmMeisai.elements["arrMeisaiTenpo[" + index + "]"].value;
				var Kigyo = document.frmMeisai.elements["arrMeisaiKigyo[" + index + "]"].value;
				document.frmKensaku.hidMeisaiselTenpo.value = Tenpo; //明細店舗CD
				document.frmKensaku.hidMeisaiselKigyo.value = Kigyo; //明細店舗CD
			}
		} else {
			document.frmKensaku.hidMeisaiselTenpo.value = document.frmMeisai.selMeisaiTenpo.value;
			var Tenpo = document.frmMeisai.elements["arrMeisaiTenpo[0]"].value;
			var Kigyo = document.frmMeisai.elements["arrMeisaiKigyo[0]"].value;
			document.frmKensaku.hidMeisaiselTenpo.value = Tenpo; //明細店舗CD
			document.frmKensaku.hidMeisaiselKigyo.value = Kigyo; //明細店舗CD		
		}
	    kensakudata['MeisaiselTenpo'] = frmKensaku.hidMeisaiselTenpo.value;
	    kensakudata['MeisaiselKigyo'] = frmKensaku.hidMeisaiselKigyo.value;
		jsSetCookie();
}

-->
</script>
<%
End Sub
%>