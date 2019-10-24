<!-- js_common.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : js_common.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/16 Ver 001 版数を001とする by T.Yamamura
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
var selStartD='';
var selEndD='';
var selStartM='';
var selEndM='';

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
	} else if (vFlg == '3') {
	// 前へ押下時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
		hidPageCount = document.frmKensaku.hidPageCount.value;
	} else if (vFlg == '4') {
	// 店舗セレクト変更時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
		hidPageCount =(eval(document.frmKensaku.selTnpo.value) + 1);
	} else if (vFlg == '5') {
	// 全店舗押下時
		if (document.frmKensaku.selTenpo)        {jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo);}
	} else if (vFlg == '6') {
	// 表示店舗押下時
	    jselTenpo = document.frmKensaku.selTnpo.value;
		hidPageCount = document.frmKensaku.hidPageCount.value;
	}
	if (document.frmKensaku.TaisyoFrom_Year)   {selStartY = document.frmKensaku.TaisyoFrom_Year.value;}
	if (document.frmKensaku.TaisyoFrom_Month)  {selStartM = document.frmKensaku.TaisyoFrom_Month.value;}
	if (document.frmKensaku.TaisyoFrom_Day)    {selStartD = document.frmKensaku.TaisyoFrom_Day.value;}
	if (document.frmKensaku.TaisyoTo_Year)     {
		if (document.frmKensaku.hidrdoKikan.value == '0') {
			selEndY = document.frmKensaku.TaisyoFrom_Year.value;
		} else {
			selEndY = document.frmKensaku.TaisyoTo_Year.value;		
		}
	}
	if (document.frmKensaku.TaisyoTo_Month)    {
		if (document.frmKensaku.hidrdoKikan.value == '0') {
			selEndM = document.frmKensaku.TaisyoFrom_Month.value;
		} else {
			selEndM = document.frmKensaku.TaisyoTo_Month.value;
		}
	}
	if (document.frmKensaku.TaisyoTo_Day)      {
		if (document.frmKensaku.hidrdoKikan.value == '0') {
			selEndD = document.frmKensaku.TaisyoFrom_Day.value;
		} else {
			selEndD = document.frmKensaku.TaisyoTo_Day.value;
		}
	}

	if (vFlg == '0' || vFlg == '1'){
		// Wait画像表示
		$("#Ajax_divWait").show();
    }

//	if (vFlg == '0' || vFlg == '1' || vFlg == '2' || vFlg == '3' || vFlg == '4'){
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisai").load
		(  "../tar010/crw.asp"
		 , {
			  hidSessionId		: document.frmKensaku.hidSessionId.value
			, hidTenpoKbn		: document.frmKensaku.hidTenpoKbn.value
			, selTenpo          : jselTenpo
			, selKigyoList		: document.frmKensaku.selKigyoList.value
			, hidTenpoCd		: document.frmKensaku.hidTenpoCd.value
			, hidDate			: document.frmKensaku.hidDate.value
			, hidTime			: document.frmKensaku.hidTime.value
			, hidPhase			: vFlg
			, rdoJyoken			: document.frmKensaku.hidrdoHizuke.value
			, rdoKikan			: document.frmKensaku.hidrdoKikan.value
			, hidMeisaijun	    : document.frmKensaku.hidMeisaijun.value
			, hidShuturyoku	    : document.frmKensaku.hidShuturyoku.value
			, Taisho_Year		: jTaisho_Year
			, Taisho_Month		: jTaisho_Month
			, selHizuke_StartY	: selStartY
			, selHizuke_StartM	: selStartM
			, selHizuke_StartD	: selStartD
			, selHizuke_EndY	: selEndY
			, selHizuke_EndM	: selEndM
			, selHizuke_EndD	: selEndD
			, hidPageCount	    : hidPageCount
			, hidNow	        : document.frmKensaku.hidNow.value
           }
         , function(text, status) {asExecute_CallBack(text, status);}
         );
/*    } else {
 	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	$("#divMeisai_PDF").load
		(  "../tar010/crw.asp"
		 , {
			  hidSessionId		: document.frmKensaku.hidSessionId.value
			, hidTenpoKbn		: document.frmKensaku.hidTenpoKbn.value
			, selTenpo          : jselTenpo
			, hidTenpoCd		: document.frmKensaku.hidTenpoCd.value
			, hidDate			: document.frmKensaku.hidDate.value
			, hidTime			: document.frmKensaku.hidTime.value
			, hidMeisaijun	    : document.frmKensaku.hidMeisaijun.value
			, hidShuturyoku	    : document.frmKensaku.hidShuturyoku.value
			, hidPhase			: vFlg
			, rdoJyoken			: document.frmKensaku.hidrdoHizuke.value
			, Taisho_Year		: jTaisho_Year
			, Taisho_Month		: jTaisho_Month
			, selHizuke_StartY	: selStartY
			, selHizuke_StartM	: selStartM
			, selHizuke_StartD	: selStartD
			, selHizuke_EndY	: selEndY
			, selHizuke_EndM	: selEndM
			, selHizuke_EndD	: selEndD
			, hidPageCount	    : hidPageCount
			, hidNow	        : document.frmKensaku.hidNow.value
           }
         , function(text, status) {asExecute_CallBack(text, status);}
         );      
    }*/
}

// 帳票出力後処理(コールバック)
function asExecute_CallBack(text, status) {

	var jWaitFlg = true;	//Wait画像表示ﾌﾗｸﾞ

	if (status == "success") {
		// 通信成功

		if ($("#divMeisai").html() == ''){
		// 再読込
			jWaitFlg = false;
			setTimeout(function(){asExecute('2')},10000);	//10秒後に再検索
		}
		asSetDetail(1);
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}

	if (jWaitFlg == true){
		// Wait画像非表示
		$("#Ajax_divWait").hide();
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
		asSetMeisaiDis(1);	//明細表示 
		asSetPreviewDis(1);	//ﾌﾟﾚﾋﾞｭｰ
		asSetPDFDis(1);		//PDF
		if (document.frmKensaku.hidPageCount.valeu >= '1') {
			asSetPageBack(1);   //戻るボタン
		}
	}
}

//Cookie設定処理
function jsSetCookie() {
    kensakudata = new Array();
    var  backflg 
    var  count 
    var  jselTenpo

    jselTenpo = asGetMultipleValue(document.frmKensaku.selTenpo)
    kensakudata['TenpoCd'] = jselTenpo;
    kensakudata['TenpoKbn'] = frmKensaku.hidTenpoKbn.value;
    kensakudata['hidrdoHizuke'] = frmKensaku.hidrdoHizuke.value;
    kensakudata['hidrdoKikan'] = frmKensaku.hidrdoKikan.value;
    kensakudata['hidMasterStartDate'] = frmKensaku.hidMasterStartDate.value;
    kensakudata['hidSeniMot'] = frmKensaku.hidbackurl.value;
    kensakudata['hidMeisaijun'] = frmKensaku.hidMeisaijun.value;
    kensakudata['hidShuturyoku'] = frmKensaku.hidShuturyoku.value;
    kensakudata['hidrdoHizuke'] = frmKensaku.hidrdoHizuke.value;
    kensakudata['hidKigyoCd'] = frmKensaku.hidKigyoCd.value;
    kensakudata['hidTenpoCd'] = frmKensaku.hidTenpoCd.value;
    kensakudata['hidSessionId'] = frmKensaku.hidSessionId.value;
    kensakudata['hidMonth'] = frmKensaku.hidMonth.value;
    kensakudata['hidPhase'] = frmKensaku.hidPhase.value;
    kensakudata['hidPage'] = frmKensaku.hidPage.value;
    kensakudata['hidDate'] = frmKensaku.hidDate.value;
    kensakudata['hidTime'] = frmKensaku.hidTime.value;
    kensakudata['TenpoKbn'] = frmKensaku.hidTenpoKbn.value;
    kensakudata['hidDispCount'] = frmKensaku.hidDispCount.value;
    kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
    kensakudata['hidBackflg'] = frmKensaku.hidBackflg.value;
    kensakudata['hidKensakuOn'] = frmKensaku.hidKensakuOn.value;
    kensakudata['hidPageCount'] = frmKensaku.hidPageCount.value;
    kensakudata['hidNow'] = frmKensaku.hidNow.value;
    kensakudata['selTnpo'] = frmKensaku.selTnpo.value;
    kensakudata['hidSysYear'] = frmKensaku.hidSysYear.value;
    kensakudata['hidSysMonth'] = frmKensaku.hidSysMonth.value;
    kensakudata['hidSysDay'] = frmKensaku.hidSysDay.value;
    kensakudata['hidbackurl'] = frmKensaku.hidbackurl.value;
    kensakudata['hidSeniMot'] = frmKensaku.hidSeniMot.value;
    
    backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidDispCount.value;
    
    alert(count);

    ckSetCookie(kensakudata,backflg,count);
}

//timeout時のhtml表示
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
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
	asSetPreviewDis(0);		//ﾌﾟﾚﾋﾞｭｰ
    asSetDetail(0);         //詳細分析
	asSetPDFDis(0);			//PDF
    asSetPageBack(0);       //戻るボタン
	asSetKensakuDisplay(0);	//出力条件変更
	

	//ｸｯｷｰ設定
//	asjSetCookie();
    jsSetCookie();		

	//hidden値の設定
	document.frmKensaku.hidPhase.value = vPhase;
	document.frmKensaku.hidPage.value = csGetCookie('hidPage');
	document.frmKensaku.hidDate.value = csGetCookie('hidDate');
	document.frmKensaku.hidTime.value = csGetCookie('hidTime');
	if (vPhase == '4' || vPhase == '6') {
	    var index = document.frmMeisai.selTnpo.selectedIndex;
	    var str = document.frmMeisai.selTnpo.options[index].value;
	    document.frmKensaku.selTnpo.value = str;
    }
	//明細画面をｸﾘｱ
	$("#divMeisai").html('');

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
		document.getElementById('imgDatail').style.display = 'none';
	}else{
		document.getElementById('imgDatail').style.display = 'inline';	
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
	
	if (jLength > 0){

		if (vObject[0].selected == true){
		//選択無しが一つでもあれば、0を返す
			return 0;
		}
	
		for (var jIdx=0; jIdx < jLength; jIdx++){
	
			if (vObject[jIdx].selected == true){
			//選択されている
				if (jValueTxt == ''){
					jValueTxt = jValueTxt + vObject[jIdx].value;
				} else {
					jValueTxt = jValueTxt + ',' + vObject[jIdx].value;
				}
			}
		}
	}else{
		jValueTxt = vObject.value;
	}
	return jValueTxt;
}


//Cookie保存
/*function asjSetCookie(){
	csSetCookie("RdoVal",document.frmKensaku.hidHizukePhase.value);			//日付指定
	csSetCookie("RdoJugyoin",document.frmKensaku.rdoJugyoin.value);			//従業員区分
	csSetCookie("RdoShozoku",document.frmKensaku.hidHyoujiSyozoku.value);	//表示所属
	csSetCookie("RdoOuen",document.frmKensaku.hidOuen.value);				//応援表示
	csSetCookie("RdoKoutuuhi",document.frmKensaku.hidKoutuuhi.value);		//交通費表示
	csSetCookie("RdoCountMoney",document.frmKensaku.hidCountMoney.value);	//ｶｳﾝﾄ金額
}*/

//開始日 曜日ｾｯﾄ
function afGetYoubi_Start()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
}

//終了日 曜日ｾｯﾄ
function afGetYoubi_End()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
}

//画面遷移に必要な条件を検索フレームへ保持
function asSetPage()
{
    //ページ遷移用に、ページ番号を検索画面に保持
	document.frmKensaku.hidPageCount.value = document.frmMeisai.hidPageCount.value
	document.frmKensaku.hidNow.value = document.frmMeisai.hidNow.value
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
	//hidJokenFlgの再設定
	asjSethidJokenFlg();

	var asintJokenFlg = frmKensaku.hidrdoHizuke.value;
	var asintKikanFlg = frmKensaku.hidrdoKikan.value;
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
			
	switch (asintJokenFlg){
	//年
	case "1":
		if (asintKikanFlg == 1) {
			//対象年(From,To)大小比較チェック
			if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
				alert("年の範囲指定が誤っています");
				return false;
			}

			break;
		}		
	//月	
	case "2":
	
		apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidSysMonth.value;
		if (asintKikanFlg == 1) {//範囲指定
			if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
				alert("月の範囲指定が誤っています");
				return false;
			}
		
			//システム日付以降はエラー(TO)
			if (apstrChkDate < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
				alert("今月度以降は入力できません");
				return false;
			}
		
			break;
		} else {//単日指定
			//システム日付以降はエラー(FROM)
			if (apstrChkDate < frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value) {
				alert("今月度以降は入力できません");
				return false;
			}
			break;
		}
				
	//日	
	case "3":
		if (asintKikanFlg == 1) {//範囲指定
			//対象年月日(From,To)妥当チェック
			<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
			<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>
				     
			//対象年月日(From,To)大小比較チェック
			<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
						 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		
			//システム日付以降はエラー(TO)
			if (afSysDateCompare(document.frmKensaku.TaisyoTo_Year,document.frmKensaku.TaisyoTo_Month,document.frmKensaku.TaisyoTo_Day)==false){return false};
		} else {//単日指定
			//システム日付以降はエラー(From)
			if (afSysDateCompare(document.frmKensaku.TaisyoFrom_Year,document.frmKensaku.TaisyoFrom_Month,document.frmKensaku.TaisyoFrom_Day)==false){return false};		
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

//hidJokenFlgの再設定
function asjSethidJokenFlg(){
	
	if (document.frmKensaku.rdoHizuke[0].checked==true){document.frmKensaku.hidrdoHizuke.value=1}
	if (document.frmKensaku.rdoHizuke[1].checked==true){document.frmKensaku.hidrdoHizuke.value=2}
	if (document.frmKensaku.rdoHizuke[2].checked==true){document.frmKensaku.hidrdoHizuke.value=3}
}

-->
</script>
<%
End Sub
%>