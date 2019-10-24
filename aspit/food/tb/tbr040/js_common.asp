<!-- js_common.asp Rev 14.11.11 -->

<%
'************************************************************************
'*	ファイル名	: js_common.asp
'*	機能概要	: 共通JavaScript関数
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*  			: Rev 12.6.11  No.362 新勤怠管理 ４次(画面遷移対応) by 吉村
'*  　　　　　　: Rev 12.10.10 新勤怠4次(月給者・画面遷移対応) by 神田
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
Dim apblnConst_DebugMode
    apblnConst_DebugMode = True
%>

<%
Sub asCreateJavascript()
'************************************************************************
'*	関数名		: Sub asCreateJavascript_Command() 
'*	機能概要	: JavaScript関数
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2011/04/27 Ver 001 版数を001とする by 神田
'*				: Rev 12.7.2 ﾏﾙﾁｾﾚｸﾄの未選択対応     by 西野
'*  			: Rev 12.6.11  No.362 新勤怠管理 ４次(画面遷移対応) by 吉村
'*  　　　　　　: Rev 14.11.11 勤怠４次改修　人件費警告の条件追加  by 樋野
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*  　　　　　　: Rev 15.9.3   №15_035 店舗ごとに部署作成・時間表記対応 by 福岡
'************************************************************************
%>
<script Language="JavaScript">
<!--
var SubPdfWin

/***************
  Ajax実行処理
****************/
// 店舗検索処理
function asExecute(xVal) {

var jselTenpo = '0';
var jselBusyo = '0';
var jselKanriKubun = '0';
var jTaisho_Year = '';
var jTaisho_Month = '';
var jHizuke_StartY = '';
var jHizuke_StartM = '';
var jHizuke_StartD = '';
var jHizuke_EndY = '';
var jHizuke_EndM = '';
var jHizuke_EndD = '';
var jDiv = '';
var jYoubi_Start = '';
var jYoubi_End = '';
var jMakeTime = '';
var jPhase = document.frmKensaku.hidPhase.value;
	
	$("#idHidErrorFlg").val("0");
	
	// Wait画像表示
	$("#Ajax_divWait").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	if(xVal == 0) {
		jDiv = "#divReport";
	} else {
		jDiv = "#divMeisai";
	}

	if (jPhase != "" && jPhase != 0) {
		jMakeTime = document.frmMain.hidStrDateTime.value;
	}
	var xDataMap = {
			  hidSessionId		: document.frmMain.hidSessionId.value
			, hidHizukePhase	: document.frmMain.hidHizukePhase.value
			, selKigyoList		: document.frmMain.hidSelKigyoList.value
			, hidTenpoKbn		: document.frmMain.hidTenpoKbn.value
			, hidMasterStartDate: document.frmMain.hidMasterStartDate.value
			, Taisho_Year		: document.frmMain.hidTaisho_Year.value
			, Taisho_Month		: document.frmMain.hidTaisho_Month.value
			, selHizuke_StartY	: document.frmMain.hidSelHizuke_StartY.value
			, selHizuke_StartM	: document.frmMain.hidSelHizuke_StartM.value
			, selHizuke_StartD	: document.frmMain.hidSelHizuke_StartD.value
			, hiddateKikanDateTo_Y	: document.frmMain.hiddateKikanDateTo_Y.value
			, hiddateKikanDateTo_M	: document.frmMain.hiddateKikanDateTo_M.value
			, hiddateKikanDateTo_D	: document.frmMain.hiddateKikanDateTo_D.value
            , selKikanDateNissu	: document.frmMain.hidSelKikanDateNissu.value
			, rdoJugyoin		: document.frmMain.hidRdoJugyoin.value
			, selSort			: document.frmMain.hidSelSort.value
			, selTenpo			: document.frmMain.hidSelTenpo.value
			, hidTenpoCd		: document.frmMain.hidTenpoCd.value
			, selBusyo			: document.frmMain.hidSelBusyo.value
			, selKanriKubun		: document.frmMain.hidSelKanriKubun.value
			, hidHyoujiSyozoku	: document.frmMain.hidHyoujiSyozoku.value
			, hidOuen			: document.frmMain.hidOuen.value
			, hidKoutuuhi		: document.frmMain.hidKoutuuhi.value
			, hidCountMoney		: document.frmMain.hidCountMoney.value
			, hidKeikoku		: document.frmMain.hidKeikoku.value
			, hidJinkenhiKingaku_From		: document.frmMain.hidJinkenhiKingaku_From.value
			, hidJinkenhiKingaku_To		: document.frmMain.hidJinkenhiKingaku_To.value
			, hidPage			: document.frmMain.hidPage.value
			, hidDate			: document.frmMain.hidDate.value
			, hidTime			: document.frmMain.hidTime.value
			, hidPhase			: document.frmMain.hidPhase.value
			, hidExeFlg			: xVal
			, hidKanriKbn		: document.frmMain.hidKanriKbn.value
			, selKaiPage		: document.frmMain.hidKaiPage.value
			, selPdfFormat      : document.frmMain.hidSelPdfFormat.value
			, selSetItem1       : document.frmMain.hidSelSetItem1.value
			, selSetItem2       : document.frmMain.hidSelSetItem2.value
			, selSetItem3       : document.frmMain.hidSelSetItem3.value
			, selKanriKbn1      : document.frmMain.hidSelKanriKbn1.value.substring(8)
			, selKanriKbn2      : document.frmMain.hidSelKanriKbn2.value.substring(8)
			, selKanriKbn3      : document.frmMain.hidSelKanriKbn3.value.substring(8)
			, Youbi_Start       : EscapeSJIS(document.frmMain.hidYoubi_Start.value)
			, Youbi_End         : EscapeSJIS(document.frmMain.hidYoubi_End.value)
			, hidStrDateTime    : jMakeTime
			, selKigyoName		: EscapeSJIS(document.frmMain.hidSelKigyoName.value)
			, hidCurrentTenpo	: document.frmMain.hidCurrentTenpo.value
			, hidStartMode      : document.frmKensaku.hidStartMode.value
		   };
//	asDebugShowMap(xDataMap, "asExecute")
	
	$(jDiv).load
		(  "../tbr040/crw.asp"
		 , xDataMap
		 , function(text, status) {asExecute_CallBack(text, status, xVal, jPhase);}
		);
	document.frmMain.hidCurrentTenpo.value = ""
asConsoleLog(status, status);

}

// 帳票出力後処理(コールバック)
function asExecute_CallBack(text, status, xVal, jPhase) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数 
//asConsoleLog(text, text);

	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	// Wait画像非表示

	$("#Ajax_divWait").hide();
asConsoleLog(status, status);
	if (status == "success") {
		$("#divBtnMovePage").show();
	<% Dim xIdx
	   For xIdx = 5 To 21 %>
		asjToggleDetailKintai(<% = xIdx %>, asjGetColumnHideInfo(<% = xIdx %>));
	<% Next %>
		//全項目表示ボタン押下時処理
		$("#imgDisplayAll").click(function(){
	<% For xIdx = 5 to 21 %>
		asjToggleDetailKintai(<%= xIdx %>, true);
	<% Next %>
		});
	<% For xIdx = 5 to 21 %>
		//明細閉じるボタン押下時処理
		$(".imgKintaiClose<%= xIdx %>").click(function(){
			asjToggleDetailKintai(<%= xIdx %>, false);
		});
	<% Next %>
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可	
		asSetSearchDis(1);	//検索
		asSetPreviewDis(1);	//ﾌﾟﾚﾋﾞｭｰ
		asSetPDFDis(1);		//PDF
		<%	If (cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 1) Then %>
		$("#imgBackToPreUrl").show();
		<%	End If %>
		
		if ((xVal == 1 || (xVal == 0 && jPhase != 0)) && $("#idHidErrorFlg").val() != "1"){
			asSetDownLoadDis(1);//ﾀﾞｳﾝﾛｰﾄﾞ
		}
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}
}

//timeout時のhtml表示
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		 <td class="forMessage" style="text-align:center;">'
	jHtml = jHtml + '			処理がタイムアウトになりました<br>時間をおいて再度実行してください'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}


/******************
  ﾎﾞﾀﾝ押下処理
*******************/
//ﾌﾟﾚﾋﾞｭｰ処理
function afPreview(vPhase)
{
	//ﾎﾞﾀﾝの制御
	asSetSearchDis(0);		//明細表示
	asSetPreviewDis(0);		//ﾌﾟﾚﾋﾞｭｰ
	asSetPDFDis(0);			//PDF
<%	If (cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 1) Then %>
	$("#imgBackToPreUrl").hide();
<%	End If %>
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	asSetDownLoadDis(0);    //ﾀﾞｳﾝﾛｰﾄﾞ
	<% End If %>
	asSetKensakuDisplay(0);	//出力条件変更

	//ｸｯｷｰ設定
	asjSetCookie();

	//hidden値の設定
	document.frmKensaku.hidPhase.value = vPhase;
	document.frmKensaku.hidPage.value = csGetCookie('hidPage');
	document.frmKensaku.hidDate.value = csGetCookie('hidDate');
	document.frmKensaku.hidTime.value = csGetCookie('hidTime');
	
	document.frmMain.hidPhase.value = vPhase;
	document.frmMain.hidPage.value = csGetCookie('hidPage');
	document.frmMain.hidDate.value = csGetCookie('hidDate');
	document.frmMain.hidTime.value = csGetCookie('hidTime');

	if (vPhase == 2) {
		document.frmKensaku.hidKaiPage.value = document.frmMeisai.selKaiPage.value;
		document.frmMain.hidKaiPage.value = document.frmMeisai.selKaiPage.value;
	}
	
	if (vPhase == 0) {
		//明細画面をｸﾘｱ
		$("#divMeisai").html('');
	}
	//ﾒｯｾｰｼﾞをｸﾘｱ
	$("#divError").html('');
	
	if(vPhase == 0) {
		//検索条件をセット
		asSetSearchCondition();
	}

	//検索開始
	asExecute(0);
}

//検索処理
function afSearch(vPhase)
{
	//ﾎﾞﾀﾝの制御
	asSetSearchDis(0);		//明細表示
	asSetPreviewDis(0);		//ﾌﾟﾚﾋﾞｭｰ
	asSetPDFDis(0);			//PDF
<%	If (cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 1) Then %>
	$("#imgBackToPreUrl").hide();
<%	End If %>
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	asSetDownLoadDis(0);	//ﾀﾞｳﾝﾛｰﾄﾞ
	<% End If %>

	asSetKensakuDisplay(0);	//出力条件変更

	//ｸｯｷｰ設定
	asjSetCookie();

	//hidden値の設定
	document.frmKensaku.hidPhase.value = vPhase;
	document.frmKensaku.hidPage.value = csGetCookie('hidPage');
	document.frmKensaku.hidDate.value = csGetCookie('hidDate');
	document.frmKensaku.hidTime.value = csGetCookie('hidTime');

	var xSelIdx;
	if (vPhase == 0) {
		document.frmKensaku.hidKaiPage.value = "";
	} else if(vPhase == 1) {
		document.frmKensaku.hidKaiPage.value = document.frmMeisai.selKaiPage.value;
		document.frmMain.hidKaiPage.value = document.frmMeisai.selKaiPage.value;
	} else if(vPhase == 2) {
		xSelIdx = document.frmMeisai.selKaiPage.selectedIndex;
		xSelIdx = xSelIdx - 1;
		document.frmKensaku.hidKaiPage.value = document.frmMeisai.selKaiPage[xSelIdx].value;
		document.frmMain.hidKaiPage.value = document.frmMeisai.selKaiPage[xSelIdx].value;		
	} else if(vPhase == 3) {
		xSelIdx = document.frmMeisai.selKaiPage.selectedIndex;
		xSelIdx = xSelIdx + 1;
		document.frmKensaku.hidKaiPage.value = document.frmMeisai.selKaiPage[xSelIdx].value;
		document.frmMain.hidKaiPage.value = document.frmMeisai.selKaiPage[xSelIdx].value;
	}

	//明細画面をｸﾘｱ
	$("#divMeisai").html('');
	//ﾒｯｾｰｼﾞをｸﾘｱ
	$("#divError").html('');

	if (vPhase == 0) {
		//検索条件をセット
		asSetSearchCondition();
	}

	//検索開始
	asExecute(1);

}
//ﾘｾｯﾄﾎﾞﾀﾝ
function asjReset() {
    document.frmKensaku.reset();
    $("#idBushoSelector").val($("#idBushoSelector>option:first").val());
}
//検索条件をhidden項目にセット
function asSetSearchCondition() {

	var xstrTenpo = "," + $("#idTenpoSelector").val();
	if (xstrTenpo.indexOf("null") >= 0) {
		$("#idTenpoSelector").val("0");
	}

	var xstrBusho = "," + $("#idBushoSelector").val();
	if (xstrBusho.indexOf("null") >= 0) {
		$("#idBushoSelector").val("0");
	}

	var xstrKanriKbn = "," + $("#idKanriKubunSelector").val();
	if (xstrKanriKbn.indexOf("null") >= 0) {
		$("#idKanriKubunSelector").val("0");
	}

	if (document.frmKensaku.selTenpo)        {document.frmMain.hidSelTenpo.value = asGetMultipleValue(document.frmKensaku.selTenpo);}
	if (document.frmKensaku.selBusyo)        {document.frmMain.hidSelBusyo.value = asGetMultipleValue(document.frmKensaku.selBusyo);}
	if (document.frmKensaku.selKanriKubun)   {document.frmMain.hidSelKanriKubun.value = asGetMultipleValue(document.frmKensaku.selKanriKubun);}
	if (document.frmKensaku.Taisho_Year)     {document.frmMain.hidTaisho_Year.value = document.frmKensaku.Taisho_Year.value;}
	if (document.frmKensaku.Taisho_Month)    {document.frmMain.hidTaisho_Month.value = document.frmKensaku.Taisho_Month.value;}
	if (document.frmKensaku.selHizuke_StartY){document.frmMain.hidSelHizuke_StartY.value = document.frmKensaku.selHizuke_StartY.value;}
	if (document.frmKensaku.selHizuke_StartM){document.frmMain.hidSelHizuke_StartM.value = document.frmKensaku.selHizuke_StartM.value;}
	if (document.frmKensaku.selHizuke_StartD){document.frmMain.hidSelHizuke_StartD.value = document.frmKensaku.selHizuke_StartD.value;}
    if (document.frmKensaku.selKikanDateNissu)    {document.frmMain.hidSelKikanDateNissu.value = document.frmKensaku.selKikanDateNissu.value;} 
	if (document.frmKensaku.txtJinkenhiKingaku_From)  {document.frmMain.hidJinkenhiKingaku_From.value = document.frmKensaku.txtJinkenhiKingaku_From.value;}
	if (document.frmKensaku.txtJinkenhiKingaku_To)  {document.frmMain.hidJinkenhiKingaku_To.value = document.frmKensaku.txtJinkenhiKingaku_To.value;}

	if(document.frmKensaku.hidHizukePhase.value == 1) {
		document.frmMain.hidYoubi_Start.value = document.getElementById("idYoubi_Start").innerText; 
		document.frmMain.hidYoubi_End.value = document.getElementById("idYoubi_End").innerText; 
	}
	document.frmMain.hidSelKigyoList.value = document.frmKensaku.selKigyoList.value;
	document.frmMain.hidRdoJugyoin.value   = document.frmKensaku.rdoJugyoin.value;
	document.frmMain.hidKanriKbn.value     = document.frmKensaku.hidKanriKbn.value;
	document.frmMain.hidHyoujiSyozoku.value = document.frmKensaku.hidHyoujiSyozoku.value;
	document.frmMain.hidOuen.value         = document.frmKensaku.hidOuen.value;
	document.frmMain.hidKoutuuhi.value     = document.frmKensaku.hidKoutuuhi.value;
	document.frmMain.hidCountMoney.value   = document.frmKensaku.hidCountMoney.value;
	document.frmMain.hidKeikoku.value      = document.frmKensaku.hidKeikoku.value;
	document.frmKensaku.hidJinkenhiKingaku_From.value = document.frmMain.hidJinkenhiKingaku_From.value;
	document.frmKensaku.hidJinkenhiKingaku_To.value   = document.frmMain.hidJinkenhiKingaku_To.value;
	document.frmMain.hidSelSort.value      = document.frmKensaku.selSort.value;
	document.frmMain.hidSelPdfFormat.value = document.frmKensaku.selPdfFormat.value;
	document.frmMain.hidSelSetItem1.value  = document.frmKensaku.selSetItem1.value;
	document.frmMain.hidSelSetItem2.value  = document.frmKensaku.selSetItem2.value;
	document.frmMain.hidSelSetItem3.value  = document.frmKensaku.selSetItem3.value;
	document.frmMain.hidSelKanriKbn1.value = document.frmKensaku.selKanriKbn1.value;
	document.frmMain.hidSelKanriKbn2.value = document.frmKensaku.selKanriKbn2.value;
	document.frmMain.hidSelKanriKbn3.value = document.frmKensaku.selKanriKbn3.value;
	document.frmMain.hidSelKigyoName.value = $("#idKigyoSelector option:selected").text();
	document.frmMain.hidKaiPage.value      = document.frmKensaku.hidKaiPage.value;
	document.frmMain.hidHizukePhase.value  = document.frmKensaku.hidHizukePhase.value;
	document.frmMain.hidPhase.value        = document.frmKensaku.hidPhase.value;
	document.frmMain.hidPage.value         = document.frmKensaku.hidPage.value;
	document.frmMain.hidDate.value         = document.frmKensaku.hidDate.value;
	document.frmMain.hidTime.value         = document.frmKensaku.hidTime.value;
	document.frmMain.hiddateKikanDateTo_Y.value   = document.frmKensaku.hiddateKikanDateTo_Y.value;
	document.frmMain.hiddateKikanDateTo_M.value   = document.frmKensaku.hiddateKikanDateTo_M.value;
    document.frmMain.hiddateKikanDateTo_D.value   = document.frmKensaku.hiddateKikanDateTo_D.value;
}

//ﾀﾞｳﾝﾛｰﾄﾞ処理
function asjDownload() {
	$("input[name='hidPhase']").val("CSV");
	$("#idHidStrMakeDateTime").val($("#idHidStrDateTime").val());
	$("#idHidSort").val($("#idHidSortNo").val());
	$("#idHidTenpoCd").val($("#idHidSelTenpoCd").val());
	$("#idFrmDL").submit();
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
//検索ﾎﾞﾀﾝ
function asSetSearchDis(vFlg){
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
//PDF設定ﾎﾞﾀﾝ
function asSetPDFDis(vFlg){
	if (vFlg == 0){
		document.getElementById('imgPdfBase').style.display = 'none';
	}else{
		document.getElementById('imgPdfBase').style.display = 'inline';	
	}
}
//ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ
function asSetDownLoadDis(vFlg){
    if (vFlg == 0){
        document.getElementById('imgDownLoad').style.display = 'none';
    }else{
        document.getElementById('imgDownLoad').style.display = 'inline';	
    }
}


/****************************
  検索部の表示・非表示処理
    vFlg → 0:非表示 / 1:表示
*****************************/
//検索部の表示･非表示設定
function asSetKensakuDisplay(vFlg){

	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}


/****************************
 ◆検索部
  初期表示処理
*****************************/
//検索条件の初期表示処理
//  (項目表示制御など、初期画面表示時とリセット時に読み込まれる関数)
function asSetKensakuDisplayOnLoad(){

	//対象期間のHTML作成
	if(document.frmKensaku.hidHizukePhase.value == 1){
		asjSetHizuke();
		afGetYoubi_Start();
		afGetYoubi_End();
	}else{
		asjSetGatsudo();
	}
	


	//管理区分の表示非表示制御
	asjDispSelectKanri(document.frmKensaku.hidKanriKbn.value);

	//帳票出力フォーマットの表示非表示制御
	asjDispSelectPdfFormat(document.frmKensaku.selPdfFormat.value);
}



/****************************
 ◆検索部
  画面の設定/制御
*****************************/
//開始日 曜日ｾｯﾄ
function afGetYoubi_Start()
{
	cfSetWeekdayName_ById('idHizuke_StartY','idHizuke_StartM','idHizuke_StartD','idYoubi_Start');
}

//終了日 曜日ｾｯﾄ
function afGetYoubi_End()
{
    var xDiff
    var xKikanshitei_From
    var xKikanshitei_To
    var xBaseDate

    xKikanshitei_From = $("#idHizuke_StartY").val() + "/" + $("#idHizuke_StartM").val() + "/" + $("#idHizuke_StartD").val()

    xDiff = $("#selKikanDateNissu").val() - 1
    xKikanshitei_To = cfDateAdd("d", xDiff, xKikanshitei_From)
    xBaseDate = xKikanshitei_To;

    $("#hiddateKikanDateTo_Y").val(xBaseDate.slice(0,4));
    $("#hiddateKikanDateTo_M").val(xBaseDate.slice(5,7));
    $("#hiddateKikanDateTo_D").val(xBaseDate.slice(8,10));
    $("#dateKikanDateTo").val(xBaseDate.slice(0,10));
    $("#lbldateKikanDateTo").text($("#hiddateKikanDateTo_Y").val() + "年" + $("#hiddateKikanDateTo_M").val() + "月" + $("#hiddateKikanDateTo_D").val() + "日");

	cfSetWeekdayName_ById('hiddateKikanDateTo_Y','hiddateKikanDateTo_M','hiddateKikanDateTo_D','idYoubi_End');
}

//管理区分の表示非表示制御
function asjDispSelectKanri(xVal) {
	if(xVal == 0) {
		$('#idKanriKubunSelector').show();
		$('#idSelKanriSingle').hide();
	} else {
		$('#idKanriKubunSelector').hide();
		$('#idSelKanriSingle').show();
	}
}

//帳票出力フォーマットの表示非表示制御
function asjDispSelectPdfFormat(xVal) {
	if(xVal == 0) {
		$('#idSelPdfItem').hide();
		$('#idNoPdfItem').show();
	} else {
		$('#idSelPdfItem').show();
		$('#idNoPdfItem').hide();
	}
}

//ﾊﾟﾀｰﾝ名ﾌﾟﾙﾀﾞｳﾝ変更時(検索画面)
function asjSetPatterneForSearch(xSelVal) {
	var xSelVal;
	var xVal;
	
	//各ﾌﾟﾙﾀﾞｳﾝ選択値設定
	if(xSelVal != 0 && xSelVal != 999) {
		xVal = document.getElementById("idHidPattern" + xSelVal).value.split(":");
		$("#idSetItem1").val([xVal[0]]);
		$("#idSetItem2").val([xVal[1]]);
		$("#idSetItem3").val([xVal[2]]);
	} else if (xSelVal == 999){
		$("#idSetItem1").val(0);
		$("#idSetItem2").val(0);
		$("#idSetItem3").val(0);
	}
}

//帳票出力ﾊﾟﾀｰﾝ設定画面を擬似ﾎﾟｯﾌﾟｱｯﾌﾟ表示
function asOpenPdfPatternSet() {
	cfOpenPopup("divPdfPatternSetArea");
	$("#idSelPattern").val(0);
	$("#idTxtPattern").val("");
	$("#idDeleteBtn").css("display","none");
	$("input[name='item1']").val([0]);
	$("input[name='item2']").val([0]);
	$("input[name='item3']").val([0]);
}


/****************************
 ◆検索部
  Cookie関連
*****************************/
//Cookie取得
function asjGetCookie(){
	var jRdoVal
	//日付指定
	jRdoVal = csGetCookie("RdoVal");
	if (jRdoVal == ''){jRdoVal=0}
	document.frmKensaku.rdoHizuke[jRdoVal].checked = true
	document.frmKensaku.hidHizukePhase.value = jRdoVal

	//従業員区分
	jRdoVal = csGetCookie("RdoJugyoin");
	if (jRdoVal == ''){jRdoVal=2}
	document.frmKensaku.cbxJugyoin[jRdoVal].checked = true;
	document.frmKensaku.rdoJugyoin.value = jRdoVal;

	//表示所属
	jRdoVal = csGetCookie("RdoShozoku");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoHyoujiSyozoku[jRdoVal].checked = true;
	document.frmKensaku.hidHyoujiSyozoku.value = jRdoVal;

	//応援表示
	jRdoVal = csGetCookie("RdoOuen");
	if (jRdoVal == ''){jRdoVal=0}
	document.frmKensaku.rdoOuen[jRdoVal].checked = true;
	document.frmKensaku.hidOuen.value = jRdoVal;

	//交通費表示
	jRdoVal = csGetCookie("RdoKoutuuhi");
	if (jRdoVal == ''){jRdoVal=0}
	document.frmKensaku.rdoKoutuuhi[jRdoVal].checked = true;
	document.frmKensaku.hidKoutuuhi.value = jRdoVal;

	//ｶｳﾝﾄ金額
	jRdoVal = csGetCookie("RdoCountMoney");
	if (jRdoVal == ''){jRdoVal=0}
	document.frmKensaku.rdoCountMoney[jRdoVal].checked = true;
	document.frmKensaku.hidCountMoney.value = jRdoVal;


	//人件費警告
	jRdoVal = csGetCookie("RdoKeikoku");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoKeikoku[jRdoVal].checked = true;
	document.frmKensaku.hidKeikoku.value = jRdoVal;	

}

//Cookie保存
function asjSetCookie(){
	csSetCookie("RdoVal",document.frmKensaku.hidHizukePhase.value);			//日付指定
	csSetCookie("RdoJugyoin",document.frmKensaku.rdoJugyoin.value);			//従業員区分
	csSetCookie("RdoShozoku",document.frmKensaku.hidHyoujiSyozoku.value);	//表示所属
	csSetCookie("RdoOuen",document.frmKensaku.hidOuen.value);				//応援表示
	csSetCookie("RdoKoutuuhi",document.frmKensaku.hidKoutuuhi.value);		//交通費表示
	csSetCookie("RdoCountMoney",document.frmKensaku.hidCountMoney.value);	//ｶｳﾝﾄ金額
	csSetCookie("RdoKeikoku",document.frmKensaku.hidKeikoku.value);	        //人件費警告
}


/****************************
 ◆検索部
  画面遷移時処理
*****************************/
//初期表示→検索実行処理
function asKensakuExecute_FromOtherPG(){

	if (asKensakuLoadFrom_FromOtherPG()){
		//検索実行
		$('#imgSearch').click();
		return;
	}else{
		//もう一度判定処理
		setTimeout(function() { asKensakuExecute_FromOtherPG() }, 100);
	}
}

//共通SelectBoxのAjax処理の判定
function asKensakuLoadFrom_FromOtherPG(){

	// ロード中の場合処理を抜ける
	if (agKigyoSelect_LoadFlag == true){return false;}
	if (agTenpoSelect_LoadFlag == true){return false;}
	if (ag_idBushoSelector_LoadFlag == true){return false;}
	if (agKanriKubunSelect_LoadFlag == true){return false;}
	if (agKanriKubunSelect1_LoadFlag == true){return false;}
	if (agKanriKubunSelect2_LoadFlag == true){return false;}
	if (agKanriKubunSelect3_LoadFlag == true){return false;}

	//日付が書き出されているか
	//対象期間のHTML作成
	if(document.frmKensaku.hidHizukePhase.value == 1){
		if ($('#idHizuke_StartY').length==0){return false;}
		if ($('#idHizuke_StartM').length==0){return false;}
		if ($('#idHizuke_StartD').length==0){return false;}
		if ($('#idYoubi_Start').length==0){return false;}
		if ($('#idYoubi_End').length==0){return false;}
		if ($('#selKikanDateNissu').length==0){return false;}
	}else{
		if ($('#Taisho_Year').length==0){return false;}
		if ($('#Taisho_Month').length==0){return false;}
	}

	return true;
}


/****************************
 ◆検索部
  ﾁｪｯｸ処理
*****************************/
//年月日ﾁｪｯｸ処理
function afNengetuChk()
{
	if (frmKensaku.hidHizukePhase.value == 0){
	//(月度指定時)
		var xDate;
		xDate = document.frmKensaku.Taisho_Year.value + '/' + document.frmKensaku.Taisho_Month.value;	
		if (document.frmKensaku.hidMonth.value<xDate){
			alert("未来データの入力はできません");
			document.frmKensaku.Taisho_Year.focus();
			return false;
		}
	}else{
	//(日付範囲指定時）
		var xStartDate = new Date(document.frmKensaku.selHizuke_StartY.value + '/' + document.frmKensaku.selHizuke_StartM.value + '/' + document.frmKensaku.selHizuke_StartD.value)
		var xhidDate = frmKensaku.hidDate.value
		var xToday = new Date(parseFloat(xhidDate.substr(0,4)),parseFloat(xhidDate.substr(5,2)),parseFloat(xhidDate.substr(8,2)) )

		//日付妥当性チェック(開始日)
		<% csChkDate "document.frmKensaku.selHizuke_StartY","document.frmKensaku.selHizuke_StartM","document.frmKensaku.selHizuke_StartD" %>

		//開始日～終了日は１ヶ月以下
		xStartDate.setMonth(xStartDate.getMonth()+1);
		xStartDate.setDate(xStartDate.getDate()-1);

	}

	
	if (document.frmKensaku.txtJinkenhiKingaku_From.value != ''){
        //数字チェック
        if (!cfValidateIsNumeric2(document.frmKensaku.txtJinkenhiKingaku_From,4,0)) {
	        return false;        
        }
        //マイナスチェック
	    if (!cfValidateMinus(document.frmKensaku.txtJinkenhiKingaku_From)) {
	        return false;
	    }
    }
   	if (document.frmKensaku.txtJinkenhiKingaku_To.value != ''){   
        //数字チェック
        if (!cfValidateIsNumeric2(document.frmKensaku.txtJinkenhiKingaku_To,4,0)) {
		    return false;        
        }
        //マイナスチェック
	    if (!cfValidateMinus(document.frmKensaku.txtJinkenhiKingaku_To)) {
	        return false;
	    }
    }	

	//大小チェック
    if (!cfValidateNumCompare(document.frmKensaku.txtJinkenhiKingaku_From , document.frmKensaku.txtJinkenhiKingaku_To)){
	    return false;           
    }		
 
    return true;
	
}


/****************************
  値の設定/制御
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


/****************************
 ◆帳票出力パターンレイヤー部
  各処理
*****************************/
//帳票出力ﾊﾟﾀｰﾝ画面の更新ボタン押下時処理
function afjUpdate() {
<% Call csFuncIsBlank %>
<% Call csFuncChkSQL %>
<% Call csFuncChkLength %>
	//必須ﾁｪｯｸ
	if(!csFuncIsBlank(frmPatternSet.patternName, 'パターン名')) {
		return false;
	}
	
	//不正文字ﾁｪｯｸ
	csFuncChkSQL(frmPatternSet.patternName);
	
	//byteﾁｪｯｸ
	if(!csFuncChkLength(frmPatternSet.patternName, 30)) {
		return false;
	}
	
	//更新確認メッセージ
	if(!confirm(MSG_COMF003)) {
		return false;
	}
	
	$("#idHidPhase").val("UPDATE");
	$("#idHidPatternCd").val($("#[idSelPattern] option:selected").val());
	$("#idHidPatternName").val($("#idTxtPattern").val());	
	$("#idHidItem1").val($("input[name='item1']:checked").val());
	$("#idHidItem2").val($("input[name='item2']:checked").val());
	$("#idHidItem3").val($("input[name='item3']:checked").val());
	
	//非活性にする
	$("#idCloseBtn").attr("disabled", "disabled");
	$("#idUpdateBtn").attr("disabled", "disabled");
	$("#idSelPattern").attr("disabled", "disabled");
	$("#idTxtPattern").attr("disabled", "disabled");
	$("input[name='item1']").attr("disabled", "disabled");
	$("input[name='item2']").attr("disabled", "disabled");
	$("input[name='item3']").attr("disabled", "disabled");
	
	if($("#[idSelPattern] option:selected").val() != 0) {
		$("#idDeleteBtn").attr("disabled", "disabled");
	}
	frmPatternSet.submit();
}

//ﾊﾟﾀｰﾝ名ﾌﾟﾙﾀﾞｳﾝ変更時(帳票出力ﾊﾟﾀｰﾝ設定画面)
function asjSetPatternForPattern(xSelVal) {
	var xSelVal;
	var xVal;
	
	//新規作成以外選択
	if(xSelVal != 0) {
		$("#idTxtPattern").val($("#[idSelPattern] option:selected").text());
		//ﾃｷｽﾄﾎﾞｯｸｽ反映
		xVal = document.getElementById("idHidPattern" + xSelVal).value.split(":");
		//ﾗｼﾞｵﾎﾞﾀﾝ選択
		$("input[name='item1']").val([xVal[0]]);
		$("input[name='item2']").val([xVal[1]]);
		$("input[name='item3']").val([xVal[2]]);
		//$("#idDeleteBtn").css("display","inline");
		document.getElementById('idDeleteBtn').style.display = 'inline';
		//ﾊﾟﾀｰﾝCDｾｯﾄ
		$("#idHidPatternCd").val($("#idSelPattern").val());
	} else {
		//ﾃｷｽﾄﾎﾞｯｸｽ反映
		$("#idTxtPattern").val("");
		//ﾗｼﾞｵﾎﾞﾀﾝ選択
		$("input[name='item1']").val([0]);
		$("input[name='item2']").val([0]);
		$("input[name='item3']").val([0]);
		//削除ﾎﾞﾀﾝ非表示
		//$("#idDeleteBtn").css("display","none");
		document.getElementById('idDeleteBtn').style.display = 'none';
		
	}
}

//削除ﾎﾞﾀﾝ押下時
function afjDelete() {
	if(!confirm(MSG_COMF004)) {
		return false;
	}
	$("#idHidPhase").val("DELETE");
	frmPatternSet.submit();
}


/****************************
 ◆明細部
  明細開閉処理(Cookie関連)
*****************************/
//明細開閉処理
function asjToggleDetailKintai(vIdx, vShow) {
	$(".cell_KintaiClosable" + vIdx).toggle(vShow);
	//クッキー保存
	asjSaveColumnHideInfo(vIdx, vShow);
}

//明細開閉用Cookie値取得
function asjGetColumnHideInfo(vIdx) {
	// Cookieより設定値を取得
	var xVal = csGetCookie("HideDetail_TBR040");
	if (xVal == null) {
		return true;
	}
	
	// 指定Index番目の値を返す(1:表示 / 0:非表示)
	return (xVal.charAt(vIdx) != "1");
}

//明細開閉用Cookie値登録
function asjSaveColumnHideInfo(vIdx, vShow) {
	// vShow ⇒ true:表示 / false:非表示

	// Cookieより表示制御状態を取得
	var jVal = csGetCookie("HideDetail_TBR040");
	if (jVal == "") {
		// 値が取れない場合、初期値をセット(フラグ=0=全て表示)
		jVal = "000000000000000000000";
	}

	var newVal = "";
	for ( var i = 0; i < 22; i++ ){
		// 表示状態を保存するCookie配列を生成
		if (i == vIdx) {
			// 選択番目の場合、表示状態をセット(trueなら0を、falseなら1をセット)
			newVal = newVal + (vShow ? "0" : "1");
		} else {
			// 選択番目以外の場合、Cookieから取得した値をセット
			newVal = newVal + jVal.charAt(i);
		}
	}
	// 値をCookieに保存する
	csSetCookie("HideDetail_TBR040", newVal);
}


/****************************
 ◆明細部
  帳票出力後処理
*****************************/
function asjOutputPdf_CallBack(text, status) {
	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}
	
	//Wait画像非表示
	$("#Ajax_divWait").hide();
	
	if (status == "success") {
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
	}
	
	//ﾎﾞﾀﾝ再表示
	asSetSearchDis(1);		//明細表示
	asSetPreviewDis(1);		//ﾌﾟﾚﾋﾞｭｰ
	asSetPDFDis(1);			//PDF
	asSetKensakuDisplay(1);	//出力条件変更
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	asSetDownLoadDis(1);	//ﾀﾞｳﾝﾛｰﾄﾞ
	<% End If %>
	<%	If (cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 1) Then %>
	$("#imgBackToPreUrl").show();
	<%	End If %>
}


/****************************
 ◆明細部
  ポップアップ帳票(勤怠一覧表)出力処理
*****************************/
//氏名リンク押下時処理
function asOutputPDF_ToTBR02(vKigyoCode, vShainCode, vSearchJoken, vKikanFrom, vKikanTo){

	var dataMap = {
		 strSessionId           : ""
		,strCreateDate          : ""
		,intSearchJyoken        : vSearchJoken
		,strKikanFrom           : vKikanFrom	//月度の場合[yyyy/mm],日付範囲の場合[yyyy/mm/dd]
		,strKikanTo             : vKikanTo		//月度の場合[''],日付範囲の場合[yyyy/mm/dd]
		,strKigyo               : vKigyoCode	//企業CD
		,strTenpo               : 0
		,strBusho               : 0
		,intKanriKbnType        : 0
		,strKanriKbn            : 0
		,strKanriKbn1           : 0
		,strKanriKbn2           : 0
		,strKanriKbn3           : 0
		,intHyojiShozoku        : 0
		,intOutTaniBusho        : 0
		,intOutTaniKanriKbn     : 0
		,intShowShainKbn        : 9
		,intDakokuSaiHyoji      : 0
		,intDakokuNashiHyoji    : 0
		,txtJinkenhiKingaku_From : 0
		,txtJinkenhiKingaku_To  : 0
		,strJyugyoin            : vShainCode	//社員CD
		,strHeitenKitenDay      : $("#idSelect_Common_KitenDay").val()	//閉店起点日
	}

	//ﾎﾞﾀﾝの制御
	asSetSearchDis(0);		//明細表示
	asSetPreviewDis(0);		//ﾌﾟﾚﾋﾞｭｰ
	asSetPDFDis(0);			//PDF
<%	If (cfTryCLng(Trim(CStr(Request("hidPageMove"))), 0) = 1) Then %>
	$("#imgBackToPreUrl").hide();
<%	End If %>
	<% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
	asSetDownLoadDis(0);	//ﾀﾞｳﾝﾛｰﾄﾞ
	<% End If %>

	//Wait画像表示
	$("#Ajax_divWait").show();

	$("#divReport").html("");
	$("#divReport").hide("");
	//Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	//Ajax処理実行
	$("#divReport").load("../tbr020/report_pdfAjax.asp", dataMap,
	function(text, status) {
		asjOutputPdf_CallBack(text, status);
		asSetKensakuDisplay(0);	//出力条件変更
	});

}
<%
'************************************************************************
'*  JS関数名    : asDebugShowMap
'*  機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*  引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*  備考        : 無し
'*  更新履歴    : Rev 14.11.11新規作成 by 樋野
'************************************************************************
%>
function asDebugShowMap(vMap, vTitle) {
<% If apblnConst_DebugMode Then %>
    var xKey;
    var xMsg = cfNullToDefault(vTitle, "") +  "\n{\n  ";
    var xFlg = true;
    for (xKey in vMap) {
        if (xFlg) {
            xMsg += xKey + " : " + vMap[xKey]
            xFlg = false;
        } else {
            xMsg += "\n, " + xKey + " : " + vMap[xKey]
        }
    }
    xMsg += "\n}"
    if (xMsg) {
        alert(xMsg);
    }
<% End If %>
    <%'F12開発者ツールのコンソールに内容を出力 %>
    asConsoleLog(vMap, vTitle)
}

<%
'************************************************************************
'*  JS関数名    : asConsoleLog
'*  機能概要    : F12開発者ツールのコンソールにログを出力する
'*  引数        : vObj   : メッセージ
'*              : vTitle : タイトル(任意)
'*  備考        : 無し
'*  更新履歴    : Rev 14.11.11新規作成 by 樋野
'************************************************************************
%>
function asConsoleLog(vObj, vTitle) {
    if (window.console) {
        if (window.console.log) {
            var xTime = "[" + (+new Date()) + "]";
            if (vTitle) {
                window.console.log(xTime, vTitle, vObj);
            } else {
                window.console.log(xTime, vObj);
            }
        }
    }
}


-->
</script>
<%
End Sub
%>