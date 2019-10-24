<!-- kensaku_js.asp Rev 11.6.15 -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.6.15 新規作成 by 江崎
'************************************************************************
%>

<%
Sub asCreateJavascript_kensaku()
'************************************************************************
'*  関数名　　: Sub asCreateJavascript_kensaku() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数(kensaku.asp)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.15 新規作成 by 江崎
'************************************************************************
%>
<script Language="JavaScript">
<!--
<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>     //数値チェック

	var jDateTime = '';			// 現在日時
	var jMeisaiSelTenpo = '';	// 明細での選択店舗
	var jMeisaiSelKigyo = '';	// 明細での選択企業

	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();

/***
 * 機能概要:: 検索実行ボタンの表示/非表示切替
 ***/
function asjSetImgKensakuDisplay(jFlg){
	if (jFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

/***
 * 機能概要:: プレビューボタンの表示/非表示切替
 ***/
function asjSetImgPrevDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPreview").hide();
	}else{
		$("#imgPreview").show();
	}
}

/***
 * 機能概要:: 詳細分析ボタンの表示/非表示切替
 ***/
function asjSetImgBunsekiDisplay(jFlg){
	if (jFlg == 0){
		$("#imgDetail").hide();
	}else{
		$("#imgDetail").show();
	}
}

/***
 * 機能概要:: 帳票設定ボタンの表示/非表示切替
 ***/
function asjSetImgPdfSetDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPdfBase").hide();
	}else{
		$("#imgPdfBase").show();
	}
}

/***
 * 機能概要:: 検索部の表示/非表示切替
 ***/
function asjSetKensakuDisplay(jFlg){
	if (jFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>';
		document.imgSearchLayer.alt = '出力条件を表示します';
	}else{
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>';
		document.imgSearchLayer.alt = '出力条件を非表示にします';
	}
}
 
/***
 * 機能概要:: 対象期間チェック
 ***/
function csjTaisyobiChk()
{
	var jstrTaisyoKikan;
	var jstrFromYear;
	var jstrToYear;
	
	jstrTaisyoKikan = $("input[name=rdoDateKikan]:checked").val();
	jstrFromYear = document.frmKensaku.selFromYear.value;
	jstrToYear = document.frmKensaku.selToYear.value;
	
	//年妥当性チェック
	if (!csjCheckYear()){return false;};

	//ブランクチェック
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象期間(開始日)')){ return false; }

	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.selFromYear);

	//年の数値チェック
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象期間(開始日)')){ return false; }

	//対象年月日妥当チェック
	<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
	// Toのチェック、大小比較は範囲指定時のみ
	if(jstrTaisyoKikan == "2"){
	
		//ブランクチェック
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象期間(終了日)')){ return false; }

		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.selToYear);

		//年の数値チェック
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象期間(終了日)')){ return false; }

		//対象年月日妥当チェック
		<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
		
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay", _
						 "frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
			
	}
	return true;
}

 
/***
 * 機能概要:: 店舗未選択チェック
 ***/
function csjTenpoSelChk()
{
	var jstrSelTenpo;
	
	jstrSelTenpo = csjGetMultipleValue(frmKensaku.selTenpo);
	
	if (jstrSelTenpo==''){
		alert(cfReplaceMessage(MSG_ERR001,"店舗"));
		return false;	
	}

	return true;
}
 
/***
 * 機能概要:: マルチボックスからの値取得
 ***/
function csjGetMultipleValue(vObject){
	var jLength = vObject.length;
	var jValueTxt = '';
	
	if (jLength > 0){
		if (vObject[0].selected == true){
		//選択無しが一つでもあれば、0を返す
			return '0';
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


/***
 * 機能概要:: ｸｯｷｰより検索条件を読み込む
 ***/
function asjLoadCookie(jKbn)
{
	var jRdoVal;
	
	//対象期間
	jRdoVal = csGetCookie("RdoDateKikan");
	if (jRdoVal == ''){jRdoVal=2}
	frmKensaku.rdoDateKikan[jRdoVal-1].checked = true;

	//日付の初期値設定
	asjSetDate();

	jRdoVal = csGetCookie("RdoKaiPage");
	if (jRdoVal == ''){jRdoVal=1}
	if (jKbn==1){
		//改頁条件
		document.frmKensaku.rdoKaiPage[jRdoVal-1].checked = true;
	}

	//売上金額
	jRdoVal = csGetCookie("RdoUriage");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoUriage[jRdoVal-1].checked = true;
	
}

/***
 * 機能概要:: 日付の初期値設定
 ***/
function asjSetDate(){
	cfSetYearSelectOption(true);
	$("#idFromYear").val(agintTaCommon_InitDayY_From);
	$("#idFromMonth").val(agintTaCommon_InitDayM_From);
	$("#idFromDay").val(agintTaCommon_InitDayD_From);

	cfSetYearSelectOption(false);
	$("#idToYear").val(agintTaCommon_InitDayY_To);
	$("#idToMonth").val(agintTaCommon_InitDayM_To);
	$("#idToDay").val(agintTaCommon_InitDayD_To);
}

/***
 * 機能概要:: 検索条件をｸｯｷｰに保存する
 ***/
function asjSetCookie(){

	csSetCookie("RdoDateKikan",$("input[name=rdoDateKikan]:checked").val());			// 対象期間

	if (frmKensaku.hidTenpoKbn.value == "1"){
		csSetCookie("RdoKaiPage",$("input[name=rdoKaiPage]:checked").val());			// 改頁条件
	}
	csSetCookie("RdoUriage",$("input[name=rdoUriage]:checked").val());					// 売上金額

	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();
}


 /***
 * 機能概要: 検索条件用隠し項目設定
 ***/
function asjSethidItemsForSearch(){
	
	// 対象期間
	if(frmKensaku.selFromYear){frmKensaku.hidSelYF.value   = frmKensaku.selFromYear.value;} // 対象年（FROM)
    if(frmKensaku.selFromMonth){frmKensaku.hidSelMF.value = frmKensaku.selFromMonth.value;} // 対象月（FROM)
    if(frmKensaku.selFromDay){frmKensaku.hidSelDF.value = frmKensaku.selFromDay.value;}     // 対象日（FROM)
    if(csGetCookie("RdoDateKikan") == 2){
		if(frmKensaku.selToYear){frmKensaku.hidSelYT.value = frmKensaku.selToYear.value;}   // 対象年(TO)
		if(frmKensaku.selToMonth){frmKensaku.hidSelMT.value = frmKensaku.selToMonth.value;} // 対象月(TO)
		if(frmKensaku.selToDay){frmKensaku.hidSelDT.value = frmKensaku.selToDay.value;}     // 対象日(TO)
	}

	frmKensaku.hidRdoDateKikan.value  = $("input[name=rdoDateKikan]:checked").val();		// 対象期間(単日/範囲)
	frmKensaku.hidRdoKaiPage.value   = $("input[name=rdoKaiPage]:checked").val();			// 改頁条件
	frmKensaku.hidRdoUriage.value   = $("input[name=rdoUriage]:checked").val();				// 売上金額
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyoList.value;							// 企業CD
	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidSelTenpo.value = csjGetMultipleValue(frmKensaku.selTenpo);
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
	}

	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}

 /***
 * 機能概要:: 明細表示処理実行
 ***/
 function asjExecute(jMode, jPageMove){
	// jMode:1 ････ 検索実行(明細表示)
	// jMode:2 ････ PDFプレビュー
	
	// jPageMove:0 ････ コマンド押下でのcall
	// jPageMove:1 ････ 明細画面からのcall(次へ・前へ)

  var jLoad;				// Load先設定用
	
	//店舗コードを設定
	if (document.frmKensaku.hidSelTenpo.value=="") {
		if (document.frmKensaku.hidTenpoKbn.value=="0") {
			document.frmKensaku.hidSelTenpo.value = frmKensaku.hidTenpoCd.value;
		}
	}

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	// Load先を決定する
	jLoad = "#divMeisai";
	if(jMode == 2){
		jLoad = "#divMeisaiForPDF";
	}

// 	if ($("input[name=nextSearchExecuteFlg]").val() != "1"){
	//画面遷移でない場合
		//企業コード設定
//		jKigyoCD = document.frmKensaku.hidSelKigyo.value;

		//店舗Idx設定
//		jTenpoIdx = document.frmKensaku.hidSelTenpo.value;
//	}else{
	//画面遷移時
		//企業コード設定
//		jKigyoCD = $("#idSelect_Kigyo_InitValue").val();

		//店舗Idx設定
//		jTenpoIdx = $("#idSelect_Tenpo_InitValue").val();
		
//		$("input[name=nextSearchExecuteFlg]").val(0);
//	}
	
	$(jLoad).load
		(  "../tar640/crw.asp"
		 , {
		    KigyoCd				: document.frmKensaku.hidKigyoCd.value
		   ,TenpoCd				: document.frmKensaku.hidTenpoCd.value
		   ,KigyoKbn			: document.frmKensaku.hidKigyoKbn.value
		   ,TenpoKbn			: document.frmKensaku.hidTenpoKbn.value
		   ,Kitenbi				: document.frmKensaku.hidKitenbi.value
		   ,selKigyoList        : document.frmKensaku.hidSelKigyo.value
		   ,selMeisaiList       : document.frmKensaku.hidSelTenpo.value
//		   ,selKigyoList        : jKigyoCD
//		   ,selMeisaiList       : jTenpoIdx
		   ,TaisyoKikan         : document.frmKensaku.hidRdoDateKikan.value
		   ,TaisyoFrom_Year		: document.frmKensaku.hidSelYF.value
		   ,TaisyoFrom_Month    : document.frmKensaku.hidSelMF.value
		   ,TaisyoFrom_Day      : document.frmKensaku.hidSelDF.value
		   ,TaisyoTo_Year		: document.frmKensaku.hidSelYT.value
		   ,TaisyoTo_Month      : document.frmKensaku.hidSelMT.value
		   ,TaisyoTo_Day        : document.frmKensaku.hidSelDT.value
		   ,KaiPage				: document.frmKensaku.hidRdoKaiPage.value
		   ,Uriage				: document.frmKensaku.hidRdoUriage.value
		   ,DispMode            : jMode
		   ,PageMoveMode        : jPageMove
		   ,DateTime			: jDateTime
		   ,MeisaiSelTenpo		: frmKensaku.hidSelMeisaiTenpoCd.value
		   ,MeisaiSelKigyo		: frmKensaku.hidSelMeisaiKigyoCd.value
		   ,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value
           }
         , function(jtext, jstatus) {asjExecute_CallBack(jtext, jstatus);}
        );

}

 /***
 * 機能概要:: コールバック処理
 ***/
function asjExecute_CallBack(jtext, jstatus) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(jtext)) {
	    return;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	
	if (jstatus == "success") {
		// 通信成功
	} else if (jstatus == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asjSetTimeOutHtml();
	} else {
		// 通信失敗
		alert(MSG_ERR010);
	}

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgKensakuDisplay(1);		// 検索実行ボタン
	asjSetImgPrevDisplay(1);		// プレビューボタン
	asjSetImgPdfSetDisplay(1);		// 帳票設定ボタン
}

 /***
 * 機能概要:: timeout時のhtml表示
 ***/
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong><%=MSG_ERR001%></strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

 /***
 * 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
 ***/
function asjSetCookieForPageMove(){
	var jkensakudata = new Array(); 
	var jbackflg = frmKensaku.hidBackflg.value;
	var jcount = frmKensaku.hidCookieCount.value;

	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
    jkensakudata['hidSeniMot']        = frmKensaku.hidSeniMot.value;

    jkensakudata['rdoDateJyoken']     = '3';									// 検索条件(日固定)
    jkensakudata['rdoDateKikan']      = frmKensaku.hidRdoDateKikan.value;		// 対象期間条件(単日/範囲)
    jkensakudata['selFromYear']       = frmKensaku.hidSelYF.value;				// 対象年（FROM)
    jkensakudata['selFromMonth']      = frmKensaku.hidSelMF.value;				// 対象月（FROM)
    jkensakudata['selFromDay']        = frmKensaku.hidSelDF.value;				// 対象日（FROM)
	jkensakudata['selToYear']         = frmKensaku.hidSelYT.value;				// 対象年（TO)
    jkensakudata['selToMonth']        = frmKensaku.hidSelMT.value;				// 対象月（TO)
    jkensakudata['selToDay']          = frmKensaku.hidSelDT.value;				// 対象日（TO)

	jkensakudata['rdoKaiPage']        = frmKensaku.hidRdoKaiPage.value;			// 改頁条件
	jkensakudata['rdoUriage']         = frmKensaku.hidRdoUriage.value;			// 売上金額

	jkensakudata['KigyoCd']           = frmKensaku.hidSelKigyo.value;		    // 企業CD
	jkensakudata['TenpoCd']           = frmKensaku.hidSelTenpo.value;			// 選択店舗のﾘｽﾄ(本部ログイン時のみ設定)
	jkensakudata['MeisaiselTenpo']    = frmKensaku.hidSelMeisaiTenpoCd.value;	// 抽出対象店舗CD
	jkensakudata['MeisaiselKigyo']    = frmKensaku.hidSelMeisaiKigyoCd.value;	// 抽出対象企業CD

    // 次画面での検索実行ﾌﾗｸﾞ
    jkensakudata['nextSearchExecuteFlg'] = 1;

	// 検索条件のCookie保存
    csSetCookieDdown(jkensakudata,jbackflg,jcount);
}

-->
</script>
<%
End Sub
%>