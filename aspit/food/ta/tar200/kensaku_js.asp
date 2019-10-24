<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.8.6 新規作成 by T.Yamamura
'*                : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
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
'*  更新履歴　: Rev 11.8.6 新規作成 by T.Yamamura
'*            : Rev 18.8.21 売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'************************************************************************
%>
<script Language="JavaScript">
<!--

	var jDateTime = '';			// 現在日時
	var jMeisaiSelTenpo = '';	// 明細での選択店舗
	var jMeisaiSelKigyo = '';	// 明細での選択企業
	var jNoSelect;				// 「選択無し」の場合、文字列"NOSELECT"
	var jFlgOutput = '';		// 合計表示フラグ
	var jFlgOutputTenpo = '';	// 合計表示フラグ店舗用
	var jOutputSumErrorCode = '';  // 異なる決算日、ポータルの環境設定エラー判別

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
 * 機能概要:: グラフボタンの表示/非表示切替
 ***/
function asjSetImgGraphDisplay(jFlg){
	if (jFlg == 0){
		$("#imgGraph").hide();
	}else{
		$("#imgGraph").show();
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
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

/***
 * 機能概要:: 初期日付表示
 ***/
function asjGetDispDate(xValue)
{
	frmKensaku.selFromYear.value=xValue.substr(0,4);
	frmKensaku.selFromMonth.value=xValue.substr(5,2);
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
	
	jNoSelect = '';

	if (jLength > 0){
	
		if (vObject[0].selected == true){
			return "0";
		}

		for (var jIdx=1; jIdx < jLength; jIdx++){
	
			if ((vObject[jIdx].selected == true) || (vObject[0].selected == true)){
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
	
	//検索条件
	jRdoVal = csGetCookie("RdoUriage");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoUriage[jRdoVal-1].checked = true;
	
	//検索条件
	jRdoVal = csGetCookie("RdoSortOrder");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoSortOrder[jRdoVal-1].checked = true;

	// 本部のときのみ
	if (frmKensaku.hidTenpoKbn.value == "1"){
		//検索条件
		jRdoVal = csGetCookie("RdoMeisai");
		if (jRdoVal == ''){jRdoVal=2}
		document.frmKensaku.rdoMeisai[jRdoVal].checked = true;
	}
}

/***
 * 機能概要:: 検索条件をｸｯｷｰに保存する
 ***/
function asjSetCookie(){

	csSetCookie("RdoUriage",$("input[name=rdoUriage]:checked").val());					// 売上金額
	csSetCookie("RdoSortOrder",$("input[name=rdoSortOrder]:checked").val());			// 表示順

	// 本部のときのみ
	if (frmKensaku.hidTenpoKbn.value == "1"){
		//出力内容
		csSetCookie("RdoMeisai",$("input[name=rdoMeisai]:checked").val());					// 出力内容
	}

	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();

}

 /***
 * 機能概要:: 明細表示処理実行
 ***/
function asjExecute(jMode, jPageMove){
    // jMode:1 ････ 検索実行(明細表示)
    // jMode:2 ････ PDFプレビュー
	
    // jPageMove:0 ････ コマンド押下でのcall
    // jPageMove:1 ････ 明細画面からのcall(次へ・前へ)

    var jYearF  = '';			// 対象期間(年)
    var jMonthF = '';			// 対象期間(月)
    var jDayF   = '';			// 対象期間(月)
    var jUriage    = '';		// 売上金額
    var jKigyoList = '';		// 企業選択リスト
    var jMeisaiList= '';		// 店舗選択リスト
    var jMeisai;              // 出力内容
    var jBHoliday = '';       // 休前日
    var jLoad;				// Load先設定用

    // 検索条件を設selFromMonth定する
    if(frmKensaku.selFromYear){jYearF = frmKensaku.selFromYear.value;}		// 対象年
    if(frmKensaku.selFromMonth){jMonthF = frmKensaku.selFromMonth.value;}		// 対象月
    if(frmKensaku.selFromDay){jDayF = frmKensaku.selFromDay.value;}		// 対象月

    if(jPageMove == 0){
        <%' 検索実行時 '%>
        if(document.frmKensaku.chkBHoliday.checked){
            jBHoliday = "on";
            document.frmKensaku.hidChkBHoliday.value = "on";
        } else {
            jBHoliday = "off";
            document.frmKensaku.hidChkBHoliday.value = "off";
        }
    } else {
         <%' ページ遷移時 '%>
         jBHoliday = document.frmKensaku.hidChkBHoliday.value ;		    
	}
	// 売上金額
	jUriage = csGetCookie("RdoUriage");

	// 企業選択リスト
	if(document.frmKensaku.hidBackflg.value == 1){
		jKigyoList = document.frmKensaku.hidMvSelKigyo.value;
	} else {
		jKigyoList = document.frmKensaku.selKigyoList.value;
	}
	// 店舗選択リスト
	if (document.frmKensaku.hidTenpoKbn.value == 1) {
		if(document.frmKensaku.hidBackflg.value == 1){
			jMeisaiList = csjGetMultipleValue(frmKensaku.hidMvSelTenpo);
		} else {
			jMeisaiList = csjGetMultipleValue(frmKensaku.selTenpo);
		}
		jMeisai = $("input[name=rdoMeisai]:checked").val();
		document.frmKensaku.hidRdoMeisai.value = $("input[name=rdoMeisai]:checked").val()
	}else{
		jMeisaiList = document.frmKensaku.selTenpo.value;
		document.frmKensaku.hidRdoMeisai.value = 0;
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
	$(jLoad).load
		(  "../tar200/crw.asp"
		 , {
		    KigyoCd				: document.frmKensaku.hidKigyoCd.value
		   ,TenpoCd				: document.frmKensaku.hidTenpoCd.value
		   ,KigyoKbn			: document.frmKensaku.hidKigyoKbn.value
		   ,TenpoKbn			: document.frmKensaku.hidTenpoKbn.value
		   ,selKigyoList        : jKigyoList
		   ,selMeisaiList       : jMeisaiList
		   ,MeisaiSelTenpo		: frmKensaku.hidSelMeisaiTenpoCd.value
		   ,MeisaiSelKigyo		: frmKensaku.hidSelMeisaiKigyoCd.value
		   ,Taisyo_Year			: jYearF
		   ,Taisyo_Month		: jMonthF
		   ,Taisyo_Date			: jDayF
		   ,HyoujiJun			: $("input[name=rdoSortOrder]:checked").val()
		   ,HyoujiJoken			: $("input[name=rdoUriage]:checked").val()
		   ,Meisai				: document.frmKensaku.hidRdoMeisai.value
		   ,hidEditFlg          : jMode
		   ,PageMoveMode        : jPageMove
		   ,DateTime			: jDateTime
		   ,FlgOutputSumKigyo	: jFlgOutput
		   ,FlgOutputSumTenpo	: jFlgOutputTenpo
		   ,chkBHoliday	        : jBHoliday		   
		 //  ,MeisaiSelTenpo		: jMeisaiSelTenpo
		 //  ,MeisaiSelKigyo		: jMeisaiSelKigyo
		 //  ,NoSelect			: jNoSelect
 		   ,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value
           ,OutputSumErrorCode  : jOutputSumErrorCode
          }
         , function(jtext, jstatus) {asjExecute_CallBack(jtext, jstatus);}
        );

}

 /***
 * 機能概要:: コールバック処理
 ***/
function asjExecute_CallBack(jtext, jstatus) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(jtext)) {
		return false;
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
		
		alert("非同期通信に失敗しました");
	}

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgKensakuDisplay(1);		// 検索実行ボタン
	asjSetImgPrevDisplay(1);		// プレビューボタン
	asjSetImgPdfSetDisplay(1);		// 帳票設定ボタン
	asjSetImgGraphDisplay(1);		// グラフボタン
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
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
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

    jkensakudata['rdoSortOrder']      = frmKensaku.hidRdoSortOrder.value;		// 検索条件(年/月/日)
    jkensakudata['rdoUriage']         = frmKensaku.hidRdoUriage.value;		    // 対象期間条件(単日/範囲)
    jkensakudata['rdoDateJyoken']     = '';										// 検索条件(年/月/日)未定
    jkensakudata['rdoShuturyoku']     = frmKensaku.hidRdoMeisai.value;		    // 対象期間条件(単日/範囲)
    jkensakudata['rdoDateKikan']      = 1;										// 対象期間条件(単日)
    jkensakudata['chkBHoliday']       = frmKensaku.hidChkBHoliday.value;		// 休前日
    jkensakudata['selFromYear']       = frmKensaku.hidSelYF.value;				// 対象年（FROM)
    jkensakudata['selFromMonth']      = frmKensaku.hidSelMF.value;				// 対象月（FROM)
    jkensakudata['selFromDay']        = frmKensaku.hidSelDF.value;				// 対象日（FROM)
//	 jkensakudata['selToYear']        = frmKensaku.hidSelYT.value;				// 対象年（TO)
//    jkensakudata['selToMonth']      = frmKensaku.hidSelMT.value;				// 対象月（TO)
//    jkensakudata['selToDay']        = frmKensaku.hidSelDT.value;				// 対象日（TO)

	jkensakudata['KigyoCd']           = frmKensaku.hidSelKigyo.value;		    // 企業CD
	jkensakudata['TenpoCd']           = frmKensaku.hidSelTenpo.value;			// 選択店舗のﾘｽﾄ(本部ログイン時のみ設定)
	jkensakudata['MeisaiselTenpo']    = frmKensaku.hidSelMeisaiTenpoCd.value;	// 抽出対象店舗CD
	jkensakudata['MeisaiselKigyo']    = frmKensaku.hidSelMeisaiKigyoCd.value;	// 抽出対象企業CD

    // 次画面での検索実行ﾌﾗｸﾞ
    jkensakudata['nextSearchExecuteFlg'] = 1;

	// 検索条件のCookie保存
    csSetCookieDdown(jkensakudata,jbackflg,jcount);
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

	frmKensaku.hidRdoUriage.value = $("input[name=rdoUriage]:checked").val();		// 対象期間(年/月/日)
	frmKensaku.hidRdoSortOrder.value   = $("input[name=rdoSortOrder]:checked").val();				    // 出力順
	if(document.frmKensaku.hidBackflg.value == 1){
		frmKensaku.hidSelKigyo.value = document.frmKensaku.hidMvSelKigyo.value;
	} else {
		frmKensaku.hidSelKigyo.value = document.frmKensaku.selKigyoList.value;
	}
	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
		if (frmKensaku.hidBackflg.value != 1) {
	 		frmKensaku.hidSelTenpo.value = csjGetMultipleValue(frmKensaku.selTenpo);
	 	}
	 	var jScreenId = '<%=CInt(Right(Session("PROCID"),1))%>';
	 	// 出力内容
	 	if (jScreenId == 3){
	 		// SVR時は"0"固定
	 		frmKensaku.hidRdoMeisai.value = 0;
	 	} else {
	 		// 本部・ジー・ザーログイン時は、選択値
	 		frmKensaku.hidRdoMeisai.value = $("input[name=rdoMeisai]:checked").val();
	 	}
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
	}
	
	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}

-->
</script>

<%
End Sub
%>