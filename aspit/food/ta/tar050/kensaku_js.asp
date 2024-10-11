<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.16 新規作成 by 佐藤
'*                : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*                : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*            : Rev 13.1.22 直営/FC別の表示機能追加 by 井上
'*            : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    
		    //企業ｾﾚｸﾄを表示する
			if ($("#idKigyoSelector").length > 0){
				$("#idKigyoSelector").css("display","");
			}
			//店舗ｾﾚｸﾄを表示する
			if ($("#idTenpoSelector").length > 0){
				$("#idTenpoSelector").css("display","");
			}

		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
})

/**
 * 機能概要: 出力フォーマット(ラジオボタン)による売上チェックボックスの表示切替
 */
function asOnChangeRdoFormat(){
    //帳票No.1の場合
    //チェックボックス「売上データ:原価金額が税込」を非活性化
    $("input[name=chkFormat]").prop("disabled",($('input[name="rdoFormat"]:checked').val()=="0"));
}
 
//************************************************************************
//*  関数名      : asFormatFlagAbled
//*  機能概要    : 売上データの非活性・活性制御
//*  引数        : jVal : 出力フォーマットの値
//*  更新履歴    : Rev 24.9.11 V2A9-1027 売上報告書への人件費率追加（s-1314） by 吉田
//************************************************************************
function asFormatFlagAbled(jVal){
    switch (jVal){
        case "1":
        case "2":
            //売上データ活性化
            frmKensaku.chkFormat.disabled = false;
            break;
        default:
            //売上データ非活性化
            frmKensaku.chkFormat.disabled = true;
            jVal = "0";
            break;
    }   
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgKensakuDisplay(jFlg){
	if (jFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(ﾌﾟﾚﾋﾞｭｰ)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPrevDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPreview").hide();
	}else{
		$("#imgPreview").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(帳票設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPdfSetDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPdfBase").hide();
	}else{
		$("#imgPdfBase").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(詳細分析)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgBunsekiDisplay(jFlg){
	if (jFlg == 0){
		$("#imgDetail").hide();
	}else{
		$("#imgDetail").show();
	}
}

// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){

	//管理者の場合の年のチェック
	if (!csjCheckYear()){
		return false;
	}

	// 入力チェックを実施 
	if (!afTaisyobiChk()){
		return false;
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();

	
	// 処理開始
	// 店舗CDを検索条件に含めるか否か
	if(jBtnMode == 1){
		//検索条件のCookie保存（画面遷移用）
		asjSetCookieForPageMove();
		// 検索実行時、店舗CDを条件に含める
		asjExecute(jBtnMode, 1);
	} else {
		// プレビュー押下時、店舗CDを条件に含めない
		asjExecute(jBtnMode, 1);
	}

 }
 
 // ==========================================
// 機能概要: 検索処理実行(ﾍﾟｰｼﾞ遷移時)
// ==========================================
 function asjPrepareExecuteForPageMove(){
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgBunsekiDisplay(0);		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン

    //売上データ活性・非活性制御
	asFormatFlagAbled(csGetCookie("rdoFormat_050")); 
	
	// 検索条件をCookieにｾｯﾄ
	asjSetCookieForPageMove();
	
	// Ajax処理開始
	asjExecute(1, 1);
 }
 
 /***
 * 機能概要:: 明細表示処理実行
 ***/
 function asjExecute(jBtnMode, jWkCreateFlg){
	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー
	
	// jWkCreateFlg:0 ････ Wkを作成しない
	// jWkCreateFlg:1 ････ Wkを作成する 
	
	var jMeisaiTenpo = '0';		// 検索条件(店舗)

	var jWkCreateDate = '';		// ワーク作成日付
	
	var jDispHeader = '';		// 表示期間
	var jDispYoubi = '';		// 曜日
	var jZennenKbn = '';		// 前年表示ﾌﾗｸﾞ
	var jFlgDispGokei = '';		// 合計表示ﾌﾗｸﾞ
	var jFlgDispRuikei = '';	// 累計表示ﾌﾗｸﾞ


	// 本部ログイン時のみ項目を表示
	jMeisaiTenpo = frmKensaku.hidSelTenpo.value;

	// Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
	if(jWkCreateFlg == 0){
		jMeisaiTenpo = frmMeisai.hidselTenpo.value;
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
	
		jDispHeader = frmMeisai.hidDispHeader.value;
		jDispYoubi = frmMeisai.hidDispYoubi.value;
		jZennenKbn = frmMeisai.hidZennenKbn.value;
		jFlgDispGokei = frmMeisai.hidFlgDispGokei.value;
		jFlgDispRuikei = frmMeisai.hidFlgDispRuikei.value;
	}
	

	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	if(jBtnMode != 2 || jWkCreateFlg != 0){
		$("#divMeisai").html('');
	}
	
	$("#divMeisaiForPDF").html('');

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分 rdoMenuName
	$.ajaxSetup({timeout:180000, type:"GET"});
        
	jLoad = "#divMeisai";
	
	if(jBtnMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}
	
	//検索条件非表示
    $("#divKensaku").hide();
	
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
 
        $(jLoad).load
		(  "../tar050/crw.asp"
		 , {
			TaisyoFrom_Year		: frmKensaku.hidSelYF.value
		   ,TaisyoFrom_Month    : frmKensaku.hidSelMF.value
		   ,TaisyoFrom_Day		: frmKensaku.hidSelDF.value
		   ,TaisyoTo_Year		: frmKensaku.hidSelYT.value
		   ,TaisyoTo_Month		: frmKensaku.hidSelMT.value
		   ,TaisyoTo_Day		: frmKensaku.hidSelDT.value
		   ,rdoSort				: frmKensaku.hidRdoSort.value
		   ,rdoUriage			: frmKensaku.hidRdoUriage.value
		   ,rdoDateJyoken		: frmKensaku.hidRdoJyoken.value
		   ,rdoWeekDayJyoken	: frmKensaku.hidRdoWeekDay.value
		   ,rdoDateKikan		: frmKensaku.hidRdoKikan.value
		   ,rdoSequence			: frmKensaku.hidRdoSequence.value
		   ,rdoRuikei			: frmKensaku.hidRdoRuikei.value
		   ,rdoKizon			: frmKensaku.hidRdoKizon.value
		   ,rdoFormat			: frmKensaku.hidRdoFormat.value
		   ,chkFormat			: frmKensaku.hidChkFormatFlg.value
		   ,selKigyoList		: frmKensaku.hidSelKigyo.value
		   ,selTenpoList		: jMeisaiTenpo
		   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
 		   ,wkCreateFlg         : jWkCreateFlg
 		   ,wkCreateDate        : jWkCreateDate
  		   ,dispMode            : jBtnMode
		   ,hidBaseDate         : frmKensaku.hidBaseDate.value
		   ,hidDispHeader       : EscapeSJIS(jDispHeader)
		   ,hidDispYoubi        : EscapeSJIS(jDispYoubi)
		   ,hidZennenKbn        : jZennenKbn
		   ,hidFlgDispGokei     : jFlgDispGokei
		   ,hidFlgDispRuikei    : jFlgDispRuikei
		   ,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value		   
        }
                  
         , function(text, status) {asjExecute_CallBack(text, status);}
         

        ); 

        
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　} else {
	
		if (status == "success") {
			// 通信成功
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert("非同期通信に失敗しました");
		}
	}
	
    //ie6で画面遷移から戻ってきた時に店舗selectが残るので開いて閉じる
	// $("#divKensaku").toggle();
	// $("#divKensaku").toggle();	
	

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgKensakuDisplay(1);  // 検索実行ボタン
	asjSetImgPrevDisplay(1);	 // プレビューボタン
	asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン

	if ($("#btnOutPDFTenpo").size()!=0)	{
		$("#btnOutPDFTenpo").css("visibility","visible"); //PDF出力ボタン
	}
	
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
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

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){


	//年度/月度/日
	csSetCookie("rdoDateJyoken_050",$("input[name=rdoDateJyoken]:checked").val());

	//単日指定/範囲指定
	csSetCookie("rdoDateKikan_050",$("input[name=rdoDateKikan]:checked").val());


	//同日/同曜日
	csSetCookie("rdoWeekDayJyoken_050",$("input[name=rdoWeekDayJyoken]:checked").val());

	// 表示金額
	//純売上/純売上(税込)/総売上/総売上(税込)
	csSetCookie("rdoUriage_050",$("input[name=rdoUriage]:checked").val());

	// 表示区分・表示順は本部ﾛｸﾞｲﾝ時のみ設定する
	if (frmKensaku.hidTenpoKbn.value == "1"){
		//地区別/業態別/店舗別/直営FC別
		csSetCookie("rdoSort_050",$("input[name=rdoSort]:checked").val());
	
		//店舗順/金額順/客数順/客単価順
		csSetCookie("rdoSequence_050",$("input[name=rdoSequence]:checked").val());
	}

	// 累計表示(有/無)
	csSetCookie("rdoRuikei_050",$("input[name=rdoRuikei]:checked").val());
	
	// 既存店合計(不要/店舗単位除外/日付単位除外)
	csSetCookie("rdoKizon_050",$("input[name=rdoKizon]:checked").val());
	
	// 出力フォーマット(No.1/No.2/No.3)
	csSetCookie("rdoFormat_050",$("input[name=rdoFormat]:checked").val());
	
	//売上データ
	csSetCookie("chkFormat_050",$("input[name=chkFormat]:checked").val());
	
	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();	

}

// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){

	// 対象期間
	if(frmKensaku.selFromYear){frmKensaku.hidSelYF.value   = frmKensaku.selFromYear.value;} // 対象年（FROM)
    if(frmKensaku.selFromMonth){frmKensaku.hidSelMF.value = frmKensaku.selFromMonth.value;} // 対象月（FROM)
    if(frmKensaku.selFromDay){frmKensaku.hidSelDF.value = frmKensaku.selFromDay.value;}     // 対象日（FROM)
   
    if(csGetCookie("rdoDateKikan_050") == 2){
		if(frmKensaku.selToYear){frmKensaku.hidSelYT.value = frmKensaku.selToYear.value;}   // 対象年(TO)
		if(frmKensaku.selToMonth){frmKensaku.hidSelMT.value = frmKensaku.selToMonth.value;} // 対象月(TO)
		if(frmKensaku.selToDay){frmKensaku.hidSelDT.value = frmKensaku.selToDay.value;}     // 対象日(TO)
	}
	
	frmKensaku.hidRdoJyoken.value = $("input[name=rdoDateJyoken]:checked").val();			// 対象期間(年/月/日)
	frmKensaku.hidRdoKikan.value  = $("input[name=rdoDateKikan]:checked").val();			// 対象期間(単日/範囲)
	frmKensaku.hidRdoWeekDay.value  = $("input[name=rdoWeekDayJyoken]:checked").val();		// 対象期間(同日/同曜日)
	
	frmKensaku.hidRdoUriage.value   = $("input[name=rdoUriage]:checked").val();				// 売上条件
	frmKensaku.hidRdoRuikei.value   = $("input[name=rdoRuikei]:checked").val();				// 累計表示
	frmKensaku.hidRdoKizon.value   = $("input[name=rdoKizon]:checked").val();				// 既存店合計
	frmKensaku.hidRdoFormat.value   = $("input[name=rdoFormat]:checked").val();				// 出力ﾌｫｰﾏｯﾄ
	frmKensaku.hidChkFormatFlg.value   = $("input[name=chkFormat]:checked").val();			// 売上データ
	
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyoList.value;      // 企業CD
	
	// 売上金額
    if(frmKensaku.chkFormat){
		if(frmKensaku.chkFormat.checked == true){
			frmKensaku.hidChkFormatFlg.value = 1;
		}
	}
	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpo);   // 選択店舗
	 	
	 	// 表示区分・表示順は店舗ﾛｸﾞｲﾝ時非表示
	 	frmKensaku.hidRdoSort.value   = $("input[name=rdoSort]:checked").val();		    // 表示区分
		frmKensaku.hidRdoSequence.value   = $("input[name=rdoSequence]:checked").val();	// 表示順
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
		
		// 表示区分・表示順は店舗ﾛｸﾞｲﾝ時店舗別・店舗順
	 	frmKensaku.hidRdoSort.value       = 3;  // 表示区分(店舗順)
		frmKensaku.hidRdoSequence.value   = 1;	// 表示順(店舗別)
	}
	
	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}

// ==========================================
// 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
// ==========================================
function asjSetCookieForPageMove(){

	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
    var kensakudata = new Array();
	var vackflg;
	var count;

	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value

	// ---- 対象期間 ----
    kensakudata['rdoDateJyoken']= frmKensaku.hidRdoJyoken.value;	// 検索条件(年/月/日)
    kensakudata['rdoDateKikan'] = frmKensaku.hidRdoKikan.value;		// 対象期間条件(単日/範囲)
    kensakudata['rdoDayWeek']	= frmKensaku.hidRdoWeekDay.value;	// 対象期間条件(同日/同曜日)
   
    kensakudata['selFromYear']  = frmKensaku.hidSelYF.value;		// 対象年（FROM)
    kensakudata['selFromMonth'] = frmKensaku.hidSelMF.value;		// 対象月（FROM)
    kensakudata['selFromDay']   = frmKensaku.hidSelDF.value;		// 対象日（FROM)
	kensakudata['selToYear']    = frmKensaku.hidSelYT.value;		// 対象年（TO)
    kensakudata['selToMonth']   = frmKensaku.hidSelMT.value;		// 対象月（TO)
    kensakudata['selToDay']     = frmKensaku.hidSelDT.value;		// 対象日（TO)
    
	kensakudata['rdoUriage']	= frmKensaku.hidRdoUriage.value;	// 売上条件(純売上(税込)/純売上(税抜)/総売上(税込)/総売上(税抜))
	kensakudata['rdoSort_uri']  = frmKensaku.hidRdoSort.value;		// 表示区分(業態別/地区別/店舗別/直営FC別)
	kensakudata['rdoSequence']  = frmKensaku.hidRdoSequence.value;	// 表示順(店舗順/金額順/客数順/客単価順)
	kensakudata['rdoRuikei']	= frmKensaku.hidRdoRuikei.value;	// 累計表示(有/無)
	kensakudata['rdoKizon']		= frmKensaku.hidRdoKizon.value;		// 既存店合計(不要/店舗単位除外/日付単位除外)
	kensakudata['rdoFormat']	= frmKensaku.hidRdoFormat.value;	// 出力ﾌｫｰﾏｯﾄ(No.1/No.2/No.3)
	kensakudata['chkFormat']	= frmKensaku.hidChkFormatFlg.value; // 売上データ
	kensakudata['KigyoCd']      = frmKensaku.hidSelKigyo.value;		// 企業CD
	kensakudata['TenpoCd']      = frmKensaku.hidSelTenpo.value;		// 店舗ﾘｽﾄ選択値
	
	// 抽出対象企業・店舗CD ･･･ 売上報告書は全店舗・企業出力なので空文字を渡す
	kensakudata['MeisaiselTenpo'] = '';  // 抽出対象店舗CD
	kensakudata['MeisaiselKigyo'] = '';  // 抽出対象企業CD

	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount']		= frmKensaku.hidDispCount.value;
    kensakudata['hidCookieCount']	= frmKensaku.hidCookieCount.value;
    kensakudata['hidBackflg']		= frmKensaku.hidBackflg.value;
    kensakudata['hidKensakuOn']		= frmKensaku.hidKensakuOn.value;
    kensakudata['hidSeniMot']		= frmKensaku.hidSeniMot.value;
    
    // 次画面での検索実行ﾌﾗｸﾞ
    kensakudata['nextSearchExecuteFlg'] = 1;

	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}
// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
	var jVal;
	var jDispCnt
	
	// 遷移回数を取得(空=遷移無し)
	jDispCnt = '<%=request("hidDispCount")%>';
	
	// ﾒﾆｭｰからの遷移時のみ、検索条件をCookie値より読み込む
	if (jDispCnt == "" ){
	    //単日指定/範囲指定
	    jVal = csGetCookie("rdoDateKikan_050");
	    if (jVal == ''){jVal=2;}
	    document.frmKensaku.rdoDateKikan[jVal-1].checked = true;
	
	    //年度/月度/日
	    jVal = csGetCookie("rdoDateJyoken_050");
	
	    if (jVal == ''){jVal=3;}
	    document.frmKensaku.rdoDateJyoken[jVal-1].checked = true;

	
	    //同日/同曜日
	    jVal = csGetCookie("rdoWeekDayJyoken_050");
	    if (jVal == ''){jVal=1;}
	    document.frmKensaku.rdoWeekDayJyoken[jVal-1].checked = true;

	    // 対象期間の初期化
	    cfInitDateSelect();

	
	    //純売上/純売上(税込)/総売上/総売上(税込)
	    jVal = csGetCookie("rdoUriage_050");
	    if (jVal == ''){jVal=1;}
	    document.frmKensaku.rdoUriage[jVal-1].checked = true;

	    // 表示区分・表示順は本部ﾛｸﾞｲﾝ時のみ設定する
	    if (frmKensaku.hidTenpoKbn.value == "1"){
	        //業態別/地区別/店舗別/直営FC別
	        jVal = csGetCookie("rdoSort_050");
	        if (jVal==4){
	            if ($("#rdoSort_4").size() == 0){
	                jVal = 2;
	            }
	        }
	        $("#rdoSort_" + jVal).attr('checked', 'checked');

	        //店舗順/金額順/客数順/客単価順
	        jVal = csGetCookie("rdoSequence_050");
	        if (jVal == ''){jVal=1;}
	        document.frmKensaku.rdoSequence[jVal-1].checked = true;
	    }

	    //1:有/0:無
	    jVal = csGetCookie("rdoRuikei_050");
	    if (jVal == ''){jVal=1;}
	    if (jVal == "1") {
	        frmKensaku.rdoRuikei[0].checked = true;
	    } else {
	        frmKensaku.rdoRuikei[1].checked = true;
	    }	

	    //0:不要/1:店舗単位除外/2:日付単位除外
	    jVal = csGetCookie("rdoKizon_050");
	    if (jVal == ''){jVal=0;}
	    if (jVal == "0") {
	        frmKensaku.rdoKizon[0].checked = true;
	    } else if (jVal == "1") {
	        frmKensaku.rdoKizon[1].checked = true;
	    }else{
	        frmKensaku.rdoKizon[2].checked = true;
	    }	
	
	    //0:No.1/1:No.2/2:No.3
	    jVal = csGetCookie("rdoFormat_050");
	    if (jVal == ''){jVal=0;}
	    asFormatFlagAbled(jVal)
	    $(frmKensaku.rdoFormat).val([jVal]);

	    //売上データチェック制御
	    jVal = csGetCookie("chkFormat_050");
	    if (jVal == "1" | jVal == ''){
	        frmKensaku.chkFormat.checked  = true;
	    }else{
	        frmKensaku.chkFormat.checked  = false;
	    }
	
	    //企業ｾﾚｸﾄを表示する
	    if ($("#idKigyoSelector").length > 0){
	        $("#idKigyoSelector").css("display","");
	    }
	    //店舗ｾﾚｸﾄを表示する
	    if ($("#idTenpoSelector").length > 0){
	        $("#idTenpoSelector").css("display","");
	    }
	}else{
	    asOnChangeRdoFormat();
	}

}
// ==========================================
// 機能概要: 入力チェック
// ==========================================

// 対象期間チェック
function afTaisyobiChk()
{
<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>     //数値チェック
	
var xSysYearF = document.frmKensaku.selFromYear.value;
var xSysYearT = document.frmKensaku.selToYear.value;
	
	//年の入力チェック
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象期間(年)')){ return false; }
	
	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.selFromYear);
	
	//年の数値チェック
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象期間(年)')){ return false; }
	
	
	switch ($("input[name=rdoDateJyoken]:checked").val()){
	case "1":
	
		
		if ($("input[name=rdoDateKikan]:checked").val() == '2') {
		
			//年の入力チェック
			if (!csFuncIsBlank(frmKensaku.selToYear, '対象期間(年)')){ return false; }


			//全角文字から半角文字へ変換
			csFuncToHankaku(frmKensaku.selToYear);
	
			//年の数値チェック
			if (!csFuncIsNumeric(frmKensaku.selToYear, '対象期間(年)')){ return false; }

			//年 - 大小比較チェック 
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				frmKensaku.selFromYear.focus();
				alert(cfReplaceMessage(MSG_ERR002_1, '年'));
				return false;
			}
		}
		break;
	
	case "2":
	
		if ($("input[name=rdoDateKikan]:checked").val() == '2') {
		
			//月 - 大小比較チェック
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				frmKensaku.selFromYear.focus();
				alert(cfReplaceMessage(MSG_ERR002_1, '月'));
				return false;
			}
		}
		break;

	case "3":
		//日 - 妥当チェック
		<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
		if ($("input[name=rdoDateKikan]:checked").val() == '2') {
			<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>  
			//日 - 大小比較チェック
			<% csDatecompare "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay", _
							 "frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
		}
		break;
	}

	// 店舗選択ﾁｪｯｸ
	if (frmKensaku.selTenpo.value==''){
		alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
		return false;
	}
		
	return true;
}

 
// ==========================================
// 機能概要: ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽからの選択値取得
// ==========================================
function asjGetMultipleValue(vObject){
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
-->
</script>
<%
End Sub
%>

