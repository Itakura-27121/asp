<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.26 新規作成  by 池松
'*  　　　　　　　: Rev 12.1.23 出力レイアウト追加 by 神田
'*                : Rev 15.1.5  計出力内容の追加  by 内田
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.7.26 新規作成  by 池松
'*            : Rev 15.1.5  計出力内容の追加  by 内田
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
%>
<script Language="JavaScript">
<!--
    
/*
// ==========================================
// 機能概要: title部出力条件指定ボタン押下
// ==========================================
function asjChangeKensakuDisplay(){
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asjSetKensakuDisplay(1);
	}else{
		//非表示にする
		asjSetKensakuDisplay(0);
	}
}

// ==========================================
// 機能概要: 検索条件表示切替
// ==========================================
function asjSetKensakuDisplay(jFlg){
	if (jFlg == 0){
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
	
	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
}
*/

$(function () {
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","検索条件を閉じる");
		    $("#idTenpoSelector").css("display","");
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		    $("#idSearchLayer").attr("alt","検索条件を開く");
		}
    });

    //------------------------------------------------
    // 検索条件の出力種類切替時処理
    //------------------------------------------------
    $("input[name=rdoOutputPattern]").click(function () {
        asjChangeOutputPattern();
    });    
})

//------------------------------------------------
// 参照期間再表示
//------------------------------------------------
function asjSelKensakuKigyoChange(jValue){
    // 選択企業をhidden項目に格納し、検索条件とする
    frmKensaku.hidSelKigyoCd.value = jValue;
    <%' 管理者ログイン以外 ' %>
    <% If Trim(Session("ComType")) <> CON_ASPIT Then %>
           window.console.log("チェンジイベント発生");
           asDispSanshoDate();
    <% End If %>
}

// ==========================================
// 機能概要: ﾏｽﾀﾃﾞｰﾀなしｴﾗｰ時、項目非表示
// ==========================================
function asjSetItemHide(jErrCd){

	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
	$("#idSearchLayer").hide();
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
// 機能概要: ｺﾏﾝﾄﾞ(ｸﾞﾗﾌ出力)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgGraphDisplay(jFlg){
	if (jFlg == 0){
		$("#imgGraph").hide();
	}else{
		$("#imgGraph").show();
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
// 機能概要: 検索条件の出力種類切替時処理
// ==========================================
function asjChangeOutputPattern(){

	if ($('input[name=rdoOutputPattern]:checked').val()=='1'){
		//パターン1
		$('input[name=rdoKingakuKbn]').attr('disabled','disabled');
	}else{
		//パターン2
		$('input[name=rdoKingakuKbn]').attr('disabled','');
	}
}

<%
'************************************************************************
'*  関数名　　: function asjSetCookie() 
'*  機能概要　: 検索条件のCookie保存
'*  備考　　　:
'*  更新履歴　: Rev 15.1.5 計出力内容の追加  by 内田
'************************************************************************
%>
function asjSetCookie(){
	csSetCookie("RdoSort",$("input[name=rdoSort]:checked").val());			   // 表示順
	csSetCookie("RdoUriage",$("input[name=rdoUriage]:checked").val());		   // 表示条件
	csSetCookie("RdoWeekDay",$("input[name=rdoWeekDayJyoken]:checked").val()); // 対象期間(同日/同曜日)
	csSetCookie("RdoJyoken",$("input[name=rdoDateJyoken]:checked").val());	   // 対象期間(年月日)
	csSetCookie("RdoKikan",$("input[name=rdoDateKikan]:checked").val());	   // 対象期間条件(単日/範囲)
	csSetCookie("RdoOutputPattern",$("input[name=rdoOutputPattern]:checked").val());// 出力種類(パターン1/パターン2)
	csSetCookie("RdoKingakuKbn",$("input[name=rdoKingakuKbn]:checked").val());// 金額表示区分(本部仕入金額/店舗仕入金額)
	csSetCookie("chkSumKigyo",$("input[name=chkSumKigyo]:checked").val());     // 企業計
	csSetCookie("chkTotal",$("input[name=chkTotal]:checked").val());           // 総合計

	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();
}

<%
'************************************************************************
'*  関数名　　: function asjSethidItemsForSearch() 
'*  機能概要　: 検索条件用隠し項目設定
'*  備考　　　:
'*  更新履歴　: Rev 15.1.5 計出力内容の追加  by 内田
'************************************************************************
%>
function asjSethidItemsForSearch(){
	
	frmKensaku.hidRdoSort.value = $("input[name=rdoSort]:checked").val();					// 表示順
	frmKensaku.hidRdoUriage.value = $("input[name=rdoUriage]:checked").val();				// 表示条件(純売/総売)
	frmKensaku.hidSelPage.value = frmKensaku.selDayPerPage.value;							// グラフ表示
	frmKensaku.hidRdoJyoken.value = $("input[name=rdoDateJyoken]:checked").val();		    // 対象期間(年/月/日)
	frmKensaku.hidRdoKikan.value  = $("input[name=rdoDateKikan]:checked").val();		    // 対象期間(単日/範囲)
	frmKensaku.hidRdoWeekDay.value = $("input[name=rdoWeekDayJyoken]:checked").val();       // 対象期間(同日/同曜日)
    	    
	if(frmKensaku.selFromYear){frmKensaku.hidSelYF.value   = frmKensaku.selFromYear.value;} // 対象年（FROM)
    if(frmKensaku.selFromMonth){frmKensaku.hidSelMF.value = frmKensaku.selFromMonth.value;} // 対象月（FROM)
    if(frmKensaku.selFromDay){frmKensaku.hidSelDF.value = frmKensaku.selFromDay.value;}     // 対象日（FROM)
    if($("input[name=rdoDateKikan]:checked").val() == 2){
		if(frmKensaku.selToYear){frmKensaku.hidSelYT.value = frmKensaku.selToYear.value;}   // 対象年(TO)
		if(frmKensaku.selToMonth){frmKensaku.hidSelMT.value = frmKensaku.selToMonth.value;} // 対象月(TO)
		if(frmKensaku.selToDay){frmKensaku.hidSelDT.value = frmKensaku.selToDay.value;}     // 対象日(TO)
	}
	
	frmKensaku.hidOutputPattern.value = $("input[name=rdoOutputPattern]:checked").val();	// 出力種類(パターン1/パターン2)
	if (frmKensaku.rdoKingakuKbn){
		frmKensaku.hidKingakuKbn.value = $("input[name=rdoKingakuKbn]:checked").val();		// 金額表示区分(本部仕入金額/店舗仕入金額)
	}

	//企業計
    if(frmKensaku.chkSumKigyo){
        //SVRログイン時
		if(frmKensaku.chkSumKigyo.checked == true){
			//チェックオン
			frmKensaku.hidChkSumKigyo.value = 1;    //表示
		}else{
			//チェックオフ
			frmKensaku.hidChkSumKigyo.value = 0;    //非表示
		}
	}else{
	    //上記以外
		frmKensaku.hidChkSumKigyo.value = 0;        //非表示
	}
	//総合計
    if(frmKensaku.chkTotal){
        //SVRログイン時
		if(frmKensaku.chkTotal.checked == true){
			//チェックオン
			frmKensaku.hidChkTotal.value = 1;     //表示
		}else{
			//チェックオフ
			frmKensaku.hidChkTotal.value = 0;     //非表示
		}
	}else{
	    //上記以外
		frmKensaku.hidChkTotal.value = 1;         //表示
	}
	
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyoList.value;							// 選択企業CD
	
	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}

<%
'************************************************************************
'*  関数名　　: function asjSetCookieForPageMove() 
'*  機能概要　: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
'*  備考　　　:
'*  更新履歴　: Rev 15.1.5 計出力内容の追加  by 内田
'************************************************************************
%>
function asjSetCookieForPageMove(){

	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
    var kensakudata = new Array();
	var backflg;
	var count;
	
	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value

    // ---- 画面検索項目 ----
    kensakudata['rdoSortOrder230'] = frmKensaku.hidRdoSort.value;     // 表示順
    kensakudata['selPage']       = frmKensaku.hidSelPage.value;       // グラフ表示
    kensakudata['rdoDateJyoken'] = frmKensaku.hidRdoJyoken.value;	  // 検索条件(年/月/日)
    kensakudata['rdoDateKikan']  = frmKensaku.hidRdoKikan.value;	  // 対象期間条件(単日/範囲)
    kensakudata['rdoDayWeek']    = frmKensaku.hidRdoWeekDay.value;	  // 対象期間条件(同日/同曜日)
    kensakudata['rdoUriage']     = frmKensaku.hidRdoUriage.value;     // 表示条件(純売/総売)
    kensakudata['selFromYear']   = frmKensaku.hidSelYF.value		  // 対象年（FROM)
    kensakudata['selFromMonth']  = frmKensaku.hidSelMF.value		  // 対象月（FROM)
    kensakudata['selFromDay']    = frmKensaku.hidSelDF.value		  // 対象日（FROM)
	kensakudata['selToYear']     = frmKensaku.hidSelYT.value		  // 対象年（TO)
    kensakudata['selToMonth']    = frmKensaku.hidSelMT.value		  // 対象月（TO)
    kensakudata['selToDay']      = frmKensaku.hidSelDT.value		  // 対象日（TO)
	kensakudata['MeisaiselKigyo']  = frmKensaku.hidSelKigyoCd.value;  // 抽出対象企業CD
	kensakudata['MeisaiselTenpo']  = frmKensaku.hidSelTenpoCd.value;  // 抽出対象店舗CD
	kensakudata['KigyoCd']       = frmKensaku.hidSelKigyo.value;	  // 企業CD
	kensakudata['TenpoCd']       = 0;								  // 店舗CD
	kensakudata['rdoOutputPattern'] = frmKensaku.hidOutputPattern.value; // 出力種類
	kensakudata['rdoKingakuKbn']    = frmKensaku.hidKingakuKbn.value;	 // 金額表示区分
	kensakudata['chkSumKigyo']   = frmKensaku.hidChkSumKigyo.value;	  // 企業計
	kensakudata['chkTotal']      = frmKensaku.hidChkTotal.value;	  // 総合計
	
	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
	kensakudata['hidDispCount'] = frmKensaku.hidDispCount.value;
    kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
    kensakudata['hidBackflg'] = frmKensaku.hidBackflg.value;
    kensakudata['hidKensakuOn'] = frmKensaku.hidKensakuOn.value;
    kensakudata['hidSeniMot'] = frmKensaku.hidSeniMot.value;
    
    // 次画面での検索実行ﾌﾗｸﾞ
    kensakudata['nextSearchExecuteFlg'] = 1;
	
	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}

<%
'************************************************************************
'*  関数名　　: function asjLoadCookie() 
'*  機能概要　: 検索条件Cookie読込
'*  備考　　　:
'*  更新履歴　: Rev 15.1.5 計出力内容の追加  by 内田
'************************************************************************
%>
function asjLoadCookie(){
	var jRdoVal;
	var jDispCnt;
	
	jDispCnt = '<%=request("hidDispCount")%>';
	// ﾒﾆｭｰからの遷移時のみ、Cookie値から設定値を読み込む
	if (jDispCnt == ""){
		//出力順
		jRdoVal = csGetCookie("RdoSort");
		if (jRdoVal == ''){jRdoVal=1}
		if (frmKensaku.rdoSort[jRdoVal-1]){
			//※Cookie保存した区分が存在しないかもしれないので。
			frmKensaku.rdoSort[jRdoVal-1].checked = true;
		}

		//表示条件
		jRdoVal = csGetCookie("RdoUriage");
		if (jRdoVal == ''){jRdoVal=1}
		document.frmKensaku.rdoUriage[jRdoVal-1].checked = true;
	
		//対象期間(年度/月度/日)
		jRdoVal = csGetCookie("RdoJyoken");
		if (jRdoVal == ''){jRdoVal=3}
		document.frmKensaku.rdoDateJyoken[jRdoVal-1].checked = true;

		//対象期間条件(同日/同曜日)
		jRdoVal = csGetCookie("RdoWeekDay");
		if (jRdoVal == ''){jRdoVal=2}
		document.frmKensaku.rdoWeekDayJyoken[jRdoVal-1].checked = true;

		//対象期間条件(単日/範囲)
		jRdoVal = csGetCookie("RdoKikan");
		if (jRdoVal == ''){jRdoVal=2}
		document.frmKensaku.rdoDateKikan[jRdoVal-1].checked = true;

		// 対象期間の初期化
		cfInitDateSelect();

		//出力種類(パターン1/パターン2)
		jRdoVal = csGetCookie("RdoOutputPattern");
		if (jRdoVal == ''){jRdoVal=1}
		document.frmKensaku.rdoOutputPattern[jRdoVal-1].checked = true;

		//金額表示区分(本部仕入金額/店舗仕入金額)
		jRdoVal = csGetCookie("RdoKingakuKbn");
		if (jRdoVal == ''){jRdoVal=0}
		if (document.frmKensaku.rdoKingakuKbn){
			document.frmKensaku.rdoKingakuKbn[jRdoVal].checked = true;
		}

		// 計出力内容はSVRﾛｸﾞｲﾝ時のみ設定する
		if (frmKensaku.Select_Common_Mode.value == "3"){
		    //企業計
		    jRdoVal = csGetCookie("chkSumKigyo");
		    if (jRdoVal == "1" | jRdoVal == ''){
			    frmKensaku.chkSumKigyo.checked = true;
		    }else{
			    frmKensaku.chkSumKigyo.checked = false;
		    }

		    //総合計
		    jRdoVal = csGetCookie("chkTotal");
		    if (jRdoVal == "1" | jRdoVal == ''){
			    frmKensaku.chkTotal.checked = true;
		    }else{
			    frmKensaku.chkTotal.checked = false;
		    }
		}
	}
}

// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){
	// 新規の検索時は抽出対象店舗CDをｸﾘｱする
	frmKensaku.hidSelKigyoCd.value = "";
	
	// 入力チェックを実施
	// 年が1900～9999の範囲でなければエラー(特に管理者ﾛｸﾞｲﾝでの手入力時)
	if(!csjCheckYear()){
		return false;
	}
	
	// 入力チェックを実施
	if (!csjTaisyobiChk()){
		return false;
	}
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	var jSelTenpoCd = 0;
	if(jBtnMode == 1){
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝ押下での明細出力時、検索条件に店舗CDを含む
		jSelTenpoCd = 1;
	}
	
	// Ajax処理開始
	asjExecute(jBtnMode, 1, jSelTenpoCd);
 }
 
// ==========================================
// 機能概要: 検索処理実行(ﾍﾟｰｼﾞ遷移時)
// ==========================================
 function asjPrepareExecuteForPageMove(){
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgGraphDisplay(0);		// グラフ出力ボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// Ajax処理開始
	asjExecute(1, 1, 1);
 }
 
// ==========================================
// 機能概要: 入力チェック(対象期間範囲)
// ==========================================
function csjTaisyobiChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric %>

	var jHani;
	
	jHani = $("input[name=rdoDateKikan]:checked").val();
	jYMD  = $("input[name=rdoDateJyoken]:checked").val();
	
	//年(FROM)の入力チェック(ﾌﾞﾗﾝｸ、数値)
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	
	if(jHani == "2"){
		//年(TO)の入力チェック(ﾌﾞﾗﾝｸ、数値/範囲指定の場合のみ)
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象年(TO)')){ return false; }
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象年(TO)')){ return false; }
	}
	
	if (jYMD == 1){
	//年
		//対象年(From,To)大小比較チェック(範囲指定の場合のみ)
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				// 「年の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '年'));
				frmKensaku.selFromYear.focus();
				return false;
			}
		}
		
	//月(範囲指定の場合のみ)	
	}else if (jYMD == 2){
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				// 「月の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '月'));
				frmKensaku.selFromYear.focus();
				return false;
			}
		}
		
	//日	
	}else{
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
		// Toのチェック、大小比較は範囲指定時のみ
		if(jHani == "2"){
			<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
		
			//対象年月日(From,To)大小比較チェック
			var dayF
			var dayT
			
			dayF = frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value;
			dayT = frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value;
			if(dayF > dayT){
				// 「日付の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '日付'));
				frmKensaku.selFromYear.focus();
				return false;
			}
		}
	}

    //対象期間の範囲チェック
	<%' 管理者ログイン以外 ' %>
    <% If Trim(Session("ComType")) <> CON_ASPIT Then %>
	    if (jYMD == 1){
	        //年度	    
	        if(jHani == "2"){
	            //(範囲指定の場合のみ）
	            if (moment(frmKensaku.selToYear.value + "/01/01").diff(moment(frmKensaku.selFromYear.value + "/01/01"), "year", true) >= 3.0) {
	                alert('対象期間は3年未満で入力してください');
	                return false;
	            }
	        }		
	    }else if (jYMD == 2){
	        //月度
	        if(jHani == "2"){
	            //(範囲指定の場合のみ)
	            if (moment(frmKensaku.selToYear.value +  "/" + frmKensaku.selToMonth.value + "/01").diff(moment(frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/01"), "year", true) >= 3.0) {
	                alert('対象期間は3年未満で入力してください');
	                return false;
	            }
	        }
	    }else{
            //日
	        if(jHani == "2"){
	            //(範囲指定の場合のみ)
	            if (moment(frmKensaku.selToYear.value +  "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value).diff(moment(frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value), "year", true) >= 3.0) {
	                alert('対象期間は3年未満で入力してください');
	                return false;
	            }
	        }
        }    
    <% End If %>
	return true;
}

<%
'************************************************************************
'*  関数名　　: function asjExecute() 
'*  機能概要　: 明細表示処理実行
'*  備考　　　:
'*  更新履歴　: Rev 15.1.5 計出力内容の追加  by 内田
'************************************************************************
%>
 function asjExecute(jBtnMode, jWkCreateFlg, jKigyoSelFlg){
	// jWkCreateFlg:1　････ WKの作成う
	// jWkCreateFlg:0　････ WKの作成を行わない
	
	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー
	// jBtnMode:3 ････ グラフ出力
	
	// jKigyoSelFlg:0 ････ 企業CDを条件に含まない
	// jKigyoSelFlg:1 ････ 企業CDを条件に含む
	
    // WK未作成時用ﾊﾟﾗﾒｰﾀ初期化
    var jWkCreateDate = '';   // ワーク作成日付
    var jWkExistFlg = '0';    // wk存在ﾁｪｯｸﾌﾗｸﾞ

	if (jWkCreateFlg != 1){
		// WK未作成時ﾊﾟﾗﾒｰﾀ設定
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
		jWkExistFlg = frmMeisai.hidDataExistFlg.value;
	}
	
	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	if(jBtnMode != 2 || jWkCreateFlg != 0){
		$("#divMeisai").html('');
	}
	
	$("#divMeisaiForPDF").html('');
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	// Load先を決定する
	var jLoad;
	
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
		(  "../tar230/crw.asp"
		 , {
		    selFromYear         : frmKensaku.hidSelYF.value
		   ,selFromMonth        : frmKensaku.hidSelMF.value
		   ,selFromDay          : frmKensaku.hidSelDF.value
		   ,selToYear           : frmKensaku.hidSelYT.value
		   ,selToMonth          : frmKensaku.hidSelMT.value
		   ,selToDay            : frmKensaku.hidSelDT.value
		   ,rdoJyoken           : frmKensaku.hidRdoJyoken.value
		   ,rdoKikan	        : frmKensaku.hidRdoKikan.value
		   ,rdoZennen           : frmKensaku.hidRdoWeekDay.value
		   ,rdoUriage           : frmKensaku.hidRdoUriage.value
		   ,rdoSort             : frmKensaku.hidRdoSort.value
		   ,selDayPerPage       : frmKensaku.hidSelPage.value
		   ,selKigyoList        : frmKensaku.hidSelKigyo.value
		   ,selTenpoList        : frmKensaku.hidSelTenpo.value
		   ,searchKigyoCd       : frmKensaku.hidSelKigyoCd.value
		   ,rdoOutputPattern    : frmKensaku.hidOutputPattern.value
		   ,hidKingakuKbn       : frmKensaku.hidKingakuKbn.value
		   ,chkSumKigyo         : frmKensaku.hidChkSumKigyo.value
		   ,chkTotal            : frmKensaku.hidChkTotal.value
		   ,wkCreateFlg         : jWkCreateFlg
		   ,wkCreateDate        : jWkCreateDate
		   ,editFlg             : jBtnMode
		   ,kitenbi             : frmKensaku.Select_Common_KitenDay.value
		   ,wkDataExist         : jWkExistFlg
		   ,addJyokenKigyo      : jKigyoSelFlg
		   ,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value
           ,hidReferWorkCreateDate      : $('#hidReferWorkCreateDate').val()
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
			alert(MSG_ERR010);
		}

		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
		asjSetImgKensakuDisplay(1);  // 検索実行ボタン
		asjSetImgPrevDisplay(1);	 // プレビューボタン
		asjSetImgGraphDisplay(1);	 // グラフ出力ボタン
		asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<table align="center" height="100px" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class="forMessage">処理がタイムアウトになりました<br>時間をおいて再度実行してください</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	$("#divMeisai").html(jHtml);
}

// ==========================================
// 機能概要: 画面遷移時、ﾌﾗｸﾞがONの場合は検索処理実行
// ==========================================
function asjSearchExecute() {

	if(frmKensaku.nextSearchExecuteFlg.value == 1){
		asjPrepareExecuteForPageMove();
	}
}

<%'
'************************************************************************
'*  JS関数名    : asDispSanshoDate
'*  機能概要    : 参照日付取得処理(ajax)
'*  　　        :
'*  備考        : FCｼﾞｰ、ｻﾞｰ、SVRのときのみ(管理者を除く)
'*  更新履歴     Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
%>
function asDispSanshoDate() {
    var xDataMap;
    var xstrReferWorkCreateDate;
    var vlngSelKigyoCd;
    var xstrSelFromYear;
    var xstrSelToYear

    <%' ajaxWait画像を表示 '%>
	$("#Ajax_divWait").show();

    <%' 参照日付表示エリアをクリア '%>
    $("#idSanshoArea").html("");
    
    <%' 参照日付用のワークテーブル作成日時 '%>
    xstrReferWorkCreateDate = $('#hidReferWorkCreateDate').val();

    <%' 選択企業CDを設定 '%>
    vlngSelKigyoCd = frmKensaku.hidSelKigyoCd.value;

var xDataMap = {
        lngSelKigyoCd   : vlngSelKigyoCd        //企業CD
        , strReferWorkCreateDate  : xstrReferWorkCreateDate   //ワーク作成日時
    }

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asDispSanshoDate"
        ,url        : "../tar230/referLimitAjax.asp"
        ,data       : xDataMap
        ,procid     : "<%=SESSION("PROCID")%>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            window.console.log("正常系処理");
            if(json.lngErrorCd == 0){                
                if(json.strLimitMessage == ''){
                    //参照期間が空の場合
                    //対象年のリストボックスの変更処理
                    //対象年Fromの最小値を設定しなおし（デフォルトの参照期間を設定）
                    $("#idTaCommon_MinYear_Nendo_From").val($('#idTaCommon_MaxYear_Nendo_From').val() - <%=URIAGE_YEARRANGE_PREV%>);
                    $("#idTaCommon_MinYear_Gatsudo_From").val($('#idTaCommon_MaxYear_Gatsudo_From').val() - <%=URIAGE_YEARRANGE_PREV%>);
                    $("#idTaCommon_MinYear_Day_From").val($('#idTaCommon_MaxYear_Day_From').val() - <%=URIAGE_YEARRANGE_PREV%>);
                    //対象年Toの最小値を設定しなおし（デフォルトの参照期間を設定）
                    $("#idTaCommon_MinYear_Nendo_To").val($('#idTaCommon_MaxYear_Nendo_To').val() - <%=URIAGE_YEARRANGE_PREV%>);
                    $("#idTaCommon_MinYear_Gatsudo_To").val($('#idTaCommon_MaxYear_Gatsudo_To').val() - <%=URIAGE_YEARRANGE_PREV%>);
                    $("#idTaCommon_MinYear_Day_To").val($('#idTaCommon_MaxYear_Day_To').val() - <%=URIAGE_YEARRANGE_PREV%>);
                }else{
                    //参照期間メッセージを表示
                    $("#idSanshoArea").text(json.strLimitMessage);
                    //対象年のリストボックスの変更処理
                    //対象年Fromの最小値を設定しなおし
                    $("#idTaCommon_MinYear_Nendo_From").val(json.lngLimitNendo);
                    $("#idTaCommon_MinYear_Gatsudo_From").val(json.lngLimitGatsudoY);
                    $("#idTaCommon_MinYear_Day_From").val(json.lngLimitDateY);
                    //対象年Toの最小値を設定しなおし
                    $("#idTaCommon_MinYear_Nendo_To").val(json.lngLimitNendo);
                    $("#idTaCommon_MinYear_Gatsudo_To").val(json.lngLimitGatsudoY);
                    $("#idTaCommon_MinYear_Day_To").val(json.lngLimitDateY);
                }

                //現在選択中の「年」を取得（cfSetYearSelectOptionで書き変わるため）
                xstrSelFromYear = frmKensaku.selFromYear.value;
                xstrSelToYear = frmKensaku.selToYear.value;

                //<option>を作り直し（リストボックス変更）
                cfSetYearSelectOption(true);
                cfSetYearSelectOption(false);

                // 対象年セレクトボックスに値を再セット（企業セレクト時、選択値を初期化しないよう選択していた「年」の値を再セット）
                switch ($("*[name=rdoDateJyoken]:checked").val()) {
                    case "1": // 年度
                        $("#idFromYear").val(xstrSelFromYear);
                        $("#idToYear").val(xstrSelToYear);
                        break;
                    case "2": // 月度
                        $("#idFromYear").val(xstrSelFromYear);
                        $("#idToYear").val(xstrSelToYear);
                        break;
                    default: // 日
                        $("#idFromYear").val(xstrSelFromYear);
                        $("#idToYear").val(xstrSelToYear);
                        break;
                }

                //カレンダーアイコンの「年」の表示範囲変更処理
                if(json.strLimitMessage == ''){
                    //参照期間が空の場合
                    agintTaCommon_CalendarMinY_From = $('#idTaCommon_MaxYear_Day_From').val() - <%=URIAGE_YEARRANGE_PREV%>;
                    agintTaCommon_CalendarMinY_To = $('#idTaCommon_MaxYear_Day_To').val() - <%=URIAGE_YEARRANGE_PREV%>;
                }else{
                    agintTaCommon_CalendarMinY_From = json.lngLimitDateY;
                    agintTaCommon_CalendarMinY_To = json.lngLimitDateY;
                }
            
            }else{
                <%'エラー内容を明細部に表示 '%>
                asShowReferLimitErrorMessage();
                <%'検索条件非表示 '%>
                $("#divKensaku").hide();
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%'エラー内容を明細部に表示 '%>
                asShowReferLimitErrorMessage();
            <%'検索条件非表示 '%>
            $("#divKensaku").hide();
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asShowReferLimitErrorMessage
'*  機能概要    : 参照日付取得処理エラーメッセージを明細部に表示
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
%>
function asShowReferLimitErrorMessage(){
    var jHtml = '';
    jHtml = jHtml + '<table align="center" height="100px" width="100%">'
    jHtml = jHtml + '	<tr valign="center">'
    jHtml = jHtml + '		<td nowrap align="center">'
    jHtml = jHtml + '			<span class="forMessage">'
    jHtml = jHtml + '               <%=MSG_ERR057%>'
    jHtml = jHtml + '		    </span>'
    jHtml = jHtml + '		</td>'
    jHtml = jHtml + '	</tr>'
    jHtml = jHtml + '</table>'
    $("#divMeisai").html(jHtml);
}
-->
</script>
<%
End Sub
%>