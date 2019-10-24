<!-- kensaku_js.asp Rev 11.7.5 -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.7.5 新規作成 by 江崎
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
'*  更新履歴　: Rev 11.7.5 新規作成 by 江崎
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
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>';
		document.imgSearchLayer.alt = '出力条件を非表示にします';
	}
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
 * 機能概要: 入力チェック(対象期間範囲)
 ***/
function csjTaisyobiChk()
{

	var jHaniJyoken;
	
	jHaniJyoken = $("input[name=rdoDateKikan]:checked").val();
	
	//年の入力チェック
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象年(開始日)')){ return false; }
	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.selFromYear);
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象年(開始日)')){ return false; }
	
	if(jHaniJyoken == "2"){
		//年の入力チェック
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象年(終了日)')){ return false; }
		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.selToYear);
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象年(終了日)')){ return false; }
	}
	
	if (document.frmKensaku.rdoDateJyoken[0].checked==true){
	//年
		//対象年(From,To)大小比較チェック(範囲指定の場合のみ)
		if(jHaniJyoken == "2"){
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				// 「年の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '年'));
				return false;
			}
		}
		
	//月(範囲指定の場合のみ)	
	}else if (document.frmKensaku.rdoDateJyoken[1].checked==true){
		if(jHaniJyoken == "2"){
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				// 「月の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '月'));
				return false;
			}
		}
	
	//日	
	}else{

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
		// Toのチェック、大小比較は範囲指定時のみ
		if(jHaniJyoken == "2"){
			<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
		
			//対象年月日(From,To)大小比較チェック
			<% csDatecompare "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay", _
							 "frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
			
		}
	}
	return true;
}

/***
 * 機能概要:: ｸｯｷｰより検索条件を読み込む
 ***/
function asjLoadCookie(jKbn)
{
	var jRdoVal;

	//遷移してきた場合は、初期設定値のロードを行わない
	if ("<%=request("hidDispCount")%>" != ""){
		return;
	}
	
	//出力順
	jRdoVal = csGetCookie("RdoSort");
	if (jRdoVal == ''){jRdoVal=3}
	document.frmKensaku.rdoSort[jRdoVal-1].checked = true;
	//対象期間
	jRdoVal = csGetCookie("RdoDateJyoken");
	if (jRdoVal == ''){jRdoVal=3}
	document.frmKensaku.rdoDateJyoken[jRdoVal-1].checked = true;
	jRdoVal = csGetCookie("RdoDateKikan");
	if (jRdoVal == ''){jRdoVal=2}
	document.frmKensaku.rdoDateKikan[jRdoVal-1].checked = true;
	//グラフ表示
	jRdoVal = csGetCookie("RdoGraph");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoGraph[jRdoVal-1].checked = true;
	//グラフ出力
	jRdoVal = csGetCookie("RdoOutputGraph");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoOutputGraph[jRdoVal-1].checked = true;

	// 本部のときのみ
	if (jKbn == "1"){
		//出力内容
		jRdoVal = csGetCookie("RdoOutputContent");

		if (jRdoVal == ''){jRdoVal=2}
		document.frmKensaku.rdoOutputContent[jRdoVal].checked = true;
	}
}

/***
 * 機能概要:: 検索条件をｸｯｷｰに保存する
 ***/
function asjSetCookie(){

	//出力順
	csSetCookie("RdoSort",$("input[name=rdoSort]:checked").val());
	//対象期間
	csSetCookie("RdoDateJyoken",$("input[name=rdoDateJyoken]:checked").val());
	csSetCookie("RdoDateKikan",$("input[name=rdoDateKikan]:checked").val());
	//グラフ表示
	csSetCookie("RdoGraph",$("input[name=rdoGraph]:checked").val());
	//グラフ出力
	csSetCookie("RdoOutputGraph",$("input[name=rdoOutputGraph]:checked").val());

	// 本部のときのみ
	if (frmKensaku.hidTenpoKbn.value == "1"){
		//出力内容
		csSetCookie("RdoOutputContent",$("input[name=rdoOutputContent]:checked").val());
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

	var jGraphPage = '';		// グラフ表示(頁)
	var jLoad;					// Load先設定用
	var jScreenId = '<%=CInt(Right(Session("PROCID"),1))%>';
	
	//グラフ表示
	if(frmKensaku.selGraphPageList){jGraphPage = frmKensaku.selGraphPageList.value;}
	
	//店舗コードを設定
	if (document.frmKensaku.hidSelTenpo.value=="") {
		if (document.frmKensaku.hidTenpoKbn.value=="0") {
			document.frmKensaku.hidSelTenpo.value = "<%= cfGetLogonTenpoIndex(apintScreenId, aplngKigyoCd, aplngTenpoCd, apstrUserID, True)%>";
		}
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	// Load先を決定する
	jLoad = "#divMeisai";
	if(jMode != 1){
		jLoad = "#divMeisaiForPDF";
	}

	$(jLoad).load
		(  "../tar040/crw.asp"
		 , {
		    KigyoCd				: document.frmKensaku.hidKigyoCd.value
		   ,TenpoCd				: document.frmKensaku.hidTenpoCd.value
		   ,TenpoKbn			: document.frmKensaku.hidTenpoKbn.value
		   ,Kitenbi				: document.frmKensaku.hidKitenbi.value
		   ,Joken				: document.frmKensaku.hidRdoDateJyoken.value
		   ,Kikan				: document.frmKensaku.hidRdoDateKikan.value
		   ,selKigyoList        : document.frmKensaku.hidSelKigyo.value
		   ,selMeisaiList       : document.frmKensaku.hidSelTenpo.value
		   ,selFromYear			: document.frmKensaku.hidSelYF.value
		   ,selFromMonth		: document.frmKensaku.hidSelMF.value
		   ,selFromDay			: document.frmKensaku.hidSelDF.value
		   ,selToYear			: document.frmKensaku.hidSelYT.value
		   ,selToMonth			: document.frmKensaku.hidSelMT.value
		   ,selToDay			: document.frmKensaku.hidSelDT.value
		   ,Sort				: document.frmKensaku.hidRdoSort.value
		   ,Graph				: document.frmKensaku.hidRdoGraph.value
		   ,GraphPage			: jGraphPage
		   ,OutputGraph			: document.frmKensaku.hidRdoOutputGraph.value
		   ,OutputContent		: document.frmKensaku.hidRdoOutputContent.value
		   ,DispMode            : jMode
		   ,PageMoveMode        : jPageMove
		   ,DateTime			: jDateTime
		   ,MeisaiSelTenpo		: frmKensaku.hidSelMeisaiTenpoCd.value
		   ,MeisaiSelKigyo		: frmKensaku.hidSelMeisaiKigyoCd.value
		   ,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value
		   ,hidblnDiffKigyo	    : $("#hidblnDiffKigyo").val()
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
	asjSetImgGraphDisplay(1);		// グラフボタン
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

	frmKensaku.hidRdoDateJyoken.value = $("input[name=rdoDateJyoken]:checked").val();		// 対象期間(年/月/日)
	frmKensaku.hidRdoDateKikan.value  = $("input[name=rdoDateKikan]:checked").val();		// 対象期間(単日/範囲)
	frmKensaku.hidRdoSort.value   = $("input[name=rdoSort]:checked").val();				    // 出力順
	frmKensaku.hidRdoGraph.value = $("input[name=rdoGraph]:checked").val();					// グラフ表示
	frmKensaku.hidRdoOutputGraph.value = $("input[name=rdoOutputGraph]:checked").val();     // グラフ出力
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyoList.value;							// 企業CD
	if(frmKensaku.hidSelKigyo.value == ""){
		frmKensaku.hidSelKigyo.value = 0;
	}

	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidSelTenpo.value = csjGetMultipleValue(frmKensaku.selTenpo);
	 	if(frmKensaku.hidSelTenpo.value == ""){
	 		frmKensaku.hidSelTenpo.value = 0;
	 	}
	 	
	 	var jScreenId = '<%=CInt(Right(Session("PROCID"),1))%>';
	 	// 出力内容
//	 	if (jScreenId == 3){
	 		// SVR時は"0"固定
//	 		frmKensaku.hidRdoOutputContent.value = 0;
//	 	} else {
	 		// 本部・ジー・ザーログイン時は、選択値
	 		frmKensaku.hidRdoOutputContent.value = $("input[name=rdoOutputContent]:checked").val();
//	 	}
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
 * 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
 ***/
function asjSetCookieForPageMove(){
	var jkensakudata = new Array(); 
	var jbackflg = frmKensaku.hidBackflg.value;
	var jcount = frmKensaku.hidCookieCount.value;

	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
    jkensakudata['hidSeniMot']        = frmKensaku.hidSeniMot.value;

    jkensakudata['rdoDateJyoken']     = frmKensaku.hidRdoDateJyoken.value;		// 検索条件(年/月/日)
    jkensakudata['rdoDateKikan']      = frmKensaku.hidRdoDateKikan.value;		// 対象期間条件(単日/範囲)
    jkensakudata['selFromYear']       = frmKensaku.hidSelYF.value;				// 対象年（FROM)
    jkensakudata['selFromMonth']      = frmKensaku.hidSelMF.value;				// 対象月（FROM)
    jkensakudata['selFromDay']        = frmKensaku.hidSelDF.value;				// 対象日（FROM)
	jkensakudata['selToYear']         = frmKensaku.hidSelYT.value;				// 対象年（TO)
    jkensakudata['selToMonth']        = frmKensaku.hidSelMT.value;				// 対象月（TO)
    jkensakudata['selToDay']          = frmKensaku.hidSelDT.value;				// 対象日（TO)

	jkensakudata['rdoSort']           = frmKensaku.hidRdoSort.value;			// 出力順(コード順/数量順/金額順/粗利順)
	jkensakudata['rdoGraph']          = frmKensaku.hidRdoGraph.value;			// グラフ表示(金額/原価/粗利)
	jkensakudata['rdoOutputGraph']    = frmKensaku.hidRdoOutputGraph.value;     // グラフ出力(実数グラフ/構成比グラフ)
	jkensakudata['rdoShuturyoku']     = frmKensaku.hidRdoOutputContent.value;   // 出力内容(店舗/総合計/店+総)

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