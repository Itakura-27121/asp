<!-- kensaku_js.asp Rev 11.6.17 -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 共通JavaScript関数
'*  備考　　　　　:
'*  更新履歴　    : Rev 11.6.17 新規作成 by 江崎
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
'*  更新履歴　: Rev 11.6.17 新規作成 by 江崎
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
 * 機能概要:: 初期日付表示
 ***/
function asjGetDispDate(jYear,jMonth)
{
	frmKensaku.selTaisyo_Year.value=jYear;
	frmKensaku.selTaisyo_Month.value=jMonth;

}
 
/***
 * 機能概要:: 対象期間チェック
 ***/
function csjTaisyobiChk()
{
	var jstrFromYear;
	jstrFromYear = document.frmKensaku.selTaisyo_Year.value;
	
	//年妥当性チェック
	if (!csjCheckYear_220()){return false;};
	
	//ブランクチェック
	if (!csFuncIsBlank(frmKensaku.selTaisyo_Year, '対象年月')){ return false; }

	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.selTaisyo_Year);

	//年の数値チェック
	if (!csFuncIsNumeric(frmKensaku.selTaisyo_Year, '対象年月')){ return false; }

	return true;
}

//管理者の場合の年のチェック
function csjCheckYear_220(){
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 9999;
	
	if ($("#idTaisyo_Year").val() < J_MIN_YEAR){
		$("#idTaisyo_Year").focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < $("#idTaisyo_Year").val()){
		$("#idTaisyo_Year").focus();
		alert(MSG_ERR012);
		return false;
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

	//遷移してきた場合は、初期設定値のロードを行わない
	if ("<%=request("hidDispCount")%>" != ""){
		return;
	}
	
	//検索条件
	jRdoVal = csGetCookie("RdoUriage");
	if (jRdoVal == ''){jRdoVal=1}
	document.frmKensaku.rdoUriage[jRdoVal-1].checked = true;
	jRdoVal = csGetCookie("RdoOutputContent");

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

	csSetCookie("RdoUriage",$("input[name=rdoUriage]:checked").val());					// 売上金額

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

  var jLoad;				// Load先設定用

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
	if(jMode == 2){
		jLoad = "#divMeisaiForPDF";
	}
	
	$(jLoad).load
		(  "../tar220/crw.asp"
		 , {
		    KigyoCd				: document.frmKensaku.hidKigyoCd.value
		   ,TenpoCd				: document.frmKensaku.hidTenpoCd.value
		   ,KigyoKbn			: document.frmKensaku.hidKigyoKbn.value
		   ,TenpoKbn			: document.frmKensaku.hidTenpoKbn.value
		   ,Kitenbi				: document.frmKensaku.hidKitenbi.value
		   ,selKigyoList        : document.frmKensaku.hidSelKigyo.value
		   ,selMeisaiList       : document.frmKensaku.hidSelTenpo.value
		   ,Taisyo_Year			: document.frmKensaku.hidSelY.value
		   ,Taisyo_Month		: document.frmKensaku.hidSelM.value
		   ,Uriage				: document.frmKensaku.hidRdoUriage.value
		   ,OutputContent		: document.frmKensaku.hidRdoOutputContent.value
		   ,DispMode            : jMode
		   ,PageMoveMode        : jPageMove
		   ,DateTime			: jDateTime
		   ,MeisaiSelTenpo		: frmKensaku.hidSelMeisaiTenpoCd.value
		   ,MeisaiSelKigyo		: frmKensaku.hidSelMeisaiKigyoCd.value
		   ,hidPage			    : frmKensaku.hidPage.value
		   ,hidDate				: frmKensaku.hidDate.value
		   ,hidTime			    : frmKensaku.hidTime.value
		   ,DiffKessan			: frmKensaku.hidSelMeisaiDiffKessan.value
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
		alert("非同期通信に失敗しました");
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
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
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
	if(frmKensaku.selTaisyo_Year){frmKensaku.hidSelY.value   = frmKensaku.selTaisyo_Year.value;} // 対象年
    if(frmKensaku.selTaisyo_Month){frmKensaku.hidSelM.value = frmKensaku.selTaisyo_Month.value;} // 対象月（FROM)

	frmKensaku.hidRdoUriage.value = $("input[name=rdoUriage]:checked").val();					 // 売上金額
	frmKensaku.hidSelKigyo.value = frmKensaku.selKigyoList.value;								 // 企業CD
	
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidSelTenpo.value = csjGetMultipleValue(frmKensaku.selTenpo);
	 		// 本部・ジー・ザーログイン時は、選択値
	 		frmKensaku.hidRdoOutputContent.value = $("input[name=rdoOutputContent]:checked").val();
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
function asjSetCookieForPageMove(jMode){
	var jkensakudata = new Array(); 
	var jbackflg = frmKensaku.hidBackflg.value;
	var jcount = frmKensaku.hidCookieCount.value;

	// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
    jkensakudata['hidSeniMot']        = frmKensaku.hidSeniMot.value;
    jkensakudata['rdoDateKikan']      = '1';									// 対象期間条件(単日固定)

    jkensakudata['rdoUriage']         = frmKensaku.hidRdoUriage.value;			// 検索条件(年/月/日)
    jkensakudata['selFromYear']       = frmKensaku.hidSelY.value;				// 対象年(FROM)
    jkensakudata['selFromMonth']      = frmKensaku.hidSelM.value;				// 対象月(FROM)
    jkensakudata['selToYear']         = frmKensaku.hidSelY.value;				// 対象年(To)
    jkensakudata['selToMonth']        = frmKensaku.hidSelM.value;				// 対象月(To)
	if (jMode=='1'){
		jkensakudata['selFromDay']    = frmKensaku.hidSelD.value;				// 対象日(FROM)
		jkensakudata['selToDay']      = frmKensaku.hidSelD.value;				// 対象日(To)
		jkensakudata['rdoDateJyoken'] = '3';									// 検索条件(日固定)
	}else{
		jkensakudata['rdoDateJyoken'] = '2';									// 検索条件(月固定)
	}

	jkensakudata['rdoShuturyoku']     = frmKensaku.hidRdoOutputContent.value;   // 出力内容(店舗/総合計/店+総)

	jkensakudata['KigyoCd']           = frmKensaku.hidSelKigyo.value;		    // 企業CD
	jkensakudata['TenpoCd']           = frmKensaku.hidSelTenpo.value;			// 選択店舗のﾘｽﾄ(本部ログイン時のみ設定)
	
	if (frmKensaku.hidSelMeisaiTenpoCd.value == "9999"){
		jkensakudata['MeisaiselTenpo']    = "99999";	// 抽出対象店舗CD
	}else{
		jkensakudata['MeisaiselTenpo']    = frmKensaku.hidSelMeisaiTenpoCd.value;	// 抽出対象店舗CD
	}
	if (frmKensaku.hidSelMeisaiTenpoCd.value == "999999999"){
		jkensakudata['MeisaiselKigyo']    = "99999999";	// 抽出対象企業CD
	}else{
		jkensakudata['MeisaiselKigyo']    = frmKensaku.hidSelMeisaiKigyoCd.value;	// 抽出対象企業CD
	}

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