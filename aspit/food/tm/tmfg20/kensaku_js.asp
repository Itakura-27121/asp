
<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncChkZenkaku %>    //全角チェック
<%	Call csFuncIsNumeric %>     //数値チェック
<%	Call csFuncChkLength %>     //桁数チェック
<%	Call csFuncChkSQL %>        //SQL文チェック(禁則文字チェック)
<%	Call csFuncNumcompare %>    //数値大小比較チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換

$(function () {
	
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
    
})
function asToggleDivKensaku(flag) {
	if (flag) {
		$("#divKensaku").show();
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>");
		$("#idSearchLayer").attr("alt","出力条件を非表示にします");
	} else {
		$("#divKensaku").hide();
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
		$("#idSearchLayer").attr("alt","出力条件を表示します");
	}
}
// ==========================================
// 機能概要: 設定単位による検索条件切替
// ==========================================
function asTaniChange(jFlg){
	//価格設定単位：FC
	if (jFlg == 1) {	
		// 表示ブロック切替
		$("#idFCOwnerSelector").show();
		$("#areaFC").show();
		$("#idTenpoSelector").hide();
		$("#areaTenpo").hide();
	}		
	//価格設定単位：店舗
	if (jFlg == 2){
		// 表示ブロック切替
		$("#idFCOwnerSelector").hide();
		$("#areaFC").hide();
		$("#idTenpoSelector").show();
		$("#areaTenpo").show();
	}
}
function asTaniChange_Hasu(jFlg){
	//端数設定単位：企業
	if (jFlg == 3){
		// 表示ブロック切替
		$("#idFCOwnerSelector").hide();
		$("#areaFC_Hasu").hide();
	}
	//端数設定単位：FC
	if (jFlg == 4){
		// 表示ブロック切替
		$("#idFCOwnerSelector").show();
		$("#areaFC_Hasu").show();
	}
}

// ==========================================
// 機能概要: ﾏｽﾀﾃﾞｰﾀなしｴﾗｰ時、項目非表示
// ==========================================
function asjSetItemHide(jErrCd){

	asjSetImgKensakuDisplay(0);		// 検索実行ﾎﾞﾀﾝ
	asjSetImgCopyDisplay(0);		// 複写登録ﾎﾞﾀﾝ
	asjSetImgFractionDisplay(0);	// 端数設定ﾎﾞﾀﾝ
	asjSetImgPriceDisplay(0);		// 価格設定ﾎﾞﾀﾝ
	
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
// 機能概要: ｺﾏﾝﾄﾞ(複写登録)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgCopyDisplay(jFlg){
	if (jFlg == 0){
		$("#imgCopy").hide();
	}else{
		$("#imgCopy").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(端数設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgFractionDisplay(jFlg){
	if (jFlg == 0){
		$("#imgFraction").hide();
	}else{
		$("#imgFraction").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(価格設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPriceDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPrice").hide();
	}else{
		$("#imgPrice").show();
	}
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(jDispMode){
//--- jDispMode   0:価格設定、1:端数設定

    csSetCookie("SelectKensu",$("#selKensu").val());										//--- 表示件数
    if (jDispMode == 0){
		csSetCookie("RdoKakakuSeteiTani",$("input[name=rdoSettingMode]:checked").val());	//--- 価格設定単位	
		csSetCookie("SelFCOwner", asjGetMultipleValue(frmKensaku.selFCOwnerList));			//--- FCｵｰﾅｰ名ﾏﾙﾁｾﾚｸﾄ選択値
		csSetCookie("SelTenpo", asjGetMultipleValue(frmKensaku.selTenpoList));				//--- 店舗名ﾏﾙﾁｾﾚｸﾄ選択値
		csSetCookie("ChkDaibunrui",$("input[name=chkDaibunrui]:checked").val());			//--- 検索表示指定（大分類）
		csSetCookie("ChkSyokuzai",$("input[name=chkSyokuzai]:checked").val());				//--- 検索表示指定（食材）
		
	}else{
		csSetCookie("RdoHasuSeteiTani",$("input[name=rdoSettingMode_Hasu]:checked").val());	//--- 端数設定単位
	}
	
	// 検索条件用hidden項目への値セット
	asjSethidItemsForSearch(jDispMode);
}

// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(jDispMode){
//--- jDispMode   0:価格設定、1:端数設定
	
	// ■共通項目
	frmKensaku.hidHyojiKensu.value = csGetCookie('SelectKensu');							//--- 表示件数
	frmKensaku.hidDataViewFlg.value = $("input[name=rdoSettei]:checked").val();				//--- 価格/端数設定
	
	if (jDispMode == 0){
	// ■価格設定項目
		frmKensaku.hidSetteiTani.value = csGetCookie('RdoKakakuSeteiTani');					//--- 設定単位
		frmKensaku.hidSelFCOwner.value = csGetCookie('SelFCOwner');							//--- FCｵｰﾅｰ名ﾏﾙﾁｾﾚｸﾄ選択値
		frmKensaku.hidSelTenpo.value   = csGetCookie('SelTenpo');							//--- 店舗名ﾏﾙﾁｾﾚｸﾄ選択値
		if(frmKensaku.selShiireList){														//--- 仕入先
			frmKensaku.hidSelShiire.value = frmKensaku.selShiireList.value;
		}
		if(frmKensaku.selDaiBunruiList){													//--- 大分類
			frmKensaku.hidSelDaiBunrui.value = frmKensaku.selDaiBunruiList.value;
		}
		frmKensaku.hidSyokuzaiCd_From.value	= $("#txtSyokuzaiCD_From").val();				//--- 食材ｺｰﾄﾞ（From）
		frmKensaku.hidSyokuzaiCd_To.value	= $("#txtSyokuzaiCD_To").val();					//--- 食材ｺｰﾄﾞ（To）
		frmKensaku.hidSyokuzaiName.value	= $("#txtSyokuzaiName").val();					//--- 食材名称
		frmKensaku.hidChkDaiBunrui.value	= csGetCookie('ChkDaibunrui');					//--- 検索表示指定（大分類）
		frmKensaku.hidChkSyokuzai.value		= csGetCookie('ChkSyokuzai');					//--- 検索表示指定（食材）
		frmKensaku.hidChkToriatukai.value	= $("input[name=chkToriatukai]:checked").val();	//--- 取扱終了
	
	}else{
	// ■端数設定項目
		frmKensaku.hidSetteiTani.value = csGetCookie('RdoHasuSeteiTani');					//--- 設定単位
		frmKensaku.hidSelFCOwner.value = asjGetMultipleValue(frmKensaku.selFCOwnerList);	//--- FCｵｰﾅｰ名ﾏﾙﾁｾﾚｸﾄ選択値
	}
}

// ==========================================
// 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
// ==========================================
function asjSetCookieForPageMove(){

	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
    var kensakudata = new Array();
	var backflg;
	var count;
	
	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value

    // ---- 画面検索項目 ----
    kensakudata['rdoDateJyoken'] = frmKensaku.hidRdoJyoken.value;	  // 検索条件(年/月/日)
    kensakudata['rdoDateKikan']  = frmKensaku.hidRdoKikan.value;	  // 対象期間条件(単日/範囲)
    kensakudata['selFromYear']  = frmKensaku.hidSelYF.value			  // 対象年（FROM)
    kensakudata['selFromMonth'] = frmKensaku.hidSelMF.value			  // 対象月（FROM)
    kensakudata['selFromDay']   = frmKensaku.hidSelDF.value			  // 対象日（FROM)
	kensakudata['selToYear']    = frmKensaku.hidSelYT.value			  // 対象年（TO)
    kensakudata['selToMonth']   = frmKensaku.hidSelMT.value			  // 対象月（TO)
    kensakudata['selToDay']     = frmKensaku.hidSelDT.value			  // 対象日（TO)
	kensakudata['rdoSortOrder']	= frmKensaku.hidRdoSort.value;		  // 出力順
	kensakudata['MeisaiselKigyo']  = frmKensaku.hidSelKigyoCd.value;  // 抽出対象企業CD
	kensakudata['MeisaiselTenpo']  = frmKensaku.hidSelTenpoCd.value;  // 抽出対象店舗CD
	kensakudata['rdoShuturyoku'] = frmKensaku.hidRdoShuturyoku.value; // 出力内容
	kensakudata['KigyoCd']       = frmKensaku.hidSelKigyo.value;	  // 企業CD
	kensakudata['TenpoCd']       = frmKensaku.hidSelTenpo.value;	  // 店舗名称ﾏﾙﾁｾﾚｸﾄ選択値
	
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

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(jDispMode){
//--- jDispMode   0:価格設定、1:端数設定
//--- jDispList   設定単位による検索条件切替(asTaniChange)

	var jRdoVal;
//	var jDispCnt
	var jDispList
	
//	jDispCnt = '<%=request("hidDispCount")%>';
	// メニューからの遷移時のみ、検索条件よりCookieを読み込む
//	if (jDispCnt == ""){

	//--- 表示件数
	jRdoVal = csGetCookie("SelectKensu");
	if (jRdoVal == ''){jRdoVal=10;}
	$("#selKensu").val(jRdoVal);

    if (jDispMode == 0){
		//--- 価格設定単位
		jRdoVal = csGetCookie("RdoKakakuSeteiTani");
		if (jRdoVal == ''){jRdoVal=1;}
		$("input[name=rdoSettingMode]").val([jRdoVal]);
		
		if (jRdoVal <= 2){
			jDispList = 1;
		}else{
			jDispList = 2;
		}
		
		// --- 検索表示指定（大分類）
		jRdoVal = csGetCookie("ChkDaibunrui");
		if (jRdoVal == 1){
			$("input:checkbox[name=chkDaibunrui]").attr('checked', 'checked');
		}else{
			$("input:checkbox[name=chkDaibunrui]").attr('checked', false);
		}
		// --- 検索表示指定（食材）
		jRdoVal = csGetCookie("ChkSyokuzai");
		if (jRdoVal == 1){
			$("input:checkbox[name=chkSyokuzai]").attr('checked', 'checked');
		}else{
			$("input:checkbox[name=chkSyokuzai]").attr('checked', false);
		}

		//-- 検索条件のﾘｽﾄ表示制御（FCｵｰﾅｰ、店舗ﾘｽﾄ）
		asTaniChange(jDispList);
		
	}else{
		//--- 端数設定単位
		jRdoVal = csGetCookie("RdoHasuSeteiTani");
		if (jRdoVal == ''){jRdoVal=1}
		$("input[name=rdoSettingMode_Hasu]").val([jRdoVal])
		if (jRdoVal == 1){
			jDispList = 3;
		}else{
			jDispList = 4;
		}

		//-- 検索条件のﾘｽﾄ表示制御（FCｵｰﾅｰ、店舗ﾘｽﾄ）
		asTaniChange_Hasu(jDispList);
	}
}

// ==========================================
// 機能概要: コマンドボタン押下Ⅰ
//			（価格設定、端数設定）
// ==========================================
 function asChangeMode(jBtnMode){
	
	frmKensaku.hidDispMode.value = jBtnMode;	//--- 画面ﾓｰﾄﾞ設定
	
	frmKensaku.action='default.asp';
	frmKensaku.submit();	

}

// ==========================================
// 機能概要: コマンドボタン押下Ⅱ
//			（検索実行、複写登録）
// ==========================================
 function asjPrepareExecute(jBtnMode){
//--- jBtnMode　1:検索実行、2:複写登録

	var jDispMode		//--- 画面ﾓｰﾄﾞ
	var jSetteiTani		//--- 設定単位（1:FC単位、2:店舗単位、3:企業単位）
	
	//--- 画面ﾓｰﾄﾞ取得、設定
	if (jBtnMode == 1){
		jDispMode = frmKensaku.hidDispMode.value;
		frmKensaku.hidPageIndex.value = 0;
	}else{
		jDispMode = 0;
	}
	
	//--- 設定単位の設定
	if (jDispMode == 0){ 
		if ($("input[name=rdoSettingMode]:checked").val() <= 2){
			jSetteiTani = 1;
		}else{
			jSetteiTani = 2;
		}
	}else{
		if ($("input[name=rdoSettingMode_Hasu]:checked").val() == 1){
			jSetteiTani = 3;
		}else{
			jSetteiTani = 1;
		}
	}
	
	// ■入力チェックを実施
	//--- 複写登録用（複数選択、選択なし不可）
	if (jBtnMode == 2){
		if (!asjCopyCheck(jDispMode,jSetteiTani)){
			return false;
		}
	}
	//--- FCｵｰﾅｰ/店舗が1件も選択されていない場合、エラー
	switch (jSetteiTani){
	case 1:
		var jSelFCOwner = asjGetMultipleValue(frmKensaku.selFCOwnerList);
		if (jSelFCOwner == ""){
			asToggleDivKensaku(true);
			alert(cfReplaceMessage(MSG_ERR001, 'FCｵｰﾅｰ'));
			return false;
		}
		break;
	case 2:
		var jSelTenpo = asjGetMultipleValue(frmKensaku.selTenpoList);
		if (jSelTenpo == ""){
			asToggleDivKensaku(true);
			alert(cfReplaceMessage(MSG_ERR001, '店舗'));
			return false;
		}
		break;
	}
	//--- ﾃｷｽﾄ入力項目
	if (jDispMode == 0){ 
		//--- 食材ｺｰﾄﾞ
		if (!asCheckFromTo(frmKensaku.txtSyokuzaiCD_From,frmKensaku.txtSyokuzaiCD_To)){return false};
		//--- 食材名称
		if (!asCheck(frmKensaku.txtSyokuzaiName,"食材名称",false,false,false,true,true,false)){return false};
	}
	
	
	if(jBtnMode == 1){
		// 表示制御 - ボタン、検索条件エリアを非表示に
		asjSetImgKensakuDisplay(0);		// 検索実行ボタン
		asjSetImgCopyDisplay(0);		// 複写登録ﾎﾞﾀﾝ
		asjSetImgFractionDisplay(0);	// 端数設定ﾎﾞﾀﾝ
		asjSetImgPriceDisplay(0);		// 価格設定ﾎﾞﾀﾝ
	}

	// 検索条件のｸｯｷｰ保存
	asjSetCookie(jDispMode);	

	if (jDispMode == 0){
		if (frmKensaku.hidSetteiTani.value <= 2){
			jSetteiTani = 1;
		}else{
			jSetteiTani = 2;
		}
	}else{
		if (frmKensaku.hidSetteiTani.value == 1){
			jSetteiTani = 3;
		}else{
			jSetteiTani = 1;
		}
	}
	
	// Ajax処理開始（検索実行）
	asjExecute(jBtnMode, 1, jSetteiTani);
 }
 
// ==========================================
// 機能概要: 検索処理実行(ﾍﾟｰｼﾞ遷移時)
// ==========================================
 function asjPrepareExecuteForPageMove(){
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ﾎﾞﾀﾝ
	asjSetImgCopyDisplay(0);	 // 複写登録ﾎﾞﾀﾝ
	asjSetImgFractionDisplay(0); // 端数設定ﾎﾞﾀﾝ
	asjSetImgPriceDisplay(0);	 // 価格設定ﾎﾞﾀﾝ
	
	// Ajax処理開始
	asjExecute(1, 1, 1);
 }
 
// ================================================================
// 機能概要: 入力チェック(FCｵｰﾅｰ/店舗選択) 複写登録押下時
// ================================================================
function asjCopyCheck(jDispMode,jSetteiTani)
{

	//--- FCｵｰﾅｰ/店舗名ﾏﾙﾁｾﾚｸﾄ選択ﾁｪｯｸ
	if (jSetteiTani == 1){
		if(!asjMultipleSelectCheck(frmKensaku.selFCOwnerList,'FCｵｰﾅｰ')){
			return false;
		}
	}else{
		if(!asjMultipleSelectCheck(frmKensaku.selTenpoList,'店舗')){
			return false;
		}
	}
	return true;
}
// ==========================================
// 機能概要: ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽ選択ﾁｪｯｸ
// ==========================================
function asjMultipleSelectCheck(vObject,jStr){

	var jLength = vObject.length;
	var jCnt	= 0;

	if (jLength > 0){
	
		if (vObject[0].selected == true){
			//--- 選択無しNG
			asToggleDivKensaku(true);
			alert(jStr+"が「選択なし」の場合、複写登録はできません。");
			return false;
		}

		for (var jIdx=0; jIdx < jLength; jIdx++){
	
			if (vObject[jIdx].selected == true){
				//--- 選択されている
				jCnt = jCnt + 1;
				if (jCnt > 1){
					asToggleDivKensaku(true);
					alert(jStr+"が複数選択されている場合、複写登録はできません。");
					return false;
				}
			}
		}
	}else{

		alert(cfReplaceMessage(MSG_ERR001, jStr));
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

//=================================================
// 入力チェック
//=================================================
function asCheck(textBox,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku) {

    //全角文字から半角文字へ変換
    if (ToHankaku) {
        csFuncToHankaku(textBox)
    }
	//SQL文チェック(禁則文字チェック)
    if (chkSQL) {
	    csFuncChkSQL(textBox)
    }
    //必須チェック
    if (chkIsBlank) {
        if (!csFuncIsBlank(textBox,Name)){return false};    
    }
	//全角チェック
    if (chkZenkaku) {
	    if (!csFuncChkZenkaku(textBox)){return false};
    }
	//数値チェック
    if (chkIsNumeric) {
	    if (!csFuncIsNumeric(textBox)){return false};
    }
	//桁数チェック
    if (chkLength) {
	    if (!csFuncChkLength(textBox,textBox.maxLength)){return false};
    }
    
    return true;
}

//=================================================
// 入力チェック(FromTo)
//=================================================
function asCheckFromTo(textBoxFrom,textBoxTo) {

	//From
	if (!asCheck(textBoxFrom,"",false,false,false,false,true,true)){return false};
	
	//To
	if (!asCheck(textBoxTo,"",false,false,false,false,false,true)){return false};

	// 大小比較チェック
//    if (!csFuncNumcompare(textBoxFrom,textBoxTo)) {return false};
    
    return true;
}

// ==========================================
// 機能概要: 明細表示処理実行
// ==========================================
 function asjExecute(jBtnMode, jWkCreateFlg, jSetteiTaniFlg){
//--- jBtnMode　		1:検索実行、2:複写登録
//--- jSetteiTaniFlg	設定単位（1:FC単位、2:店舗単位、3:企業単位）
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	if(jBtnMode == 1){

		//検索条件非表示
		$("#divKensaku").hide();
	
		//出力条件ボタン制御
		$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
		$("#idSearchLayer").attr("alt","出力条件を表示します");
	
		//明細画面をｸﾘｱ
		$("#divMeisai").html('');
			
		$("#divMeisai").load
			(  "../tmfg20/meisai.asp"
			, {
				 hidDispMode		: frmKensaku.hidDispMode.value
				,hidStartingMode	: frmKensaku.hidStartingMode.value
				,hidSetteiTaniFlg	: jSetteiTaniFlg
				,hidapstrKitenDay	: frmKensaku.hidapstrKitenDay.value
				,hidPageIndex		: frmKensaku.hidPageIndex.value
				
				,hidHyojiKensu		: frmKensaku.hidHyojiKensu.value
				,hidSetteiTani		: frmKensaku.hidSetteiTani.value
				,hidSelFCOwner		: frmKensaku.hidSelFCOwner.value
				,hidSelTenpo		: frmKensaku.hidSelTenpo.value
				,hidSelShiire		: frmKensaku.hidSelShiire.value
				,hidSelDaiBunrui	: frmKensaku.hidSelDaiBunrui.value
				,hidSyokuzaiCd_From	: frmKensaku.hidSyokuzaiCd_From.value
				,hidSyokuzaiCd_To	: frmKensaku.hidSyokuzaiCd_To.value
				,hidSyokuzaiName	: EscapeSJIS(frmKensaku.hidSyokuzaiName.value)
				,hidDataViewFlg		: frmKensaku.hidDataViewFlg.value
				,hidChkDaiBunrui	: frmKensaku.hidChkDaiBunrui.value
				,hidChkSyokuzai		: frmKensaku.hidChkSyokuzai.value
				,hidChkToriatukai	: frmKensaku.hidChkToriatukai.value
			  }
			, function(text, status) {
				asjExecute_CallBack(text, status);
			  }
			);
		}else{

		//複写登録画面をｸﾘｱ
		$("#divCopy").html('');
			
		$("#divCopy").load
			(  "../tmfg20/Copy.asp"
			, {
				 hidDispMode		: frmKensaku.hidDispMode.value
				,hidSetteiTaniFlg	: jSetteiTaniFlg
				,hidapstrKitenDay	: frmKensaku.hidapstrKitenDay.value
				
				,hidDispMode		: frmKensaku.hidDispMode.value
				,hidSetteiTani		: frmKensaku.hidSetteiTani.value
				,hidSelFCOwner		: frmKensaku.hidSelFCOwner.value
				,hidSelTenpo		: frmKensaku.hidSelTenpo.value
				,hidChkToriatukai	: frmKensaku.hidChkToriatukai.value
			  }
			, function(text, status) {
				asjExecute_CallBack(text, status);
				cfOpenPopup("divCopy");
			  }
			);
	}
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　}
	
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
	asjSetImgKensakuDisplay(1);  // 検索実行ﾎﾞﾀﾝ
	asjSetImgCopyDisplay(1);	 // 複写登録ﾎﾞﾀﾝ
	asjSetImgFractionDisplay(1); // 端数設定ﾎﾞﾀﾝ
	asjSetImgPriceDisplay(1);	 // 価格設定ﾎﾞﾀﾝ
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

	if(frmKensaku.hidStartingMode.value == 1){
	    asjPrepareExecuteForPageMove();
	}	
}

-->
</script>
<%
End Sub
%>