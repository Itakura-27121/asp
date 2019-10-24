<!-- crw_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : crw_js.asp
'*  機能概要　　　: 明細画面用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.16 新規作成 by 佐藤
'*			　	  : Rev 11.8.10 画面遷移処理追加 by 田坂
'*				  : Rev 12.11.16 iOS6,Android4対応 by 高木
'************************************************************************
%>

<%
Sub asCreateJavascriptForMeisai()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForMeisai() 
'*  機能概要　: 明細画面用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*			　: Rev 11.8.10 画面遷移処理追加 by 田坂
'*			  : Rev 12.11.16 iOS6,Android4対応 by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: 画面遷移リンク押下
// ==========================================
function asjLinkOnClick(jURL,jAddMonth){
    var kensakudata = new Array();
	var backflg;
	var count;

	//対象期間年月でDateオブジェクト作成
	var jToDate = new Date($("#hidselTaisyoY").val(),$("#hidselTaisyoM").val()-1,1);

    if(jAddMonth !== ''){
		if(jAddMonth != 'goukei'){
			jToDate.setMonth( jToDate.getMonth() + jAddMonth);
			kensakudata['selFromYear']	= jToDate.getFullYear();
			kensakudata['selFromMonth']	= ("0"+String(jToDate.getMonth()+1)).slice(-2);
		}
        kensakudata['rdoDateKikan']  = 1;
    }else{
		jToDate.setMonth( jToDate.getMonth() + 11);
		kensakudata['selToYear']	= jToDate.getFullYear();
		kensakudata['selToMonth']	= ("0"+String(jToDate.getMonth()+1)).slice(-2);
        kensakudata['rdoDateKikan']  = 2;
    }
	
	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value;

	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);

	document.frmKensaku.action = jURL;
	document.frmKensaku.submit();
}

// ==========================================
// 機能概要: 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjSelMeisaiTenpoChange(jValue){
	// 選択店舗をhidden項目に格納し、検索条件とする
	frmMeisai.hidselMeisaiTenpo.value = jValue;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
}

// ==========================================
// 機能概要: 次へ/前へ押下(ﾍﾟｰｼﾞ内遷移)
// ==========================================
function asjBtnMovePage(jHoukou){
	// jHoukou:0 前へ
	// jHoukou:1 次へ
	
	var jSelIdx;
	var jValue;
	
	jSelIdx = frmMeisai.hidSelPos.value; 
	if(jHoukou == 0) {
		jSelIdx = parseInt(jSelIdx) - 1;
	} else {
		jSelIdx = parseInt(jSelIdx) + 1;
	}
	
	// 現在選択値の次(前)の値を隠し項目にセット
	jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
	frmMeisai.hidselMeisaiTenpo.value = jValue;
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);	// 条件指定
	asjSetImgKensakuDisplay(0);	// 検索実行ボタン
	asjSetImgPrevDisplay(0);	// プレビューボタン
	$("#imgDetail").hide();		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);  // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(検索実行・明細からの呼出)
	asjExecute(1, 0, 1);
}
// ==========================================
// 機能概要: PDF(全店舗)出力ボタン押下
// ==========================================
function asjOutPDFAllOnClick(){

	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含まない)
	asjExecute(2, 0, 0);
}

// ==========================================
// 機能概要: PDF(選択店舗)出力ボタン押下
// ==========================================
function asjOutPDFOnClick(){
	var jSelIdx;
	var jValue;

	// 現在選択値の値を隠し項目にセット(本部ログイン時)
	if(<%=cint(Request("tenpoKbn"))%> == 1){
	
		jSelIdx = frmMeisai.hidSelPos.value; 
		jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
	} else {
		// 店舗ログイン時は隠し項目のValue値より
		jValue = frmMeisai.selTenpoMeisai.value;
	}


//	? frmKensaku.hidselMeisaiTenpo.value = jValue;
	frmMeisai.hidselMeisaiTenpo.value = jValue;
	
	// 表示制御 - ボタンを非表示に
	asjSetImgKensakuDisplay(0);  // 検索実行ボタン
	asjSetImgPrevDisplay(0);	 // プレビューボタン
	asjSetImgPdfSetDisplay(0);   // 帳票設定ボタン
	
	// Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含む)
	asjExecute(2, 0, 1);

}

// ==========================================
// 機能概要: 検索条件のCookie保存(ﾍﾟｰｼﾞ遷移用)
// ==========================================
function asjSetCookieForPageMove(jProcessing,jTenpoIndex){
	// jProcessing:0 ページ遷移
	// jProcessing:1 検索実行

	// 検索条件のCookie保存(画面遷移用)
	// 検索条件全てを連想配列にして保存
    var kensakudata = new Array();

	switch (jProcessing) {
	case 1:
		var jKigyoCD
		var jTenpoIdx

		//企業コード設定
		switch ("<%= Session("PROCID") %>") {
		case "TAR630":
			jKigyoCD = <%= Session("Wk_ComCD") %>;
			break;
		case "TAR633":
			jKigyoCD = 0;
			break;
		default:
		    jKigyoCD = $("#idKigyoSelector").val()
		}
	
		//店舗Idx設定
		if ("<%= Cstr(Session("Wk_ComType")) %>" != "<%= CON_TENPO %>"){
			jTenpoIdx = String($("#idTenpoSelector").val());
			//地区・業態の店舗Indexが入っていたら置き換える
			if (jTenpoIndex != ""){
				jTenpoIdx = jTenpoIndex;
			}
		}else{
			jTenpoIdx = 0
		}

		// ---- 対象期間 ----
		kensakudata['KigyoCd'] = jKigyoCD;
		kensakudata['TenpoCd'] = jTenpoIdx;

		kensakudata['rdoDateJyoken']		= 2;
		kensakudata['selFromYear']			= $("#selTaisyoY").val();
		kensakudata['selFromMonth']			= ("0"+$("#selTaisyoM").val()).slice(-2);
		kensakudata['selFromYear_tar630']	= $("#selTaisyoY").val();
		kensakudata['selFromMonth_tar630']	= ("0"+$("#selTaisyoM").val()).slice(-2);
		$("#hidselTaisyoY").val(kensakudata['selFromYear']);
		$("#hidselTaisyoM").val(kensakudata['selFromMonth']);
		
		kensakudata['rdoTenpoTani']			= $("input[name=rdoTenpoTani]:checked").val();
		if (kensakudata['rdoTenpoTani']==undefined){
			kensakudata['rdoTenpoTani'] = 3;
		}
		kensakudata['selChikuList']			= $("#idChikuSelector").val();
		kensakudata['selGyotaiList']		= $("#idGyotaiSelector").val();
		kensakudata['rdoListChiku']			= $("input[name=rdoListTiku]:checked").val();
		kensakudata['rdoListGyotai']		= $("input[name=rdoListGyotai]:checked").val();
		kensakudata['rdoJoken']				= $("input[name=rdoJoken]:checked").val();
		kensakudata['idMenuGroupSelector']	= $("#idMenuGroupSelector").val();
		kensakudata['txtMenuBmnCode_From']	= $("#txtMenuBmnCode_From").val();
		kensakudata['txtMenuBmnCode_To']	= $("#txtMenuBmnCode_To").val();
		kensakudata['rdoMenuBmnCode']		= $("input[name=rdoMenuBmnCode]:checked").val();
		kensakudata['txtMenuBmnName']		= $("#txtMenuBmnName").val();
		kensakudata['rdoMenuBmnName']		= $("input[name=rdoMenuBmnName]:checked").val();
		kensakudata['txtMenuCode_From']		= $("#txtMenuCode_From").val();
		kensakudata['txtMenuCode_To']		= $("#txtMenuCode_To").val();
		kensakudata['rdoMenuCode']			= $("input[name=rdoMenuCode]:checked").val();
		kensakudata['txtMenuName']			= $("#txtMenuName").val();
		kensakudata['rdoMenuName']			= $("input[name=rdoMenuName]:checked").val();
		kensakudata['chkMenuGrp']			= $("#chkMenuGrp").attr('checked');
		kensakudata['chkMenuBmn']			= $("#chkMenuBmn").attr('checked');
		kensakudata['chkMenu']				= $("#chkMenu").attr('checked');

		asjSetCookieMeisaiSelect(kensakudata);

		// ﾄﾞﾘﾙﾀﾞｳﾝ用項目
		kensakudata['hidDispCount'] = frmKensaku.hidDispCount.value;
		kensakudata['hidCookieCount'] = frmKensaku.hidCookieCount.value;
		kensakudata['hidBackflg'] = frmKensaku.hidBackflg.value;
		kensakudata['hidKensakuOn'] = frmKensaku.hidKensakuOn.value;
		kensakudata['hidSeniMot'] = frmKensaku.hidSeniMot.value;
    
		// 次画面での検索実行ﾌﾗｸﾞ
		kensakudata['nextSearchExecuteFlg'] = 1;
		break;
	case 0:
		asjSetCookieMeisaiSelect(kensakudata);
		break;
	}
	
	var backflg;
	var count;
	
	backflg = frmKensaku.hidBackflg.value;
    count = frmKensaku.hidCookieCount.value;

	// 検索条件のCookie保存
    csSetCookieDdown(kensakudata,backflg,count);
}
function ZeroSuppress(jValue) {
	return jValue.replace(/^0+([0-9]+.*)/, "$1");
}

function asjSetCookieMeisaiSelect(kensakudata) {
		var jTenpoCD

		if ($("#selTenpo_meisai").is(':visible')){
			jTenpoCD = $("#selTenpo_meisai option:selected").val()
		}else{
			jTenpoCD = $("#selTenpo_meisai").val()
		}
		kensakudata['MeisaiselKigyo']  = ZeroSuppress(jTenpoCD.substring(0,8));
		kensakudata['MeisaiselTenpo']  = ZeroSuppress(jTenpoCD.substring(8));
}
-->
</script>
<%
End Sub
%>