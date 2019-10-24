<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.4.10 新規作成 by 佐藤
'*  　　　　　　  : Rev 15.8.21 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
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
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>");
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
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
})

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
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){

	// 入力チェックを実施 
	if (!afTaisyobiChk()){
		return false;
	}

	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// 処理開始
	// 店舗CDを検索条件に含めるか否か
	if(jBtnMode == 1){
		// 検索実行時、店舗CDを条件に含める
		asjExecute(jBtnMode, 1, 1);
	} else {
		// プレビュー押下時、店舗CDを条件に含めない
		asjExecute(jBtnMode, 1, 0);
	}

 }
 
 
 /***
 * 機能概要:: 明細表示処理実行
 ***/
 function asjExecute(jBtnMode, jWkCreateFlg, jAddTenpo){
	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー
	
	// jWkCreateFlg:0 ････ Wkを作成しない
	// jWkCreateFlg:1 ････ Wkを作成する 

	// jAddTenpo:0 ････ 検索条件に店舗CDを含めない
	// jAddTenpo:1 ････ 検索条件に店舗CDを含める	

	
	var jMeisaiTenpo = '0';		// 検索条件(店舗)
	var jTenpoCd = '';			// 検索対象店舗CD

	var jWkCreateDate = '';		// ワーク作成日付
	
	var jDispHeader = '';		// 表示期間

	// 本部ログイン時のみ項目を表示 hidSelTenpo
	jMeisaiTenpo = frmKensaku.hidSelTenpo.value;


	// Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
	if(jWkCreateFlg == 0){
		jTenpoCd = frmMeisai.hidselMeisaiTenpo.value;
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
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
        
	jLoad = "#divMeisai";
	
	if(jBtnMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}
	
	//検索条件非表示
    $("#divKensaku").hide();
    
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	

        $(jLoad).load
		(  "../ter090/crw.asp"
		 , {
			Taisho_Year			: frmKensaku.Taisho_Year.value
		   ,Taisho_Month		: frmKensaku.Taisho_Month.value
		   ,selKigyoList		: frmKensaku.selKigyoList.value
		   ,selTenpoList		: jMeisaiTenpo
		   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
 		   ,wkCreateFlg         : jWkCreateFlg
 		   ,wkCreateDate        : jWkCreateDate
  		   ,dispMode            : jBtnMode
  		   ,addJyokenTenpo      : jAddTenpo
		   ,searchTenpoCd       : jTenpoCd
		   ,hidBaseDate         : frmKensaku.hidBaseDate.value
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
	jHtml = jHtml + '			<span style="color: red; font-weight: bold;">処理がタイムアウトになりましたa<br>時間をおいて再度実行してください</strong></span>'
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
	
	// 検索条件Cookie保存用hidden項目への値セット
	asjSethidItemsForSearch();	

}


// ==========================================
// 機能概要: 検索条件用隠し項目設定
// ==========================================

function asjSethidItemsForSearch(){


	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpo);   // 選択店舗
	 	
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
		
	}
	
	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');
}


// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================

function asjLoadCookie(){
	
	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
	//店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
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


var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;

	//管理者の場合の年のチェック
	if (frmKensaku.Taisho_Year.value < J_MIN_YEAR){
		frmKensaku.Taisho_Year.focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < frmKensaku.Taisho_Year.value){
		frmKensaku.Taisho_Year.focus();
		alert(MSG_ERR012);
		return false;
	}
	

	//年の入力チェック
	if (!csFuncIsBlank(frmKensaku.Taisho_Year, '年月')){ return false; }
	
	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.Taisho_Year);
	
	//年の数値チェック
	if (!csFuncIsNumeric(frmKensaku.Taisho_Year, '年月')){ return false; }
	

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

// ==========================================
// 機能概要: Body onload時処理
// ==========================================
function asjOnLoad(vErrCd)
{
	// 初期表示にエラーが発生している場合、
	// コマンドボタンや出力条件指定ボタンを非表示にする
	
	if (vErrCd != 0) {
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝ表示制御
		asjSetImgKensakuDisplay(0);
		asjSetImgPrevDisplay(0);
		asjSetImgPdfSetDisplay(0);
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
	}
}
-->
</script>
<%
End Sub
%>

