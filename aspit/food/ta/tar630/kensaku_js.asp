<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 11.6.16 新規作成 by 佐藤
'*			　    : Rev 11.8.10 画面遷移処理追加 by 田坂
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.6.16 新規作成 by 佐藤
'*			　: Rev 11.8.10 画面遷移処理追加 by 田坂
'*            : Rev 12.5.11 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
%>
<script Language="JavaScript">
<!--

// ==========================================
// 機能概要: title部ｺﾏﾝﾄﾞﾎﾞﾀﾝ押下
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
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){


	// 入力チェックを実施
	if (!afNyuryokuChk()){
		return false;
	}

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);	// 条件指定
	asjSetImgKensakuDisplay(0);	// 検索実行ボタン
	asjSetImgPrevDisplay(0);	// プレビューボタン
	$("#imgDetail").hide();		// 詳細分析ボタン
	asjSetImgPdfSetDisplay(0);  // 帳票設定ボタン
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();

	
	// 処理開始
	//asjExecute(jBtnMode, 0);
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
	  
	var jYearF = '';			// 対象期間FROM(年)
	var jMonthF = '';			// 対象期間FROM(月)
	
	var jMenuGrpList = '0';		// メニューグループ
	var jTenpoTani = '';		// 出力区分(地区別、業態別、店舗別、総合計)
	var jJoken = '';			// 出力区分(金額、数量)
	var jMeisaiTenpo = '0';		// 検索条件(店舗)
	var jMeisaiData = '0';		// 検索条件(業態、地区)
	var jTyohyoKbn = '';		// 帳票区分(店舗明細、地区計(業態計))
	var jTenpoCd = '';			// 検索対象店舗CD
	var jWkCreateDate = '';		// ワーク作成日付
	var jselKigyoList


	// 検索条件を設定する
	if(frmKensaku.selTaisyoY){jYearF = frmKensaku.selTaisyoY.value;} // 対象年(FROM)
	if(frmKensaku.selTaisyoM){jMonthF = frmKensaku.selTaisyoM.value;} // 対象月(FROM)


	// 本部ログイン時のみ項目を表示
	if (frmKensaku.hidTenpoKbn.value == "1"){
		jTenpoTani = $("input[name=rdoTenpoTani]:checked").val(); // 出力区分
		
		// (出力区分が総合計以外の場合のみ設定)
		if(jTenpoTani < 4){
			// 明細(地区・業態・店舗)
			if(jTenpoTani == 1){jMeisaiData = asjGetMultipleValue(frmKensaku.selChiku);}
			if(jTenpoTani == 2){jMeisaiData = asjGetMultipleValue(frmKensaku.selGyotai);}
			if(jTenpoTani == 3){
				jMeisaiData  = asjGetMultipleValue(frmKensaku.selTenpo);
				jMeisaiTenpo = asjGetMultipleValue(frmKensaku.selTenpo);
			}
		}
		
		// 帳票区分(出力区分=地区別・業態別の場合のみ設定)
		if(jTenpoTani < 3){
			if(jTenpoTani == 1){jTyohyoKbn = $("input[name=rdoListTiku]:checked").val();}
			if(jTenpoTani == 2){jTyohyoKbn = $("input[name=rdoListGyotai]:checked").val();}
		}
	}else{
		// 店舗ログイン時
		jTenpoTani = frmKensaku.rdoTenpoTani.value;
		jMeisaiData = frmKensaku.selTenpo.value;
		jMeisaiTenpo = frmKensaku.selTenpo.value;
		jTyohyoKbn = frmKensaku.rdoList.value; //とりあえず
		
	}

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
	
	// Ajax処理実行  timeoutの設定は3分 rdoMenuName
	$.ajaxSetup({timeout:180000, type:"GET"});
        
        
	jLoad = "#divMeisai";
	
	if(jBtnMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}

 	if ($("input[name=nextSearchExecuteFlg]").val() != "1"){
 	//画面遷移でない場合
 		jMenuGrpList = frmKensaku.selMenuGrpList.value;

		switch ("<%= Session("PROCID") %>") {
		case "<%= P_CON_PROGRAM_ID_SVR %>":
			jselKigyoList = 0;
			break;
		default:
		    jselKigyoList = frmKensaku.selKigyoList.value;
		}
	}else{
	//画面遷移時
		//メニューグループ
		if ($("#idSelect_MenuGroup_InitValue").val() != ""){
			jMenuGrpList = $("#idSelect_MenuGroup_InitValue").val();
		}

		//企業コード設定
 		jselKigyoList = $("#idSelect_Kigyo_InitValue").val();

		//出力区分
		switch ($("input[name=rdoTenpoTani]:checked").val()) {
		case "1":	//地区
			jMeisaiData = $("#idSelect_Chiku_InitValue").val();
			break;
		case "2":	//業態
			jMeisaiData = $("#idSelect_Gyotai_InitValue").val();
			break;
		case "3":	//店舗
			jMeisaiTenpo = $("#idSelect_Tenpo_InitValue").val();
			break;
		}

		//明細部分の店舗セレクトボックス設定用
		if(jWkCreateFlg != 0){
			jTenpoCd = $("#hidselTenpo_meisai").val();
		}

		$("input[name=nextSearchExecuteFlg]").val("0");
	}
       
    $(jLoad).load
	(  "../tar630/crw.asp"
	 , {
		TaisyoFrom_Year		: jYearF
	   ,TaisyoFrom_Month    : jMonthF
	   ,selKigyoList        : jselKigyoList
	   ,txtMenuCode_From    : frmKensaku.txtMenuCode_From.value
	   ,txtMenuCode_To      : frmKensaku.txtMenuCode_To.value
	   ,txtMenuName			: EscapeSJIS($("#txtMenuName").val())
	   ,selMenuGrpList		: String(jMenuGrpList)
	   ,txtMenuBmnCode_From	: frmKensaku.txtMenuBmnCode_From.value
	   ,txtMenuBmnCode_To	: frmKensaku.txtMenuBmnCode_To.value
	   ,txtMenuBmnName		: EscapeSJIS($("#txtMenuBmnName").val())
	   ,rdoJoken			: $("input[name=rdoJoken]:checked").val()
	   ,rdoMenuName			: $("input[name=rdoMenuName]:checked").val()
	   ,rdoMenuBmnName		: $("input[name=rdoMenuBmnName]:checked").val()
	   ,rdoTenpoTani        : jTenpoTani
	   ,selMeisaiList       : jMeisaiData
	   ,selTenpoList		: jMeisaiTenpo 
	   ,rdoList             : jTyohyoKbn
	   ,dispMode            : jBtnMode
	   ,chkMenuBmn          : $("input[name=chkMenuBmn]:checked").val()
	   ,chkMenuGrp          : $("input[name=chkMenuGrp]:checked").val()
	   ,chkMenu				: $("input[name=chkMenu]:checked").val()
	   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
	   ,wkCreateFlg         : jWkCreateFlg
	   ,searchTenpoCd       : jTenpoCd
	   ,wkCreateDate        : jWkCreateDate
	   ,addJyokenTenpo      : jAddTenpo
	   ,rdoMenuCode			: $("input[name=rdoMenuCode]:checked").val()
	   ,rdoMenuBmnCode		: $("input[name=rdoMenuBmnCode]:checked").val()
	   ,hidBaseDate         : frmKensaku.hidBaseDate.value
	   ,hidPage				: csGetCookie('hidPage')
	   ,hidDate				: csGetCookie('hidDate')
	   ,hidTime				: csGetCookie('hidTime')
       }
           
     , function(text, status) {asjExecute_CallBack(text, status);}
    );    
   
        

}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status) {

	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
	    return;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	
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
	asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
	$("#imgDetail").show();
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
	jHtml = jHtml + '			<font color="red"><strong><%=MSG_ERR001%></strong></font>'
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

	csSetCookie("MenuGrp",$("input[name=chkMenuGrp]:checked").val());				
	csSetCookie("MenuBmn",$("input[name=chkMenuBmn]:checked").val());				
	csSetCookie("MenuCD",$("input[name=chkMenu]:checked").val());					
	
	csSetCookie("rdoShuturyokuKubun",$("input[name=rdoJoken]:checked").val());
	
	csSetCookie("RdoMenuName",$("input[name=rdoMenuName]:checked").val());			//ﾒﾆｭｰ名称
	csSetCookie("RdoMenuCode",$("input[name=rdoMenuCode]:checked").val());			//ﾒﾆｭｰｺｰﾄﾞ

	csSetCookie("RdoMenuBmnName",$("input[name=rdoMenuBmnName]:checked").val());	//ﾒﾆｭｰ部門名称
	csSetCookie("RdoMenuBmnCode",$("input[name=rdoMenuBmnCode]:checked").val());	//ﾒﾆｭｰ部門ｺｰﾄﾞ

	
	if(frmKensaku.hidTenpoKbn.value == "1"){ 
		csSetCookie("RdoKbn",$("input[name=rdoTenpoTani]:checked").val());			// 出力区分(本部ログイン時のみ)
	}	

}


// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(xKbn){
	var jVal;


	// ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	jVal = csGetCookie("MenuGrp");

	if (jVal == "1" | jVal == ''){
		frmKensaku.chkMenuGrp.checked = true;
	}else{
		frmKensaku.chkMenuGrp.checked = false;
	}	


	// ﾒﾆｭｰ部門
	jVal = csGetCookie("MenuBmn");

	if (jVal == "1" | jVal == ''){
		frmKensaku.chkMenuBmn.checked = true;
	}else{
		frmKensaku.chkMenuBmn.checked = false;
	}	

	// ﾒﾆｭｰCD
	jVal = csGetCookie("MenuCD");
	if (jVal == "1" | jVal == ''){
		frmKensaku.chkMenu.checked = true;
	}else{
		frmKensaku.chkMenu.checked = false;
	}	
	
	//出力区分(金額/数量)
	jVal = csGetCookie("rdoShuturyokuKubun");
	if (jVal == ''){jVal=1;}
	document.frmKensaku.rdoJoken[jVal-1].checked = true;

	//ﾒﾆｭｰ部門名称
	jVal = csGetCookie("RdoMenuBmnName");
	if (jVal == ''){jVal=1;}
	document.frmKensaku.rdoMenuBmnName[jVal-1].checked = true;	
	
	//ﾒﾆｭｰ部門ｺｰﾄﾞ
	jVal = csGetCookie("RdoMenuBmnCode");
	if (jVal == ''){jVal=2;}
	document.frmKensaku.rdoMenuBmnCode[jVal-1].checked = true;
	asMenuCdChange(jVal-1,'txtMenuBmnCode_To');

	
	//ﾒﾆｭｰ名称
	jVal = csGetCookie("RdoMenuName");
	if (jVal == ''){jVal=1;}
	document.frmKensaku.rdoMenuName[jVal-1].checked = true;	
	
	//ﾒﾆｭｰｺｰﾄﾞ
	jVal = csGetCookie("RdoMenuCode");
	if (jVal == ''){jVal=2;}
	document.frmKensaku.rdoMenuCode[jVal-1].checked = true;
	asMenuCdChange(jVal-1,'txtMenuCode_To');
	
		
	if(frmKensaku.hidTenpoKbn.value == "1"){ 
		//出力区分(地区別/業態別/店舗別/総合計)
		jVal = csGetCookie("RdoKbn");
		if (jVal == ''){jVal=1;}
		document.frmKensaku.rdoTenpoTani[jVal-1].checked = true;
				
		// 検索条件切替
		if(jVal == 4){
			
			// 総合計の場合は、地区ﾘｽﾄを非活性状態で表示
			document.getElementById('areaGyotai').style.display = "none";
			document.getElementById('areaTenpo').style.display = "none";
			document.getElementById('areaTiku').style.display = "block";
	
			frmKensaku.rdoListTiku[0].disabled =true;
			frmKensaku.rdoListTiku[1].disabled =true;
					
		} else {
			// 項目の制御
			asKbnChange(jVal-1);
		} 
		
	}

	
}
 
// ==========================================
// 機能概要: 入力チェック
// ==========================================

function afNyuryokuChk()
{

<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncIsNumeric %>     //数値チェック
<%	Call csFuncChkLength %>     //桁数チェック
<%	Call csFuncNumcompare %>    //数値大小比較チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncChkZenkaku %>    //全角チェック
<%	Call csFuncChkSQL %>        //SQL文チェック(禁則文字チェック)

var xSysYear = document.frmKensaku.selTaisyoY.value;

	//年の入力チェック
	if (!csFuncIsBlank(frmKensaku.selTaisyoY, '対象期間')){ return false; }
	
	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.selTaisyoY);
	
	//年の数値チェック
	if (!csFuncIsNumeric(frmKensaku.selTaisyoY, '対象期間')){ return false; }


	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 9999;
	
	if (xSysYear < J_MIN_YEAR){
		frmKensaku.selTaisyoY.focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < xSysYear){
		frmKensaku.selTaisyoY.focus();
		alert(MSG_ERR012);
		return false;
	}


	//全角文字から半角文字へ変換
	csFuncToHankaku(frmKensaku.txtMenuBmnCode_To);
	csFuncToHankaku(frmKensaku.txtMenuBmnCode_To);

	csFuncToHankaku(frmKensaku.txtMenuCode_From);
	csFuncToHankaku(frmKensaku.txtMenuCode_To);

	
	//ﾒﾆｭｰ部門ｺｰﾄﾞのマイナスチェック
	<% csMinusChk "document.frmKensaku.txtMenuBmnCode_From" %>	
	<% csMinusChk "document.frmKensaku.txtMenuBmnCode_To" %>	
	
	
	//ﾒﾆｭｰ部門ｺｰﾄﾞの数値チェック
	if (!csFuncIsNumeric(frmKensaku.txtMenuBmnCode_From, 'ﾒﾆｭｰ部門ｺｰﾄﾞ(FROM)')){ return false; }
	if (!csFuncIsNumeric(frmKensaku.txtMenuBmnCode_To, 'ﾒﾆｭｰ部門ｺｰﾄﾞ(TO)')){ return false; }

	//ﾒﾆｭｰ部門ｺｰﾄﾞのマイナスチェック
	<% csMinusChk "document.frmKensaku.txtMenuCode_From" %>	
	<% csMinusChk "document.frmKensaku.txtMenuCode_To" %>	

	//全角から半角へ変更(txtMenuCode_From)
	<% csToHankaku "document.frmKensaku.txtMenuCode_From" %>
	if (document.frmKensaku.txtMenuCode_From.value != ""){
		<% csChkMenuCd "document.frmKensaku.txtMenuCode_From","ﾒﾆｭｰｺｰﾄﾞ(FROM)" %>
	}
	//to
	//全角から半角へ変更(txtMenuCode_To)
	<% csToHankaku "document.frmKensaku.txtMenuCode_To" %>
	if (document.frmKensaku.txtMenuCode_To.value != ""){
		<% csChkMenuCd "document.frmKensaku.txtMenuCode_To","ﾒﾆｭｰｺｰﾄﾞ(TO)" %>
	}

	//ﾒﾆｭｰ部門ｺｰﾄﾞの大小チェック
	if (!csFuncNumcompare(frmKensaku.txtMenuBmnCode_From,frmKensaku.txtMenuBmnCode_To)) {return false};

	//ﾒﾆｭｰｺｰﾄﾞの大小チェック
	//if (!csFuncNumcompare(frmKensaku.txtMenuCode_From,frmKensaku.txtMenuCode_To)) {return false};
	//from<to
	//if ((document.frmKensaku.txtMenuCode_From.value > document.frmKensaku.txtMenuCode_To.value) && (document.frmKensaku.txtMenuCode_To.value != "")){
	//	alert("ﾒﾆｭｰCDの範囲指定が誤っています");return false;}
	//from
	//全角から半角へ変更(txtMenuCode_From)
	<% csToHankaku "document.frmKensaku.txtMenuCode_From" %>
	if (document.frmKensaku.txtMenuCode_From.value != ""){
		<% csChkMenuCd "document.frmKensaku.txtMenuCode_From","コード検索(From)" %>
	}
	//to
	//全角から半角へ変更(txtMenuCode_To)
	<% csToHankaku "document.frmKensaku.txtMenuCode_To" %>
	if (document.frmKensaku.txtMenuCode_To.value != ""){
		<% csChkMenuCd "document.frmKensaku.txtMenuCode_To","コード検索(To)" %>
	}
	//from<to
	if ((document.frmKensaku.txtMenuCode_From.value > document.frmKensaku.txtMenuCode_To.value) && (document.frmKensaku.txtMenuCode_To.value != "")){
		document.frmKensaku.txtMenuCode_From.focus();
		alert("ﾒﾆｭｰCDの範囲指定が誤っています");return false;}


	//ﾒﾆｭｰ部門名称の禁則文字チェック
	csFuncChkSQL(frmKensaku.txtMenuBmnName)

	
	//ﾒﾆｭｰ名称の禁則文字チェック
	csFuncChkSQL(frmKensaku.txtMenuName)

	//出力単位の未選択チェック
	if (document.frmKensaku.chkMenuGrp.checked==false){
		if (document.frmKensaku.chkMenuBmn.checked==false){
			if (document.frmKensaku.chkMenu.checked==false){
				//出力単位を選択してください
				alert(cfReplaceMessage(MSG_ERR001, '出力単位'));
				return false;	
			}
		}
	}
	
	var xTenpoTani = $("input[name=rdoTenpoTani]:checked").val();

	if (xTenpoTani == 1){
	//地区名称の未選択チェック
		if (document.frmKensaku.selChiku.value == "" ){
			//地区名を選択してください
			alert(cfReplaceMessage(MSG_ERR001, '地区名'));
			return false;
		}
	}else if (xTenpoTani == 2){
	//業態名称の未選択チェック
		if (document.frmKensaku.selGyotai.value == "" ){
			//業態名を選択してください
			alert(cfReplaceMessage(MSG_ERR001, '業態名'));
			return false;
		}


	}else if (xTenpoTani == 3){
	//店舗名の未選択チェック
		if (document.frmKensaku.selTenpo.value == "" ){
			//店舗名を選択してください
			alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
			return false;
		}
	}
	
		
	return true;
}

	
// ==========================================
// 機能概要: 出力区分による検索条件切替
// ==========================================
function asKbnChange(jFlg){
	
	// 項目のdisabled解除
	asItemDisabledRelease();
	
	
	switch(jFlg){
	//地区選択時
	case 0:		
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display = "block";
		document.getElementById('areaGyotai').style.display = "none";
		document.getElementById('areaTenpo').style.display = "none";
		
		frmKensaku.hidSentakuKbn.value=jFlg+1;
		return true;
		
	//業態選択時
	case 1:
	
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display = "none";
		document.getElementById('areaGyotai').style.display = "block";
		document.getElementById('areaTenpo').style.display = "none";
		
		frmKensaku.hidSentakuKbn.value=jFlg+1;
		return true;
	//店舗選択時
	case 2:
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display = "none";
		document.getElementById('areaGyotai').style.display = "none";
		document.getElementById('areaTenpo').style.display = "block";
		$(".TenpoSearchAreaOpener").attr("disabled",false);
		
		frmKensaku.hidSentakuKbn.value=jFlg+1;
	
		return true;
	//総合計選択時
	case 3:
		if(frmKensaku.hidSentakuKbn.value==3){
			//店舗選択不可
			frmKensaku.selTenpo.value ="0";
			frmKensaku.selTenpo.disabled = true;
			$(".TenpoSearchAreaOpener").attr("disabled",true);
			
		}else if(frmKensaku.hidSentakuKbn.value<3){
			if(frmKensaku.hidSentakuKbn.value == 1){
				frmKensaku.selChiku.disabled = true;
			} else {
				frmKensaku.selGyotai.disabled = true;
			}
			
			//帳票選択を押下不可に
			if(frmKensaku.hidSentakuKbn.value==1){
				frmKensaku.rdoListTiku[0].disabled =true;
				frmKensaku.rdoListTiku[1].disabled =true;
			}else{
				frmKensaku.rdoListGyotai[0].disabled =true;
				frmKensaku.rdoListGyotai[1].disabled =true;
			}
		}
		frmKensaku.hidSentakuKbn.value= eval(frmKensaku.hidSentakuKbn.value) + jFlg + 1;
		return true;

	}
}

// ==========================================
// 機能概要: ﾒﾆｭｰ部門CD,ﾒﾆｭｰCDのdisabled制御解除
// ==========================================
function asMenuCdChange(jFlg, jtxtNm){
		
	if (jFlg == 0) {
	//値選択
		$("#" + jtxtNm).attr("disabled","disabled");
		$("#" + jtxtNm).addClass("txtDisabled");
		$("#" + jtxtNm).val('');
	} else {
	//
	//範囲選択
		$("#" + jtxtNm).removeAttr("disabled");
		$("#" + jtxtNm).removeClass("txtDisabled");
	}	
		
}


// ==========================================
// 機能概要: 項目のdisabled制御解除
// ==========================================
function asItemDisabledRelease(){

	frmKensaku.selTenpo.disabled = false;
	frmKensaku.selChiku.disabled = false;
	frmKensaku.selGyotai.disabled = false;
	
	//帳票選択のdisabled解除
	frmKensaku.rdoListTiku[0].disabled =false;
	frmKensaku.rdoListTiku[1].disabled =false;
	frmKensaku.rdoListGyotai[0].disabled =false;
	frmKensaku.rdoListGyotai[1].disabled =false;
	
	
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
// 機能概要: 検索処理実行(ﾍﾟｰｼﾞ遷移時)
// ==========================================
function asjPrepareExecuteForPageMove(){

	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetKensakuDisplay(0);		// 条件指定
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// Ajax処理開始
	asjExecute(1, 1, 1);
}
-->
</script>
<%
End Sub
%>

