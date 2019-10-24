<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 13.4.25 新規作成 by 佐藤
'*          　	  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　    : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 13.4.25 新規作成 by 佐藤
'*          　: Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　: Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
%>
<script Language="JavaScript">
<!--
var apTargetDateFrom;
var apTargetDateTo;

$(function () {

    <% If Trim(CStr(Session("ComType"))) = 1 Then %>
    apTargetDateFrom = cfCreateDateObj("dateTargetDateFrom", "対象期間(From)","","","",100,100);
    apTargetDateTo = cfCreateDateObj("dateTargetDateTo", "対象期間(To)","","","",100,100);
    <% Else %>
    apTargetDateFrom = cfCreateDateObj("dateTargetDateFrom", "対象期間(From)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
    apTargetDateTo = cfCreateDateObj("dateTargetDateTo", "対象期間(To)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
    <% End If %>
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
//    $(document).on("click", "img.img_button", function() {
//        
//        <%'全画像ボタンをdisabled化 '%>
//        $("img.img_button").prop("disabled", true);

//        
//        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
//        var xName = $(this).attr("name");
//        switch (xName) {
//        case "imgTargetDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
//            apTargetDateFrom.showCalendar();
//            break;
//        case "imgTargetDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
//            apTargetDateTo.showCalendar();
//            break;
//		}
//        <%'全画像ボタンのDisabled解除 '%>
//        $("img.img_button").prop("disabled", false);
//        
//    });
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF %>");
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
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });

    <%'カレンダーの設定 '%>
    $("#dateTargetDateFrom_Y, #dateTargetDateFrom_M, #dateTargetDateFrom_D").change(apTargetDateFrom.setWeekName);
    $("#dateTargetDateTo_Y, #dateTargetDateTo_M, #dateTargetDateTo_D").change(apTargetDateTo.setWeekName);
    <%'表示初期化処理 '%>
    asInitialize(false);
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
	if (!afInputCheck()){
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
	
	var jKingakuKbn	='';		// 表示期間

	// 本部ログイン時のみ項目を表示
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
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");

        $(jLoad).load
		(  "../tfr020/crw.asp"
		 , {
			rdoDateMode			: $("input[name=rdoDateMode]:checked").val()
		   ,dateTargetDateFrom_Y: frmKensaku.dateTargetDateFrom_Y.value
		   ,dateTargetDateFrom_M: frmKensaku.dateTargetDateFrom_M.value
		   ,dateTargetDateFrom_D: frmKensaku.dateTargetDateFrom_D.value
		   ,dateTargetDateTo_Y	: frmKensaku.dateTargetDateTo_Y.value
		   ,dateTargetDateTo_M	: frmKensaku.dateTargetDateTo_M.value
		   ,dateTargetDateTo_D	: frmKensaku.dateTargetDateTo_D.value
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
 		   ,rdoKeihiHyoujiKbn	: $("input[name=rdoKeihiHyoujiKbn]:checked").val()
 		   ,rdoJinkenhiHyoujiKbn: $("input[name=rdoJinkenhiHyoujiKbn]:checked").val()
 		   ,rdoSyuuKei			: $("input[name=rdoSyuuKei]:checked").val()
 		   ,rdoKingakuKbn		: frmKensaku.hidKingakuKbn.value
 		   ,rdoKoutuuhi			: $("input[name=rdoKoutuuhi]:checked").val()
 		   ,rdoCountMoney		: $("input[name=rdoCountMoney]:checked").val()	   
 		   ,hidFurikae	    	: frmKensaku.hidFurikae.value
		   	   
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
	
	// 検索条件Cookie保存用hidden項目への値セット
	// 選択店舗CDを隠し項目にｾｯﾄ
	// 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
	if (frmKensaku.hidTenpoKbn.value == "1"){
	 	frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpo);   // 選択店舗
	 	
	}else{
	 	// 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
		frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
		
	}
	
	csSetCookie("tfr020KeihiHyoujiKbn",$("input[name=rdoKeihiHyoujiKbn]:checked").val());
	csSetCookie("tfr020JinkenhiHyoujiKbn",$("input[name=rdoJinkenhiHyoujiKbn]:checked").val());
	csSetCookie("tfr020SyuuKei",$("input[name=rdoSyuuKei]:checked").val());
	csSetCookie("tfr020kingaku",frmKensaku.hidKingakuKbn.value);
	csSetCookie("tfr020Koutuuhi",$("input[name=rdoKoutuuhi]:checked").val());
	csSetCookie("tfr020CountMoney",$("input[name=rdoCountMoney]:checked").val());
	csSetCookie("tfr020FurikaeMoney",frmKensaku.hidFurikae.value);

	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');

}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================

function asjLoadCookie(){
var xValue;
	

	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
	
	//店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}

	
	// 経費表示区分
	xValue = csGetCookie("tfr020KeihiHyoujiKbn");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoKeihiHyoujiKbn]").val([xValue]);
	
	// 人件費表示区分
	xValue = csGetCookie("tfr020JinkenhiHyoujiKbn");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoJinkenhiHyoujiKbn]").val([xValue]);
	
	// 週計基点区分
	xValue = csGetCookie("tfr020SyuuKei");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoSyuuKei]").val([xValue]);
	
	// 金額表示区分
	if (frmKensaku.hidKingakuKbnDisp.value == "1") {

		xValue = csGetCookie("tfr020kingaku");
		if (xValue == "") {
			xValue = "0";
		}
		$("input[name=rdoKingakuKbn]").val([xValue]);
		frmKensaku.rdoKingakuKbn[xValue].click();
	}
	
	// 交通費表示
	xValue = csGetCookie("tfr020Koutuuhi");
	
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoKoutuuhi]").val([xValue]);
	
	// ｶｳﾝﾄ金額
	xValue = csGetCookie("tfr020CountMoney");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoCountMoney]").val([xValue]);

    // 社内間振替金額
	if (frmKensaku.hidFurikae.value != -1) {
	    xValue = csGetCookie("tfr020FurikaeMoney");
	    if (xValue == "" || xValue == "-1") {
	        xValue = "0";
	    }
	    $("input[name=rdoFurikae]").val([xValue]);
	    frmKensaku.rdoFurikae[xValue].click();	
	}
	
}

// ==========================================
// 機能概要: 入力チェック
// ==========================================
//入力チェック(プレビューボタン押下時)
function afInputCheck()
{
<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>     //数値チェック


var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;


    <%'対象日付：日付妥当性チェック・大小比較チェック・跨ぎチェック・未来日チェック '%>
    var $xFromY = $("#dateTargetDateFrom_Y");
    var $xFromM = $("#dateTargetDateFrom_M");
    var $xFromD = $("#dateTargetDateFrom_D");
    var xDateFrom = $xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val();
	var $xToY	= $("#dateTargetDateTo_Y");
	var $xToM	= $("#dateTargetDateTo_M");
	var $xToD	= $("#dateTargetDateTo_D");

    var xDateTo = $xToY.val() + "/" + $xToM.val() + "/" + $xToD.val();
 
	if ($("input[name=rdoDateMode]:checked").val() == "<% = P_CON_KIKAN_RANGE %>"){
	   <%if Trim(CStr(Session("ComType"))) = 1 Then %>
			<%'From年・数値チェック %>
			if (!cfValidateIsNumeric_jQueryObj($xFromY)) {
				return false;
			}
			<%'From年・範囲チェック %>
			if (!cfValidateYearRange_jQueryObj($xFromY)) {
				return false;
			}
			<%'To年・数値チェック %>
			if (!cfValidateIsNumeric_jQueryObj($xToY)) {
				return false;
			}
			<%'To年・範囲チェック %>
			if (!cfValidateYearRange_jQueryObj($xToY)) {
				return false;
			}
		<%End If %>
		<%'対象期間From：日付チェック'%>
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
		<%'対象期間To：日付チェック'%>
		if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
			return false;
		}	
		<%'対象期間：大小チェック'%>
		if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
			return false;
		}
		
		if (afgetDiff(xDateFrom, xDateTo) > 31) {
			alert("対象日付の範囲は31日以内で指定してください");
			frmKensaku.dateTargetDateFrom_Y.focus();
			return false;
		}
	} else {

		//年月チェック
		var xDate;
		
		//管理者の場合の年のチェック
		if (frmKensaku.dateTargetDateFrom_Y.value < J_MIN_YEAR){
			frmKensaku.dateTargetDateFrom_Y.focus();
			alert(MSG_ERR012);
			return false;
		}

		if (J_MAX_YEAR < frmKensaku.dateTargetDateFrom_Y.value){
			frmKensaku.dateTargetDateFrom_Y.focus();
			alert(MSG_ERR012);
			return false;
		}
		

		//年の入力チェック
		if (!csFuncIsBlank(frmKensaku.dateTargetDateFrom_Y, '年月')){ return false; }
		
		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.dateTargetDateFrom_Y);
		
		//年の数値チェック
		if (!csFuncIsNumeric(frmKensaku.dateTargetDateFrom_Y, '年月')){ return false; }	
		
		
		//システム月以後はエラー
		xDate = document.frmKensaku.dateTargetDateFrom_Y.value + '/' + document.frmKensaku.dateTargetDateFrom_M.value;
		if (frmKensaku.hidGatsudo.value < xDate){
			alert("未来日付は指定できません");
			return false;
		}
	}	
	// 店舗選択ﾁｪｯｸ
	if (frmKensaku.selTenpo.value==''){
		alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
		return false;
	}

	return true;
}

// 金額表示区分ラジオボタン選択値設定
function asSetKingakuKbn(apValue)
{
	document.frmKensaku.hidKingakuKbn.value = apValue;
}


// 社内間振替金額ラジオボタン選択値設定
function asSetFurikaeKbn(apValue)
{
    document.frmKensaku.hidFurikae.value = apValue;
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
		
	}else{
	
		//クッキー値の呼び出し
		asjLoadCookie();
	}
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }

    <%'表示制御 '%>
    asChangeTargetDateMethod();

    apTargetDateFrom.setWeekName();
    apTargetDateTo.setWeekName();

    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdZaikoKaiten]").show();
        $("img[name=imgCmdLossRate]").show();
        $("img[name=imgCmdNyuShukko]").show();
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        $("img[name=imgPdfBase]").show();
        $("img[name=imgCmdDownload]").show();
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }

}

<%'
'************************************************************************
'*  JS関数名    : asShowCalender
'*  機能概要    : 表示初期化処理
'*  引数        : vMode : 日付モード: 1:From 1:To
'*  備考        : 
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'************************************************************************
%>
function asShowCalender(vMode) {
	if (vMode == 1) {
		apTargetDateFrom.showCalendar();
	} else {
		apTargetDateTo.showCalendar();
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeTargetDateMethod
'*	機能概要    : 対象期間のラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'************************************************************************
%>
function asChangeTargetDateMethod() {
	var xTargetDateMethod = $("input[name=rdoDateMode]:checked").val();
	
	switch (xTargetDateMethod) {

	//【単月指定】
	case "1":
		$("#dateTargetDateFrom_Y").val("<% =cfYear(apstrTargetDateFrom)%>");
		$("#dateTargetDateFrom_M").val("<% =cfMonth(apstrTargetDateFrom)%>");
		$("#dateTargetDateFrom_D").hide();
		$("#lblDate").hide();
		$("#dateTargetDateFrom_W").hide();
		$("img[name=imgTargetDateFrom_Calender]").hide();
		$("#lblFromTo").hide();
		$("#divDateTo").hide();
		$("#lblDateMode").text("月度");
		break;
		
	//【範囲指定】
	case "2": 
		$("#dateTargetDateFrom_Y").val("<% =cfYear(apstrTargetDateFrom)%>");
		$("#dateTargetDateFrom_M").val("<% =cfMonth(apstrTargetDateFrom)%>");
		$("#dateTargetDateFrom_D").val("<% =cfDay(apstrTargetDateFrom)%>");
		$("#dateTargetDateTo_Y").val("<% =cfYear(apstrTargetDateTo)%>");
		$("#dateTargetDateTo_M").val("<% =cfMonth(apstrTargetDateTo)%>");
		$("#dateTargetDateTo_D").val("<% =cfDay(apstrTargetDateTo)%>");
		$("#dateTargetDateFrom_D").show();
		$("#lblDate").show();
		$("#dateTargetDateFrom_W").show();
		$("img[name=imgTargetDateFrom_Calender]").show();
		$("#lblFromTo").show();
		$("#divDateTo").show();
		$("#lblDateMode").text("月");
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : afgetDiff
'*	機能概要    : 日付の差分を取得する処理
'*	引数		: vFrom
'*				: vTo
'*	備考        : 無し
'*          　  : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'************************************************************************
%>
function afgetDiff(vFrom, vTo) {
	var xDateFrom = new Date(vFrom);
	var xDateTo = new Date(vTo);
	var msDiff = xDateTo.getTime() - xDateFrom.getTime();
	var daysDiff = Math.floor (msDiff / (1000 * 60 * 60 * 24));
	return ++daysDiff;
}

-->
</script>
<%
End Sub
%>

