<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索部・コマンド部用JavaScript
'*  備考        : 
'*  更新履歴    : Rev 12.6.20  新規作成 by 佐藤
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'************************************************************************


Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForSearch
'*  機能概要    : 検索部用JavaScript関数
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.6.20  新規作成 by 佐藤
'*              : Rev 15.8.20  No.15_035 店舗ごと部署作成・60進法表示対応 ソースチェック反映 by 江崎
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#Ajax_divWait").hide();
}
<%'JS関数afAjaxSearch_EscapeSJISの追加'%>
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});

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
			if ($("#idTenpoSelector_c").length > 0){
				$("#idTenpoSelector_c").css("display","");
			}

		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
   
    // 検索条件のラジオボタン変更時処理 
    $("*[name=rdoSearch]").click(function(){
		switch ($(this).val()) {
			case "0": // 日別

				$("#idTargetKikanArea_To").css("display","none");
				$("#idTargetDispKbn").css("display","");
				
				// 対象期間の日付を初期値に戻す
				frmKensaku.selFromYear.value = '<%=apstrSysDate%>'.substring(0, 4);
				frmKensaku.selFromMonth.value = '<%=apstrSysDate%>'.substring(5, 7);
				frmKensaku.selFromDay.value = '<%=apstrSysDate%>'.substring(8, 10);
				
				// 曜日取得
				afGetYoubi_F();
				
				break;
				
			case "1": // 従業員別
			
				$("#idTargetKikanArea_To").css("display","");
				$("#idTargetDispKbn").css("display","none");
				
				// 対象期間の日付を初期値に戻す
				frmKensaku.selFromYear.value = '<%=apstrSysDate%>'.substring(0, 4);
				frmKensaku.selFromMonth.value = '<%=apstrSysDate%>'.substring(5, 7);
				frmKensaku.selFromDay.value = '<%=apstrSysDate%>'.substring(8, 10);

				frmKensaku.selToYear.value = '<%=apstrSysDate%>'.substring(0, 4);
				frmKensaku.selToMonth.value = '<%=apstrSysDate%>'.substring(5, 7);
				frmKensaku.selToDay.value = '<%=apstrSysDate%>'.substring(8, 10);
				
				// 曜日取得
				afGetYoubi_F()
				afGetYoubi_T();
				
				break;
		}
    }) 
})

//曜日名表示
function afGetYoubi_F()
{

	$("#hidJyugyoinDefaultYear").val($("#idFromYear").val());
	$("#hidJyugyoinDefaultMonth").val($("#idFromMonth").val());

	if ($('input[name=rdoSearch]:checked').val() == 0 | $('input[name=rdoSearch]:checked').val() == 1) {
	//日別or従業員別
		$("#hidJyugyoinDefaultDay").val($("#idFromDay").val());
	}else{
	//それ以外
		$("#hidJyugyoinDefaultDay").val("01");
	}

	<% csGetDayname "frmKensaku.selFromYear", _
					"frmKensaku.selFromMonth", _
					"frmKensaku.selFromDay","idFromYoubi" %>
					
					
	return true;
}

function afGetYoubi_T()
{
	<% csGetDayname "frmKensaku.selToYear", _
					"frmKensaku.selToMonth", _
					"frmKensaku.selToDay","idToYoubi" %>
	return true;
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
 function asjPrepareExecute(){


	// 入力チェック
	if (!afItemChk()){
		return false;
	}
	
	//クッキーに保存
	csSetCookie("KensakuJoken",$("input[name=rdoSearch]:checked").val());
	csSetCookie("JugyoinKubun",$("input[name=rdoJugyoin]:checked").val());

	$("#idJyugyoinName").text("");
		
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	asjExecute();
	
 }
 
  /***
 * 機能概要:: 明細表示処理実行
 ***/
 function asjExecute(){

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	$("#divMeisai").html('');
 	$("#divMeisaiForPDF").html('');
       
	jLoad = "#divMeisaiForPDF";
	
	//検索条件非表示
    $("#divKensaku").hide();
    
	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
        $(jLoad).load
		(  "../ter070/crw.asp"
		 , {
			YearF				: frmKensaku.selFromYear.value
		   ,MonthF				: frmKensaku.selFromMonth.value
		   ,DayF				: frmKensaku.selFromDay.value
		   ,YearT				: frmKensaku.selToYear.value
		   ,MonthT				: frmKensaku.selToMonth.value
		   ,DayT				: frmKensaku.selToDay.value
		   ,selTenpoList		: frmKensaku.selTenpo.value
		   ,selKigyoList		: frmKensaku.selKigyoList.value
 		   ,rdoSearch			: $("input[name=rdoSearch]:checked").val()
  		   ,rdoJugyoin			: $("input[name=rdoJugyoin]:checked").val()
 		   ,rdoShinseiYotei		: $("input[name=rdoShinseiYotei]:checked").val()
 		   ,rdoDispKbn			: $("input[name=rdoDispKbn]:checked").val()
		   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
		   ,txtJyugyoin         : frmKensaku.txtJyugyoin.value 
		   ,Kitenbi			    : frmKensaku.hidKitenbi.value 
		   ,hidPage			    : csLoadCookie('hidPage')
		   ,hidDate				: csLoadCookie('hidDate')
		   ,hidTime			    : csLoadCookie('hidTime')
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
	asjSetImgPrevDisplay(1);	 // プレビューボタン
	asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
}
 

//入力チェック
function afItemChk() {

var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;

var xDateFr;
var xDateTo;
var xDateHani;

	xDateFr = frmKensaku.selFromYear.value + frmKensaku.selFromMonth.value + frmKensaku.selFromDay.value;
	xDateTo = frmKensaku.selToYear.value  + frmKensaku.selToMonth.value +  frmKensaku.selToDay.value;


	/*----------------------- */
	/* 対象期間(FROM) */
	/*----------------------- */
	//年の入力チェック
	if (!cfValidateIsBlank_ById("idFromYear", '対象期間From')){ return false; }

	//全角文字から半角文字へ変換
	cfConvertToHankaku_ById("idFromYear");
	
	//最小年のチェック
	if ($("#idFromYear").val() < J_MIN_YEAR) {
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}
	
	//最大年のチェック
	if (J_MAX_YEAR < $("#idFromYear").val()){
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}

	//日付の妥当性チェック
	if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}
	
	/*---------------------- */
	/* 対象期間(TO)  */
	/*---------------------- */
	//範囲指定を選択している場合のみTOのチェック
	if ($("input[name=rdoSearch]:checked").val() == "1") {
	
		//年の入力チェック(ブランク)
		if (!cfValidateIsBlank_ById("idToYear", '対象期間To')){ return false; }

		//全角文字から半角文字へ変換
		cfConvertToHankaku_ById("idToYear");
			
		//最小年のチェック
		if ($("#idToYear").val() < J_MIN_YEAR) {
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}
	
		//最大年のチェック
		if (J_MAX_YEAR < $("#idToYear").val()){
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}		
			
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idToYear","idToMonth","idToDay")) {return false;}
			
		//大小チェック
		if (!cfValidateDateCompare_ById("idFromYear","idFromMonth","idFromDay","idToYear","idToMonth","idToDay")) {
			return false;
		}	
	
		//範囲チェック
		//１日～末日
		if ($("#idFromDay").val() == "01"){
			if ($("#idFromYear").val() + $("#idFromMonth").val() !== $("#idToYear").val() + $("#idToMonth").val()){
				alert("一ヶ月以内を指定できます");
				$("#idToYear").focus();
				return false;
			}
			
		}else{
		//１日以外はselFromDayの翌月の前日迄
		
			//12月
			if ($("#idFromMonth").val() == "12"){
				xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
			}else{
				xDateHani = eval(eval(xDateFr) + 100 - 1);
			}
			
			if (eval(xDateTo) > eval(xDateHani)){
				alert("一ヶ月以内を指定できます");
				$("#idToYear").focus();
				return false;
			}
		}
	}

	/*----------------------*/
	/* 従業員  */
	/*----------------------*/
	//全角から半角へ変更
	cfConvertToHankaku_ById("txtJyugyoin");
	
	//数値、正数、整数チェック
	if (!cfValidateIsCode_ById("txtJyugyoin")) {return false;}
	
	return true;

}

/**
 *機能概要：Cookieからの初期設定値ロード
 */
function asjCookieLoad() {
var xValue;
	
	// 検索条件
	xValue = csGetCookie("KensakuJoken");
	if (xValue == "") {
		xValue = "0";
	}
	
	$("input[name=rdoSearch]").val([xValue]);
	frmKensaku.rdoSearch[xValue].click();
	
	// 従業員区分
	xValue = csGetCookie("JugyoinKubun");
	if (xValue == "") {
		xValue = "2";
	}
	
	$("input[name=rdoJugyoin]").val([xValue]);

}

//リセット
function asjClearSubWin() {

	// 検索条件をクリア
	frmKensaku.reset();
	afGetYoubi_F();
	afGetYoubi_T();
	
	$("#idJyugyoinName").text("");

	asjCookieLoad();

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
	jHtml = jHtml + '			<span style="color: red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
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
		asjSetImgPrevDisplay(0);
		asjSetImgPdfSetDisplay(0);
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
	}else{
	
		afGetYoubi_F();	
		afGetYoubi_T();

		//クッキー値の呼び出し
		asjCookieLoad();
	
	}
	
}

-->
</script>
<%
End Sub
%>

