<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　  : kensaku_js.asp
'*  機能概要　　　: 検索部・コマンド部用JavaScript
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.5.14 新規作成 by 小川
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForSearch() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 12.5.14 新規作成 by 小川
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
// 機能概要: 検索実行ボタン押下
// ==========================================
 function asjPrepareExecute(){

	// 入力チェックを実施 
	if (!afTaisyobiChk()){
		return false;
	}
	
	// ﾏﾙﾁﾘｽﾄ未選択チェック
	if (!asjMultiListNoSelectChk()){
		return false;
	}
	
	// 検索条件用隠し項目設定
	asjSethidItemsForSearch();
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);
	
	// 検索処理実行
	asjExecute();
 } 
 
// ==========================================
// 機能概要: ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽ未選択ﾁｪｯｸ
// ==========================================
function asjMultiListNoSelectChk(){

	var jTani = $("input[name=rdoOutput_Type]:checked").val();
	var jMeisaiList;
	var jErrStr;
	
	if(jTani == 0){
		jMeisaiList = asjGetMultipleValue(frmKensaku.selChikuList);
		jErrStr = "地区名称"
	}
		
	if(jTani == 1){
		jMeisaiList = asjGetMultipleValue(frmKensaku.selGyotaiList);
		jErrStr = "業態名称"
	}
		
	if(jTani == 2){
		jMeisaiList = asjGetMultipleValue(frmKensaku.selTenpoList);
		jErrStr = "店舗名"
	}
	
	if (jMeisaiList == ""){
		alert(cfReplaceMessage(MSG_ERR001, jErrStr));
		return false;
	}
	
	// ﾁｪｯｸOK
	return true;
} 
 
 // ==========================================
// 機能概要: 出力区分による検索条件切替
// ==========================================
function asKbnChange(jFlg){

	//地区選択時
	if (jFlg == 0) {
	    // 表示ブロック切替
		document.getElementById('areaTiku').style.display = "block";
		document.getElementById('areaGyotai').style.display = "none";
		document.getElementById('areaTenpo').style.display = "none";
	}
		
	//業態選択時
	if (jFlg == 1){
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display = "none";
		document.getElementById('areaGyotai').style.display = "block";
		document.getElementById('areaTenpo').style.display = "none";
	}

	//店舗選択時
	if (jFlg == 2){
		// 表示ブロック切替
		document.getElementById('areaTiku').style.display = "none";
		document.getElementById('areaGyotai').style.display = "none";
		document.getElementById('areaTenpo').style.display = "block";
	}
	return true;
}

// ==========================================
// 機能概要: 対象期間切替時処理
// ==========================================
function asjOnChangeKikanType(jFlg){
	// jFlg : 0 ⇒ 単日指定
	// jFlg : 1 ⇒ 範囲指定
	
	// 値を初期値に戻す
	var jDate = '<%=apstrTaisyoKikan%>';

	if(jFlg == 0){
	    // 対象期間(From)表示
		$("#divDispKikanTan").css("display","");
		// 対象期間(To)非表示
		$("#divDispKikanHani").css("display","none");
		
		// 対象期間の日付を初期値に戻す
		frmKensaku.Taisho_Year.value = jDate.substring(0, 4);
		frmKensaku.Taisho_Month.value = jDate.substring(5, 7);
		frmKensaku.Taisho_Day.value = jDate.substring(8, 10);
		// 曜日取得
		cfGetYoubi();
		
	}else{
	    // 対象期間(To)表示
		$("#divDispKikanTan").css("display","none");
	    // 対象期間(To)表示
		$("#divDispKikanHani").css("display","");
		
		// 対象期間(From)の日付を初期値に戻す
		frmKensaku.Taisho_YearFrom.value = jDate.substring(0, 4);
		frmKensaku.Taisho_MonthFrom.value = jDate.substring(5, 7);
		frmKensaku.Taisho_DayFrom.value = jDate.substring(8, 10);
		
		// 対象期間(To)の日付を初期値に戻す
		frmKensaku.Taisho_YearTo.value = jDate.substring(0, 4);
		frmKensaku.Taisho_MonthTo.value = jDate.substring(5, 7);
		frmKensaku.Taisho_DayTo.value = jDate.substring(8, 10);
		// 曜日取得
		cfGetYoubi_From();
		cfGetYoubi_To();
	}
}
 
// ==========================================
// 機能概要: 明細表示処理実行
// ==========================================
 function asjExecute(){

	// Wait画像表示
	$("#divMeisai").html('');
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
    
	//検索条件非表示
    $("#divKensaku").hide();

	//出力条件ボタン制御
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
        $("#divMeisai").load
		(  "../ter180/crw.asp"
		 , {
			rdoKikan_Type		: $("input[name=rdoKikan_Type]:checked").val()
		   ,rdoOutput_Type      : $("input[name=rdoOutput_Type]:checked").val()
		   ,Taisho_Year			: frmKensaku.Taisho_Year.value
		   ,Taisho_Month		: frmKensaku.Taisho_Month.value
		   ,Taisho_Day	    	: frmKensaku.Taisho_Day.value
		   ,Taisho_YearFrom		: frmKensaku.Taisho_YearFrom.value
		   ,Taisho_MonthFrom	: frmKensaku.Taisho_MonthFrom.value
		   ,Taisho_DayFrom	    : frmKensaku.Taisho_DayFrom.value
		   ,Taisho_YearTo		: frmKensaku.Taisho_YearTo.value
		   ,Taisho_MonthTo  	: frmKensaku.Taisho_MonthTo.value
		   ,Taisho_DayTo	    : frmKensaku.Taisho_DayTo.value
		   ,selKigyoList		: frmKensaku.selKigyoList.value
		   ,selTenpoList		: frmKensaku.hidSelTenpo.value
		   ,selChikuList		: frmKensaku.hidSelChiku.value
		   ,selGyotaiList		: frmKensaku.hidSelGyotai.value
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

	//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
	asjSetImgKensakuDisplay(1);  // 検索実行ボタン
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
// 機能概要: 検索条件(マルチセレクト)用隠し項目設定
// ==========================================
function asjSethidItemsForSearch(){

	var jOutputType = $("input[name=rdoOutput_Type]:checked").val();

	// 出力区分により、取得するリストを区別
	if (jOutputType == 0) {
	    frmKensaku.hidSelChiku.value = asjGetMultipleValue(frmKensaku.selChikuList);      // 地区リスト
	} else if (jOutputType == 1) {
	    frmKensaku.hidSelGyotai.value = asjGetMultipleValue(frmKensaku.selGyotaiList);    // 業態リスト
	} else if (jOutputType == 2) {
	    frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpoList);      // 店舗リスト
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

var Taisho_From = '';			//対象期間FROM
var Taisho_To = '';			    //対象期間TO
	
	//対象期間
	if ($("input[name=rdoKikan_Type]:checked").val() == 0) {
	    
	    //年の入力チェック
		if (!csFuncIsBlank(frmKensaku.Taisho_Year, '対象期間')){
		    return false;
		}
		
		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.Taisho_Year);
		
		//年の数値チェック
		if (!csFuncIsNumeric(frmKensaku.Taisho_Year, '対象期間')){
		    return false;
		}
		
		//対象年月日妥当チェック
		<% csChkDate "frmKensaku.Taisho_Year", "frmKensaku.Taisho_Month", "frmKensaku.Taisho_Day" %>
		
	} else {
	    
	    //範囲指定時
	    //年の入力チェック
		if (!csFuncIsBlank(frmKensaku.Taisho_YearFrom, '対象期間(From)')){
		    return false;
		}
		
		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.Taisho_YearFrom);
		
		//年の数値チェック
		if (!csFuncIsNumeric(frmKensaku.Taisho_YearFrom, '対象期間(From)')){
		     return false;
		}
		
		//年の入力チェック
		if (!csFuncIsBlank(frmKensaku.Taisho_YearTo, '対象期間(To)')){
		    return false;
		}
		
		//全角文字から半角文字へ変換
		csFuncToHankaku(frmKensaku.Taisho_YearTo);
		
		//年の数値チェック
		if (!csFuncIsNumeric(frmKensaku.Taisho_YearTo, '対象期間(To)')){
		    return false;
		}
		
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.Taisho_YearFrom", "frmKensaku.Taisho_MonthFrom", "frmKensaku.Taisho_DayFrom" %>
		<% csChkDate "frmKensaku.Taisho_YearTo", "frmKensaku.Taisho_MonthTo", "frmKensaku.Taisho_DayTo" %>
		
		// 大小比較チェック
		Taisho_From = frmKensaku.Taisho_YearFrom.value + frmKensaku.Taisho_MonthFrom.value + frmKensaku.Taisho_DayFrom.value
		Taisho_To = frmKensaku.Taisho_YearTo.value + frmKensaku.Taisho_MonthTo.value + frmKensaku.Taisho_DayTo.value
		if (Taisho_From > Taisho_To) {
		    alert("日付の範囲指定が誤っています");
		    frmKensaku.Taisho_YearFrom.focus();
			return;
		}
	}

	//企業選択ﾁｪｯｸ
	if (frmKensaku.selKigyoList.value==''){
		alert(cfReplaceMessage(MSG_ERR001, '企業名'));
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
// 機能概要: 対象期間の曜日取得
// ==========================================
function cfGetYoubi() {
	<% csGetDayname "$('#idYear')[0]", "$('#idMonth')[0]", "$('#idDay')[0]","idYoubi" %>
}

// ==========================================
// 機能概要: 対象期間(From)の曜日取得
// ==========================================
function cfGetYoubi_From() {
	<% csGetDayname "$('#idFromYear')[0]", "$('#idFromMonth')[0]", "$('#idFromDay')[0]","idFromYoubi" %>
}

// ==========================================
// 機能概要: 対象期間(To)の曜日取得
// ==========================================
function cfGetYoubi_To() {
	<% csGetDayname "$('#idToYear')[0]", "$('#idToMonth')[0]", "$('#idToDay')[0]","idToYoubi" %>
}

// ==========================================
// 機能概要: 画面OnLoad時処理
// ==========================================
function asjOnLoad(vErrFlg)
{
	if (vErrFlg == 0) {
		// 対象期間切替
		asjOnChangeKikanType($("input[name=rdoKikan_Type]:checked").val());
	
		// 出力区分切替
		asKbnChange($("input[name=rdoOutput_Type]:checked").val());
	
		// 曜日取得
		cfGetYoubi();
		cfGetYoubi_From();
		cfGetYoubi_To();
	} else {
		// 初期表示時にエラー発生時は、検索・出力条件指定ボタンを非表示
		asjSetImgKensakuDisplay(0);
		
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
	}
}

// ==========================================
// 機能概要: kensakuフォームリセット処理
// ==========================================
function asjFrmKensakuReset()
{
	// フォームリセット
	frmKensaku.reset();
	
	// 対象期間切替
	asjOnChangeKikanType($("input[name=rdoKikan_Type]:checked").val());
	
	// 出力区分切替
	asKbnChange($("input[name=rdoOutput_Type]:checked").val());
	
	// 曜日取得
	cfGetYoubi();
	cfGetYoubi_From();
	cfGetYoubi_To();
}

-->
</script>
<%
End Sub
%>

