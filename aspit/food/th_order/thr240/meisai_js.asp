<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	
		'地区セレクトボックスを利用
		Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	If apstrwkComType <> CON_TENPO Then
		'配送部門セレクトボックスを利用 
		Call csIncludeTenpoSelectHeader_Param("idHaisoubumonSelector", apblnConst_DebugMode)
	End If
	
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			
			case "imgCmdPreview":   //『プレビュー』（コマンド） 
			    // 一番上にScrollTopさせる
				$(window).scrollTop(0);
			    
			    // クッキー値保存
				asSetCookie();
				
				 //入力チェック
				if (asCheckInput()==false){break;};
				 
				 // 検索実行
				asMeisaiSearch();
				break;
				 
			case "imgReset":	<%' 『入力リセット』（ボタン） %>
				if (confirm(MSG_COMF016)) {
					afReset();
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdPreview]").css("display", "block");

	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	//デフォルト表示設定
	asLoadCookie();
	
	//曜日の取得
	afGetYoubi_Shitei();
	afGetYoubi_Koushin();
	
	//チェックボックスの使用可・不可の設定
	asChangeChkBox(<%=apintDefaultOutput %>);
	
	//出力ﾊﾟﾀｰﾝ変更時の処理
	$(".OutputPattern").live("change", function(){
	asChangeChkBox($("*[name=rdoOutput]:checked").val());           
	})
	
	
	//配送ﾊﾟﾀｰﾝチェックボックス変更時の処理
	$("#idchkHaisouSyuuyaku").live("change", function(){
	if ($("#idchkHaisouSyuuyaku:checked").val() == 1){    //チェック時→配送パターンリスト・配送ﾊﾟﾀｰﾝ改ページチェックボックス非活性化
	    $("#idHaisoPatternSelector").attr('disabled', true);
	    $("#chkPage_Haisou").attr('disabled', true);
	} else {                                                                //チェック解除時→配送パターンリスト・配送ﾊﾟﾀｰﾝ改ページチェックボックス活性化
	    $("#idHaisoPatternSelector").attr('disabled', false);
	    $("#chkPage_Haisou").attr('disabled', false);
	}
	})
    
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : afReset
'*	機能概要    : リセットボタン押下時処理
'*	引数        : 無し
'*	備考        : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function afReset(){
    frmSearch.reset();
    
    //◆ラジオボタンのクッキー値の取得
    var jVal
    //--出力ﾊﾟﾀｰﾝ
    jVal = csGetCookie("DefaultOutput")-0
    $("#rdoOutput_" + jVal ).attr('checked',true);
    //---チェックボックスの使用可・不可の設定
	asChangeChkBox(jVal);
	//--単位指定
    jVal = csGetCookie("DefaultTanni")-0;
    $("#rdoTanni_" + jVal ).attr('checked',true);
    //--日付指定
    jVal = csGetCookie("DefaultDay")-0;
    $("#rdoDay_" + jVal ).attr('checked',true);
    //--表示順
    jVal = csGetCookie("DefaultSort")-0;
    $("#rdoSort_" + jVal ).attr('checked',true);
    
    
    
	
	//配送ﾊﾟﾀｰﾝ改ページチェックボックスの活性化
	$("#chkPage_Haisou").attr('disabled', false);
	
	//配送パターンリストの活性化
    $("#idHaisoPatternSelector").attr('disabled', false);
    
    //改ページ条件のクッキー値の取得
	asLoadCookie();
	
	//曜日の取得
	afGetYoubi_Shitei();
	afGetYoubi_Koushin();
	
	//セレクトボックスのセット
	$("#idChikuSelector").val(0);
	$("#idTenpoSelector").val(0);
}


<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function asCheckInput(){
  
    <%If apstrComType = CON_ASPIT Then %>  
        //指定日(年)・必須チェック
        if (!cfValidateIsBlank_ById("Shitei_Year", "指定年")) {
		return false;
	    }
        
        //指定日(年)・数値チェック
        if (!cfValidateIsNumeric_ById("Shitei_Year")) {
		    return false;
	    }
    
        //指定日(年)・範囲チェック
        	if (!cfValidateYearRange_ById("Shitei_Year")) {
		return false;
	    }
   <%End If %> 
    
    //指定日・妥当性チェック
    if (!cfValidateIsDate_ById("Shitei_Year","Shitei_Month","Shitei_Day")){
        return false;
	}
	
	//更新日(年)の値をhiddenにセット
   $("#hidKoushinbi_Year").val($("#Koushinbi_Year").val());
	
	<%If apstrComType = CON_ASPIT Then %>  
        if ($("#Koushinbi_Year").val() != ''){
            //更新日(年)・数値チェック
            if (!cfValidateIsNumeric_ById("Koushinbi_Year")) {
		        return false;
	        }
        
            //更新日(年)・範囲チェック
        	if (!cfValidateYearRange_ById("Koushinbi_Year")) {
		    return false;
	        }
	    } else { $("#hidKoushinbi_Year").val(9999) ;}
   <%End If %> 
    
    //更新日・nullチェック
    var jYear = $("#hidKoushinbi_Year").val();
    var jMonth = $("#Koushinbi_Month").val();
    var jDay = $("#Koushinbi_Day").val();
    var jHour = $("#Koushin_Hour").val();
    var jMin = $("#Koushin_Min").val();
    
    if (jYear==9999 && jMonth==99 && jDay==99 && jHour==99 && jMin==99){    //どの項目も指定されていない場合は妥当性チェックをしない
    } else if (jYear!=9999 && jMonth!=99 && jDay!=99 && jHour!=99 && jMin!=99){
	    //更新日・妥当性チェック
        if (!cfValidateIsDate_ById("hidKoushinbi_Year","Koushinbi_Month","Koushinbi_Day")){
            $("#Koushinbi_Year").focus();
            return false;
	    } 
	} else if (jYear!=9999 || jMonth!=99 || jDay!=99 || jHour!=99 || jMin!=99){
	    if (jYear==9999){
			alert("年を選択してください");
			$("#Koushinbi_Year").focus();
			return false;}
		if (jMonth==99){
			alert("月を選択してください");
			$("#Koushinbi_Month").focus();
			return false;}
		if (jDay==99){
			alert("日を選択してください");
			$("#Koushinbi_Day").focus();
			return false;}
		if (jHour==99){
			alert("時間を選択してください");
			$("#Koushin_Hour").focus();
			return false;}
		if (jMin==99){
			alert("分を選択してください");
			$("#Koushin_Min").focus();
			return false;}
	}	        
    	
	//管理番号・整数チェック/桁数チェック
	if (!cfValidateIsNumeric2_ById("idtxtKanriNo",10,0)) {
	    return false;
	}
	//管理番号・正の数チェック
	if (!cfValidateMinus_ById("idtxtKanriNo")){
	    return false;
	}
	
	//地区セレクト・必須チェック
	if ($("select[name='selChiku']").val()==null) {
		alert('地区名を選択してください');
		$("#idChikuSelector").focus();
		return false;
	}
	//店舗セレクト・必須チェック
	if ($("select[name='selTenpo']").val()==null) {
		alert('店舗名を選択してください');
		$("#idTenpoSelector").focus();
		return false;
	}  
}



<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (document.getElementById('divKensaku').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}


<%
'************************************************************************
'*	JS関数名    : asChangeChkBox
'*	機能概要    : 管理番号チェックボックスの使用可・不可の切り替え
'*	引数        : 0:使用可　1:使用不可
'*	備考        : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function asChangeChkBox(vFlg) {
	if (vFlg == 0){
	    $("#chkPage_Kanri").attr('disabled', false); 
    }else{
        $("#chkPage_Kanri").attr('disabled', true);    
    }
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function asMeisaiSearch() {

	 
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//改ページ区分の取得
	var jlngPage = afSend_Page()
	
	//店舗Idxの取得
	var xstrTenpo = "," + $("#idTenpoSelector").val();
	if ((xstrTenpo.indexOf(",0,") >= 0)||(xstrTenpo.indexOf("null") >= 0)) {
		xstrTenpo = "0";
		$("#idTenpoSelector").val("0");
	} else {
		xstrTenpo = xstrTenpo.substring(1);
	}
	
	//地区CDの取得
	var xstrChiku = "," + $("#idChikuSelector").val();
	if ((xstrChiku.indexOf(",0,") >= 0)||(xstrChiku.indexOf("null") >= 0)) {
		xstrChiku = "0";
		$("#idChikuSelector").val("0");
	} else {
		xstrChiku = xstrChiku.substring(1);
	}
	
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		strLogName          : "<% = apstrLogName %>"
		, strKitenDay       : "<% = apstrKitenDay %>"
		, intOutputPattern  : $("*[name=rdoOutput]:checked").val()
		, intTanni          : $("*[name=rdoTanni]:checked").val()
		, intDay            : $("*[name=rdoDay]:checked").val()
		, strShiteibi       : $("#Shitei_Year" ).val() + "/" + $("#Shitei_Month" ).val() + "/" + $("#Shitei_Day" ).val()
		, strKoushinbi      : $("#hidKoushinbi_Year" ).val() + "/" + $("#Koushinbi_Month" ).val() + "/" + $("#Koushinbi_Day" ).val() + " " + $("#Koushin_Hour" ).val() + ":" +  $("#Koushin_Min" ).val() + ":00"
		, intHaisoubumon    : $("#idHaisoubumonSelector" ).val()
		, intKamoku         : $("#idKamokuSelector" ).val()
		, strChiku          : xstrChiku
		, strTenpo          : xstrTenpo
		, intHaisouPattern  : $("#idHaisoPatternSelector" ).val()
		, lngKanri          : $("#idtxtKanriNo" ).val()
		, intSort           : $("*[name=rdoSort]:checked").val()
		, chkHaisouSyuuyaku : $("*[name=chkHaisouSyuuyaku]:checked").val()
		, lngKaiPage         : jlngPage
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../thr240/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubi
'*	機能概要    : 曜日の取得
'*	引数        : 無し
'*	備考        : _Shitei:指定日用 _Koushin:更新日用
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function afGetYoubi_Shitei(){
		cfSetWeekdayName_ById("Shitei_Year","Shitei_Month","Shitei_Day","Shitei_Youbi");
}

function afGetYoubi_Koushin(){	
		cfSetWeekdayName_ById("Koushinbi_Year","Koushinbi_Month","Koushinbi_Day","Koushin_Youbi")
}

<%
'************************************************************************
'*	JS関数名    : afSend_Page
'*	機能概要    :選択した改ページ区分のデータを取得
'*	引数        : jPage:改ページ区分のデータ(OUT)
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function afSend_Page()
{
	var jVal
	var total1;
	var total2;
	var total3;
	var total4;
	var total5;

	if ($("*[name=chkPage_Picking]:checked").val() == 1){
		total1 = 1;
	}else{
		total1 = 0;
	}
	if ($("*[name=chkPage_Nouhin]:checked").val() == 1){
		total2 = 10;
	}else{
		total2 = 0;
	}
	if ($("*[name=chkPage_Haisou]:checked").val() == 1){
		total3 = 100;
	}else{
		total3 = 0;
	}
    if ( $("*[name=chkPage_Kamoku]:checked").val() == 1){
		total4 = 1000;
	}else{
		total4 = 0;
	}
    if ($("*[name=chkPage_Kanri]:checked").val() == 1){
		total5 = 10000;
	}else{
		total5 = 0;
	}
    
	jVal = total1 + total2 + total3 + total4 + total5;
	
	return jVal;
}

<%
'************************************************************************
'*	JS関数名    : asSetCookie
'*	機能概要    :出力ﾊﾟﾀｰﾝ・日付・改頁・ソート順セット 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>
function asSetCookie(){
    csSetCookie("DefaultOutput", $("*[name=rdoOutput]:checked").val());   //出力ﾊﾟﾀｰﾝ
    
    csSetCookie("DefaultTanni", $("*[name=rdoTanni]:checked").val());   //単位指定    
    
    csSetCookie("DefaultDay", $("*[name=rdoDay]:checked").val());   //日付指定
    
    csSetCookie("DefaultPagePicking",  $("*[name=chkPage_Picking]:checked").val());     //改ページ条件・ピッキング日
    csSetCookie("DefaultPageNouhin",  $("*[name=chkPage_Nouhin]:checked").val());     //改ページ条件・納品日
    csSetCookie("DefaultPageHaisou",  $("*[name=chkPage_Haisou]:checked").val());     //改ページ条件・配送ﾊﾟﾀｰﾝ
    csSetCookie("DefaultPageKamoku",  $("*[name=chkPage_Kamoku]:checked").val());     //改ページ条件・科目
    csSetCookie("DefaultPageKanri",  $("*[name=chkPage_Kanri]:checked").val());     //改ページ条件・管理番号

    csSetCookie("DefaultSort", $("*[name=rdoSort]:checked").val());  //表示順
    


}

<%
'************************************************************************
'*	JS関数名    : asLoadCookie
'*	機能概要    :改ページ条件のデフォルト表示設定 
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************
%>

function asLoadCookie(){
var jVal;
	
	 //ピッキング日
    jVal = csGetCookie("DefaultPagePicking");
    
    if (jVal == "1"){
		frmSearch.chkPage_Picking.checked = true;
	}else{
		frmSearch.chkPage_Picking.checked = false;
	}	
	
	 //納品日
    jVal = csGetCookie("DefaultPageNouhin");
    
    if (jVal == "1"){
		frmSearch.chkPage_Nouhin.checked = true;
	}else{
		frmSearch.chkPage_Nouhin.checked = false;
	}	
	
	 //配送ﾊﾟﾀｰﾝ
    jVal = csGetCookie("DefaultPageHaisou");
    
    if (jVal == "1"){
		frmSearch.chkPage_Haisou.checked = true;
	}else{
		frmSearch.chkPage_Haisou.checked = false;
	}	
	
    //科目
    jVal = csGetCookie("DefaultPageKamoku");
    
    if (jVal == "1"){
		frmSearch.chkPage_Kamoku.checked = true;
	}else{
		frmSearch.chkPage_Kamoku.checked = false;
	}	
	
	 //管理番号
    jVal = csGetCookie("DefaultPageKanri");
    
    if (jVal == "1"){
		frmSearch.chkPage_Kanri.checked = true;
	}else{
		frmSearch.chkPage_Kanri.checked = false;
	}
	

}

// -->
</script>
<%
End Sub
%>
