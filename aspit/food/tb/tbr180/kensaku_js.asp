<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索部JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 16.6.28  入力リセット時の部署が未選択となるバグ修正（No.16_024 タイムカードタブレット対応（#238））by 高木
'************************************************************************
%>

<%
Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名      : Sub asJavaScript_Kensaku()
'*  機能概要    : 検索画面のJavaScript作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.7.20  新規作成 by 神田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 16.6.28  入力リセット時の部署が未選択となるバグ修正（No.16_024 タイムカードタブレット対応（#238））by 高木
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

/** 画面ロード時 **/
$(function () {

	//Cookie取得
	asGetCookieData()

	//日付作成
	afInnerHtml_Date()
	//プレビューボタン表示制御
	asSetPreviewDisabled()
    //管理区分作成
	asChangeKanriKubun()


	//リセットボタン押下処理
	$("#imgReset").click(function () {
		document.frmKensaku.reset();

		//Cookie取得
		asGetCookieData()

		//日付作成
		afInnerHtml_Date()
		//プレビューボタン表示制御
		asSetPreviewDisabled()
		//管理区分作成
		asChangeKanriKubun()

	    //部署セレクト先頭行選択
		$("#idBushoSelector").val($("#idBushoSelector>option:first").val());
	    //氏名リセット
		$('#idJyugyoinName').html('');
	});
})



//●○●日付関数●○●

//検索条件変更時、日付HTML作成
function afInnerHtml_Date(){

var jInnerHtml = '';

	if (document.frmKensaku.rdoKensakuType[0].checked==true){
	//実績
		//日付指定　使用可
		$('input[name=rdoSearch]').attr('disabled','');
		//表示対象データ　使用可
		$('input[name=rdoTaishou]').attr('disabled','');
		//プレビューボタン　使用可
		$('#imgPreview').show();

		if (document.frmKensaku.rdoSearch[0].checked==true){
			//月度指定
			jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','asSetGatsudo()',0);
			$('#spnDate').html(jInnerHtml);
			asSetGatsudo();
		}else{
			//日付範囲指定
			jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From()',1);
			jInnerHtml = jInnerHtml + '&nbsp;&nbsp;～&nbsp;&nbsp;'
			jInnerHtml = jInnerHtml + afCreateDateHtml('selYearTo','selMonthTo','selDayTo','lblToYoubi','afGetYoubi_To()',1);
			$('#spnDate').html(jInnerHtml);
			afGetYoubi_From();
			afGetYoubi_To();
		}
		//タイトル名
		$('#idDateTitle').html('対象期間');

	}else{
	//打刻詳細(エラー含む)
		//日付指定　使用不可
		$('input[name=rdoSearch]').attr('disabled','disabled');
		//表示対象データ　使用不可
		$('input[name=rdoTaishou]').attr('disabled','disabled');
		//プレビューボタン　使用不可
		$('#imgPreview').hide();

		//年月日
		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From()',2)
		$('#spnDate').html(jInnerHtml);
		afGetYoubi_From();
		//タイトル名
		$('#idDateTitle').html('年月日');
	}
}

//日付HTML作成関数
function afCreateDateHtml(vYear, vMonth, vDate, vYoubi, vFunction, vFlg){

//初期値
var jDate;
var jNowYear;
var jNowMonth;
var jNowDate;
var jIdName;
var jCalName;

	switch (vFlg) {
		case 0:
		//月度
			jNowYear  = '<%= Left(apstrGatsudo,4) %>';
			jNowMonth = '<%= Right(apstrGatsudo,2) %>';
			jIdName = '';
			break;
		case 1:
		//日付指定
			if (vYear.indexOf('From') > 0){
				//From
				jNowYear  = '<%= Left(apstrGatsudoStart,4) %>';
				jNowMonth = '<%= Mid(apstrGatsudoStart,6,2) %>';
				jNowDate  = '<%= Right(apstrGatsudoStart,2) %>';
				jIdName = 'From'
			}else{
				//To
				jNowYear  = '<%= Left(apstrTodayDate,4) %>';
				jNowMonth = '<%= Mid(apstrTodayDate,6,2) %>';
				jNowDate  = '<%= Right(apstrTodayDate,2) %>';
				jIdName = 'To'
			}
			jCalName = jIdName;
			break;
		case 2:
		//年月日
			jNowYear  = '<%= Left(apstrTodayDate,4) %>';
			jNowMonth = '<%= Mid(apstrTodayDate,6,2) %>';
			jNowDate  = '<%= Right(apstrTodayDate,2) %>';
			jIdName  = 'From'
			jCalName = '';
			break;
	}

var jNowYearFrom = Number(jNowYear)-2;
var jNowYearTo   = Number(jNowYear)+1;
var jHtml = '';
var jIdx;

	//年:システム日付-2～システム日付+1で表示
<%If Trim(CStr(Session("ComType"))) = CON_ASPIT Then%>
	jHtml = jHtml + '<input type="text" id="idYear' + jIdName + '" name="' + vYear + '" class="txtNum4" maxlength="4" value="' + jNowYear + '" onchange="' + vFunction + '">年'
<%Else%>
	jHtml = jHtml + '<select name="' + vYear + '" id="idYear' + jIdName + '"'
	jHtml = jHtml + ' class="selNum4" onchange="' + vFunction + '">'
	for (jIdx=jNowYearFrom; jIdx <= jNowYearTo; jIdx++){
		if (jIdx == jNowYear){
			jHtml = jHtml + '<option value="' + jIdx + '" selected>' + jIdx + '</option>'
		}else{
			jHtml = jHtml + '<option value="' + jIdx + '">' + jIdx + '</option>'
		}
	}
	jHtml = jHtml + '</select>年'

<%End If%>

	//月
	jHtml = jHtml + '<select name="' + vMonth + '" id="idMonth' + jIdName + '"'
	jHtml = jHtml + ' class="selNum2" onchange="' + vFunction + '">'
	for (jIdx=1; jIdx <= 12; jIdx++){
		if (jIdx == jNowMonth){
			jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '" selected>' + jIdx + '</option>'
		}else{
			jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '">' + jIdx + '</option>'
		}
	}
	if (vFlg==0){
		jHtml = jHtml + '</select>月度'
	}else{
		jHtml = jHtml + '</select>月'
	}

	if (vFlg==1 || vFlg==2){
		//日
		jHtml = jHtml + '<select name="' + vDate + '" id="idDate' + jIdName + '"'
		jHtml = jHtml + ' class="selNum2" onchange="' + vFunction + '">'
		for (jIdx=1; jIdx <= 31; jIdx++){
			if (jIdx == jNowDate){
				jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '" selected>' + jIdx + '</option>'
			}else{
				jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '">' + jIdx + '</option>'
			}
		}
		jHtml = jHtml + '</select>日'

		//曜日・カレンダー
		jHtml = jHtml + '<font id="' + vYoubi + '"></font>'
		jHtml = jHtml + '&nbsp;&nbsp;'
		jHtml = jHtml + '<img src="<%= G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します"'
		jHtml = jHtml + ' onclick=csSetCalender("idYear' + jIdName + '","idMonth' + jIdName + '","idDate' + jIdName + '","年月日' + jCalName + '","",' + vFunction.replace('()','') + ',"' + jNowYearFrom + '","' + jNowYearTo + '",100,250)>'
	}

	return jHtml;
}

//対象年月日(From)の曜日取得
function afGetYoubi_From(){

var jDate = $('#idYearFrom').val() + '/' + $('#idMonthFrom').val() + '/' + $('#idDateFrom').val();

	$('#idhidDateFrom').val(jDate);
	cfSetWeekdayName_ById('idYearFrom','idMonthFrom','idDateFrom','lblFromYoubi')

	//従業員検索レイヤー用hidden項目設定
	$('#hidJyugyoinDefaultYear').val( $('#idYearFrom').val() );
	$('#hidJyugyoinDefaultMonth').val( $('#idMonthFrom').val() );
	$('#hidJyugyoinDefaultDay').val( $('#idDateFrom').val() );

	return true;
}

//対象年月日(To)の曜日取得
function afGetYoubi_To(){

var jDate = $('#idYearTo').val() + '/' + $('#idMonthTo').val() + '/' + $('#idDateTo').val();

	$('#idhidDateTo').val(jDate);
	cfSetWeekdayName_ById('idYearTo','idMonthTo','idDateTo','lblToYoubi')

	return true;
}

//対象月度(yyyy/mm)の設定
function asSetGatsudo(){

var jDate = $('#idYear').val() + '/' + $('#idMonth').val();

	$('#idhidDateGatsudo').val(jDate);

	//従業員検索レイヤー用hidden項目設定
	$('#hidJyugyoinDefaultYear').val( $('#idYear').val() );
	$('#hidJyugyoinDefaultMonth').val( $('#idMonth').val() );
	$('#hidJyugyoinDefaultDay').val( '01' );
}



//●○●管理区分関数●○●

//管理区分条件変更時、項目制御
function asChangeKanriKubun(){

	if (document.frmKensaku.rdoKanriKbnType[0].checked==true){
	//OR
		$('#idKanriKubun2Selector').show();
		$('#tblKanriKubun123').hide();

	}else{
	//AND
		$('#idKanriKubun2Selector').hide();
		$('#tblKanriKubun123').show();
	}
}


//●○●入力チェック関数●○●

function afKensakuCheck(){

	//★★対象期間★★
	if ($('input[name=rdoKensakuType]:checked').val()==1){
		if ($('input[name=rdoSearch]:checked').val()==1){
		//月度
			//管理者チェック
			if ( asCheckTextYear('idYear')==false ){return false;}
			//未来日チェック
			if ( $('#idhidDateGatsudo').val() > $('#idhidNowGatsudo').val() ){
				alert('未来データの入力できません。');
				return false;
			}
		}else{
		//日付範囲
			//管理者チェック
			if ( asCheckTextYear('idYearFrom')==false ){return false;}
			if ( asCheckTextYear('idYearTo')==false ){return false;}
			//日付妥当性チェック
			if ( cfValidateIsDate_ById('idYearFrom','idMonthFrom','idDateFrom')==false ){return false;}
			if ( cfValidateIsDate_ById('idYearTo','idMonthTo','idDateTo')==false ){return false;}
			//日付大小チェック
			if ( cfValidateDateCompare_ById('idYearFrom','idMonthFrom','idDateFrom','idYearTo','idMonthTo','idDateTo')==false ){return false;}
			//範囲チェック(1ヶ月以内であること)
			var jStart = new Date( $('#idhidDateFrom').val() );
			var jEnd   = new Date( $('#idhidDateTo').val() );
			jStart.setMonth(jStart.getMonth()+1);	//一ヶ月たす
			jEnd.setDate(jEnd.getDate()-1);			//一ヶ月引く
			if ( jStart < jEnd ){
				alert('設定可能な日付の範囲を超えています。');
				return false;
			}
			//未来日チェック
			if ( $('#idhidDateTo').val() > $('#idhidNowToday').val() ){
				alert('未来データの入力できません。');
				return false;
			}
		}
	}else{
		//管理者チェック
		if ( asCheckTextYear('idYearFrom')==false ){return false;}
		//日付妥当性チェック
		if ( cfValidateIsDate_ById('idYearFrom','idMonthFrom','idDateFrom')==false ){return false;}
		//未来日チェック
		if ( $('#idhidDateFrom').val() > $('#idhidNowToday').val() ){
			alert('未来データの入力できません。');
			return false;
		}
	}

	//★★部署名★★
	if ( document.frmKensaku.selBusho.value=="" ){
		alert('部署名を選択してください。');
		return false;
	}

	//★★管理区分★★
	if ( $('input[name=rdoKanriKbnType]:checked').val()==0 ){
		if ( document.frmKensaku.selKanriKbn.value=="" ){
			alert('管理区分を選択してください。');
			return false;
		}
	}

	//★★従業員CD★★
	// 全角から半角へ変更(From)
	cfConvertToHankaku_ById('txtJyugyoin')
	// 数値チェック(From)
	if (!cfValidateIsCode_ById('txtJyugyoin')){return false;}


	return true;
}


//管理者の場合の年のチェック
function asCheckTextYear(vYearId){

	// 全角から半角へ変更(From)
	cfConvertToHankaku_ById(vYearId)
	// 数値チェック(From)
	if (!cfValidateIsCode_ById(vYearId)){return false;}

	//範囲チェック
	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	if ($("#" + vYearId).val() < J_MIN_YEAR){
		$("#" + vYearId).focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < $("#" + vYearId).val()){
		$("#" + vYearId).focus();
		alert(MSG_ERR012);
		return false;
	}
	
	return true;
}


//●○●Cookie関連関数●○●

//Cookie保存
function asSaveCookieData(){

	//日付指定
	csSetCookie("rdoSearch",$('input[name=rdoSearch]:checked').val());

	//従業員区分
<%If Cstr(Session("wk_ComType")) = CON_TENPO And CStr(apstrKintaiShuseiKbn) = "1" Then%>
<%Else%>
	csSetCookie("rdoJugyoinKbn",$('input[name=rdoJugyoinKbn]:checked').val());
<%End If%>

	//表示対象データ
	csSetCookie("rdoTaishou",$('input[name=rdoTaishou]:checked').val());
}

//Cookie取得
function asGetCookieData(){
var jValue

	//日付指定
	jValue = csGetCookie("rdoSearch");
	if (jValue==""){jValue = 1}
	$('input[name=rdoSearch]').val([jValue]);

	//従業員区分
<%If Cstr(Session("wk_ComType")) = CON_TENPO And CStr(apstrKintaiShuseiKbn) = "1" Then%>
<%Else%>
	jValue = csGetCookie("rdoJugyoinKbn");
	if (jValue==""){jValue = 2}
	$('input[name=rdoJugyoinKbn]').val([jValue]);
<%End If%>

	//表示対象データ
	jValue = csGetCookie("rdoTaishou");
	if (jValue==""){jValue = 1}
	$('input[name=rdoTaishou]').val([jValue]);
}

//-->
</script>
<%
End Sub
%>