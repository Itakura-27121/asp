<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.3 新規作成 by 福岡
'*                : Rev 24.7.26  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
%>

<%
Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Kensaku()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.3 新規作成 by 福岡
'*                : Rev 24.7.26  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//Cookie取得
	asGetCookieData()
	//日付作成
	afInnerHtml_Date()

	//リセットボタン押下処理
	$("#imgReset").click(function () {
		//フォームのリセット
		document.frmKensaku.reset();
		//Cookie取得
		asGetCookieData()
		//日付作成
		afInnerHtml_Date()
		//科目セレクト初期化
		$("#idKoguchiGenkinKamokuSelector").val($("#idKoguchiGenkinKamokuSelector>option:first").val());
		
		afChgOutputOrder()
	});

	//ボタンの表示
	$('.imgSearch').show();

	afChgOutputOrder()

	//出力順変更時処理
	$("#rdoOutputOrder_1").click(function () {
		document.getElementById('chkTotalOnly').checked = false;
		document.getElementById('chkTotalOnly').disabled = true;
	});
	$("#rdoOutputOrder_2").click(function () {
		document.getElementById('chkTotalOnly').disabled = false;
	});
	$("#rdoOutputOrder_3").click(function () {
		document.getElementById('chkTotalOnly').disabled = false;
	});
	$("#rdoOutputOrder_4").click(function () {
		document.getElementById('chkTotalOnly').disabled = false;
	});
})

//出力順変更時の合計のみの制御
function afChgOutputOrder(){
	if (document.getElementById('chkTotalOnly')){
		if ($('input[name=rdoOutputOrder]:checked').val() == 1){
			document.getElementById('chkTotalOnly').disabled = true;
		}else{
			document.getElementById('chkTotalOnly').disabled = false;
		}
	}
}

//●○●日付関数●○●

//検索条件変更時、日付HTML作成
function afInnerHtml_Date(){

var jInnerHtml = '';
var jInnerHtml_2 = '';

	if ($('input[name=rdoTargetDateKubun]:checked').val()=='0'){
	// 単日指定
		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From()',0);
		$('#spnDate_From').html(jInnerHtml);
		$('#spnDate_To').hide();
		afGetYoubi_From();
	}else{
		//日付範囲指定
		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From()',1);
		jInnerHtml = jInnerHtml + '&nbsp;&nbsp;～'
<%	If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
		//PC
		jInnerHtml = jInnerHtml + '&nbsp;&nbsp;'
<%	End If%>
		jInnerHtml_2 = jInnerHtml_2 + afCreateDateHtml('selYearTo','selMonthTo','selDayTo','lblToYoubi','afGetYoubi_To()',1);

<%	If Not cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
		//PC
		$('#spnDate_From').html(jInnerHtml + jInnerHtml_2);
<%	Else%>
		//タブレット
		$('#spnDate_From').html(jInnerHtml);
		$('#spnDate_To').html(jInnerHtml_2);
		$('#spnDate_To').show();
<%	End If%>
		afGetYoubi_From();
		afGetYoubi_To();
	}
}

//日付HTML作成関数
function afCreateDateHtml(vYear, vMonth, vDate, vYoubi, vFunction, vFlg){

//初期値
var jDate;
var jNowYear;
var jNowMonth;
var jNowDate;
var jIdName  = '';
var jCalName = '';

	switch (vFlg) {
		case 0:
		//単日
			jNowYear  = '<%= Left(apstrSystemDate,4) %>';
			jNowMonth = '<%= Mid(apstrSystemDate, 6, 2) %>';
			jNowDate  = '<%= Right(apstrSystemDate, 2) %>';
			jIdName  = 'From';
			break;
		case 1:
		//範囲
			if (vYear.indexOf('From') > 0){
				//From
				jNowYear  = '<%= Left(apstrKitenbi,4) %>';
				jNowMonth = '<%= Mid(apstrKitenbi, 6, 2) %>';
				jNowDate  = '<%= Right(apstrKitenbi, 2) %>';
				jIdName = 'From'
			}else{
				//To
				jNowYear  = '<%= Left(apstrSystemDate,4) %>';
				jNowMonth = '<%= Mid(apstrSystemDate,6,2) %>';
				jNowDate  = '<%= Right(apstrSystemDate,2) %>';
				jIdName = 'To'
			}
			jCalName = jIdName;
			break;
	}

var jNowYearFrom = Number(jNowYear)-2;
var jNowYearTo   = Number(jNowYear)+2;
var jHtml = '';
var jIdx;

	//年:システム日付-2～システム日付+2で表示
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
	jHtml = jHtml + '</select>月'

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
	jHtml = jHtml + ' onclick=csSetCalender("idYear' + jIdName + '","idMonth' + jIdName + '","idDate' + jIdName + '","対象期間' + jCalName + '","",' + vFunction.replace('()','') + ',"' + jNowYearFrom + '","' + jNowYearTo + '",100,250)>'

	return jHtml;
}

//対象年月日(From)の曜日取得
function afGetYoubi_From(){

var jDate = $('#idYearFrom').val() + '/' + $('#idMonthFrom').val() + '/' + $('#idDateFrom').val();

	$('#idhidDateFrom').val(jDate);
	cfSetWeekdayName_ById('idYearFrom','idMonthFrom','idDateFrom','lblFromYoubi');

	return true;
}

//対象年月日(To)の曜日取得
function afGetYoubi_To(){

var jDate = $('#idYearTo').val() + '/' + $('#idMonthTo').val() + '/' + $('#idDateTo').val();

	$('#idhidDateTo').val(jDate);
	cfSetWeekdayName_ById('idYearTo','idMonthTo','idDateTo','lblToYoubi');

	return true;
}

//対象月度(yyyy/mm)の設定
function asSetGatsudo(){

var jDate = $('#idYear').val() + '/' + $('#idMonth').val();

	$('#idhidDateGatsudo').val(jDate);

}


//●○●入力チェック関数●○●

function afKensakuCheck(){

	//★★対象期間★★
	if ($('input[name=rdoTargetDateKubun]:checked').val()=='0'){
	//単日
		//管理者チェック
		if ( asCheckTextYear('idYearFrom')==false ){return false;}
		//日付妥当性チェック
		if ( cfValidateIsDate_ById('idYearFrom','idMonthFrom','idDateFrom')==false ){return false;}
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
/*
		var jStart = new Date( $('#idhidDateFrom').val() );
		var jEnd   = new Date( $('#idhidDateTo').val() );
		jStart.setMonth(jStart.getMonth()+1);	//一ヶ月たす
		jStart.setDate(jStart.getDate()-1);		//一日ひく

		if ( jStart < jEnd ){
			alert('対象期間は1ヶ月以内で入力してください。');
			return false;
		}
*/
	}

	//★★店舗名★★
	if ( document.getElementById('idTenpoSelector').value=="" ){
		alert('店舗名を選択してください。');
		return false;
	}

	//★★科目名★★
	if ( document.getElementById('idKoguchiGenkinKamokuSelector').value=="" ){
		alert('科目名を選択してください。');
		return false;
	}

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

	//対象期間
	csSetCookie("rdoTargetDateKubun",$('input[name=rdoTargetDateKubun]:checked').val());

	//出力順
	if ( document.frmKensaku.rdoOutputOrder ){
		// 企業の場合
		if ($('input[name=rdoOutputOrder]:checked').val() == 4){
			if ( document.getElementById('rdoOutputOrder_4') ){
			//出力順
			csSetCookie("rdoOutputOrder",$('input[name=rdoOutputOrder]:checked').val());
			}
		}else{
			//出力順
			csSetCookie("rdoOutputOrder",$('input[name=rdoOutputOrder]:checked').val());
		}
	}

	//店舗明細無し
	if ( document.getElementById('chkTotalOnly') ){
		csSetCookie("chkTotalOnly",$("#chkTotalOnly").checked());
	}
}

//Cookie取得
function asGetCookieData(){
var jValue

	//対象期間
	jValue = csGetCookie("rdoTargetDateKubun");
	if (jValue==""){jValue = 1}
	$('input[name=rdoTargetDateKubun]').val([jValue]);

	//出力順
	if ( document.frmKensaku.rdoOutputOrder ){
		jValue = csGetCookie("rdoOutputOrder");
		if (jValue==""){jValue = 1}
		$('input[name=rdoOutputOrder]').val([jValue]);
	}

	//店舗明細無し
	if ( document.getElementById('chkTotalOnly') ){
		jValue = csGetCookie("chkTotalOnly");
		if (jValue == "true"){
			document.getElementById('chkTotalOnly').checked = true;
		}else{
			document.getElementById('chkTotalOnly').checked = false;
		}		
	}
}

//●○●科目関連関数●○●

//科目変更時
function asChangeKamoku(){
	var jIdy;
	var jText = "";

	for(jIdy=0;jIdy<document.getElementById('idKoguchiGenkinKamokuSelector').options.length;jIdy++){  

		if(document.getElementById('idKoguchiGenkinKamokuSelector').options[jIdy].selected){
			if (jText != ""){
				jText = jText + ",";
			}
			jText = jText + document.getElementById('idKoguchiGenkinKamokuSelector').options[jIdy].text
		}
	}

	// 隠し項目に名称をセット
	$('#idhidKamokuNm').val(escape(jText));
}
//-->
</script>
<%
End Sub
%>