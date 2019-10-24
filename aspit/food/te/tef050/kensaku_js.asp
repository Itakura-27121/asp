<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索部JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 15.8.20  No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 18.9.20  No.18_037 レスポンス改善(s-867) by 松尾み
'************************************************************************


Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名      : Sub asJavaScript_Kensaku()
'*  機能概要    : 検索画面のJavaScript作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.8.17  新規作成 by 神田
'*              : Rev 15.8.20  No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//Cookie取得
	asGetCookieData();
	//日付設定
	afInnerHtml_Date();
	//disabled制御
	asSetDisabledFromOutputType();

	//出力条件:コメントのdisabled制御
	if ($('#idhidCommentTypeFlg').val()=='0'){
		//単日・範囲コメントの設定が混在していない
		if ($('#idhidCommentTypeVal_0').val()=='0'){
			//単日コメント
			$('#rdoOutputType_3').hide();
			$('#lblOutputType_3').hide();
		}
	}

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


	//------------------------------------------------
	// 検索実行押下時処理
	//------------------------------------------------
	$("#imgReset").click(function () {
		//リセット処理
		document.frmKensaku.reset();
		$('#idSyainNm').html('');
		//Cookie取得
		asGetCookieData();
		//日付設定
		afInnerHtml_Date();
		//disabled制御
		asSetDisabledFromOutputType();
	});



})


//●○●日付関数●○●

//検索条件変更時、日付HTML作成
function afInnerHtml_Date(){

var jInnerHtml = '';

	if (document.frmKensaku.rdoKensakuJouken[0].checked==true){
	//年月日
		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From()',1);
		jInnerHtml = jInnerHtml + '&nbsp;&nbsp;～&nbsp;&nbsp;'
		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearTo','selMonthTo','selDayTo','lblToYoubi','afGetYoubi_To()',1);
		$('#spnDate').html(jInnerHtml);
		afGetYoubi_From();
		afGetYoubi_To();
		$('#spnTitle').html('年月日');
	}else{
	//月度
		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','asSetGatsudo()',0);
		$('#spnDate').html(jInnerHtml);
		asSetGatsudo();
		$('#spnTitle').html('月度');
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
			jNowYear  = '<%= Left(apstrKigyoGatsudo,4) %>';
			jNowMonth = '<%= Right(apstrKigyoGatsudo,2) %>';
			jIdName = '';
			break;
		case 1:
		//日付指定
			if (vYear.indexOf('From') > 0){
				//From
				jNowYear  = '<%= Left(apstrSystemDate,4) %>';
				jNowMonth = '<%= Mid(apstrSystemDate,6,2) %>';
				jNowDate  = '<%= Right(apstrSystemDate,2) %>';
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

var jNowYearFrom = Number(jNowYear)-1;
var jNowYearTo   = Number(jNowYear)+1;
var jHtml = '';
var jIdx;

	//年:システム日付-2～システム日付+1で表示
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
		jHtml = jHtml + '<span id="' + vYoubi + '"></span>'
		jHtml = jHtml + '&nbsp;&nbsp;'
		jHtml = jHtml + '<img src="<%= G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します"'
		jHtml = jHtml + ' onclick=asChangeCalenderClass(true);csSetCalender("idYear' + jIdName + '","idMonth' + jIdName + '","idDate' + jIdName + '","年月日' + jCalName + '","",' + vFunction.replace('()','') + ',"' + jNowYearFrom + '","' + jNowYearTo + '",100,250)>'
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



//●○●disabled制御関連関数●○●

//出力条件によりdisabled制御
function asSetDisabledFromOutputType(){

	switch ($('input[name=rdoOutputType]:checked').val()){
		case '1':
		//申請状況を確認
			$('input[name=rdoShinseiData]').attr('disabled','');			//申請データ
			$('input[name=rdoKinmuKeitai]').attr('disabled','disabled');	//勤務形態
			$('input[name=rdoCommentInput]').attr('disabled','');			//コメント入力
			$('input[name=rdoDisplayOrder]').attr('disabled','disabled');	//出力単位ラジオ
			$('input[name=chkDisplayPage]').attr('disabled','disabled');	//出力単位チェック
			break;

		case '2':
		//申請内容を確認
			$('input[name=rdoShinseiData]').attr('disabled','');	//申請データ
			$('input[name=rdoKinmuKeitai]').attr('disabled','');	//勤務形態
			$('input[name=rdoCommentInput]').attr('disabled','');	//コメント入力
			$('input[name=rdoDisplayOrder]').attr('disabled','');	//出力単位ラジオ
			$('input[name=chkDisplayPage]').attr('disabled','');	//出力単位チェック
			break;

		case '3':
		//コメント
			$('input[name=rdoShinseiData]').attr('disabled','disabled');	//申請データ
			$('input[name=rdoKinmuKeitai]').attr('disabled','disabled');	//勤務形態
			$('input[name=rdoCommentInput]').attr('disabled','disabled');	//コメント入力
			$('input[name=rdoDisplayOrder]').attr('disabled','');			//出力単位ラジオ
			$('input[name=chkDisplayPage]').attr('disabled','');			//出力単位チェック
			if ($('input[name=rdoDisplayOrder]:checked').val()=='2'){
				$('input[name=chkDisplayPage]').attr('disabled','disabled');	//出力単位チェック
			}
			break;
	}
}


//●○●Cookie関連関数●○●

//Cookie保存
function asSaveCookieData(){

	//検索条件
	csSetCookie("rdoKensakuJouken",$('input[name=rdoKensakuJouken]:checked').val());
}

//Cookie取得
function asGetCookieData(){
var jValue

	//検索条件
	jValue = csGetCookie("rdoKensakuJouken");
	if (jValue==""){jValue = 1}
	$('input[name=rdoKensakuJouken]').val([jValue]);
}



//●○●入力チェック関連関数●○●

function afKensakuCheck(){


	//★★対象期間★★
	if (document.frmKensaku.rdoKensakuJouken[0].checked==true){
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
		if (asCheckCompareMonth($('#idYearFrom').val(), $('#idMonthFrom').val(), $('#idDateFrom').val(), $('#idYearTo').val(), $('#idMonthTo').val(), $('#idDateTo').val())==false){
			alert('一ヶ月以内を指定できます');
			$('#idYearFrom').focus();
			return false;
		}
	}else{
	//月度
		//管理者チェック
		if ( asCheckTextYear('idYear')==false ){return false;}
	}

	//★★従業員CD★★
	// 全角から半角へ変更
	cfConvertToHankaku_ById('idTxtShainCd')
	// 数値チェック
	if (!cfValidateIsCode_ById('idTxtShainCd')) { return false; }

    //部署リスト表示チェック
	if ($("#idBushoSelector").val() == null) {
	    alert("部署リストが読み込まれていないため、検索できません。");
	    $("#idBushoSelector").focus();
	    return false;
	}

	return true;
}

//店舗CDとコメント入力方法のチェック
function afCheckCommentType(){

	var jSelTenpoIdx = $('#idTenpoSelector').val();
	var jIdx;

	if (jSelTenpoIdx=='0'){
		//店舗:選択無し
		if ($('#idhidCommentTypeFlg').val()=='1'){
			//単日・範囲コメントの設定が混在している
			alert('店舗によりマスタの設定が異なるので、店舗を選択してください');
			$('#idTenpoSelector').focus();
			return false;
		}
	}

	for (jIdx=0; jIdx<=$('#idhidCommentTypeCount').val(); jIdx++){
		if ($('#idhidCommentTypeTenpo_' + jIdx).val()==jSelTenpoIdx){
			if ($('#idhidCommentTypeVal_' + jIdx).val()=='0'){
				//その店舗の設定は「単日」コメント
				if ($('input[name=rdoOutputType]:checked').val()=='3'){
					alert('選択した店舗では、出力条件でコメントを選択出来ません');
					$('#idTenpoSelector').focus();
					return false;
				}
			}else{
				//その店舗の設定は「範囲」コメント
			}
			$('#idhidShinseiType').val($('#idhidCommentTypeVal_' + jIdx).val());
		}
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

//1ヶ月チェック
//  引数1と引数2の日付範囲が1ヶ月であること
//  vDate1,vDate2 : yyyy/mm/dd形式
function asCheckCompareMonth(vFromYear, vFromMonth, vFromDate, vToYear, vToMonth, vToDate){

	var jDateFr = String(vFromYear) + String(vFromMonth) + String(vFromDate);
	var jDateTo = String(vToYear) + String(vToMonth) + String(vToDate);
	var jDateHani;

	if (vFromDate == '01'){
	//１日～末日
		if (String(vFromYear) + String(vFromMonth) != String(vToYear) + String(vToMonth)){
			return false;
		}
	}else{
	//１日以外はselDayFromの翌月の前日迄
		if (vFromMonth == '12'){
		//12月
			jDateHani = eval(eval(jDateFr) + 10000 - 1100 - 1);
		}
		else{
			jDateHani = eval(eval(jDateFr) + 100 - 1);
		}
		if (eval(jDateTo) > eval(jDateHani)){
			return false;
		}
	}
	return true;
}


//●○●hidden保持関数●○●

function asSetToHiddenFromKensaku(){


	var jShinseiData  = $('input[name=rdoShinseiData]:checked').val();
	var jKinmuKeitai  = $('input[name=rdoKinmuKeitai]:checked').val();
	var jCommentInput = $('input[name=rdoCommentInput]:checked').val();
	var jDisplayOrder = $('input[name=rdoDisplayOrder]:checked').val();
	var jDisplayPage  = $('input[name=chkDisplayPage]:checked').val();


	switch ($('input[name=rdoOutputType]:checked').val()){
		case '1':
		//申請状況を確認
			jKinmuKeitai  = 3;
			jDisplayOrder = 1;
			jDisplayPage  = '';
			break;

		case '3':
		//コメント
			jShinseiData  = 3;
			jKinmuKeitai  = 3;
			jCommentInput = 3;
			if ($('input[name=rdoDisplayOrder]:checked').val()=='2'){
				jDisplayPage  = '';
			}
			break;
	}


	$('#idhidOutputType').val( $('input[name=rdoOutputType]:checked').val() );		//出力条件[1:申請状況を確認/2:申請内容を確認/3:コメント]
	$('#idhidKensakuJouken').val( $('input[name=rdoKensakuJouken]:checked').val() );//検索条件[1:年月日/2:月度]
	$('#idhidSelDateGatsudo').val( $('#idhidDateGatsudo').val() );					//月度[yyyy/mm]
	$('#idhidSelDateFrom').val( $('#idhidDateFrom').val() );						//年月日From[yyyy/mm/dd]
	$('#idhidSelDateTo').val( $('#idhidDateTo').val() );							//年月日To[yyyy/mm/dd]
	$('#idhidselTenpo').val( $('#idTenpoSelector').val() );							//検索店舗INDEX
	$('#idhidselBusho').val( $('#idBushoSelector').val() );							//部署CD
	$('#idhidJugyouinKubun').val( $('input[name=rdoJugyouinKubun]:checked').val() );//従業員区分[1:社員/2:PA/3:全員]
	$('#idhidShainCode').val( $('#idTxtShainCd').val() );							//従業員CD
	$('#idhidShinseiData').val( jShinseiData );										//申請データ[1:有/2:無/3:全て]
	$('#idhidKinmuKeitai').val( jKinmuKeitai );										//勤務形態[1:出勤/2:休暇/3:全て]
	$('#idhidCommentInput').val( jCommentInput );									//コメント入力[1:有/2:無/3:全て]
	$('#idhidDisplayOrder').val( jDisplayOrder );									//出力単位ラジオ[1:従業員/2:年月日]
	$('#idhidDisplayPage').val( jDisplayPage );										//出力単位チェック[1:選択した出力単位で改頁する]

}



//-->
</script>
<%
End Sub
%>
