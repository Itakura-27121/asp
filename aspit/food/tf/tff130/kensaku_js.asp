<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Kensaku()
'*  機能概要　　: 検索画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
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
	});

	//ボタンの表示
	$('#imgInsert').show();
	$('#imgSearch').show();
	$('#imgPreview').show();
	$('#imgPdfBase').show();

	<%If apstrPhase = P_CON_PHASE_BACK Then%>
		//戻るボタン押下時、検索実行処理をする
		asKensakuExecute_FromBack();
	<%End If%>

})



//●○●日付関数●○●

//検索条件変更時、日付HTML作成
function afInnerHtml_Date(){

var jInnerHtml = '';
var jInnerHtml_2 = '';

	if ($('input[name=rdoKounyuDateKubun]:checked').val()=='0'){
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
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
		//スマホ
		jInnerHtml = jInnerHtml + '<br>'
<%	End If%>
		jInnerHtml_2 = jInnerHtml_2 + afCreateDateHtml('selYearTo','selMonthTo','selDayTo','lblToYoubi','afGetYoubi_To()',1);

<%	If Not cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
		//PC・スマホ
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
	jHtml = jHtml + ' onclick=csSetCalender("idYear' + jIdName + '","idMonth' + jIdName + '","idDate' + jIdName + '","購入日' + jCalName + '","",' + vFunction.replace('()','') + ',"' + jNowYearFrom + '","' + jNowYearTo + '",100,250)>'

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



//●○●入力チェック関数●○●

function afKensakuCheck(){

	//★★購入日★★
	if ($('input[name=rdoKounyuDateKubun]:checked').val()=='0'){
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

//範囲チェックはとりあえずコメントアウト[2013/01/17]
//		//範囲チェック(1ヶ月以内であること)
//		var jStart = new Date( $('#idhidDateFrom').val() );
//		var jEnd   = new Date( $('#idhidDateTo').val() );
//		jStart.setMonth(jStart.getMonth()+1);	//開始月を一ヶ月足し一日引く
//		jStart.setDate(jStart.getDate()-1);
//		if ( jStart < jEnd ){
//			alert('購入日は1ヶ月以内で入力してください。');
//			return false;
//		}

	}

	//★★店舗名★★
	if ( document.frmKensaku.selTenpo.value=="" ){
		alert('店舗名を選択してください。');
		return false;
	}

	//★★購入先名★★
	//SQL文字チェック
	cfValidateSQL_ById('idtxtKounyuSaki');
	//桁数チェック
	if (cfValidateZenkakuLength_ById("idtxtKounyuSaki", 100)==false){return false;}

	//★★伝票番号★★
	// 全角から半角へ変更
	cfConvertToHankaku_ById('idtxtDenpyoFrom');
	cfConvertToHankaku_ById('idtxtDenpyoTo');
	// 数値チェック
	if (cfValidateIsCode_ById('idtxtDenpyoFrom')==false){return false;}
	if (cfValidateIsCode_ById('idtxtDenpyoTo')  ==false){return false;}
	// 大小チェック
	if (cfValidateNumCompare_ById('idtxtDenpyoFrom','idtxtDenpyoTo')==false){return false;}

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

	//検索条件[単日指定/範囲指定]
	csSetCookie("rdoKounyuDateKubun",$('input[name=rdoKounyuDateKubun]:checked').val());
	//検索条件[事業者情報]
	csSetCookie("rdoJigyosha",$('input[name=rdoJigyosha]:checked').val());
}

//Cookie取得
function asGetCookieData(){
var jValue

	//検索条件[単日指定/範囲指定]
	jValue = csGetCookie("rdoKounyuDateKubun");
	if (jValue==""){jValue = 1}
	$('input[name=rdoKounyuDateKubun]').val([jValue]);
	//検索条件[事業者情報]
	jValue = csGetCookie("rdoJigyosha");
	if (jValue==""){jValue = 9}
	$('input[name=rdoJigyosha]').val([jValue]);
}


//●○●画面遷移関数●○●
//戻るボタン押下時の検索実行
function asKensakuExecute_FromBack(){

	if (asKensakuLoadFrom_FromBack()){
		//値を設定
		$('#idYearFrom').val('<%= Left(Request("hidKenDateFrom"), 4)%>');
		$('#idMonthFrom').val('<%=Mid(Request("hidKenDateFrom"), 6, 2)%>');
		$('#idDateFrom').val('<%= Right(Request("hidKenDateFrom"), 2)%>');
		$('#idYearTo').val('<%= Left(Request("hidKenDateTo"), 4)%>');
		$('#idMonthTo').val('<%=Mid(Request("hidKenDateTo"), 6, 2)%>');
		$('#idDateTo').val('<%= Right(Request("hidKenDateTo"), 2)%>');
		$('#idhidDateFrom').val('<%=Request("hidKenDateFrom")%>');
		$('#idhidDateTo').val('<%=Request("hidKenDateTo")%>');
		$('#idKigyoSelector').val('<%=Request("hidKenKigyoCd")%>');
		$('#idTenpoSelector').val([<%=Request("hidKenTenpoIdx")%>]);
		$('#idtxtKounyuSaki').val('<%=Request("hidKenName")%>');
		$('#idtxtDenpyoFrom').val('<%=Request("hidKenNumFrom")%>');
		$('#idtxtDenpyoTo').val('<%=Request("hidKenNumTo")%>');
		$('input[name=rdoKakunin]').val(['<%=Request("hidKenKakunin")%>']);
		$('input[name=rdoJigyosha]').val(['<%=Request("hidKenJigyosha")%>']);
		//検索実行
		asLoadExecute("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);
		return;
	}else{
		//もう一度判定処理
		setTimeout(function() { asKensakuExecute_FromBack() }, 100);
	}
}

//共通SelectBoxのAjax処理の判定
function asKensakuLoadFrom_FromBack(){

	// ロード中の場合処理を抜ける
	if (agKigyoSelect_LoadFlag == true){return false;}
	if (agTenpoSelect_LoadFlag == true){return false;}

	return true;
}


//-->
</script>
<%
End Sub
%>