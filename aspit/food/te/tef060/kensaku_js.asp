<!-- kensaku_js.asp -->
<%
'************************************************************************
'*	ファイル名　: kensaku_js.asp
'*  機能概要　　: 検索画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　　: Rev 12.6.13  FL管理表からの遷移を追加 by 神田
'*  　　　　　　: Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*  　　　　　　: Rev 14.07.25 勤怠シフト改修一次 by 樋野
'*  　　　　    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　  : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*  　　　　    : Rev 15.9.2 コードチェック対応 by 佐藤
'*              : Rev 18.9.20  No.18_037 レスポンス改善(s-867) by 松尾み
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
%>

<%
Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Kensaku()
'*  機能概要　: 検索部のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*　　　　　　: Rev 14.07.25 勤怠シフト改修一次 by 樋野
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　  : Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
    Call csFixKeyCookie()
%>
<script Language="JavaScript">
<!--

$(function () {

	//Cookie読込
//	asGetCookieKensaku(true);

	//日付HTML作成
	afInnerHtml_Date();

<%	If apblnBackFlag_tar94 Then%>
	//FL管理表(tar94*)から遷移してきた場合
		//Disabled制御
		asKensakuDisabled_tar94(true);
		//検索実行
		asKensakuExecute_tar94();
<%	End If%>

    if ($('#hidPageMove').val() != 0){
    	//期間シフト入力(tef21*)or予実表(ter10*)から遷移してきた場合
		//検索実行
		asKensakuExecute_tar94();
    }
    
	//Reset処理の設定
	$('#imgKensakuReset').click(function (){
		//Reset
		document.frmSearch.reset();
		
		//従業員名をクリア
		$('#idSyainNm').text('');

	    //Cookie読込
	    asGetCookieKensaku(false);

		//日付HTML作成
		afInnerHtml_Date();

	});

	//従業員CDのonchange処理の設定
	$('#idTxtShainCd').change(function (){
		//氏名をクリアにする
		$('#idSyainNm').text('');
	});
	
})

<%Call csFuncIsCode()
  Call csFuncIsNumeric2()
  Call csFuncNumcompare()%>


//●○●FL管理表からの画面遷移処理●○●

//検索条件・年月日・店舗をdisabled制御
function asKensakuDisabled_tar94(vFlag){

	document.frmSearch.radKensakuJyouken[0].disabled = vFlag;
	document.frmSearch.radKensakuJyouken[1].disabled = vFlag;
	document.frmSearch.radKensakuJyouken[2].disabled = vFlag;
	document.frmSearch.radKensakuJyouken[3].disabled = vFlag;
	document.frmSearch.radHyojiJyouken[0].disabled = vFlag;
	document.frmSearch.radHyojiJyouken[1].disabled = vFlag;
	document.frmSearch.selYearFrom.disabled  = vFlag;
	document.frmSearch.selMonthFrom.disabled = vFlag;
	document.frmSearch.selDayFrom.disabled   = vFlag;
	if (vFlag){
		$('.imgCalender').attr('disabled','disabled');
		$('.imgCalender').attr('src','<%= G_CON_IMG_CALENDER_DIS %>');
		$('.imgCalender').removeClass('point');
	}else{
		$('.imgCalender').attr('disabled','');
		$('.imgCalender').attr('src','<%= G_CON_IMG_CALENDER %>');
		$('.imgCalender').addClass('point');
	}
}

//初期表示→検索実行処理
function asKensakuExecute_tar94(){

	if (asKensakuLoadFrom_tar94()){
		//検索実行
		$('#imgSearch').click();
		return;
	}else{
		//もう一度判定処理
		setTimeout(function() { asKensakuExecute_tar94() }, 100);
	}
}

//共通SelectBoxのAjax処理の判定
function asKensakuLoadFrom_tar94(){

	// ロード中の場合処理を抜ける
	<%If Clng(apintMode) = 1 Then 'ジーログイン時のみ%>
    	if (ag_idKigyoSelector_LoadFlag){return false;}
    <%End If %>
    <%if Clng(apintTenpoKbn) = 1 Then '本部ログイン時のみ%>
    	if (ag_idTenpoSelector_LoadFlag){return false;}
    <%End If %>
	if (ag_idBushoSelector_LoadFlag){return false;}
	if (ag_idKanriKubunSelector_LoadFlag){return false;}
	if (ag_idKanriKubunSelector2_LoadFlag){return false;}
	if (ag_idKanriKubunSelector3_LoadFlag){return false;}
	return true;
}


//●○●Cookie関数●○●

<%'
'************************************************************************
'*  JS関数名    : asGetCookieKensaku
'*  機能概要    : Cookie取得
'*  引数        : vDefaultFlg :true→初期表示 false→リセット
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function asGetCookieKensaku(vDefaultFlg) {

var jValue

    if(vDefaultFlg){
        //初期表示時
        <%	If Not apblnBackFlag_tar94 And apintPageMove = 0 Then%>
            //検索条件
	        jValue = csGetCookie('radKensakuJyouken');
	        if (jValue==''){jValue = 1}
	        $("#radKensakuJyouken" + jValue).attr('checked', 'checked');

            //表示条件
	        jValue = csGetCookie('radHyojiJyouken');
	        if (jValue==''){jValue = 1}
	        $("#radHyojiJyouken" + jValue).attr('checked', 'checked');
        <%End If %>
    }else{
        //入力リセット時
        //検索条件
        jValue = csGetCookie('radKensakuJyouken');
        if (jValue==''){jValue = 1}
        $("#radKensakuJyouken" + jValue).attr('checked', 'checked');

        //表示条件
        jValue = csGetCookie('radHyojiJyouken');
        if (jValue==''){jValue = 1}
        $("#radHyojiJyouken" + jValue).attr('checked', 'checked');
    }

    //申請/予定を表示する
	jValue = csGetCookie('chkShinseiYotei');
	if (jValue=='true'){
    	$("#idchkShinseiYotei").attr('checked', 'checked');
    }else{
    	$("#idchkShinseiYotei").attr('checked', '');
    }

    //人件費予算/予測を表示する
	jValue = csGetCookie('chkJinkenhi');
	if (jValue=='true'){
    	$("#idchkJinkenhi").attr('checked', 'checked');
    }else{
    	$("#idchkJinkenhi").attr('checked', '');
    }

    //必要合計人数を表示する
	jValue = csGetCookie('chkHituyoNinzu');
	if (jValue=='true'){
    	$("#idchkHituyoNinzu").attr('checked', 'checked');
    }else{
    	$("#idchkHituyoNinzu").attr('checked', '');
    }

    //所属単位-店舗
	jValue = csGetCookie('chkShozokuTanni_Tenpo');
	if (jValue=='true'){
    	$("#idShozokuTanni_Tenpo").attr('checked', 'checked');
    }else{
    	$("#idShozokuTanni_Tenpo").attr('checked', '');
    }

    //所属単位-部署
	jValue = csGetCookie('chkShozokuTanni_Busho');
	if (jValue=='true'){
    	$("#idShozokuTanni_Busho").attr('checked', 'checked');
    }else{
    	$("#idShozokuTanni_Busho").attr('checked', '');
    }

    //入力方法
	jValue = csGetCookie('rdoNyuryoku');
	if (jValue==''){jValue = 0}
	$("#rdoNyuryoku_" + jValue).attr('checked', 'checked');

    //複写先表示内容
	jValue = csGetCookie('rdoCopyToDisplay');
	if (jValue==''){jValue = 0}
	$("#rdoCopyToDisplay_" + jValue).attr('checked', 'checked');

    //表示順
    jValue = csGetCookie('rdoSort');
    if (jValue==''){jValue = 0}
    $("#rdoSort_" + jValue).attr('checked', 'checked');

	document.frmSearch.hidSort.value = $("input[name=rdoSort]:checked").val();

}

//Cookie設定
function asSetCookieKensaku() {

var jValue;

	//検索条件
	csSetCookie('radKensakuJyouken', $("input[name=radKensakuJyouken]:checked").val());
	//表示条件
	csSetCookie('radHyojiJyouken', $("input[name=radHyojiJyouken]:checked").val());

	//申請/予定を表示する
	if ($("input[name=chkShinseiYotei]").attr('checked') == true){
    	jValue = 1;
    }else{
    	jValue = "";
    }
	csSetCookie('chkShinseiYotei', jValue);

	//人件費予算/予測を表示する
	if ($("input[name=chkJinkenhi]").attr('checked') == true){
    	jValue = 1;
    }else{
    	jValue = "";
    }
	csSetCookie('chkJinkenhi', jValue);

	//必要合計人数を表示する
	if ($("input[name=chkHituyoNinzu]").attr('checked') == true){
    	jValue = 1;
    }else{
    	jValue = "";
    }
	csSetCookie('chkHituyoNinzu', jValue);

	//所属単位-店舗
	if ($("input[name=chkShozokuTanni_Tenpo]").attr('checked') == true){
    	jValue = 1;
    }else{
    	jValue = "";
    }
	csSetCookie('chkShozokuTanni_Tenpo', jValue);

	//所属単位-部署
	if ($("input[name=chkShozokuTanni_Busho]").attr('checked') == true){
    	jValue = 1;
    }else{
    	jValue = "";
    }
	csSetCookie('chkShozokuTanni_Busho', jValue);

	//入力方法
	csSetCookie('rdoNyuryoku', $("input[name=rdoNyuryoku]:checked").val());
	//複写先表示内容
	csSetCookie('rdoCopyToDisplay', $("input[name=rdoCopyToDisplay]:checked").val());
	//表示順
	csSetCookie('rdoSort', $("input[name=rdoSort]:checked").val());

}


//●○●disabled制御関数●○●
<%'
'************************************************************************
'*  JS関数名    : asSetDisabled_KensakuJouken
'*  機能概要    : 各項目のdisabled制御関数
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function asSetDisabled_KensakuJouken(){

	if (document.frmSearch.radKensakuJyouken[2].checked){
    //警告者を表示する
        //表示条件-disabled
        document.frmSearch.radHyojiJyouken[0].disabled = true;
        document.frmSearch.radHyojiJyouken[1].disabled = true;
        //年月日
        $("#idLblDate").html("対象期間");
		$("#trCopyToDate").hide();      //複写先年月日を非表示
        //表示内容-「警告者のみ表示する」をdisabled
		document.frmSearch.chkShinseiYotei.disabled = false;
		document.frmSearch.chkJinkenhi.disabled = false;
		document.frmSearch.chkHituyoNinzu.disabled = false;
		document.frmSearch.chkKeikokusha.disabled = true;
		document.frmSearch.chkShozokuTanni_Tenpo.disabled = false;
		document.frmSearch.chkShozokuTanni_Busho.disabled = false;
		//警告条件-disabled解除
		document.frmSearch.txtTimeFrom.disabled     = false;
		document.frmSearch.txtTimeTo.disabled       = false;
		document.frmSearch.txtWorkTimeFrom.disabled = false;
		document.frmSearch.txtWorkTimeTo.disabled   = false;
		document.frmSearch.txtRestTime.disabled     = false;
		$('#tdKeikoku :text').removeClass('txtDisabled');
	    //入力方法-disabled解除
        document.frmSearch.rdoNyuryoku[0].disabled = false;
        document.frmSearch.rdoNyuryoku[1].disabled = false;
        document.frmSearch.rdoNyuryoku[2].disabled = false;
	    //複写先表示内容-disabled
        document.frmSearch.rdoCopyToDisplay[0].disabled = true;
        document.frmSearch.rdoCopyToDisplay[1].disabled = true;
        document.frmSearch.rdoCopyToDisplay[2].disabled = true;
        document.frmSearch.rdoCopyToDisplay[3].disabled = true;
	    //表示順-disabled解除
        document.frmSearch.rdoSort[0].disabled = false;
        document.frmSearch.rdoSort[1].disabled = false;

	}else if (document.frmSearch.radKensakuJyouken[3].checked){
	//メールを送信する
        //表示条件-disabled
        document.frmSearch.radHyojiJyouken[0].disabled = true;
        document.frmSearch.radHyojiJyouken[1].disabled = true;
        //年月日
        $("#idLblDate").html("対象期間");
		$("#trCopyToDate").hide();      //複写先年月日を非表示
	    $("#trCopyDisplay").hide();     //複写先表示内容を非表示
        //表示内容-disabled
		document.frmSearch.chkShinseiYotei.disabled = true;
		document.frmSearch.chkJinkenhi.disabled = true;
		document.frmSearch.chkHituyoNinzu.disabled = true;
		document.frmSearch.chkKeikokusha.disabled = true;
		document.frmSearch.chkShozokuTanni_Tenpo.disabled = true;
		document.frmSearch.chkShozokuTanni_Busho.disabled = true;
		//警告条件-disabled
		document.frmSearch.txtTimeFrom.disabled     = true;
		document.frmSearch.txtTimeTo.disabled       = true;
		document.frmSearch.txtWorkTimeFrom.disabled = true;
		document.frmSearch.txtWorkTimeTo.disabled   = true;
		document.frmSearch.txtRestTime.disabled     = true;
		$('#tdKeikoku :text').addClass('txtDisabled');
	    //入力方法-disabled
        document.frmSearch.rdoNyuryoku[0].disabled = true;
        document.frmSearch.rdoNyuryoku[1].disabled = true;
        document.frmSearch.rdoNyuryoku[2].disabled = true;
	    //複写先表示内容-disabled
        document.frmSearch.rdoCopyToDisplay[0].disabled = true;
        document.frmSearch.rdoCopyToDisplay[1].disabled = true;
        document.frmSearch.rdoCopyToDisplay[2].disabled = true;
        document.frmSearch.rdoCopyToDisplay[3].disabled = true;
	    //表示順-部署順を選択してdisabled
        document.frmSearch.rdoSort[0].disabled = true;
        document.frmSearch.rdoSort[1].disabled = true;
        if(document.frmSearch.rdoSort[0].checked == true){
            document.frmSearch.rdoSort[2].checked = true;
        }

    }else{
    //シフトを作成する、シフトを作成する(複写)
        //表示条件-disabled解除
        document.frmSearch.radHyojiJyouken[0].disabled = false;
        document.frmSearch.radHyojiJyouken[1].disabled = false;
        //年月日
        if (document.frmSearch.radKensakuJyouken[0].checked){
        //シフトを作成する
            if (document.frmSearch.radHyojiJyouken[0].checked){
                $("#idLblDate").html("年月日");
                $("#idLblKeikokusha").html("警告者のみ表示する");
            }else{
                $("#idLblDate").html("対象期間");
                $("#idLblKeikokusha").html("警告対象日のみ表示する");
            }
		    $("#trCopyToDate").hide();      //複写先年月日を非表示
	        //複写先表示内容-disabled
            document.frmSearch.rdoCopyToDisplay[0].disabled = true;
            document.frmSearch.rdoCopyToDisplay[1].disabled = true;
            document.frmSearch.rdoCopyToDisplay[2].disabled = true;
            document.frmSearch.rdoCopyToDisplay[3].disabled = true;
            //表示内容-disabled解除
		    document.frmSearch.chkShinseiYotei.disabled = false;
		    document.frmSearch.chkJinkenhi.disabled = false;
		    document.frmSearch.chkHituyoNinzu.disabled = false;
		    document.frmSearch.chkKeikokusha.disabled = false;
		    document.frmSearch.chkShozokuTanni_Tenpo.disabled = false;
		    document.frmSearch.chkShozokuTanni_Busho.disabled = false;
        }else{
        //シフトを作成する(複写)
            if (document.frmSearch.radHyojiJyouken[0].checked){
                $("#idLblDate").html("複写元年月日");
                $("#idLblDateCopyTo").html("複写先年月日");
                $("#idLblKeikokusha").html("警告者のみ表示する");
            }else{
                $("#idLblDate").html("複写元対象期間");
                $("#idLblDateCopyTo").html("複写先対象期間");
                $("#idLblKeikokusha").html("警告対象日のみ表示する");
            }
		    $("#trCopyToDate").show();      //複写先年月日を表示
	        //複写先表示内容-disabled
            document.frmSearch.rdoCopyToDisplay[0].disabled = false;
            document.frmSearch.rdoCopyToDisplay[1].disabled = false;
            document.frmSearch.rdoCopyToDisplay[2].disabled = false;
            document.frmSearch.rdoCopyToDisplay[3].disabled = false;
            //表示内容-「警告者のみ表示する」をdisabled
		    document.frmSearch.chkShinseiYotei.disabled = false;
		    document.frmSearch.chkJinkenhi.disabled = false;
		    document.frmSearch.chkHituyoNinzu.disabled = false;
		    document.frmSearch.chkKeikokusha.disabled = true;
		    document.frmSearch.chkShozokuTanni_Tenpo.disabled = false;
		    document.frmSearch.chkShozokuTanni_Busho.disabled = false;
        }
		//警告条件-disabled解除
		document.frmSearch.txtTimeFrom.disabled     = false;
		document.frmSearch.txtTimeTo.disabled       = false;
		document.frmSearch.txtWorkTimeFrom.disabled = false;
		document.frmSearch.txtWorkTimeTo.disabled   = false;
		document.frmSearch.txtRestTime.disabled     = false;
		$('#tdKeikoku :text').removeClass('txtDisabled');
	    //入力方法-disabled解除
        document.frmSearch.rdoNyuryoku[0].disabled = false;
        document.frmSearch.rdoNyuryoku[1].disabled = false;
        document.frmSearch.rdoNyuryoku[2].disabled = false;
	    //表示順-disabled解除
        document.frmSearch.rdoSort[0].disabled = false;
        document.frmSearch.rdoSort[1].disabled = false;
	}
}

//●○●日付関数●○●
//①←対象期間(FROM)/複写元対象期間(FROM)
//②←対象期間(TO)
//②'←複写元対象期間(TO)
//③←複写先対象期間(FROM)
//④←複写先対象期間(TO)

//
<%'
'************************************************************************
'*  JS関数名    : afInnerHtml_Date
'*  機能概要    : 検索条件変更時の日付HTML作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afInnerHtml_Date(){

var jInnerHtml = '';

	//disabled制御を入れる
	asSetDisabled_KensakuJouken();

	//シフトを作成する（複写）の場合
	if (document.frmSearch.radKensakuJyouken[1].checked){
		//複写先年月日(FROM)…③・④
		if(document.frmSearch.radHyojiJyouken[0].checked==true){
		    //日付指定
    		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearCopyS','selMonthCopyS','selDayCopyS','lblCopyYoubi','afGetYoubi_ToDate', '複写先年月日')
	    }else{
	        //従業員指定
    		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearCopyS','selMonthCopyS','selDayCopyS','lblCopyYoubi','afGetYoubi_ToDate', '複写先対象期間From')
	    }
	    jInnerHtml = jInnerHtml + '&nbsp;<input type="hidden" name="selYearCopyE">'
	    jInnerHtml = jInnerHtml + '<input type="hidden" name="selMonthCopyE">'
		jInnerHtml = jInnerHtml + '<input type="hidden" name="selDayCopyE">'
		$('#spnCopyToDate').html(jInnerHtml);
		//初期表示日付をセット
		afSetDefaultDate_Copy();
		//曜日をセット
		afGetYoubi_Copy();
        
        jInnerHtml = '';
    }

    $('#lblCopyToDateEnd').html("");    //複写先の年月日(TO)をクリア
    $('#lblDateTo').html("");           //年月日(TO)をクリア
    
	if ((document.frmSearch.radKensakuJyouken[0].checked==true || document.frmSearch.radKensakuJyouken[1].checked==true) && document.frmSearch.radHyojiJyouken[0].checked==true){
	//(シフトを作成する、またはシフトを作成する（複写）の場合)かつ、日付指定…①・②
		if(document.frmSearch.radKensakuJyouken[0].checked==true){
    		//シフトを作成する
    		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From_0','年月日')
	    }else{
	        //シフトを作成する（複写）
    		jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From_0','複写元年月日')
	    }
		jInnerHtml = jInnerHtml + '&nbsp;<input type="hidden" name="selYearTo">'
		jInnerHtml = jInnerHtml + '<input type="hidden" name="selMonthTo">'
		jInnerHtml = jInnerHtml + '<input type="hidden" name="selDayTo">'
		$('#spnDate').html(jInnerHtml);
		//初期表示日付をセット
		afSetDefaultDate();
		//曜日をセット
		afGetYoubi_From(0);
	}else{
	//(シフトを作成する、またはシフトを作成する（複写）の場合)かつ、従業員指定
	//または警告者を表示する、メールを送信するの場合
	    if (document.frmSearch.radKensakuJyouken[1].checked){
	    //シフトを作成する（複写）の場合…①・②'
	        jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From_1','複写元対象期間From')
		    jInnerHtml = jInnerHtml + '&nbsp;&nbsp;から&nbsp;&nbsp;'
		    jInnerHtml = jInnerHtml + afCreateDateHtml_For('selDayFor','afGetDateToCopy')
		    jInnerHtml = jInnerHtml + '&nbsp;<input type="hidden" name="selYearTo">'
		    jInnerHtml = jInnerHtml + '<input type="hidden" name="selMonthTo">'
    		jInnerHtml = jInnerHtml + '<input type="hidden" name="selDayTo">'
		    $('#spnDate').html(jInnerHtml);
		    //初期表示日付をセット
		    afSetDefaultDate();
		    //曜日をセット
		    afGetYoubi_From(1);
		    //複写先の年月日(TO)を設定…④
		    afGetDateTo(true);
        }else{
        //上記以外の場合…①・②
		    jInnerHtml = jInnerHtml + afCreateDateHtml('selYearFrom','selMonthFrom','selDayFrom','lblFromYoubi','afGetYoubi_From_2','対象期間From')
		    jInnerHtml = jInnerHtml + '&nbsp;&nbsp;から&nbsp;&nbsp;'
		    jInnerHtml = jInnerHtml + afCreateDateHtml_For('selDayFor','afGetDateTo_f')
		    jInnerHtml = jInnerHtml + '&nbsp;<input type="hidden" name="selYearTo">'
		    jInnerHtml = jInnerHtml + '<input type="hidden" name="selMonthTo">'
    		jInnerHtml = jInnerHtml + '<input type="hidden" name="selDayTo">'
		    $('#spnDate').html(jInnerHtml);
		    //初期表示日付をセット
		    afSetDefaultDate();
		    //曜日をセット
		    afGetYoubi_From(2);
		    afGetDateTo(false);
        }
	}
	
}

//(複写元)年月日Fromの曜日取得
function afGetYoubi_From_0(){
    afGetYoubi_From(0);
}
//複写元対象期間Fromの曜日取得
function afGetYoubi_From_1(){
    afGetYoubi_From(1);
}
//対象期間Fromの曜日取得
function afGetYoubi_From_2(){
    afGetYoubi_From(2);
}

//複写先対象期間の年月日(TO)を取得
function afGetDateTo_f(){
    afGetDateTo(false);
}
//対象期間の年月日(TO)を取得
function afGetDateTo_t(){
    afGetDateTo(true);
}


//日付HTML作成関数…①・②・③
<%'
'************************************************************************
'*  JS関数名    : afCreateDateHtml
'*  機能概要    : 日付HTML作成関数…①・②・③
'*  引数        : vNameYear     : 年のName属性
'*              : vNameMonth    : 月のName属性
'*              : vNameDate     : 日のName属性
'*              : vIdYoubi      : 曜日のID属性
'*              : vFunctionName : onchange時の関数名
'*              : vCalTitle     : カレンダータイトル
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　  : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
%>
function afCreateDateHtml(vNameYear,vNameMonth,vNameDate,vIdYoubi,vFunctionName, vCalTitle){

var jDate     = new Date()
var jNowYear  = jDate.getFullYear()
var jNowMonth = jDate.getMonth() + 1
var jNowDate  = jDate.getDate()
var jNowYearFrom = jNowYear-2;
var jNowYearTo   = jNowYear+1;
var jIdName;
var jCalTitle;
var jHtml = '';
var jIdx;

	if (vNameYear.indexOf('From') > 0){
		jIdName = 'From'
	}else if (vNameYear.indexOf('To') > 0){
		jIdName = 'To'
	}else{
		jIdName = 'Copy'
	}

	//年:システム日付-2～システム日付+1で表示
	jHtml = jHtml + '<select name="' + vNameYear + '" id="idYear' + jIdName + '"'
	jHtml = jHtml + ' class="selNum4" onchange="' + vFunctionName + '()">'
	for (jIdx=jNowYearFrom; jIdx <= jNowYearTo; jIdx++){
		if (jIdx == jNowYear){
			jHtml = jHtml + '<option value="' + jIdx + '" selected>' + jIdx + '</option>'
		}else{
			jHtml = jHtml + '<option value="' + jIdx + '">' + jIdx + '</option>'
		}
	}
	jHtml = jHtml + '</select>年'

	//月
	jHtml = jHtml + '<select name="' + vNameMonth + '" id="idMonth' + jIdName + '"'
	jHtml = jHtml + ' class="selNum2" onchange="' + vFunctionName + '()">'
	for (jIdx=1; jIdx <= 12; jIdx++){
		if (jIdx == jNowMonth){
			jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '" selected>' + jIdx + '</option>'
		}else{
			jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '">' + jIdx + '</option>'
		}
	}
	jHtml = jHtml + '</select>月'


	//日
	jHtml = jHtml + '<select name="' + vNameDate + '" id="idDate' + jIdName + '"'
	jHtml = jHtml + ' class="selNum2" onchange="' + vFunctionName + '()">'
	for (jIdx=1; jIdx <= 31; jIdx++){
		if (jIdx == jNowDate){
			jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '" selected>' + jIdx + '</option>'
		}else{
			jHtml = jHtml + '<option value="' + cfRight('0' + jIdx,2) + '">' + jIdx + '</option>'
		}
	}
	jHtml = jHtml + '</select>日'

	jHtml = jHtml + '<span id="' + vIdYoubi + '"></span>'
	jHtml = jHtml + '&nbsp;&nbsp;'
	jHtml = jHtml + '<img src="<%= G_CON_IMG_CALENDER %>" class="point imgCalender" alt="カレンダーを表示します"'
	jHtml = jHtml + ' onclick=csSetCalender("idYear' + jIdName + '","idMonth' + jIdName + '","idDate' + jIdName + '","' + vCalTitle + '","",' + vFunctionName + ',"' + jNowYearFrom + '","' + jNowYearTo + '",100,250)>'

	return jHtml;
}

//日付HTML作成関数(複写元対象期間(TO))…②'
<%'
'************************************************************************
'*  JS関数名    : afCreateDateHtml_For
'*  機能概要    : 日付HTML作成関数(複写元対象期間(TO))…②'
'*  引数        : vNameDate     : 日数のName属性
'*              : vFunctionName : onchange時の関数名
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*  　　　　　  : Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
function afCreateDateHtml_For(vNameDate,vFunctionName){

var jHtml = '';
var jIdx;
var jDefaultDays = 7;

    <%	If (apblnBackFlag_tar94 or apintPageMove <> 0) and apstrDefaultHyojiJouken = 2 Then%>
        //他画面からの遷移の場合、対象期間Toを○日間に変換
        var jDateFrom = new Date(document.frmSearch.hidDefaultFromYear.value + "/" + document.frmSearch.hidDefaultFromMonth.value + "/" + document.frmSearch.hidDefaultFromDay.value);
        var jDateTo = new Date(document.frmSearch.hidDefaultToYear.value + "/" + document.frmSearch.hidDefaultToMonth.value + "/" + document.frmSearch.hidDefaultToDay.value);
		jDefaultDays = (jDateTo.getTime() - jDateFrom.getTime()) / (1000 * 60 * 60 *24);
		jDefaultDays++;
    <%End If %>


	//日
	jHtml = jHtml + '<select name="' + vNameDate + '" id="idDateTo"'
	jHtml = jHtml + ' class="selNum2" onchange="' + vFunctionName + '()">'
	for (jIdx=1; jIdx <= 31; jIdx++){
		if (jIdx == jDefaultDays){
			jHtml = jHtml + '<option value="' + jIdx + '" selected>' + jIdx + '</option>'
		}else{
			jHtml = jHtml + '<option value="' + jIdx + '">' + jIdx + '</option>'
		}
	}
	jHtml = jHtml + '</select>日間'

	return jHtml;

}

//対象年月日(From)の曜日取得…①
<%'
'************************************************************************
'*  JS関数名    : afCreateDateHtml
'*  機能概要    : 日付HTML作成関数…①・②・③
'*  引数        : vFlg : 0→(複写元)年月日Fromの曜日取得
'*              :        1→複写元対象期間Fromの曜日取得
'*              :        2→対象期間Fromの曜日取得
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afGetYoubi_From(vFlg){

	document.frmSearch.hidDateFrom.value = frmSearch.selYearFrom.value + '/' + frmSearch.selMonthFrom.value + '/' + frmSearch.selDayFrom.value;
	$("#idKijunDate").val(document.frmSearch.hidDateFrom.value);
	cfSetWeekdayName(document.frmSearch.selYearFrom, document.frmSearch.selMonthFrom, document.frmSearch.selDayFrom, $("#lblFromYoubi").get()[0])
	
	if(vFlg == 1){
    	afGetDateTo(false);
    	afGetDateTo(true);
    }else if(vFlg == 2){
    	afGetDateTo(false);
    }
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : afGetYoubi_To
'*  機能概要    : 対象年月日(To)の曜日取得…②
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afGetYoubi_To(){

	document.frmSearch.hidDateTo.value = frmSearch.selYearTo.value + '/' + frmSearch.selMonthTo.value + '/' + frmSearch.selDayTo.value;
	cfSetWeekdayName(document.frmSearch.selYearTo, document.frmSearch.selMonthTo, document.frmSearch.selDayTo, $("#lblToYoubi").get()[0])
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : afGetYoubi_Copy
'*  機能概要    : 複写先対象年月日の曜日取得…③
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afGetYoubi_Copy(){

	document.frmSearch.hidDateCopyS.value = frmSearch.selYearCopyS.value + '/' + frmSearch.selMonthCopyS.value + '/' + frmSearch.selDayCopyS.value;
	cfSetWeekdayName(document.frmSearch.selYearCopyS, document.frmSearch.selMonthCopyS, document.frmSearch.selDayCopyS, $("#lblCopyYoubi").get()[0])
	
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : afSetDefaultDate
'*  機能概要    : 日付の初期表示をセット
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afSetDefaultDate(){

	//From日付…①
	if (document.frmSearch.hidDefaultFromYear.value != ''){
		document.frmSearch.selYearFrom.value  = document.frmSearch.hidDefaultFromYear.value;
		document.frmSearch.selMonthFrom.value = document.frmSearch.hidDefaultFromMonth.value;
		document.frmSearch.selDayFrom.value   = document.frmSearch.hidDefaultFromDay.value;
	}
	//To日付
	if (document.frmSearch.radKensakuJyouken[1].checked==true && document.frmSearch.radHyojiJyouken[1].checked==true){
	    //シフトを作成する（複写）かつ従業員指定の場合、一週間後の日付をセット…③
	    if (document.frmSearch.hidDefaultToYear.value != ''){
		    document.frmSearch.selYearTo.value  = document.frmSearch.hidDefaultCopyYearS.value;
		    document.frmSearch.selMonthTo.value = document.frmSearch.hidDefaultCopyMonthS.value;
		    document.frmSearch.selDayTo.value   = document.frmSearch.hidDefaultCopyDayS.value;
	    }
    }else{
        //上記以外…②
	    if (document.frmSearch.hidDefaultToYear.value != ''){
		    document.frmSearch.selYearTo.value  = document.frmSearch.hidDefaultToYear.value;
		    document.frmSearch.selMonthTo.value = document.frmSearch.hidDefaultToMonth.value;
		    document.frmSearch.selDayTo.value   = document.frmSearch.hidDefaultToDay.value;
	    }
    }
}

<%'
'************************************************************************
'*  JS関数名    : afSetDefaultDate_Copy
'*  機能概要    : 複写先年月日の初期表示(システム日付 + 一週間)をセット…③
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afSetDefaultDate_Copy(){

	if (document.frmSearch.hidDefaultCopyYearS.value != ''){
		document.frmSearch.selYearCopyS.value  = document.frmSearch.hidDefaultCopyYearS.value;
		document.frmSearch.selMonthCopyS.value = document.frmSearch.hidDefaultCopyMonthS.value;
		document.frmSearch.selDayCopyS.value   = document.frmSearch.hidDefaultCopyDayS.value;
	}
}

<%'
'************************************************************************
'*  JS関数名    : afGetDateToCopy
'*  機能概要    : 複写元・先の表示日付を変更(複写元対象期間Fromを変更時)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afGetDateToCopy(){
    afGetDateTo(true);  //複写先
    afGetDateTo(false); //複写元
}

//対象期間の年月日(TO)を取得…④
<%'
'************************************************************************
'*  JS関数名    : afGetDateTo
'*  機能概要    : 対象期間の年月日(TO)を取得…①・②・③
'*  引数        : vFlg  : true→対象期間の年月日(TO)
'*              :       : false→複写先対象期間の年月日(TO)
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afGetDateTo(vFlg){

    if(vFlg){
        //複写
        var xBaseDate = document.frmSearch.selYearCopyS.value + "/" + document.frmSearch.selMonthCopyS.value + "/" + document.frmSearch.selDayCopyS.value;
    }else{
        //ｼﾌﾄ作成
        var xBaseDate = document.frmSearch.selYearFrom.value + "/" + document.frmSearch.selMonthFrom.value + "/" + document.frmSearch.selDayFrom.value;
    }
    var date1 = new Date(xBaseDate);

    //複写先対象期間(TO)…③から複写元対象期間(TO)…②'の日数を加算
    date1.setDate(date1.getDate() + Number(document.frmSearch.selDayFor.value - 1));
    
    var xYear = date1.getFullYear();
    var xMonth = date1.getMonth() + 1;
    var xDay = date1.getDate();
    var xYobi;
    
	switch (date1.getDay()){
	case 0:
	    xYobi = "(日)";
	    break;
	case 1:
	    xYobi = "(月)";
	    break;
	case 2:
	    xYobi = "(火)";
	    break;
	case 3:
	    xYobi = "(水)";
	    break;
	case 4:
	    xYobi = "(木)";
	    break;
	case 5:
	    xYobi = "(金)";
	    break;
	default:
	    xYobi = "(土)";
	    break;
    }
    
    if(vFlg){
        //複写先
	    document.frmSearch.hidDateCopyE.value = xYear + '/' + cfRight('0' + xMonth, 2) + '/' + cfRight('0' + xDay, 2);
        $('#lblCopyToDateEnd').html(" ～ " + xYear + "年" + cfRight('0' + xMonth, 2) + "月" + cfRight('0' + xDay, 2) + "日" + xYobi);
    }else{
        //ｼﾌﾄ作成、複写元
	    document.frmSearch.hidDateTo.value = xYear + '/' + cfRight('0' + xMonth, 2) + '/' + cfRight('0' + xDay, 2);
        $('#lblDateTo').html(" [" + xYear + "年" + cfRight('0' + xMonth, 2) + "月" + cfRight('0' + xDay, 2) + "日" + xYobi + "]");
    }

}

<%'
'************************************************************************
'*  JS関数名    : afGetYoubi_ToDate
'*  機能概要    : 複写先年月日(対象日付)の曜日、年月日(TO)を取得…③・④
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afGetYoubi_ToDate(){
    afGetYoubi_Copy();
    if (document.frmSearch.radHyojiJyouken[1].checked){
        //従業員指定のみ
        afGetDateTo(true);
    }
}
//●○●数値ﾌｫｰﾏｯﾄ処理●○●

//時間丸め
function afTimeRound(vControl,vRoundTime,vRoundFlg)
{
var xCnt;
var xMin;
var xHour;
var xFlg;
var xTmpH;
var xTmpM;

	//時・分の設定
	if (vControl.value.substr(0,1)=="."){
		vControl.value= "0" + vControl.value;
	}

	if (vControl.value.search(":")!=-1){
		var tmpTime = vControl.value.split(":");
		xTmpH=tmpTime[0];
		xTmpM=tmpTime[1];
	}else{
		switch (vControl.value.length){
		case 1:
			xTmpH=vControl.value;
			xTmpM=0;
			break;
		case 2:
			xTmpH=vControl.value;
			xTmpM=0;
			break;
		case 3:
			xTmpH=vControl.value.substr(0,1);
			xTmpM=vControl.value.substr(1,2);
			break;
		case 4:
			xTmpH=vControl.value.substr(0,2);
			xTmpM=vControl.value.substr(2,2);
			break;
		default :
			xTmpH=99;
			xTmpM=99;
		}
	}

	//時間の妥当性チェック
	xFlg=false;
	
	if (vControl.value==""){return true}
	if (isNaN(xTmpH) || isNaN(xTmpM)){xFlg=true}
	if (Number(xTmpH)<0 || Number(xTmpH)>23){xFlg=true}
	if (Number(xTmpM)<0 || Number(xTmpM)>59){xFlg=true}
	if (xFlg){
		alert("正しい時間を入力してください")
		vControl.value="";
		vControl.focus();
		return false;
	}

	//時：分に設定
	xHour = Number(xTmpH);
	xCnt = 60 / vRoundTime;
	
	for (i=0;i<xCnt;i++){

		if (vRoundFlg==1){
			if (Number(xTmpM)>=i*vRoundTime && Number(xTmpM)<(i+1)*vRoundTime){
				xMin = i*vRoundTime;
				break;
			}
		}else{
			xMin=0;
			if (Number(xTmpM)>i*vRoundTime && Number(xTmpM)<=(i+1)*vRoundTime){
				xMin = (i+1)*vRoundTime;
				if (Number(xMin)==60){
					xHour = xHour + 1;
					xMin = 0;
					if (Number(xHour)==24){xHour=0}
				}
				break;
			}
		}
	}
	xHour = "0" + String(xHour);
	xMin  = "0" + String(xMin);
	vControl.value = xHour.substr(xHour.length-2,2) + ":" + xMin.substr(xMin.length-2,2);
	return true;
}

//HH:MMを○分に変換
//※vTimeはHH:MM形式であること
function afFormatTimeToMinute(vTime){

	var jHour    = vTime.substr(0, 2);
	var jMinutes = vTime.substr(3, 2);
	var jReturn  = Number(jHour) * 60 + Number(jMinutes);
	
	return jReturn
}


//●○●入力ﾁｪｯｸ処理●○●

//入力ﾁｪｯｸ処理
function afKensakuCheck(){
var jIdx

var xKensakuJyoken;
var xHyojiJyoken;
var xConfirmMsg;

    //検索条件を分かりやすく変数に格納
    if (document.frmSearch.radKensakuJyouken[0].checked){
        xKensakuJyoken = "Shift";   //シフトを作成する
    }else if (document.frmSearch.radKensakuJyouken[1].checked){
        xKensakuJyoken = "Copy";    //シフトを作成する(複写)
    }else if (document.frmSearch.radKensakuJyouken[2].checked){
        xKensakuJyoken = "Alert";   //警告者を表示する
    }else{
        xKensakuJyoken = "Mail";    //メールを送信する
    }

    if(document.frmSearch.radHyojiJyouken[0].checked){
        xHyojiJyoken = "Hiduke";    //日付指定
    }else{
        xHyojiJyoken = "Shain";     //従業員指定
    }

    //年月日(FROM)…①
	document.frmSearch.hidDateFrom.value = frmSearch.selYearFrom.value + '/' + frmSearch.selMonthFrom.value + '/' + frmSearch.selDayFrom.value;
	
	if (xKensakuJyoken == "Copy"){
	    if(xHyojiJyoken == "Shain"){
            //シフトを作成する（複写）かつ従業員指定の場合、複写元年月日+○日間を設定
            var date1 = new Date(document.frmSearch.hidDateFrom.value );
            date1.setDate(date1.getDate() + Number(document.frmSearch.selDayFor.value - 1));

            var xYear = date1.getFullYear();
            var xMonth = date1.getMonth() + 1;
            var xDay = date1.getDate();
            
            //年月日(TO)…②'
            document.frmSearch.hidDateTo.value = xYear + '/' + cfRight('0' + xMonth, 2) + '/'+ cfRight('0' + xDay, 2);
        }
        //複写先年月日(FROM)…③
    	document.frmSearch.hidDateCopyS.value = frmSearch.selYearCopyS.value + '/' + frmSearch.selMonthCopyS.value + '/'+ frmSearch.selDayCopyS.value;
	}
	
	//対象日付(From)…①の妥当性チェック
	if (asChkDate(frmSearch.selYearFrom,frmSearch.selMonthFrom,frmSearch.selDayFrom)==false) {return false;}
	
	//複写先年月日(FROM)…③の妥当性チェック
	if(xKensakuJyoken == "Copy"){
	    if (asChkDate(frmSearch.selYearCopyS,frmSearch.selMonthCopyS,frmSearch.selDayCopyS)==false) {return false;}
	    if(xHyojiJyoken == "Hiduke"){
	        //日付指定で複写元と複写先の年月日が同一の場合NG
	        if(document.frmSearch.hidDateFrom.value == document.frmSearch.hidDateCopyS.value){
	            alert("複写元年月日と複写先年月日は同じ日付を設定できません。");
	            frmSearch.selYearFrom.focus();
	            return false;
	        }
	        xConfirmMsg = "複写元年月日と複写先年月日の曜日が違いますが\n複写処理を行ってもよろしいですか？";
	    }else{
	        //従業員指定で複写元と複写先の対象期間が重複している場合NG
	        if((document.frmSearch.hidDateFrom.value <= document.frmSearch.hidDateCopyS.value && document.frmSearch.hidDateCopyS.value <= document.frmSearch.hidDateTo.value)
	            || (document.frmSearch.hidDateFrom.value <= document.frmSearch.hidDateCopyE.value && document.frmSearch.hidDateCopyE.value <= document.frmSearch.hidDateTo.value)){
	            alert("複写元対象期間と複写先対象期間が重複しています。");
	            frmSearch.selYearFrom.focus();
	            return false;
	        }
	        xConfirmMsg = "複写元対象期間と複写先対象期間の曜日が違いますが\n複写処理を行ってもよろしいですか？";
	    }
	}

	//従業員をクリア
	if (frmSearch.txtSyainCd.value == ""){
		idSyainNm.innerText="";
	}

    //部署リスト表示チェック
	if ($("#idBushoSelector").val() == null) {
	    alert("部署リストが読み込まれていないため、検索できません。");
	    $("#idBushoSelector").focus();
	    return false;
	}


	//従業員コードの属性チェック
	if (csFuncIsCode(document.frmSearch.txtSyainCd)==false){return false;}

	if ((xKensakuJyoken == "Shift" || xKensakuJyoken == "Copy") && xHyojiJyoken == "Shain"){
	//検索条件が(シフトを作成する、またはシフトを作成する(複写))かつ従業員指定の場合、従業員コードの入力チェック
		if (frmSearch.txtSyainCd.value==""){
			alert("従業員コードを入力してください");
			frmSearch.txtSyainCd.focus();
			return false;
		}
	}

	if (xKensakuJyoken == "Alert" || (xKensakuJyoken != "Mail" && $("input[name=chkKeikokusha]").attr('checked') == true)){
	//検索条件が警告の場合または、警告者のみ表示するがチェックオンの場合、警告条件必須チェック
		if (frmSearch.txtTimeFrom.value=="" && frmSearch.txtTimeTo.value=="" &&
		    frmSearch.txtWorkTimeFrom.value=="" && frmSearch.txtWorkTimeTo.value=="" &&
		    frmSearch.txtRestTime.value==""){
			alert("警告条件を入力してください");
			frmSearch.txtTimeFrom.focus();
			return false;
		}
	}

	//時間指定のチェック
	if (document.frmSearch.txtTimeFrom.value != ''){
		if (afCheckTime(document.frmSearch.txtTimeFrom.value)==false){
			alert('正しい時間を入力してください');
			document.frmSearch.txtTimeFrom.focus();
			return false;
		}
	}
	if (document.frmSearch.txtTimeTo.value != ''){
		if (afCheckTime(document.frmSearch.txtTimeTo.value)==false){
			alert('正しい時間を入力してください');
			document.frmSearch.txtTimeTo.focus();
			return false;
		}
	}

	//時間日跨ぎチェック
var jStartTime = '';
	for (jIdx = 0; jIdx < document.frmSearch.hidShiftStartTimeArray_Cnt.value; jIdx ++){
		if (document.frmSearch.hidShiftStartTimeArray_Cnt.value == 1){
			//一件の場合
			jStartTime = document.frmSearch.hidShiftStartTimeArray_Val.value;
			break;
		}else{
			//複数の場合
			if ( document.frmSearch.hidShiftStartTimeArray_Key[jIdx].value == $("#idTenpoSelector").val() ){
				//ｷｰCD(店舗SelectValue)と一致する時間をｾｯﾄ
				jStartTime = document.frmSearch.hidShiftStartTimeArray_Val[jIdx].value;
				break;
			}
		}
	}
	if (jStartTime != ''){
		if (afCheckShiftStartOver(document.frmSearch.txtTimeFrom.value, document.frmSearch.txtTimeTo.value, jStartTime)==false){
			alert('時間設定は、シフト開始時間(' + jStartTime + ')をまたがない範囲を入力してください');
			document.frmSearch.txtTimeFrom.focus();
			return false;
		}
	}

	//労働時間のチェック
	if (csFuncIsNumeric2(document.frmSearch.txtWorkTimeFrom,2,2)==false){return false;}
	if (afCheckPlus(document.frmSearch.txtWorkTimeFrom)==false){return false;}
	if (csFuncIsNumeric2(document.frmSearch.txtWorkTimeTo,2,2)==false){return false;}
	if (afCheckPlus(document.frmSearch.txtWorkTimeTo)==false){return false;}
	if (document.frmSearch.txtWorkTimeFrom.value != '' && document.frmSearch.txtWorkTimeTo.value != ''){
		if (Number(document.frmSearch.txtWorkTimeFrom.value) < Number(document.frmSearch.txtWorkTimeTo.value)){
			//OK
		}else{
			//NG
			alert('範囲指定が誤っています');
			document.frmSearch.txtWorkTimeFrom.focus();
			return false;
		}
	}

	//休憩時間のチェック
	if (csFuncIsCode(document.frmSearch.txtRestTime)==false){return false;}

    //複写元と複写先の同一曜日チェック
	if(xKensakuJyoken == "Copy"){
	    var dateFrom = new Date(document.frmSearch.hidDateFrom.value);
	    var dateTo = new Date(document.frmSearch.hidDateCopyS.value);
	    if(dateFrom.getDay() != dateTo.getDay()){
			//曜日が違う場合確認メッセージ
			if (! confirm(xConfirmMsg)) {
				return false;
			}
	    }
	}

}

<%'
'************************************************************************
'*  JS関数名    : afSysDateCompare
'*  機能概要    : 対象年月日大小比較・範囲チェック
'*  引数        : 無し
'*  備考        : 対象期間Toの選択方法が変更になったので未使用
'*  更新履歴    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
function afSysDateCompare()
{
	var xDateFr;
	var xDateTo;
	var xDateHani;
	
	xDateFr = frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value + frmSearch.selDayFrom.value;
	xDateTo = frmSearch.selYearTo.value  + frmSearch.selMonthTo.value +  frmSearch.selDayTo.value;
	//大小比較
	if (eval(xDateFr) > eval(xDateTo)){
		alert("日付の範囲指定が誤っています");
		frmSearch.selYearFrom.focus();
		return false;
	}
	//範囲チェック
	//１日～末日
	if (frmSearch.selDayFrom.value == "01"){
		if (frmSearch.selYearFrom.value + frmSearch.selMonthFrom.value !== frmSearch.selYearTo.value  + frmSearch.selMonthTo.value){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	//１日以外はselDayFromの翌月の前日迄
	else
	{
		//12月
		if (frmSearch.selMonthFrom.value == "12"){
			xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
		}
		else{
			xDateHani = eval(eval(xDateFr) + 100 - 1);
		}
		if (eval(xDateTo) > eval(xDateHani)){
			alert("一ヶ月以内を指定できます");
			frmSearch.selYearTo.focus();
			return false;
		}
	}
	
	return true;
}

// 半角文字に変換
function asToHankaku(obj)
{	
	<% csToHankaku "obj" %>
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//時刻の妥当性ﾁｪｯｸ
function afCheckTime(vValue) {

	if (vValue.indexOf(':',0) == -1){return false;}

	var jHour    = vValue.substr(0, 2);
	var jMinutes = vValue.substr(3, 2);

	//数値ﾁｪｯｸ	
	if (isNaN(jHour)){return false;}
	if (isNaN(jMinutes)){return false;}

	//時間ﾁｪｯｸ
	if(Number(jHour) >= 0 && Number(jHour) <= 24 && Number(jMinutes) >= 0 && Number(jMinutes) <= 59){
		return true;
	}else{
		return false;
	}
}

//
<%'
'************************************************************************
'*  JS関数名    : afCheckShiftStartOver()
'*  機能概要    : ｼﾌﾄ開始時間をまたいでないかのﾁｪｯｸ処理
'*  引数        : vStartValue:開始時間
'*              : vEndValue  :終了時間
'*              : vStartTime :シフト開始時間
'*  備考        : 
'*  更新履歴    : Rev 15.1.16 勤怠シフト改修５次 by 内田
'************************************************************************
%>
function afCheckShiftStartOver(vStartValue,vEndValue,vStartTime){

	if (vStartValue != '' && vEndValue != '' && vStartTime != ''){

		var jStart = afFormatTimeToMinute(vStartValue);
		var jEnd   = afFormatTimeToMinute(vEndValue);
		var jTime  = afFormatTimeToMinute(vStartTime);

		if (jStart < jEnd){
			if (jStart < jTime && jTime < jEnd){return false;}
		}else{
			var jDefault = afFormatTimeToMinute('23:59');
			if (jStart < jTime && jTime < jDefault){return false;}
			if (0 <= jTime && jTime < jEnd){return false;}
		}
	}
	return true;
}

//正数ﾁｪｯｸ
function afCheckPlus(vObject){

	if (vObject.value < 0){
		alert('マイナスは入力できません');
		vObject.focus();
		return false;
	}
	return true;
}


//-->
</script>
<%
End Sub
%>