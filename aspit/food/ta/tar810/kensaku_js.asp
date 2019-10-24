<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名: kensaku_js.asp
'*  機能概要　: 検索画面用JavaScript
'*  備考　　　:
'*  更新履歴　: Rev.11.8.1 新規作成 by 田坂
'*          　: Rev.11.10.7 画面遷移時の検索実行は戻ってきた時のみに変更 by 田坂
'*			  : Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
Call cfChgNumToStr()
Call cfChgStrToNum()
%>
<script type="text/javascript">
//=================================================
// 画面ロード時
//=================================================
$(function () {
	//遷移してきた場合は、初期設定値のロードを行わない
	if ("<%= request("hidDispCount") %>" == ""){
		//クッキー取得
		asjLoadCookieData();
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
    }

    //対象曜日を有効無効制御する
	asjOnchangeDateJyoken();

    //対象曜日(祝)有効無効制御
	asjControlTaishouYoubi_Holiday_Disabled();

	//祝日売上比較設定を有効無効制御する
	asjControlHoliday_HikakuSettei_Disabled();

	//表示順有効無効制御
	asjControlHyoujijunDisabled();

	asjLoadBunsekiSelect();
	
    //企業変更時
    $("#idKigyoSelector").change(function () {
		//分析セレクトボックスを企業で絞り込み
		asjLoadBunsekiSelect();
    }).bind('keyup', function() {
		$("#idKigyoSelector").change();
	});

    //分析グループ変更時
    $("#selBunsekiGroup").live("change", function(){
		//店舗セレクトボックスを分析グループで絞り込み
		asjLoadTenpoSelect();
    })
    $("#selBunsekiGroup").live("keyup", function(){
		//店舗セレクトボックスを分析グループで絞り込み
		asjLoadTenpoSelect();
    })

	//比較対象 変更時
	$("input[name=rdoHikakuTaishou]").click(function () {
		//表示順有効無効制御
		asjControlHyoujijunDisabled();
	});

	//年度・月度・日 変更時
	$("input[name=rdoDateJyoken]").click(function () {
		//対象曜日を有効無効制御する
	    asjOnchangeDateJyoken();
	});
	
    //対象曜日選択時
	$("input[name=TaishouYoubi]").click(function () {
	    //祝日売上比較設定有効無効制御
	    asjControlHoliday_HikakuSettei_Disabled();
	});

    //祝日売上比較設定 変更時
	$("input[name=rdoHoliday_HikakuSettei]").click(function () {
	    //対象曜日(祝)有効無効制御
	    asjControlTaishouYoubi_Holiday_Disabled();
	});

    $(".CommaEdit").blur(function () {
		if (isNaN($(this).val())){
			return;
		}
		$(this).val(cfChgNumToStr($(this).val()));
    })

    $(".CommaEdit").focus(function () {
		$(this).val($(this).val().split(",").join(""));
    })

    var apInputNumber;

    if(!cfEqDeviceType(G_CON_DEVICE_PC)){
        apInputNumber = new InputNumber();
        apInputNumber.clearInput();
        //純売(税込)
        apInputNumber.addInput("lblJunuriFrom", {"fieldId": "txtJunuriFrom", "intlength":12, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblJunuriFrom"), "name":"純売(税込)"});
        apInputNumber.addInput("lblJunuriTo", {"fieldId": "txtJunuriTo", "intlength":12, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblJunuriTo"), "name":"純売(税込)"});

        //予算
        apInputNumber.addInput("lblYosanFrom", {"fieldId": "txtYosanFrom", "intlength":12, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblYosanFrom"), "name":"予算"});
        apInputNumber.addInput("lblYosanTo", {"fieldId": "txtYosanTo", "intlength":12, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblYosanTo"), "name":"予算"});

        //客数
        apInputNumber.addInput("lblKyakusuFrom", {"fieldId": "txtKyakusuFrom", "intlength":9, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblKyakusuFrom"), "name":"客数"});
        apInputNumber.addInput("lblKyakusuTo", {"fieldId": "txtKyakusuTo", "intlength":9, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblKyakusuTo"), "name":"客数"});

        //客数予算
        apInputNumber.addInput("lblKyakusuYosanFrom", {"fieldId": "txtKyakusuYosanFrom", "intlength":9, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblKyakusuYosanFrom"), "name":"客数予算"});
        apInputNumber.addInput("lblKyakusuYosanTo", {"fieldId": "txtKyakusuYosanTo", "intlength":9, "declength":3, "AllowNegative":true, "validate":afFuncValidate("lblKyakusuYosanTo"), "name":"客数予算"});
    }

    //------------------------------------------------
    // 入力リセット押下時処理
    //------------------------------------------------
    $("#imgReset").click(function () {
 
		frmKensaku.reset();
        cfInitDateSelect();

        //ソフトウェアキーボード搭載用の初期化 
		if(!cfEqDeviceType(G_CON_DEVICE_PC)){
		    // 純売(税込)
		    $("#lblJunuriFrom").text("");
		    $("#txtJunuriFrom").val("");
		    $("#lblJunuriTo").text("");
		    $("#txtJunuriTo").val("");

		    // 予算
		    $("#lblYosanFrom").text("");
		    $("#txtYosanFrom").val("");
		    $("#lblYosanTo").text("");
		    $("#txtYosanTo").val("");

		    // 客数
		    $("#lblKyakusuFrom").text("");
		    $("#txtKyakusuFrom").val("");
		    $("#lblKyakusuTo").text("");
		    $("#txtKyakusuTo").val("");

		    // 客数予算
		    $("#lblKyakusuYosanFrom").text("");
		    $("#txtKyakusuYosanFrom").val("");
		    $("#lblKyakusuYosanTo").text("");
		    $("#txtKyakusuYosanTo").val("");
		}

		if ("<%= request("hidDispCount") %>" == ""){
		//メニューから遷移時
			//クッキー取得
			asjLoadCookieData();
			$("#selBunsekiGroup").val("NOSELECT");
			$("#selBunsekiGroup").trigger("change");
		}else{
		//他画面から遷移時
			//遷移時の検索条件取得
			asjLoadSenniKensakuJouken();
			asjLoadTenpoSelect();
		}
    });
	
	//画面遷移時の検索実行は戻る遷移の時のみ	
	if("<%= request("hidBackflg") %>" == "1"){
		if(frmKensaku.nextSearchExecuteFlg.value == 1){
			switch ($("#ExecuteCommand").val()) {
			case "<%= P_CON_PHASE_HIKAKU_NIKKEI %>":
				$("#imgNikkei").click();
				break;
			case "<%= P_CON_PHASE_HIKAKU_JIKANTAI %>":
				$("#imgJikantai").click();
				break;
			case "<%= P_CON_PHASE_HIKAKU_JIKAN %>":
				$("#imgJikan").click();
				break;
			case "<%= P_CON_PHASE_HIKAKU_BUMON %>":
				$("#imgBumon").click();
				break;
			case "<%= P_CON_PHASE_HIKAKU_MENU %>":
				$("#imgMenu").click();
				break;
			}
		}
	}else{
		//検索実行したことにする
		frmKensaku.nextSearchExecuteFlg.value = 0;
	}
})

//=================================================
// 年度・月度・日　変更時制御
//=================================================
function asjOnchangeDateJyoken(){
    if ($("input[name=rdoDateJyoken]:checked").val() == "<% cwStr( P_CON_DATEJOUKEN_NITI ) %>") {
        $(".TaishouYoubi").attr("disabled",false);
        asjControlHoliday_HikakuSettei_Disabled()
    }else{
        //対象曜日・祝日売上比較設定を初期化
        $(".TaishouYoubi").attr({disabled:true, checked:false});
        $(".rdoHoliday_HikakuSettei").val(["<% cwStr( P_CON_HOLIDAY_INCLUDE ) %>"]);
        $(".rdoHoliday_HikakuSettei").attr("disabled",true);
        
    }
}

//=================================================
// 対象曜日(祝)有効無効制御
//=================================================
function asjControlTaishouYoubi_Holiday_Disabled(){
    if ($("input[name=rdoDateJyoken]:checked").val() == "<% cwStr( P_CON_DATEJOUKEN_NITI ) %>") {
        if ($("input[name=rdoHoliday_HikakuSettei]:checked").val() == "<% cwStr( P_CON_HOLIDAY_NOT_INCLUDE ) %>") {
            $("#chkTaishouYoubi_Holiday").attr({disabled:true, checked:false});
            asjControlHoliday_HikakuSettei_Disabled()
        }else{
            $("#chkTaishouYoubi_Holiday").attr("disabled",false);
        }
    }
}

//=================================================
// 祝日売上比較設定有効無効制御
//=================================================
function asjControlHoliday_HikakuSettei_Disabled(){
    //「対象曜日」を1つ以上選択している場合のみ活性化する
    if ($("input[name=TaishouYoubi]").is(":checked")){
        $(".rdoHoliday_HikakuSettei").attr("disabled",false);
    }else{    
        $(".rdoHoliday_HikakuSettei").val(["<% cwStr( P_CON_HOLIDAY_INCLUDE ) %>"]);
        $(".rdoHoliday_HikakuSettei").attr("disabled",true);
        if ($("input[name=rdoDateJyoken]:checked").val() == "<% cwStr( P_CON_DATEJOUKEN_NITI ) %>"){
            //対象曜日(祝)を活性化
            $("#chkTaishouYoubi_Holiday").attr("disabled",false);
        }
    }
}

//=================================================
// 表示順有効無効制御
//=================================================
function asjControlHyoujijunDisabled(){
	if ($("input[name=rdoHikakuTaishou]:checked").val() == "<%= P_CON_HIKAKUTAISHOU_TENPO %>") {
		$("input[name=rdoHyoujijun]").attr("disabled",false);
	}else{
		$("input[name=rdoHyoujijun]").attr("disabled",true);
	}
}

//=================================================
// 店舗セレクトボックスを分析グループで絞り込み
//=================================================
function asjLoadTenpoSelect(){
	if ($("#idTenpoSelector").attr("disabled")){
		return;
	}

	// 店舗セレクト無効化
	$("#idTenpoSelector").attr("disabled", "disabled");

	// 選択企業CD取得
	var xSelKigyoCd = "0";
	if (($("#idKigyoSelector").size() != 0) && (cfIsMultchSelectBox("idKigyoSelector") == false)) {
		xSelKigyoCd = $("#idKigyoSelector").val();
	}

	var xBunsekiGroup = "NOSELECT";
	if ($("#selBunsekiGroup option:selected").val()!=undefined){
		xBunsekiGroup = $("#selBunsekiGroup option:selected").val();
	}
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$("#idTenpoSelector").load
		("../tar810/ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOADTENPOSELECT %>
		    , hidKintnDay     : $("#idSelect_Common_KitenDay").val()
		    , hidSelKigyoCd   : xSelKigyoCd
		    , selBunsekiGroup : xBunsekiGroup
           }
         , function(text, status) {cfLoadTenpoSelect_CallBack(text, status);}
        );
}
// 店舗セレクトの再読込み(コールバック)
function cfLoadTenpoSelect_CallBack(text, status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
	　　return;
	}
	if (status == "success") {
		// 店舗セレクト無効化解除
		$("#idTenpoSelector").removeAttr("disabled");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
	}
	
	if ($("#idSelect_Tenpo_InitValue").val()!=undefined){
		$("#idTenpoSelector").val($("#idSelect_Tenpo_InitValue").val().split(","));
	}
}

//=================================================
// 分析セレクトボックスを企業で絞り込み
//=================================================
function asjLoadBunsekiSelect(){
var xSelKigyoCd = new Array;

	// 分析セレクト無効化
	$("#selBunsekiGroup").attr("disabled", "disabled");

	if ($("#idKigyoSelector option:selected").val() == 0){
		$('#idKigyoSelector option').each(function() {
			if ($(this).val() != 0){
				xSelKigyoCd[xSelKigyoCd.length] = $(this).val();
			}
		});
	}else{
		xSelKigyoCd[xSelKigyoCd.length] = String($("#idKigyoSelector option:selected").val());
	}
	
	// Ajax処理実施
	$.ajaxSetup({timeout:10000, type:"GET"});
	$(".tdBunsekiGroup").load
		("../tar810/ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOADBUNSEKISELECT %>
		    , hidKintnDay     : $("#idSelect_Common_KitenDay").val()
		    , hidSelKigyoCd   : xSelKigyoCd.join(",")
           }
         , function(text, status) {
				cfLoadBunsekiSelect_CallBack(text, status);
			}
        );
}
// 分析セレクトの再読込み(コールバック)
function cfLoadBunsekiSelect_CallBack(text, status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {
	　　return;
	}

	if (status == "success") {
		// 分析セレクト無効化解除
		$("#selBunsekiGroup").removeAttr("disabled");
	}

	if ("<%= request("hidDispCount") %>" == "" || $("#idSelect_BunsekiGroup_InitValue").val()==""){
		$('#selBunsekiGroup').val("NOSELECT");
		$("#selBunsekiGroup").trigger("change");
	} else {
		$("#selBunsekiGroup").val($("#idSelect_BunsekiGroup_InitValue").val());
		$("#selBunsekiGroup").trigger("change");
	}
}

//=================================================
// 入力チェック
//=================================================
function csjInputChk(){

	//管理者の場合の年のチェック
	if (!csjCheckYear()){
		return false;
	}

	//対象期間
	if (!csjTaisyobiChk()){
		return false;
	}

	if (!csjCheckDateRange()){
		return false;
	}
	

    //総売（税込）
    if(!asCheckFromTo(frmKensaku.txtJunuriFrom,frmKensaku.txtJunuriTo)){return false};

    //予算
    if(!asCheckFromTo(frmKensaku.txtYosanFrom,frmKensaku.txtYosanTo)){return false};

    //客数
    if(!asCheckFromTo(frmKensaku.txtKyakusuFrom,frmKensaku.txtKyakusuTo)){return false};

    //客数予算
    if(!asCheckFromTo(frmKensaku.txtKyakusuYosanFrom,frmKensaku.txtKyakusuYosanTo)){return false};

	//店舗
    if ($("#idTenpoSelector").is(':visible')){

		if ($("#idTenpoSelector").val() == null){
			alert("店舗名を選択してください");
			return false;
		}
	}
	return true;
}


//=================================================
// 対象期間の範囲チェック
// 年度指定：10年以内、月度指定：2年以内、日指定：1ヶ月以内
//=================================================
function csjCheckDateRange(){

	if ($("input[name=rdoDateKikan]:checked").val() == <%= P_CON_KIKAN_TANJITU %> ){
		return true;
	}
	
	switch ($("input[name=rdoDateJyoken]:checked").val()){
	  case "<%= P_CON_DATEJOUKEN_NENDO %>":
	    if (parseInt($("#idToYear").val()) - parseInt($("#idFromYear").val()) >= 10){
			alert(MSG_ERR013);
			return false;
	    }
	    break;
	  case "<%= P_CON_DATEJOUKEN_GETUDO %>":
	    jFrom = new Date(parseInt($("#idFromYear").val()) + 2, $("#idFromMonth").val()-1, 1);
	    jTo = new Date(parseInt($("#idToYear").val()), $("#idToMonth").val()-1, 1);
	    if (jFrom <= jTo){
			alert(MSG_ERR013);
			return false;
	    }
	    break;
	  case "<%= P_CON_DATEJOUKEN_NITI %>":
	    jFrom = new Date(parseInt($("#idFromYear").val()), $("#idFromMonth").val(), $("#idFromDay").val());
	    jTo = new Date(parseInt($("#idToYear").val()), $("#idToMonth").val()-1, $("#idToDay").val());
	    if (jFrom <= jTo){
			alert(MSG_ERR013);
			return false;
	    }
	    break;
	}	

	return true;
}

// ==========================================
// 機能概要: 入力チェック(対象期間範囲)
// ==========================================
function csjTaisyobiChk()
{
//ブランクチェック
<%	Call csFuncIsBlank %>
// 数値チェック
<%  Call csFuncIsNumeric %>

	var jHani;
	
	jHani = $("input[name=rdoDateKikan]:checked").val();
	jYMD  = $("input[name=rdoDateJyoken]:checked").val();
	
	//年(FROM)の入力チェック
	if (!csFuncIsBlank(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	
	if(jHani == "2"){
		//年(TO)の入力チェック(範囲指定の場合のみ)
		if (!csFuncIsBlank(frmKensaku.selToYear, '対象年(TO)')){ return false; }
		if (!csFuncIsNumeric(frmKensaku.selToYear, '対象年(TO)')){ return false; }
	}
	
	if (jYMD == 1){
	//年
		//対象年(From,To)大小比較チェック(範囲指定の場合のみ)
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
				// 「年の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '年'));
				return false;
			}
		}
		
	//月(範囲指定の場合のみ)	
	}else if (jYMD == 2){
		if(jHani == "2"){
			if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
				// 「月の範囲指定が間違っています」
				alert(cfReplaceMessage(MSG_ERR002_1, '月'));
				return false;
			}
		}
		
	//日	
	}else{
		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
		// Toのチェック、大小比較は範囲指定時のみ
		if(jHani == "2"){
			<% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
		
			//対象年月日(From,To)大小比較チェック
			<% csDatecompare "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay", _
							 "frmKensaku.selToYear","frmKensaku.selToMonth","frmKensaku.selToDay" %>
		}
	}
	return true;
}

//=================================================
// 入力チェック
//=================================================
function asCheck(textBox) {
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>     //数値チェック

	if (textBox.value == ""){
		return true;
	}

	textBox.value = textBox.value.split(",").join("");

    //全角文字から半角文字へ変換
    csFuncToHankaku(textBox)

	//数値チェック
	if (!csFuncIsNumeric(textBox)){return false};

    return true;
}

//=================================================
// 入力チェック(FromTo)
//=================================================
function asCheckFromTo(textBoxFrom,textBoxTo) {
<%	Call csFuncNumcompare %>    //数値大小比較チェック

	//From
	if (!asCheck(textBoxFrom)){
		asjChgNumToStr(textBoxFrom,textBoxTo);
		return false;
	};
	
	//To
	if (!asCheck(textBoxTo)){
		asjChgNumToStr(textBoxFrom,textBoxTo);
		return false
	};

	// 大小比較チェック
    if (!csFuncNumcompare(textBoxFrom,textBoxTo)){
		asjChgNumToStr(textBoxFrom,textBoxTo);
		return false
    };
    
	asjChgNumToStr(textBoxFrom,textBoxTo);
    
    return true;
}

function asjChgNumToStr(textBoxFrom,textBoxTo){
	if (!isNaN(textBoxFrom.value)){
		textBoxFrom.value = cfChgNumToStr(textBoxFrom.value);
	}
	if (!isNaN(textBoxTo.value)){
		textBoxTo.value = cfChgNumToStr(textBoxTo.value);
	}
}
//=================================================
// クッキー取得処理
//=================================================
function asjLoadCookieData() {
	
	// 年度・月度・日
	asjLoadCookieData_rdo("rdoDateJyoken",3)
	
	// 単日指定・範囲指定
	asjLoadCookieData_rdo("rdoDateKikan",2)

	// 比較対象
	asjLoadCookieData_rdo("rdoHikakuTaishou",2);

	// 比較項目
	asjLoadCookieData_rdo("rdoHikakuKoumoku",3);

	// 表示順
	asjLoadCookieData_rdo("rdoHyoujijun",7);
}

//=================================================
// クッキー取得処理(ラジオボタン)
//=================================================
function asjLoadCookieData_rdo(jId,jMax){
var xValue
var re

	xValue = csGetCookie(jId);
    re = new RegExp("[1-" + jMax + "]");
	if (!re.test(xValue)){
        return;
	}

	$("#" + jId + "_" + xValue).attr('checked', 'checked');
	$("#" + jId + "_" + xValue).click();
}

//=================================================
// クッキー保存処理
//=================================================
function asjSaveCookieData() {
	// 年度・月度・日
	asjSetCookieData_rdo("rdoDateJyoken");

	// 単日指定・範囲指定
	asjSetCookieData_rdo("rdoDateKikan");

	// 比較対象
	asjSetCookieData_rdo("rdoHikakuTaishou");

	// 比較項目
	asjSetCookieData_rdo("rdoHikakuKoumoku");

	// 表示順
	asjSetCookieData_rdo("rdoHyoujijun");
}

//=================================================
// クッキー保存処理(ラジオボタン)
//=================================================
function asjSetCookieData_rdo(jId){
	csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
}
//=================================================
//遷移時の検索条件取得
//=================================================
function asjLoadSenniKensakuJouken(){
	// 年度・月度・日
	$("#rdoDateJyoken_" + $("#reset_rdoDateJyoken").val()).attr('checked', 'checked');
	$("#rdoDateJyoken_" + $("#reset_rdoDateJyoken").val()).click();

	// 単日指定・範囲指定
	$("#rdoDateKikan_" + $("#reset_rdoDateKikan").val()).attr('checked', 'checked');
	$("#rdoDateKikan_" + $("#reset_rdoDateKikan").val()).click();
				
	//表示期間From
	$("#idFromYear").val($("#reset_idFromYear").val());
	$("#idFromMonth").val($("#reset_idFromMonth").val());
	$("#idFromDay").val($("#reset_idFromDay").val());

	//表示期間To
	$("#idToYear").val($("#reset_idToYear").val());
	$("#idToMonth").val($("#reset_idToMonth").val());
	$("#idToDay").val($("#reset_idToDay").val());

	//比較対象
	$("#rdoHikakuTaishou_" + $("#reset_rdoHikakuTaishou").val()).attr('checked', 'checked');
	$("input[name=rdoHikakuTaishou]:checked").click();
			
	//対象曜日
	$("#chkTaishouYoubi_1").attr('checked', "true"==$("#reset_chkTaishouYoubi_1").val());
	$("#chkTaishouYoubi_2").attr('checked', "true"==$("#reset_chkTaishouYoubi_2").val());
	$("#chkTaishouYoubi_3").attr('checked', "true"==$("#reset_chkTaishouYoubi_3").val());
	$("#chkTaishouYoubi_4").attr('checked', "true"==$("#reset_chkTaishouYoubi_4").val());
	$("#chkTaishouYoubi_5").attr('checked', "true"==$("#reset_chkTaishouYoubi_5").val());
	$("#chkTaishouYoubi_6").attr('checked', "true"==$("#reset_chkTaishouYoubi_6").val());
	$("#chkTaishouYoubi_7").attr('checked', "true"==$("#reset_chkTaishouYoubi_7").val());
	$("#chkTaishouYoubi_Holiday").attr('checked', "true"==$("#reset_chkTaishouYoubi_Holiday").val());
	$("#chkTaishouYoubi_BeforeHoliday").attr('checked', "true"==$("#reset_chkTaishouYoubi_BeforeHoliday").val());

    //祝日売上比較設定
	if($("#reset_rdoHoliday_HikakuSettei").val() == 1){
	    $("#rdoHoliday_Include").attr('checked', 'checked');
	}else{
	    $("#rdoHoliday_Not_Include").attr('checked', 'checked');
	}
	asjControlTaishouYoubi_Holiday_Disabled()

	//純売（税込）From
	$("#txtJunuriFrom").val($("#reset_txtJunuriFrom").val());

	//純売（税込）To
	$("#txtJunuriTo").val($("#reset_txtJunuriTo").val());

	//予算From
	$("#txtYosanFrom").val($("#reset_txtYosanFrom").val());

	//予算To
	$("#txtYosanTo").val($("#reset_txtYosanTo").val());

	//客数From
	$("#txtKyakusuFrom").val($("#reset_txtKyakusuFrom").val());

	//客数To
	$("#txtKyakusuTo").val($("#reset_txtKyakusuTo").val());

	//客数予算From
	$("#txtKyakusuYosanFrom").val($("#reset_txtKyakusuYosanFrom").val());

	//客数予算To
	$("#txtKyakusuYosanTo").val($("#reset_txtKyakusuYosanTo").val());

	//比較項目
	$("#rdoHikakuKoumoku_" + $("#reset_rdoHikakuKoumoku").val()).attr('checked', 'checked');

	//表示順
	$("#rdoHyoujijun_" + $("#reset_rdoHyoujijun").val()).attr('checked', 'checked');

	//分析グループ
	if($("#idSelect_BunsekiGroup_InitValue").val()!=""){
		$("#selBunsekiGroup").val($("#idSelect_BunsekiGroup_InitValue").val());
		$("#selBunsekiGroup").trigger("change");
	}
}

//=================================================
//数値入力レイヤが閉じる前の処理
//=================================================
function afFuncValidate(vId) {
    return function() {
        
        //テキストをカンマ区切りにする
        var jLblObj = $("#" + vId);
        if(jLblObj.text() != ""){
        var xNumber = cfChgStrToNum(jLblObj.text());
            jLblObj.text(cfChgNumToStr(xNumber));
        }
        return true;
    }
}

</script>
