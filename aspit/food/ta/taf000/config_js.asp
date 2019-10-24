<!-- config_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asConfigJavascript()
'************************************************************************
'*  関数名		: Sub asConfigJavascript() 
'*  機能概要	: 設定画面のJavascriptを生成する
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.5.6 新規作成 by 鈴木
'*				: Rev 18.8.6 No.18_035  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加(s-831) by 松尾み
'************************************************************************
	
	Call cfChgNumToStr
	
	'エラー発生時はJavascriptを読み込まない
	If apintPortal_ErrorCd <> 0 Then Exit Sub

%>
<script type="text/javascript">
<!--

$(function(){
	
	// 『表示項目1』ラジオ変更時処理
	$("*[name=rdoDispItem1]").click(function(){
		if ($("*[name=rdoImageKubun]:checked").val() != "1") { return; }
		$("#idImageKubunTitle").html($(this).attr("alt") + "<br>(表示項目１)");
		afSetLabelBaseValue();
	})
	// 『表示項目2』ラジオ変更時処理
	$("*[name=rdoDispItem2]").click(function(){
		if ($("*[name=rdoImageKubun]:checked").val() != "2") { return; }
		$("#idImageKubunTitle").html($(this).attr("alt") + "<br>(表示項目２)");
		afSetLabelBaseValue();
	})
	// 『表示項目3』ラジオ変更時処理
	$("*[name=rdoDispItem3]").click(function(){
		if ($("*[name=rdoImageKubun]:checked").val() != "3") { return; }
		$("#idImageKubunTitle").html($(this).attr("alt") + "<br>(表示項目３)");
		afSetLabelBaseValue();
	})
	// 『表示項目4』ラジオ変更時処理
	$("*[name=rdoDispItem4]").click(function(){
		if ($("*[name=rdoImageKubun]:checked").val() != "4") { return; }
		$("#idImageKubunTitle").html($(this).attr("alt") + "<br>(表示項目４)");
		afSetLabelBaseValue();
	})
	
    // 『画像表示』ラジオ変更時処理
	$("*[name=rdoImageKubun]").click(function(){
		switch($(this).val()) {
			case "1": $("*[name=rdoDispItem1]:checked").trigger("click"); break;
			case "2": $("*[name=rdoDispItem2]:checked").trigger("click"); break;
			case "3": $("*[name=rdoDispItem3]:checked").trigger("click"); break;
			case "4": $("*[name=rdoDispItem4]:checked").trigger("click"); break;
		}
		afSetLabelBaseValue();
    })
	
	// 『基準値設定』変更時処理
	$("*[name=selItemKijyuKubun]").change(function(){
		var xId = $(this).attr("id").split("_")[1];
		switch ($(this).attr("value")) {
			case "0":
				$("#idKijyuValueTanni_" + xId).html("");
				$("#idTxtItemKijyuValue_" + xId).attr("disabled", true);
				$("#idTxtItemKijyuValue_" + xId).addClass("txtDisabled");
				break;
			case "1":
				$("#idKijyuValueTanni_" + xId).html("％");
				$("#idTxtItemKijyuValue_" + xId).removeAttr("disabled");
				$("#idTxtItemKijyuValue_" + xId).removeClass("txtDisabled");
				break;
			case "2":
				$("#idKijyuValueTanni_" + xId).html("円");
				$("#idTxtItemKijyuValue_" + xId).removeAttr("disabled");
				$("#idTxtItemKijyuValue_" + xId).removeClass("txtDisabled");
				break;
		}
	})
	
    // 数値入力ボックス変更時処理
	$(".NumberTextBox").blur(function(){
		$(this).val($(this).val().split(',').join(''));
		$(this).val(cfChgNumToStr($(this).val(), 1));
		// 基準値の場合ラベルセット処理を行う
		if ($(this).attr("name").indexOf("txtBaseValue") != -1) {
			afSetLabelBaseValue();
		}
	})
    
    // 『祝日売上』ラジオ変更時処理
	$("*[name=rdoYoubiKubun_Holiday]").click(function(){
	    afSetRadio_HolidayBeforeHolidayKubun();
	})

    // 『祝前日売上』ラジオ変更時処理
	$("*[name=rdoYoubiKubun_BeforeHoliday]").click(function(){
	    afSetRadio_HolidayBeforeHolidayKubun();
	})
	
    // 初期表示処理実行
    afInitialDisplay();
    
})

// 画面の初期表示処理
function afInitialDisplay() {
    $("*[name=rdoImageKubun]:checked").trigger("click");
    $(".NumberTextBox").each(function(){
        $(this).val($(this).val().split(',').join(''));
        $(this).val(cfChgNumToStr($(this).val(), 1));
    });
    afSetLabelBaseValue();
    $("*[name=selItemKijyuKubun]").trigger("change");
    afSetRadio_HolidayBeforeHolidayKubun();
}

// 『基準2～4』のラベル設定
function afSetLabelBaseValue() {
	// 単位判定
	var xTanni
	if ($("*[name=rdoImageKubun]:checked").val() == "1") {
		xTanni = "円";
	} else if ($("*[name=rdoImageKubun]:checked").val() == "2") {
		if ($("*[name=rdoDispItem2]:checked").val() == "0") {
			xTanni = "人";
		} else {
			xTanni = "組";
		}
	} else if ($("*[name=rdoImageKubun]:checked").val() == "3") {
		if ($("*[name=rdoDispItem3]:checked").val() == "2") {
			xTanni = "人";
		} else {
			xTanni = "円";
		}
	} else {
		xTanni = "％";
	}
	
	// 基準1
	$("#idBaseValue1").html(xTanni + "以上");
	// 基準2
	if ($("*[name=txtBaseValue2]").val() == "") {
		$("#idBaseValue2").html("");
	} else {
		$("#idBaseValue2").html(xTanni + "以上 " + $("*[name=txtBaseValue1]").val() + xTanni + "未満");
	}
	// 基準3
	if ($("*[name=txtBaseValue3]").val() == "") {
		$("#idBaseValue3").html("");
	} else {
		if ($("*[name=txtBaseValue2]").val() != "") {
			$("#idBaseValue3").html(xTanni + "以上 " + $("*[name=txtBaseValue2]").val() + xTanni + "未満");
		} else {
			$("#idBaseValue3").html(xTanni + "以上 " + $("*[name=txtBaseValue1]").val() + xTanni + "未満");
		}
	}
	// 基準4
	if ($("*[name=txtBaseValue3]").val() != "") {
		$("#idBaseValue4").html($("*[name=txtBaseValue3]").val() + xTanni + "未満");
	} else if ($("*[name=txtBaseValue2]").val() != "") {
		$("#idBaseValue4").html($("*[name=txtBaseValue2]").val() + xTanni + "未満");
		return;
	} else {
		$("#idBaseValue4").html($("*[name=txtBaseValue1]").val() + xTanni + "未満");
	}
}

// 基準画像押下時処理
function afOnClickBaseImage(xIdx) {
	$("*[name=hidCurBaseImageIndex]").val(xIdx);
	$("*[name=txtBaseImageSettingName]").val($("*[name=hidBaseImageName" + xIdx + "]").val());
	cfOpenPopup("idBaseImageSettingWrapper", 250, 200);
}
// 基準画像設定押下時処理
function afOnClickBaseImageSetting() {
	// 入力チェック
	$("*[name=txtBaseImageSettingName]").val(cfCheckFileName($("*[name=txtBaseImageSettingName]").val()));
	if ($("*[name=txtBaseImageSettingName]").val() == "") {
		alert('ファイル名が未入力です');
		$("*[name=txtBaseImageSettingName]").focus();
		return;
	}
	// 入力ファイル名を保存
	$("*[name=hidBaseImageName" + $("*[name=hidCurBaseImageIndex]").val() + "]").val($("*[name=txtBaseImageSettingName]").val());
	cfClosePopup();
}

// 入力リセットボタン押下時処理
function afClickResetButton() {
	// フォーム値のリセット
	frmConfig.reset();
	// 初期表示処理実行
    afInitialDisplay();
}

// アドレス追加ボタン押下時処理
function afClickAppendAddressButton() {
	// 新規アドレス入力行追加
	$("#idMailAddressTable").html($("#idMailAddressTable").html() + $("#idNewMailAddressLine").html());
	
}

// 更新ボタン押下時処理
function afClickUpdate() {
	// チェック前に全数値テキストのカンマ編集をキャンセル
	$(".NumberTextBox").each(function(){
		$(this).val($(this).val().split(',').join(''));
	});
	// チェック実行
	if (afInputCheck() == true) {
		$("*[name=txtItemKijyuValue]").removeAttr("disabled");
		frmConfig.submit();
	}
	// 全数値テキストのカンマ編集を復活
	$(".NumberTextBox").each(function(){
		$(this).val(cfChgNumToStr($(this).val(), 1));
	});
}

// 入力チェック
function afInputCheck() {
	var xCompareIndex
	// 基準１値
	if (csFuncIsBlank($("*[name=txtBaseValue1]")[0], "基準１値") == false) {return false;}	// 必須チェック
	if (csFuncToHankaku($("*[name=txtBaseValue1]")[0]) == false) {return false;}			// 全角⇒半角
	if (csFuncChkLength($("*[name=txtBaseValue1]")[0], 10) == false) {return false;}		// 最大桁数10
	if ($("*[name=rdoImageKubun]:checked").val() == "4") {									// 数値、小数点以下チェック
		if (csFuncIsNumeric2($("*[name=txtBaseValue1]")[0], 10, 4) == false) {return false;}
	} else {
		if (csFuncIsNumeric2($("*[name=txtBaseValue1]")[0], 10, 0) == false) {return false;}
	}
	if (parseInt($("*[name=txtBaseValue1]").val()) < 0) {									// 正数チェック
		alert(MSG_ERR003_1);
		$("*[name=txtBaseValue1]")[0].focus();
		return false;
	}
	xCompareIndex = 1;
	// 基準２値
	if ($.trim($("*[name=txtBaseValue2]").val()) != "") {
		if (csFuncToHankaku($("*[name=txtBaseValue2]")[0]) == false) {return false;}			// 全角⇒半角
		if (csFuncChkLength($("*[name=txtBaseValue2]")[0], 10) == false) {return false;}		// 最大桁数10
		if ($("*[name=rdoImageKubun]:checked").val() == "4") {									// 数値、小数点以下チェック
			if (csFuncIsNumeric2($("*[name=txtBaseValue2]")[0], 10, 4) == false) {return false;}
		} else {
			if (csFuncIsNumeric2($("*[name=txtBaseValue2]")[0], 10, 0) == false) {return false;}
		}
		if (parseInt($("*[name=txtBaseValue2]").val()) < 0) {									// 正数チェック
			alert(MSG_ERR003_1);
			$("*[name=txtBaseValue2]")[0].focus();
			return false;
		}
		if (csFuncNumcompare($("*[name=txtBaseValue2]")[0], $("*[name=txtBaseValue1]")[0]) == false) {return false;}
		xCompareIndex = 2;
	}
	// 基準３値
	if ($.trim($("*[name=txtBaseValue3]").val()) != "") {
		if (csFuncToHankaku($("*[name=txtBaseValue3]")[0]) == false) {return false;}			// 全角⇒半角
		if (csFuncChkLength($("*[name=txtBaseValue3]")[0], 10) == false) {return false;}		// 最大桁数10
		if ($("*[name=rdoImageKubun]:checked").val() == "4") {									// 数値、小数点以下チェック
			if (csFuncIsNumeric2($("*[name=txtBaseValue3]")[0], 10, 4) == false) {return false;}
		} else {
			if (csFuncIsNumeric2($("*[name=txtBaseValue3]")[0], 10, 0) == false) {return false;}
		}
		if (parseInt($("*[name=txtBaseValue3]").val()) < 0) {									// 正数チェック
			alert(MSG_ERR003_1);
			$("*[name=txtBaseValue3]")[0].focus();
			return false;
		}
		if (csFuncNumcompare($("*[name=txtBaseValue3]")[0], $("*[name=txtBaseValue" + xCompareIndex + "]")[0]) == false) {return false;}
	}
	// 日報設定の基準値
	var xErrFlag = false;
	$("*[name=txtItemKijyuValue]").each(function(){
		if ($.trim($(this).val()) != "") {
			if (csFuncToHankaku($(this)[0]) == false) {xErrFlag=true;return false;}			// 全角⇒半角
			if (csFuncChkLength($(this)[0], 10) == false) {xErrFlag=true;return false;}		// 最大桁数10
			var xId = $(this).attr("id").split("_")[1];										// 数値、小数点以下チェック
			if ($("#idSelItemKijyuKubun_" + xId).val() == "1") {
				if (csFuncIsNumeric2($(this)[0], 10, 4) == false) {xErrFlag=true;return false;}
			} else if ($("#idSelItemKijyuKubun_" + xId).val() == "2") {
				if (csFuncIsNumeric2($(this)[0], 10, 0) == false) {xErrFlag=true;return false;}
			}
			if (parseInt($(this).val()) < 0) {									// 正数チェック
				alert(MSG_ERR003_1);
				$(this)[0].focus();
				xErrFlag=true;return false;
			}
		}
	});
	if (xErrFlag == true) {return false;}
	// 送信メール設定のチェック
	var i;
	for (i=0; i<$("*[name=txtMailAddress]").length; i=i+1){
		if ($.trim($("*[name=txtMailAddress]")[i].value) != "") {
			if ((($("*[name=selMailSendHour]")[i].value == "05") && ($("*[name=selMailSendMinute]")[i].value == "30")) || ($("*[name=selMailSendHour]")[i].value == "06")) {
				alert("送信時間に5:30～6:30を設定することは出来ません");
				$("*[name=selMailSendHour]")[i].focus();
				return false;
			}
			if (csMailAddChk($("*[name=txtMailAddress]")[i], "送信先アドレス") == false) {$("*[name=txtMailAddress]")[i].focus();return false;}
		}
	}
	// チェックOK
	return true;
}

// 「祝日売上」、「祝前日売上」値による表示変更処理
function afSetRadio_HolidayBeforeHolidayKubun() {
    // 「祝日売上」、「祝前日売上」ともに「考慮しない」を選択している場合
    if ($("*[name=rdoYoubiKubun_Holiday]:checked").val() == "0" && $("*[name=rdoYoubiKubun_BeforeHoliday]:checked").val() == "0") {
        $("#rdoHoliday_BeforeHoliday_Kubun_1").attr("checked", true);
        $("*[name=rdoHoliday_BeforeHoliday_Kubun]").attr("disabled", true);
    }
    else{
        $("*[name=rdoHoliday_BeforeHoliday_Kubun]").attr("disabled", false);
    }

}

<%
Call csFuncIsBlank()
Call csFuncToHankaku()
Call csFuncChkLength()
Call csFuncIsNumeric2()
Call csFuncNumcompare()
Call csMailAddChk()
%>

// -->
</script>
<%
End Sub
%>
