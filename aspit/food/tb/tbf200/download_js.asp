<!-- download_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_js.asp
'*	機能概要		: 勤怠データダウンロード：ダウンロード画面JavaScript
'*	備考			: 
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.5.22  No.15_013 勤怠データダウンロード（応援人件費） by 江崎
'*				　　: Rev 15.7.3  20150703 勤怠データDLの表示対象データ制御不具合対応 by 江崎
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*           	    : Rev 16.10.24  No.16_018 アマノタイムプロ連携(#240) by 藤本
'*                  : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*                  : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************

Sub asCreateDownloadJavascript_jyoken()
'************************************************************************
'*	関数名			: Sub asCreateDownloadJavascript_jyoken
'*	機能概要		: 勤怠データダウンロード検索条件画面のJavaScript定義
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.5.11 新規作成 by 鈴木
'*					: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*				    : Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.5.22  No.15_013 勤怠データダウンロード（応援人件費） by 江崎
'*				　　: Rev 15.7.3  20150703 勤怠データDLの表示対象データ制御不具合対応 by 江崎
'*           	    : Rev 16.10.24  No.16_018 アマノタイムプロ連携(#240) by 藤本
'*                  : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'*                  : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************
	
	'エラー発生時はJavascriptを読み込まない
	If apstrMessage <> "" Then Exit Sub

%>

var apKensakuParameter;

$(function(){

    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
	apKensakuParameter = cfCreateParameterObj("idFrmKensaku");

	// 更新ボタン押下時処理
	$("#imgDownload").click(function(){
		if (afOnClickDownload()) {
            asStartDownload();
		}
	});
	
	// ダウンロード実行履歴ボタン押下時処理
	$("#imgCmdDownloadExecuteHistory").click(function(){
		asOpenPopupDownloadExecuteHistory();
	});
	
	// 『対象データ』ラジオ変更時処理
	$("*[name=rdoTargetData]").click(function(){
		switch (parseInt($(this).val())) {
			case 1:
				$("*[name=selDlPattern_J]").hide();
				$("*[name=selDlPattern_K]").show();
				$("*[name=selDlPattern_K]").trigger("change");
				$("*[name=rdoSearchJyoken]").removeAttr("disabled");
				$("*[name=rdoTargetKikan]").removeAttr("disabled");
				$("*[name=rdoHyojiTaisho]").removeAttr("disabled");
				$("#idTargetKikanArea_Start select, #idTargetKikanArea_Start input").removeAttr("disabled");
				$("#idTargetKikanArea_End select, #idTargetKikanArea_End input").removeAttr("disabled");
				$("#idCalender1").show();
				$("#idCalender2").hide();
				$("#idCalender3").show();
				$("#idCalender4").hide();
				$("#idTaishoDataRadio").show();
				$("#idTaishoDataLabel").hide();
				$("*[name=rdoTargetKikan]:checked").trigger("click");
			    $("#idBushoSelector").attr("disabled", false);
	            $('#selDlPattern_K').trigger("change");
				break;
			case 2:
				$("*[name=selDlPattern_J]").show();
				$("*[name=selDlPattern_K]").hide();
				$("*[name=selDlPattern_J]").trigger("change");
				$("*[name=rdoSearchJyoken]").attr("disabled", true);
				$("*[name=rdoTargetKikan]").attr("disabled", true);
				$("*[name=rdoHyojiTaisho]").attr("disabled", true);
				$("#idTargetKikanArea_Start select, #idTargetKikanArea_Start input").attr("disabled", true);
				$("#idTargetKikanArea_End select, #idTargetKikanArea_End input").attr("disabled", true);
				$("#idCalender1").hide();
				$("#idCalender2").show();
				$("#idCalender3").hide();
				$("#idCalender4").show();
			    $("#idBushoSelector").attr("disabled", false);
	            $("*[name=rdoHyojiTaisho]:checked").val(1);
				$("#idTaishoDataRadio").hide();
				$("#idTaishoDataLabel").show();
				break;
			case 3:
				$("*[name=selDlPattern_J]").show();
				$("*[name=selDlPattern_K]").hide();
				$("*[name=selDlPattern_J]").trigger("change");
				$("*[name=rdoSearchJyoken]").removeAttr("disabled");
				$("*[name=rdoTargetKikan]").removeAttr("disabled");
				$("*[name=rdoHyojiTaisho]").attr("disabled", true);
				$("#idTargetKikanArea_Start select, #idTargetKikanArea_Start input").removeAttr("disabled");
				$("#idTargetKikanArea_End select, #idTargetKikanArea_End input").removeAttr("disabled");
				$("#idCalender1").show();
				$("#idCalender2").hide();
				$("#idCalender3").show();
				$("#idCalender4").hide();
			    $("#idBushoSelector").attr("disabled", false);
				$("#idTaishoDataRadio").hide();
				$("#idTaishoDataLabel").show();
	            $("*[name=rdoHyojiTaisho]:checked").val(1);
				$("*[name=rdoTargetKikan]:checked").trigger("click");
				break;
		}
	})
	
	// 『検索条件』ラジオ変更時処理
	$("*[name=rdoSearchJyoken]").click(function(){
		if ($(this).val() == 1) {
			$("#idTargetKikanArea_Start_Day").hide();
			$("#idTargetKikanArea_End_Day").hide();
			$("#idSpanSearchJyoken").html("単月");
		} else {
			$("#idTargetKikanArea_Start_Day").show();
			$("#idTargetKikanArea_End_Day").show();
			$("#idSpanSearchJyoken").html("単日");
		}
	})
	
	// 『対象期間』ラジオ変更時処理
	$("*[name=rdoTargetKikan]").click(function(){
		if ($(this).val() == 1) {
			$("#idTargetKikanArea_End select, #idTargetKikanArea_End input").attr("disabled", true);
			$("#idCalender3").hide();
			$("#idCalender4").show();
		} else {
			$("#idTargetKikanArea_End select, #idTargetKikanArea_End input").removeAttr("disabled");
			$("#idCalender3").show();
			$("#idCalender4").hide();
		}
	})
	
	// 『対象期間』セレクト変更時処理
	$("#idTargetKikanArea_Start select, #idTargetKikanArea_Start input").change(function(){
		afGetYoubi_Start();
	})
	$("#idTargetKikanArea_End select, #idTargetKikanArea_End input").change(function(){
		afGetYoubi_End();
	})
	
	// 『従業員コード』ラジオ変更時処理
	$("*[name=rdoShainCdKbn]").click(function(){
		if ($(this).val() == "1") {
			$("*[name=txtShainCdTo]").attr("disabled", true);
			$("*[name=txtShainCdTo]").addClass("txtDisabled");
			$("*[name=txtShainCdTo]").val("");
		} else {
			$("*[name=txtShainCdTo]").removeAttr("disabled");
			$("*[name=txtShainCdTo]").removeClass("txtDisabled");
		}
    })
    
    // DL対象 変更時処理
    $("*[name=rdoDLTaisho]").click(function(){
        //DL対象が"全て"の場合はエラー内容チェックボックスを非活性にする
        var xDLTaishoAllFlg = ($("input[name=rdoDLTaisho]:checked").val() == "<%= P_CON_RDO_DOWNLOAD_ALL %>")
        $("#chkDLTaisho_Error").prop("disabled",xDLTaishoAllFlg);
        $("#chkDLTaisho_ModifyExist").prop("disabled",xDLTaishoAllFlg);
        $("#chkDLTaisho_NotExistTimeStamp").prop("disabled",xDLTaishoAllFlg);
    })
    
    // DLﾊﾟﾀｰﾝ変更時処理
    $("*[name=selDlPattern_J]").change(function(){
		if ($(this).css("display") == "none") {return;}
		afOnChangeDlPattern($(this).val());
    })
    $("*[name=selDlPattern_K]").change(function(){
		if ($(this).css("display") == "none") {return;}
		afOnChangeDlPattern($(this).val());
		
		// 勤怠ﾊﾟﾀｰﾝが2または3の場合、表示対象データをラベル表示にする
        if ($("#hidKintaiPattern").val() == '<%=P_CON_K_PATTERN_SHUKEI %>' || $("#hidKintaiPattern").val() == '<%=P_CON_K_PATTERN_SHUKEI_NENGETU %>') {
		    $("#idTaishoDataRadio").hide();
		    $("#idTaishoDataLabel").show();
		} else {
			$("#idTaishoDataRadio").show();
			$("#idTaishoDataLabel").hide();
        }

		// 勤怠ﾊﾟﾀｰﾝが10の場合、部署名を非活性にする
        if ($("#hidKintaiPattern").val() == '<%=P_CON_K_PATTERN_SHUKEI_OUENTENPOBETU %>') {
			$("#idBushoSelector").attr("disabled", true);
		} else {
			$("#idBushoSelector").attr("disabled", false);
        }

    })
    
    // 初期表示処理
	afOnLoad();
    
})

// DLﾊﾟﾀｰﾝ変更時処理
function afOnChangeDlPattern(xDlPatternCd) {
	var xDlFileName = $("#hidDlFileName_" + xDlPatternCd).val();
	if (xDlFileName != "") {
		$("#idDlInitFileName").html("(" + xDlFileName + ")");
	} else {
		$("#idDlInitFileName").html("");
	}
	$("#hidKintaiPattern").val($("#hidKintaiPattern_" + xDlPatternCd).val());

    //DL対象 表示制御
    switch($("#hidKintaiPattern").val()){
        case "<%=P_CON_K_PATTERN_KINTAI %>":
        case "<%=P_CON_K_PATTERN_KAIRI %>":
            $(".tr-dl-taisho").show();
            $("#hidDLTaishoDispFlg").val("1");
            break;
        default:
            $(".tr-dl-taisho").hide();
            $("#hidDLTaishoDispFlg").val("0");
            break;
}
}

// 初期表示時処理
function afOnLoad() {
	
	document.frmJyoken.reset();
	
	$("*[name=rdoSearchJyoken]:checked").trigger("click");
	$("*[name=rdoTargetKikan]:checked").trigger("click");
	$("*[name=rdoShainCdKbn]:checked").trigger("click");
	$("*[name=rdoTargetData]:checked").trigger("click");
	$("*[name=rdoDLTaisho]:checked").trigger("click");
	$('#selDlPattern_K').trigger("change");
	afGetYoubi_Start();
	afGetYoubi_End();
}

// リセットボタン押下時処理
function afOnClickResetButton() {
	document.frmJyoken.reset();
    $("#idBushoSelector").val($("#idBushoSelector>option:first").val());
	$("*[name=rdoSearchJyoken]:checked").trigger("click");
	$("*[name=rdoTargetKikan]:checked").trigger("click");
	$("*[name=rdoShainCdKbn]:checked").trigger("click");
	$("*[name=rdoTargetData]:checked").trigger("click");
	$("*[name=rdoDLTaisho]:checked").trigger("click");
	$('#selDlPattern_K').trigger("change");
	$('#idKigyoSelector').trigger("change");
	afGetYoubi_Start();
	afGetYoubi_End();
}

// 開始日の曜日取得
function afGetYoubi_Start() {
	cfSetWeekdayName_ById("dateTaishoDateFrom_Y","dateTaishoDateFrom_M","dateTaishoDateFrom_D","dateTaishoDateFrom_W")
}
function afGetYoubi_End() {
	cfSetWeekdayName_ById("dateTaishoDateTo_Y","dateTaishoDateTo_M","dateTaishoDateTo_D","dateTaishoDateTo_W")
}

// ダウンロード押下時処理
function afOnClickDownload() {
	
    <%'セレクトボックス未生成の状態では検索ボタン押下を不可とする%>
    if (!$("#idKigyoSelector").val() || !$("#idTenpoSelector").val() || !$("#idBushoSelector").val() || !$("#idKanriKubunSelector").val() || !$("#idKanriKubunSelector2").val() || !$("#idKanriKubunSelector3").val()) {
        return false;
    }

	<%'『検索条件』チェック%>
	var xKintaiPattern = $("#hidKintaiPattern").val();
	if (xKintaiPattern == 2 || xKintaiPattern == 3) {
		if ($("*[name=rdoSearchJyoken]:checked").val() != "<% cwStr(P_CON_RDO_SEARCH_JOKEN_GATSUDO) %>") {
			alert("勤怠集計の場合は月度を選択してください。");
			$("*[name=rdoSearchJyoken]:checked").focus();
			return false;
		}
	}
	
	<%'『対象日付』チェック(従業員情報以外の場合のみ行う)%>
	if ($("*[name=rdoTargetData]:checked").val() != "<% cwStr(P_CON_RDO_TARGET_DATA_JUGYOIN_INFO) %>") {
		<%'開始年のテキスト入力に対応(半角変換・数値チェック)%>
		cfConvertToHankaku_ById("dateTaishoDateFrom_Y");
		if (!cfValidateIsCode_ById("dateTaishoDateFrom_Y")) {
			return false;
		}
		<% If apblnRequireKigyoFlg Then %>
		if ($("*[name=rdoSearchJyoken]:checked").val() == "<% cwStr(P_CON_RDO_SEARCH_JOKEN_GATSUDO) %>") {
			if ($("#idKigyoSelector").val() == 0) {
				alert("月度を選択する場合は企業を選択してください。");
				$("#idKigyoSelector").focus();
				return false;
			}
		}
		<% End If %>
		if ($("#dateTaishoDateFrom_Y").val().length != 4) {
			alert("日付の設定が誤っています");
			$("#dateTaishoDateFrom_Y").focus();
			return false
		}
		if ($("*[name=rdoTargetKikan]:checked").val() == "<% cwStr(P_CON_RDO_TARGET_KIKAN_SINGLE) %>") {
			if ($("*[name=rdoSearchJyoken]:checked").val() == "<% cwStr(P_CON_RDO_SEARCH_JOKEN_GATSUDO) %>") {
				// 単月指定の場合%>
			} else {
				// 単日指定の場合%>
				if (!cfValidateIsDate_ById("dateTaishoDateFrom_Y", "dateTaishoDateFrom_M", "dateTaishoDateFrom_D")) {
					return false;
				}
			}
		} else {
			<%'範囲指定の場合%>
			<%'終了年のテキスト入力に対応(半角変換・数値チェック)%>
			cfConvertToHankaku_ById("dateTaishoDateTo_Y");
			if (!cfValidateIsCode_ById("dateTaishoDateTo_Y")) {
				return false;
			}
			if ($("#dateTaishoDateTo_Y").val().length != 4) {
				alert("日付の設定が誤っています");
				$("#dateTaishoDateTo_Y").focus();
				return false;
			}
			if ($("input[name=rdoSearchJyoken]:checked").val() == "<% cwStr(P_CON_RDO_SEARCH_JOKEN_GATSUDO) %>") {
				<%'月範囲指定の場合%>
				if ($("#dateTaishoDateFrom_Y").val() > $("#dateTaishoDateTo_Y").val()) {
					alert("日付の範囲指定が誤っています");
					$("#dateTaishoDateFrom_Y").focus();
					return false
				} else if ($("#dateTaishoDateFrom_Y").val() == $("#dateTaishoDateTo_Y").val()) {
					if ($("#dateTaishoDateFrom_M").val() > $("#dateTaishoDateTo_M").val()) {
						alert("日付の範囲指定が誤っています");
						$("#dateTaishoDateFrom_M").focus();
						return false;
					}
				}
			} else {
				<%'日範囲指定の場合%>
				if (!cfValidateIsDate_ById("dateTaishoDateFrom_Y", "dateTaishoDateFrom_M", "dateTaishoDateFrom_D")) {
					return false;
				}
				if (!cfValidateIsDate_ById("dateTaishoDateTo_Y", "dateTaishoDateTo_M", "dateTaishoDateTo_D")) {
					return false;
				}
				if (!cfValidateDateCompare_ById("dateTaishoDateFrom_Y", "dateTaishoDateFrom_M", "dateTaishoDateFrom_D",
										   "dateTaishoDateTo_Y", "dateTaishoDateTo_M", "dateTaishoDateTo_D")) {
					return false;
				}
			}
		}
	}
	<%'『従業員区分』選択チェック%>
	if (($("*[name=chkShainKubun1]").attr("checked") == false) && ($("*[name=chkShainKubun2]").attr("checked") == false) && ($("*[name=chkShainKubun3]").attr("checked") == false)) {
		alert('従業員区分が未選択です');
		return false;
	}
	<%'『従業員CD』チェック(半角変換・数値チェック)%>
	cfConvertToHankaku(frmJyoken.txtShainCdFrom);
	if (!cfValidateIsCode(frmJyoken.txtShainCdFrom)) {
		return false;
	}
	cfConvertToHankaku(frmJyoken.txtShainCdTo);
	if (!cfValidateIsCode(frmJyoken.txtShainCdTo)) {
		return false;
	}
	if (!cfValidateNumCompare(frmJyoken.txtShainCdFrom, frmJyoken.txtShainCdTo)) {
		return false;
	}
	<%'『氏名』チェック%>
	if (!cfValidateSQL(frmJyoken.txtShainName)) {
		return false;
	}
	if (!cfValidateLength(frmJyoken.txtShainName, 20)) {
		return false;
	}

	<%'『DL対象』チェック(「絞り込む」選択時は絞り込み項目のチェックボックスに1つ以上チェックがついていること)%>
    if($("#hidDLTaishoDispFlg").val() == "1" && $("input[name=rdoDLTaisho]:checked").val() == "<%= P_CON_RDO_DOWNLOAD_ERR %>"){
        if( !$("#chkDLTaisho_NotExistTimeStamp").prop("checked")
            && !$("#chkDLTaisho_ModifyExist").prop("checked")
            && !$("#chkDLTaisho_Error").prop("checked") ){
            alert("ダウンロード対象の絞り込み項目が未選択です");
            return false;
	}
    }
	
	
	<%'『DLファイル名』チェック(ファイル名に使用不可の文字は消す)%>
	if (!cfValidateSQL(frmJyoken.txtDlFileName)) {
		return false;
	}
	if (!cfValidateBracket(frmJyoken.txtDlFileName)) {
		return false;
	}
	if (!cfValidateFileName(frmJyoken.txtDlFileName)) {
		return false;
	}
	if ($("#idDlInitFileName").html() == "") {
		<%'必須チェック%>
		if (!cfValidateIsBlank(frmJyoken.txtDlFileName, "DLファイル名")) {
			return false;
		}
	}
	if (!cfValidateLength(frmJyoken.txtDlFileName, 50)) {
		return false;
	}
	
	// 勤怠ﾊﾟﾀｰﾝが2または3の場合、「現在の入力店舗」固定
    if ($("#hidKintaiPattern").val() == '<%=P_CON_K_PATTERN_SHUKEI %>' || $("#hidKintaiPattern").val() == '<%=P_CON_K_PATTERN_SHUKEI_NENGETU %>') {
	    $("*[name=rdoHyojiTaisho]:checked").val(1);
    }

	<%'チェックOK%>
	return true;
}


<%
'************************************************************************
'*	JS関数名    : asStartDownload
'*	機能概要    : ダウンロード開始ボタン押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 16.10.24  新規作成(No.16_018 アマノタイムプロ連携(#240)) by 藤本
'************************************************************************
%>
function asStartDownload() {

	<%'クッキー保存 %>
	csSetCookie("rdoSearchJyoken", $("*[name=rdoSearchJyoken]:checked").val());
	csSetCookie("rdoArchiveType", $("*[name=rdoArchiveType]:checked").val());
	
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strProgramId"] = "<% cwStr(SESSION("PROCID")) %>"
	
    <%' 検索条件画面の選択名称値をセット '%>
    <% If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then %>
	xDataMap["idKigyoSelectorName"] = afAjaxSearch_EscapeSJIS($("#idKigyoSelector option:selected").text());
    <% End If %>
    <% If Not apblnIsTenpo Then %>
	xDataMap["idTenpoSelectorName"] = afAjaxSearch_EscapeSJIS($("#idTenpoSelector option:selected").text());
    <% End If %>
	xDataMap["idBushoSelectorName"] = afAjaxSearch_EscapeSJIS($("#idBushoSelector option:selected").text());
	xDataMap["idKanriKubunSelectorName"] = afAjaxSearch_EscapeSJIS($("#idKanriKubunSelector option:selected").text());
	xDataMap["idKanriKubunSelector2Name"] = afAjaxSearch_EscapeSJIS($("#idKanriKubunSelector2 option:selected").text());
	xDataMap["idKanriKubunSelector3Name"] = afAjaxSearch_EscapeSJIS($("#idKanriKubunSelector3 option:selected").text());
	xDataMap["selDlPattern_K_Name"] = afAjaxSearch_EscapeSJIS($("#selDlPattern_K option:selected").text());
	xDataMap["selDlPattern_J_Name"] = afAjaxSearch_EscapeSJIS($("#selDlPattern_J option:selected").text());

    csConsoleLog(xDataMap, "asStartDownload");

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asStartDownload"
        ,url        : "../tbf200/download_Execute_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%' 履歴レイヤを更新 '%>
            if (json.strMessage) {
                asShowMessage(json.strMessage);
            } else {
                asOpenPopupDownloadExecuteHistory(json.strShoriId);
	}
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDownloadExecuteHistory
'*  機能概要    : ダウンロード実行履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.24  新規作成(No.16_018 アマノタイムプロ連携(#240)) by 藤本
'************************************************************************
%>
function asOpenPopupDownloadExecuteHistory(vstrShoriId) {
    var xstrShoriId = vstrShoriId ? vstrShoriId : "0";
    <%'レイヤを非表示化'%>
    $("#idKoumokuSelectLayer").hide();
    $("#divDownloadExecuteHistoryLayer").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName : "<% cwStr(SESSION("PROCID")) %>"
        ,strProgramId : "<% cwStr(SESSION("PROCID")) %>"
        ,intFcMode  : $("#idSelect_Common_Mode").val()
        ,strShoriId : xstrShoriId
    }
    if (xstrShoriId == "0") {
        <%' レイヤ明細Divをクリア '%>
        $("#idDownloadExecuteHistoryMeisai").html("");
    }
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#idDownloadExecuteHistoryMeisai"
        ,name       : "asOpenPopupDownloadExecuteHistory"
        ,url        : "../tbf200/download_History_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            <%' レイヤーを表示 '%>
            afShowLayer("divDownloadExecuteHistoryLayer");
            var xReloadShoriId = $("#hidDownloadExecuteHistoryLayer_ReloadShoriId").val();
            if (xReloadShoriId != "0") {
                <%' 5秒後にリロード '%>
                setTimeout(function(){
                    if ($("#divDownloadExecuteHistoryLayer").css("display") == "block") {
                        asOpenPopupDownloadExecuteHistory(xReloadShoriId);
                    }
                }, 5000);
		    }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
        }

<%'
'************************************************************************
'*  JS関数名    : asDownloadFile_DownloadExecuteHistoryLayer
'*  機能概要    : ダウンロード実行履歴レイヤでのダウンロード処理
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.10.24  新規作成(No.16_018 アマノタイムプロ連携(#240)) by 藤本
'*              : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
%>
function asDownloadFile_DownloadExecuteHistoryLayer(vstrShoriId) {

    //処理IDが渡されない場合はアラートを表示してレイヤーを閉じる
    if(!vstrShoriId){
        alert("<% cwStr(MSG_ERR022) %>");
        $("#divDownloadExecuteHistoryLayer").find('.PopupCloser').click();
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
             name       : "asDownloadFile_DownloadExecuteHistoryLayer"
            ,url        : "../tbf200/download_check_Ajax.asp"
            ,data       : ""
            ,procid     : "<% Response.Write SESSION("PROCID") %>"
    });
        return false
    }
    frmDownload_DownloadExecuteHistoryLayer.strShoriId.value = vstrShoriId;
    frmDownload_DownloadExecuteHistoryLayer.submit(); 
}

<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 16.10.24  新規作成(No.16_018 アマノタイムプロ連携(#240)) by 藤本
'************************************************************************
%>
function afShowLayer(vLayerId) {
    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}

<%
'************************************************************************
'*  JS関数名    : asShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.10.24  新規作成(No.16_018 アマノタイムプロ連携(#240)) by 藤本
'************************************************************************
%>
function asShowMessage(vMessage) {
    $("#spanJyokenMessage").html(vMessage);
    $("#idCommonMessageBlock").show();
    afAjaxWaitHide();
}
<%
End Sub
%>