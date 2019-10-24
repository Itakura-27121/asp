<!-- pattern_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_Pattern()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Pattern() 
'*  機能概要    : パターン設定画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Or apintFcMode = G_CON_FC_MODE_SVR Then
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If	
	'地区セレクトボックスを利用
	Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
	Call csIncludeChikuSelectHeader_Param("idMotoChikuSelector", apblnConst_DebugMode)
	Call csIncludeChikuSelectHeader_Param("idSakiChikuSelector", apblnConst_DebugMode)
	
	'業態セレクトボックスを利用
	Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
	Call csIncludeGyotaiSelectHeader_Param("idMotoGyotaiSelector", apblnConst_DebugMode)
	Call csIncludeGyotaiSelectHeader_Param("idSakiGyotaiSelector", apblnConst_DebugMode)		
	'店舗セレクトボックスを利用
	Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	Call csIncludeTenpoSelectHeader_Param("idMotoTenpoSelector", apblnConst_DebugMode)
	Call csIncludeTenpoSelectHeader_Param("idSakiTenpoSelector", apblnConst_DebugMode)
	'部門セレクトボックスを利用
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	Call csIncludeBumonSelectHeader_Param("idMotoBumonSelector", apblnConst_DebugMode)
	Call csIncludeBumonSelectHeader_Param("idSakiBumonSelector", apblnConst_DebugMode)		
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
	Call csIncludeKamokuSelectHeader_Param("idMotoKamokuSelector", apblnConst_DebugMode)
	Call csIncludeKamokuSelectHeader_Param("idSakiKamokuSelector", apblnConst_DebugMode)		
	'メニューセレクトボックスを利用
	Call csIncludeMenuGroupSelectHeader_Param("idMenuGroupSelector", apblnConst_DebugMode)	
	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)		
	'メニュー部門セレクトボックスを利用
	Call csIncludeMenuBumonSelectHeader_Param("idMenuBumonSelector", apblnConst_DebugMode)
	'メニュー分類セレクトボックスを利用
	Call csIncludeMenuBunruiSelectHeader_Param("idMenuBunrui1Selector", 1, apblnConst_DebugMode)
	Call csIncludeMenuBunruiSelectHeader_Param("idMenuBunrui2Selector", 2, apblnConst_DebugMode)

	'食材分類セレクトボックスを利用
	Call asIncludeDaiChuBunruiSelectHeader()	
%>


<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

$(function(){
	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
	
		// 全画像ボタンをdisabled化
		$(".img_button").prop("disabled", true);
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize_PatternConfig(true);
				}
				break;				
			case "imgPatternNew" :	<%'新規作成押下処理' %>
				asPatternNewCreate();
			    break;
			case "imgCmdUpdate" : <%'『更新』（コマンド）' %>
			    asjUpdate();	
			    break;
			case "imgBack" : <%'『戻る』（ボタン）' %>
				asBackToSelect();		
				break;
			case "imgDetailConfig" :<%'『詳細設定』（ボタン）' %>
				asjGoDetail();
				break;				
			case "imgOutputConfig" :<%'『定期出力設定』（ボタン）' %>
				asjGoConfigOutput();
				break;
			case "imgChushutsu" : <%'『抽出条件設定』（ボタン）' %>
				asjGoConfigCondition();		
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").prop("disabled", false);
		
	})
	
	// コマンドボタンの表示制御
	$("img[name=imgCmdJoken]").show();
    $("img[name=imgCmdPattern]").show();
	$("img[name=imgCmdConvert]").show();
	$("img[name=imgCmdUpdateHistory]").show();
	$("img[name=imgCmdUpdate]").show();
	// コマンド部の横幅調整
	csSetCommandWidth();
	
    <%'データ種別押下処理(ステップ１)'%>
	$("*[name=rdoDataType]").change(function(){
		asChangeDataMode($(this).val());
    })	

	<%'『実施する』or『実施しない』押下処理(ステップ４)'%>
	$("*[name=rdoDLOutput]").change(function(){
		asChangeOutputMode($(this).val());
    })	
    
    <%'出力間隔選択処理(ステップ４)'%>
	$("*[name=rdoOutputSpan]").change(function(){
		asChangeOutputSpan($(this).val());
    })
    <%'メニューコード区分変更処理(ステップ５)' %>
	$("*[name=rdoMenuCodeSitei]").change(function(){
		asChangeMenuCode($(this).val());
    })    
    <%'入力コード区分変更処理(ステップ５)' %>
 	$("*[name=rdoShokuzaiCodeSitei]").change(function(){
		asChangeShokuzaiCode($(this).val());
    })       
    asInitialize_PatternConfig(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asInitialize_PatternConfig(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		document.frmConfig.hidResetFlg.value = 1;
		document.frmConfig.hidStep.value = 5;
		document.frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
		document.frmConfig.submit();		
	}
	<%'クッキー値の適用 '%>

	<%'表示制御 '%>
	asChangeMenuCode();
	asChangeShokuzaiCode();
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdJoken]").show();
		$("img[name=imgCmdPattern]").show();
		$("img[name=imgCmdConvert]").show();
		$("img[name=imgCmdDownload]").hide();
		$("img[name=imgCmdUpdateHistory]").show();
		$("img[name=imgCmdUpdate]").show();
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%'
'************************************************************************
'*  JS関数名    : asChangeDataMode
'*  機能概要    : データ種別変更時処理(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asChangeDataMode(vVal) {
    $("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
    $("#hidStep").val("1");
    $("#hidDataType_Step1").val(vVal);
    
    frmConfig.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asPatternNewCreate
'*  機能概要    : 新規作成ボタン押下処理(ajax)
'*  引数        : vVal     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asPatternNewCreate() {
    frmConfig.hidStep.value = 2;
    frmConfig.hidPatternShoriMode.value = 4;
    frmConfig.hidDataType.value = $("*[name=rdoDataType]:checked").val()
    frmConfig.hidShoriMode.value="<%= P_CON_SHORI_MODE_PATTERN%>";
    
    frmConfig.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asPatternEdit
'*  機能概要    : 編集ボタン押下処理(ajax)
'*  引数        : vPatternCd     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asPatternEdit(vPatternCd) {
	frmConfig.hidStep.value = 2;
	frmConfig.hidPatternShoriMode.value = 1;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.hidPatternCd.value = vPatternCd;
	frmConfig.hidDataType.value = $("*[name=rdoDataType]:checked").val()	
	$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
	
	
	frmConfig.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asPatternCopy
'*  機能概要    : 複写ボタン押下処理(ajax)
'*  引数        : vPatternCd     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asPatternCopy(vPatternCd) {
	frmConfig.hidStep.value = 2;
	frmConfig.hidPatternShoriMode.value = 2;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.hidPatternCd.value = vPatternCd;
	frmConfig.hidDataType.value = $("*[name=rdoDataType]:checked").val()
	frmConfig.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asPatternDelete
'*  機能概要    : 削除ボタン押下処理(ajax)
'*  引数        : vVal     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asPatternDelete(vPatternCd) {
	if (!confirm(MSG_COMF004)) {
		return;
	}
	frmConfig.hidStep.value = 1;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.hidPatternShoriMode.value = 3;
	frmConfig.hidPatternCd.value = vPatternCd;
	frmConfig.hidDataType.value = $("*[name=rdoDataType]:checked").val();
	frmConfig.submit();
}
<%'
'************************************************************************
'*	Javascript関数名: asBackToSelect
'*	機能概要		: 戻るボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asBackToSelect() {
	if (frmConfig.hidStep.value == 2) {
		if (!confirm("入力中のパターン設定は廃棄されます。宜しいですか？")) {
			return false;
		}
		frmConfig.hidStep.value = 1;
		frmConfig.hidPatternShoriMode.value = 0;
	} else if (frmConfig.hidStep.value == 3) {
		if (asCheckPatternDetail() == false) {
			return false;
		}
		frmConfig.hidStep.value = 2;
	} else if (frmConfig.hidStep.value == 4) {
		if (asCheckOutputConfigData() == false) {
			return false;
		}		
		frmConfig.hidStep.value = 3;
	} else if (frmConfig.hidStep.value == 5) {
		if (frmConfig.hidComType.value == "<%=CON_TENPO %>") {
			if (asCheckOutputConfigData() == false) {
				return false;
			}		
			frmConfig.hidStep.value = 3;
		} else {
			if (asjCheckUpdate() == false) {
				return false;
			}
			frmConfig.hidStep.value = 4;
		}
	}

	$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_PATTERN%>" );
	frmConfig.hidBackFlg.value = 1;
	frmConfig.submit();
}

<%'
'************************************************************************
'*	Javascript関数名: asjChoiceColumn
'*	機能概要		: 追加ボタン押下時の処理
'*	引数			: vIdx：選択元項目INDEX
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asjChoiceColumn(vIdx) {
	var xColFixType			= $("#hidColFixType_" + vIdx).val();
	var xColName			= $("#hidColName_" + vIdx).val();
	var xColType			= $("#hidColType_" + vIdx).val();
	var xColFormatTarget	= $("#hidFormatTarget_" + vIdx).val();
	var xColLength			= $("#hidColLength_" + vIdx).val();
	var xColScale			= $("#hidColScale_" + vIdx).val();
	var xColHasuFlg			= $("#hidColHasuFlg_" + vIdx).val();
	var xAddCount			= $("#hidAddCount").val() - 0;
	
	var xClone = $("#tbodyAddBase > *").clone();
	<%'項目順%>
	xClone.find(".txtOrder").prop("disabled",false);
	xClone.find(".txtOrder").attr("name","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").attr("id","txtAddOrder_"+xAddCount);
	xClone.find(".txtOrder").val(asjGetNextOrder());
	<%'項目名%>
	xClone.find(".ColName").html(xColName);
	xClone.find(".hidViewColName").attr("name","hidAddViewColName_"+xAddCount);
	xClone.find(".hidViewColName").attr("id","hidAddViewColName_"+xAddCount);
	xClone.find(".hidViewColName").val(xColName);
	<%'項目型%>
	xClone.find(".hidColType").attr("name","hidAddColType_"+xAddCount);
	xClone.find(".hidColType").attr("id","hidAddColType_"+xAddCount);
	xClone.find(".hidColType").val(xColType);
	<%'固定区分%>
	xClone.find(".hidColFixType").attr("name","hidAddColFixType_"+xAddCount);
	xClone.find(".hidColFixType").attr("id","hidAddColFixType_"+xAddCount);
	xClone.find(".hidColFixType").val(xColFixType);
	<%'ﾌｫｰﾏｯﾄ対象%>
	xClone.find(".hidFormatTarget").attr("name","hidAddFormatTarget_"+xAddCount);
	xClone.find(".hidFormatTarget").attr("id","hidAddFormatTarget_"+xAddCount);
	xClone.find(".hidFormatTarget").val(xColFormatTarget);
	<%'出力桁数%>
	xClone.find(".hidColLength").attr("name","hidAddColLength_"+xAddCount);
	xClone.find(".hidColLength").attr("id","hidAddColLength_"+xAddCount);
	xClone.find(".hidColLength").val(xColLength);
	<%'出力小数点桁数%>
	xClone.find(".hidColScale").attr("name","hidAddColScale_"+xAddCount);
	xClone.find(".hidColScale").attr("id","hidAddColScale_"+xAddCount);
	xClone.find(".hidColScale").val(xColScale);
	<%'端数処理表示ﾌﾗｸﾞ%>
	xClone.find(".hidColHasuFlg").attr("name","hidAddHasuFlg_"+xAddCount);
	xClone.find(".hidColHasuFlg").attr("id","hidAddHasuFlg_"+xAddCount);
	xClone.find(".hidColHasuFlg").val(xColHasuFlg);
	<%'追加する%>
	$("#tbodyChoiceList").append(xClone);
	$("#hidAddCount").val($("#hidAddCount").val() - 0 + 1);
}

<%
'************************************************************************
'*	Javascript関数名: asjGetNextOrder
'*	機能概要		: 次の項目順取得
'*	引数			: なし
'*	戻り値			: 次の項目順
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asjGetNextOrder() {
	var xValue = 0;
	
	$(".txtOrder").each(function() {
		var xTmp = parseInt($(this).val());
		if (!isNaN(xTmp)) {
			if (xValue < xTmp) {
				xValue = xTmp;
			}
		}
	});
	xValue++;
	if (xValue > 999) {
		xValue = 999;
	}
	
	return xValue;
}

<%
'************************************************************************
'*	Javascript関数名: asjGoDetail
'*	機能概要		: 詳細設定ボタン押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
var G_CON_DL_PATTEN_COLUMNS_MAX = <% = G_CON_DL_PATTEN_COLUMNS_MAX %>;

function asjGoDetail() {
	<%'項目数チェック'%>
	if (afCheckColNumber() == false) {
		return false;
	}

	frmConfig.hidStep.value = 3;
	frmConfig.hidShoriMode.value= "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.submit();
}
<%
'************************************************************************
'*	Javascript関数名: afCheckColNumber
'*	機能概要		: ﾊﾟﾀｰﾝ詳細項目数チェック
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function afCheckColNumber() {
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				return false;
			}
		}
	}
	
	for (xIdx = 0; xIdx < $("#hidAddCount").val(); xIdx++) {
		if ($("#txtAddOrder_" + xIdx).size() > 0) {
			<%'項目順の数値チェック（空白は許可）%>
			xVal = $("#txtAddOrder_" + xIdx).val();
			if (xVal != "") {
				if (!cfValidateIsNumeric_ById("txtAddOrder_" + xIdx)) {
					return false;
				}
			}
		}
	}
	var xCount = 0;
	xCount += $("#hidPatternDetailListCnt").val() - 0;
	xCount += $("#hidAddCount").val() - 0;
	xCount -= $("#hidRemoveCount").val() - 0;
	if (xCount == 0) {
		alert(MSG_ERR008_2);
		return false;
	}
	if (xCount > G_CON_DL_PATTEN_COLUMNS_MAX) {
		alert(cfReplaceMessage(MSG_ERR011, "項目", G_CON_DL_PATTEN_COLUMNS_MAX));
		return false;
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjRemoveColumn
'*	機能概要		: 解除ボタン押下時の処理(追加分を除去）
'*	引数			: vObj：削除ボタンオブジェクト
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asjRemoveColumn(vObj) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	var xTrObj = vObj.parentNode.parentNode;
	var xTbodyObj = vObj.parentNode.parentNode.parentNode;
	$(xTrObj).html("")
	xTbodyObj.removeChild(xTrObj);
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}
<%
'************************************************************************
'*	Javascript関数名: asjDeletePatternMeisai
'*	機能概要		: 解除ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asjDeletePatternMeisai(vIdx) {
	if (!confirm(MSG_COMF011)) {
		return;
	}
	<%'削除フラグを立てる %>
	$("#hidMeisaiDeleted_" + vIdx).val(1);
	<%'隠す %>
	$("#trPatternMeisai_" + vIdx + " select").hide();
	$("#trPatternMeisai_" + vIdx).hide();
	$("#hidRemoveCount").val($("#hidRemoveCount").val() - 0 + 1);
}

<%
'************************************************************************
'*	Javascript関数名: asGoConfigOutput
'*	機能概要		: 小数変更時処理
'*	引数			: vIdx：行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asChangeScale(vIdx) {
	var xVal = $("#txtColScale_" + vIdx).val();
	if (xVal == null) {
		return false;
	}
	xVal = parseInt(xVal) + 1;
	if (1 <= xVal && xVal <= 5) {
		$("#hidFractionKeta_" + vIdx).val(xVal);
		if ($("#hidFractionKbn_" + vIdx).val() == 0) {
			$("#hidFractionKbn_" + vIdx).val(2);
		}
	}  else {
		$("#hidFractionKeta_" + vIdx).val(0);
		$("#hidFractionKbn_" + vIdx).val(0);
	}

}

<%
'************************************************************************
'*	Javascript関数名: asGoConfigOutput
'*	機能概要		: 定期出力設定ボタン押下時の処理
'*	引数			: vIdx：削除行INDEX
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asjGoConfigOutput() {
	if (asCheckPatternDetail() == false) {
		return false;
	}
	
	frmConfig.hidStep.value = 4;
	
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";

	frmConfig.submit();
}
<%
'************************************************************************
'*	Javascript関数名: asCheckPatternDetail
'*	機能概要		: パターン詳細設定入力チェック
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asCheckPatternDetail() {
	<%'項目数チェック'%>
	if (afCheckColNumber() == false) {
		return false;
	}
	<%'ダウンロードパターン名の入力チェック'%>
	if (!cfValidateIsBlank_ById("txtDLPatternName","ダウンロードパターン名")) {
		$("#txtDLPatternName").get()[0].focus();
		return false;
	}
	if (!cfValidateZenkakuLength_ById("txtDLPatternName",30)) {
		$("#txtDLPatternName").get()[0].focus();
		return false;
	}	
	<%'ダウンロードファイル名の入力チェック（空白は許可）'%>
	cfValidateSQL_ById("txtDLFileName");
	if (!cfValidateZenkakuLength_ById("txtDLFileName",50)) {
		$("#txtDLFileName").get()[0].focus();
		return false;
	}	
	<%'説明の入力チェック'%>
	cfValidateSQL_ById("txtManual");
	if (!cfValidateZenkakuLength_ById("txtManual",100)) {
		$("#txtManual").get()[0].focus();
		return false;
	}		
	<%'各項目の入力チェック' %>
	for (xIdx = 0; xIdx < $("#hidPatternDetailListCnt").val(); xIdx++) {
		if ($("#hidMeisaiDeleted_" + xIdx).val() == 1) {
			continue;
		}
		<%'項目順の数値チェック（空白は許可）'%>
		xVal = $("#txtOrder_" + xIdx).val();
		if (xVal != "") {
			if (!cfValidateIsNumeric_ById("txtOrder_" + xIdx)) {
				$("#txtOrder_" + xIdx).get()[0].focus();
				return false;
			}
		}
		<%'ヘッダ項目名の入力チェック（空白は許可）'%>
		cfValidateSQL_ById("txtHeadColName_" + xIdx);
		if (!cfValidateZenkakuLength_ById("txtHeadColName_" + xIdx,30)) {
			$("#txtHeadColName_" + xIdx).get()[0].focus();
			return false;
		}
		<%'整数桁が文字型の場合のチェック'%>
		xVal = $("#selColType_" + xIdx).val();
		if (xVal == 1) {
			if ($("#txtColScale_" + xIdx).val() != "") {
				<%'文字型の場合、小数桁数は入力できません。'%>
				alert(MSG_ERR018);
				$("#selColType_" + xIdx).get()[0].focus();
				return false;
			}
		} else {
		    <%'整数桁の必須チェック'%>
		    if ($("#txtColLength_" + xIdx).val() == "") {
			    if ($("#txtColScale_" +xIdx).val() != "") {
				    alert("桁数を入力してください。");
				    $("#txtColLength_" + xIdx).get()[0].focus();
				    return false;
			    }			
		    }
		}
		<%'整数桁の数値チェック'%>
		if (!cfValidateIsNumeric_ById("txtColLength_" + xIdx)) {
			$("#txtColLength_" + xIdx).get()[0].focus();
			return false;
		}
		if (!cfValidateMinus_ById("txtColLength_" + xIdx)) {
			$("#txtColLength_" + xIdx).get()[0].focus();
			return false;		
		}
		if (!cfValidateIsNumeric_ById("txtColScale_" + xIdx)) {
			$("#txtColScale_" + xIdx).get()[0].focus();
			return false;
		}
		<%'小数点以下端数処理の必須チェック'%>
		if ($("#hidFractionKeta_" + xIdx).val() == 0) {
			if ($("#hidFractionKbn_" +xIdx).val() != 0) {
				alert("小数点以下端数処理方法を選択してください。");
				$("#hidFractionKeta_" + xIdx).get()[0].focus();
				return false;
			}			
		} else {
			if ($("#hidFractionKbn_" + xIdx).val() == 0) {
				alert("小数点以下端数桁数を選択してください。");
				$("#hidFractionKbn_" + xIdx).get()[0].focus();
				return false;
			}
		}
	
		if ($("#hidViewColName_" + xIdx).val() == "ダミー項目") {
			<%'固定値の入力チェック（空白は許可）'%>
			cfValidateSQL_ById("txtColFixValue_" + xIdx);
			if (!cfValidateZenkakuLength_ById("txtColFixValue_" + xIdx,30)) {
				$("#txtColFixValue_" + xIdx).get()[0].focus();
				return false;
			}			
		} else {
			<%'集計チェック' %>
			if ($("#chkIsSummary_" + xIdx).val() != undefined && $("#chkIsSummary_" + xIdx).get()[0].checked == true) {
				if (xVal == 1) {
					<%'文字型の場合、集計できません。'%>
					alert(MSG_ERR017);
					$("#selColType_" + xIdx).get()[0].focus();
					return false;
				}
			}				
		}
	}
}
<%
'************************************************************************
'*	Javascript関数名: asChangeOutputMode
'*	機能概要		: 定期出力是非選択時の表示制御
'*	引数			: vVal：実施しない  : 0
'*                  :       実施する    : 1
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asChangeOutputMode(vVal) {
    asChangeOutputSpan($("*[name=rdoOutputSpan]:checked").val());
	if (vVal == 0) {
		$("*[name=rdoOutputSpan]").prop("disabled",true);
		$("#selOutputTime_M").prop("disabled",true);
		$("#selOutputTime_H").prop("disabled",true);
		$("#rdoOutputTarget_1").prop("disabled",true);
		$("#rdoOutputTarget_2").prop("disabled",true);
		$("#idSelYear_From").prop("disabled",true);
		$("#idSelMonth_From").prop("disabled",true);
		$("#idSelDay_From").prop("disabled",true);
		$("*[name=rdoEmptyFileKbn]").prop("disabled",true);
		$("*[name=rdoFileConfig]").prop("disabled",true);
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#selOutputSpan_WeekDate").prop("disabled",true);		
	} else {
		$("*[name=rdoOutputSpan]").prop("disabled",false);
		$("#selOutputTime_M").prop("disabled",false);
		$("#selOutputTime_H").prop("disabled",false);
		$("#rdoOutputTarget_2").prop("disabled",false);
		$("#idSelYear_From").prop("disabled",false);
		$("#idSelMonth_From").prop("disabled",false);
		$("#idSelDay_From").prop("disabled",false);
		$("*[name=rdoEmptyFileKbn]").prop("disabled",false);
		$("*[name=rdoFileConfig]").prop("disabled",false);
			    
	}

}

<%
'************************************************************************
'*	Javascript関数名: asChangeOutputSpan
'*	機能概要		: 出力間隔選択時の処理
'*	引数			: vVal：毎月    : 1
'*                  :       毎週    : 2
'*                  :       毎日    : 3
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asChangeOutputSpan(vVal) {
	if (vVal == 1) {
		$("#selOutputSpan_Date").prop("disabled",false);
		$("#selOutputSpan_WeekDate").prop("disabled",true);
		$("#rdoOutputTarget_1").prop("checked", false);
		$("#rdoOutputTarget_1").prop("disabled",true);
		$("#lblOutputTarget_1").css("color","gray");
	} else if (vVal == 2) {
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#selOutputSpan_WeekDate").prop("disabled",false);
		$("#rdoOutputTarget_1").prop("disabled",false);
		$("#lblOutputTarget_1").css("color","black");
    } else if (vVal == 3) {
		$("#selOutputSpan_Date").prop("disabled",true);
		$("#selOutputSpan_WeekDate").prop("disabled",true);
		$("#rdoOutputTarget_1").prop("disabled",false);
		$("#lblOutputTarget_1").css("color","black");
	}
    
}

<%
'************************************************************************
'*	Javascript関数名: asGoConfigCondition
'*	機能概要		: 抽出条件設定ボタン押下時の処理
'*	引数			:
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asjGoConfigCondition() {
	var xComType = <%=Trim(Session("wk_ComType")) %>;
	if (xComType == "<%=CON_TENPO %>" ) {
		<%'パターン詳細設定入力チェック' %>
		if (asCheckPatternDetail() == false) {
			return false;
		}	
	}
	<%'定期出力設定入力チェック' %>
	if (asCheckOutputConfigData() == false) {
		return false;
	}

	frmConfig.hidStep.value = 5;

	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";

	frmConfig.submit();
}

<%
'************************************************************************
'*	Javascript関数名: asCheckOutputConfigData
'*	機能概要		: 定期出力設定入力チェック
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asCheckOutputConfigData() {
    <%'定期出力実施時は入力チェックを実行'%>
	if ($("*[name=rdoDLOutput]:checked").val() == 1) {
		<%'出力間隔の必須チェック（日指定）'%>
		if ($("*[name=rdoOutputSpan]:checked").val() == 1) {
			if ($("#selOutputSpan_Date").val() == -1) {
			    alert("日付を指定してください。");
			    return false;
			}
	    }
	    <%'出力間隔の必須チェック（曜日指定）'%>
	    if ($("*[name=rdoOutputSpan]:checked").val() == 2) {
			if ($("#selOutputSpan_WeekDate").val() == 0) {
			    alert("曜日を指定してください。");
			    return false;
			}
	    }
	    <%'出力時間の必須チェック（時間）'%>
	    if ($("#selOutputTime_H").val() == -1 || $("#selOutputTime_M").val() == -1) {
		    alert("出力時間を指定してください。");
		    return false;
	    }	    
	    <%'出力時間の必須チェック（メンテ時間チェック）'%>
	    var xTimeValue;
	    xTimeValue = $("#selOutputTime_H").val() + $("#selOutputTime_M").val();
	    if (xTimeValue == "0530" || xTimeValue == "0600" || xTimeValue == "0630") {
		    alert("メンテナンス時間に出力することはできません。\n（５：３０、６：００、６：３０）");
		    return false;
	    }
	    <%'出力対象の必須チェック'%>
		if ($("*[name=rdoOutputTarget]:checked").val() == undefined) {
			alert("出力対象を選択してください。");
			return false;
		}
		if ($("#hidDataType").val() != "<%=P_CON_DATA_MODE_ZAIKO %>") {
			var $xDateY = $("#idSelYear_From");
			var $xDateM = $("#idSelMonth_From");
			var $xDateD = $("#idSelDay_From");	
			<%'出力対象日の必須チェック'%>
			if ($xDateY.val() != "" && $xDateM.val() != "" && $xDateD.val() != "") {
				if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
					return false;
				}
				var xNowDate = new Date();
				var xKitenDate = new Date(xNowDate.getFullYear(),xNowDate.getMonth() - 1, 1);
				var xDate = new Date($xDateY.val(),$xDateM.val() - 1,$xDateD.val());
				if (xDate < xKitenDate && $("#hidDLTargetDate").val() == xKitenDate ) {
					alert("前月初日より前の日付は指定できません。");
					return false;
				}
			} else {
				alert("出力対象日を選択してください。");
				return false;
			}
	    }
	}
	return true;
}


<%
'************************************************************************
'*	Javascript関数名: asjUpdate
'*	機能概要		: 更新処理呼び出し
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asjUpdate() {
	if (!asjCheckUpdate() == true) {
		return false;
	}
<%		If Request("hidPatternShoriMode") = "2" Then %>
	if (!confirm(MSG_COMF002)) {
<%		Else %>
	if (!confirm(MSG_COMF003)) {
<%		End If %>
		return false;
	}

	frmConfig.hidStep.value = 1;
	frmConfig.hidShoriMode.value = "<%= P_CON_SHORI_MODE_PATTERN%>";
	frmConfig.submit();
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asjCheckUpdate
'*	機能概要		: 更新処理前入力チェック
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asjCheckUpdate() {
	<%'セレクトボックスチェック' %>
	if (asCheckSearchConfig() == false) {
		return false;
	}
	<%'メニューコード・食材コードチェック' %>
	if (asCheckCodeConfig() == false) {
		return false;
	}
	return true;
}


// -->
</script>
<%
End Sub
%>
