<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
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

var apUpdateDateFrom;
var apUpdateDateTo;

$(function(){

	<%'DateObj取得 '%>
	apUpdateDateFrom = cfCreateDateObj("dateTargetDateFrom", "対象期間(From)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
	apUpdateDateTo = cfCreateDateObj("dateTargetDateTo", "対象期間(To)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);	
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(document).on("click", "img.img_button", function() {
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
			case "imgUpdateDateFrom_Calender":	<%' 『対象期間(From)』（カレンダー） '%>
				apUpdateDateFrom.showCalendar();
				break;
			case "imgUpdateDateTo_Calender":	<%' 『対象期間(To)』（カレンダー） '%>
				apUpdateDateTo.showCalendar();
				break;				
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});
	<%'対象日変更処理'%>
	$(document).on("click","*[name=rdoDateMode]", function() {
		asChangeTargetDateMethod();
	});
	
    <%'データ種別押下処理'%>
	$(document).on("change","*[name=rdoDataType]", function(){
		asChangePatternType($(this).val());
		asInitialize(false);
    });
    <%'レシピ展開区分変更処理' %>
	$(document).on("change","*[name=rdoOpenRecipe]", function() {
		asChangeRecipeKubun();
	});    
    <%'メニューコード区分変更処理' %>
	$(document).on("change","*[name=rdoMenuCodeSitei]", function() {
		asChangeMenuCode();
	});    
    <%'入力コード区分変更処理' %>  
	$(document).on("change","*[name=rdoShokuzaiCodeSitei]", function() {
		asChangeShokuzaiCode();
	});    
	<%'カレンダーの設定 '%>
	$(document).on("change","#dateTargetDateFrom_Y, #dateTargetDateFrom_M, #dateTargetDateFrom_D", function() {
		apUpdateDateFrom.setWeekName();
	});
	$(document).on("change","#dateTargetDateTo_Y, #dateTargetDateTo_M, #dateTargetDateTo_D", function() {
		apUpdateDateTo.setWeekName();
	});	

	<%'表示初期化処理 '%>
	asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲'%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 23.10.20  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		document.frmConfig.reset();
	}
	<%'クッキー値の適用 '%>
	
		<%'実績ゼロデータフラグ '%>
		$("#chkSelectJissekizero_except").prop("checked", csLoadCookie("chkSelectJissekizero_except", "true") === "true");

	<%'表示制御 '%>
	asChangeRecipeKubun();
	asChangeMenuCode();
	asChangeShokuzaiCode();
	asChangeTargetDateMethod();
	apUpdateDateFrom.setWeekName();
	apUpdateDateTo.setWeekName();
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdJoken]").show();
		$("img[name=imgCmdPattern]").show();
		$("img[name=imgCmdConvert]").show();
		$("img[name=imgCmdDownload]").show();
		$("img[name=imgCmdUpdateHistory]").show();

		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}

<%
'************************************************************************
'*	JS関数名    : asChangeTargetDateMethod
'*	機能概要    : 対象期間のラジオボタン変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by 末永
'************************************************************************
%>
function asChangeTargetDateMethod() {
	var xTargetDateMethod = $("input[name=rdoDateMode]:checked").val();
	
	switch (xTargetDateMethod) {

	//【単月指定】
	case "1":

		$("#divDateFrom").hide();
		$("#divDateTo").hide();
		break;
			
	//【単日指定】
	case "2":
		$("#divDateFrom").show();
		$("#divDateTo").hide();
		break;
		
	//【範囲指定】
	case "3": 
		$("#divDateFrom").show();
		$("#divDateTo").show();
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asChangeMenuCode
'*  機能概要    : レシピ展開区分変更処理(ajax)
'*  引数        : vstrShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asChangeRecipeKubun() {
	var xRecipeKbn = $("input[name=rdoOpenRecipe]:checked").val();

	switch (xRecipeKbn) {
	
	//【展開しない】
	case "<% = P_CON_RECIPE_KBN_OFF%>":
		$("#rdoOpenRecipe_After").prop("disabled",true);
		$("#rdoOpenRecipe_After").prop("checked",false);
		$("#rdoOpenRecipe_Before").prop("checked",true);
		break;
			
	//【展開する】
	default:
		$("#rdoOpenRecipe_After").prop("disabled",false);
		break;	
	
	}
}

<%'
'************************************************************************
'*  JS関数名    : asDownloadMeisai
'*  機能概要    : ダウンロード処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'*              : Rev 23.7.31   V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'************************************************************************
%>
function asDownloadMeisai() {
	var xDLTargetDateFrom;
	var xDLTargetDateTo;

	$("#hidShoriMode").val( "<%= P_CON_SHORI_MODE_DOWNLOAD%>" );
	$("#hidDataType").val($("*[name=rdoDataType]:checked").val());

	if ($("#hidDataType").val() == "") {
		alert(cfReplaceMessage(MSG_ERR001,"データ種別"));
		return false;
	}
	if (asDownloadChk() == false) {
		return false;
	}
	$("#hidDataTypeName").val($("#lblDataType_" + $("#hidDataType").val()).text() );
	$("#hidDLPatternName").val($("*[name=selDownLoadPattern] option:selected").text());
	if ($("#txtDLFileName").val() != "") {
		<%'ダウンロードファイル名の入力チェック'%>
		cfValidateFileName_ById("txtDLFileName");
		if (!cfValidateLength_ById("txtDLFileName",50)) {
			$("#txtDLFileName").get()[0].focus();
			return false;
		}	
	}
		
	if ($("#hidDataType").val() != "<%=P_CON_DATA_MODE_TANAOROSHI%>" && $("#hidDataType").val() != "<%=P_CON_DATA_MODE_ZAIKO%>") {
		$("#hidOpenRecipeKbnName").val($("#lblOpenRecipe_" + $("*[name=rdoOpenRecipe]:checked").val()).text());
	}
	$("#hidPressFormatName").val($("#lblPressFormat_" + $("*[name=rdoPressFormat]:checked").val()).text());
	<%'対象期間取得'%>
	var xStrMessage;
	switch ($("*[name=rdoDateMode]:checked").val()) {
	case "1":
		xDLTargetDateFrom = $("#dateTargetDateFrom_Y").val() + "/" + $("#dateTargetDateFrom_M").val();
		$("#hidDLTargetDate").val(xDLTargetDateFrom);
		$("#hidDLTargetDateFrom").val(xDLTargetDateFrom);
		$("#hidDLTargetDateTo").val(xDLTargetDateFrom);
		xStrMessage = "年月"
		break;
	case "2":
		xDLTargetDateFrom = $("#dateTargetDateFrom_Y").val() + "/" + $("#dateTargetDateFrom_M").val() + "/" + $("#dateTargetDateFrom_D").val()
		$("#hidDLTargetDate").val(xDLTargetDateFrom);
		$("#hidDLTargetDateFrom").val(xDLTargetDateFrom);
		$("#hidDLTargetDateTo").val(xDLTargetDateFrom);
		xStrMessage = "年月日"
		break;
	case "3":
		xDLTargetDateFrom = $("#dateTargetDateFrom_Y").val() + "/" + $("#dateTargetDateFrom_M").val() + "/" + $("#dateTargetDateFrom_D").val();
		xDLTargetDateTo = $("#dateTargetDateTo_Y").val() + "/" + $("#dateTargetDateTo_M").val() + "/" + $("#dateTargetDateTo_D").val();
		$("#hidDLTargetDate").val(xDLTargetDateFrom + "～" + xDLTargetDateTo);
		$("#hidDLTargetDateFrom").val(xDLTargetDateFrom);
		$("#hidDLTargetDateTo").val(xDLTargetDateTo);
		xStrMessage = "年月日"
		break;
	}
	<%'対象期間の在庫締チェック' %>
	var xFrom = $("#hidZaikoKikanFrom").val();
	var xTo = $("#hidZaikoKikanTo").val();
	if ($("*[name=rdoDateMode]:checked").val() == 1) {
		if (xTo.substring(0,7) < xDLTargetDateFrom) {
			alert("選択した" + xStrMessage + "は在庫管理対象期間外です。");
			return false;
		}			
	} else { 
		if (xTo < xDLTargetDateFrom) {
			alert("選択した" + xStrMessage + "は在庫管理対象期間外です。");
			return false;
		}
		if ($("*[name=rdoDateMode]:checked").val() == 3) {	
			if (xTo < xDLTargetDateTo) {
				alert("選択した" + xStrMessage + "は在庫管理対象期間外です。");
				return false;				
			}
		}
	}

	$("#hidKigyoSelect").val($("*[name=selKigyo] [value= '"+ $("#idKigyoSelector").val() +"']").text());
	if ($("#hidDataType").val() == "<%= P_CON_DATA_MODE_FURIKAE%>") {
		asSetSelectNameList("selMotoChiku","hidMotoChikuSelect","地区");
		asSetSelectNameList("selMotoGyotai","hidMotoGyotaiSelect","業態");
		asSetSelectNameList("selMotoTenpo","hidMotoTenpoSelect","店舗");
		asSetSelectNameList("selMotoBumon","hidMotoBumonSelect","部門");
		asSetSelectNameList("selMotoKamoku","hidMotoKamokuSelect","科目");
		asSetSelectNameList("selSakiChiku","hidSakiChikuSelect","地区");
		asSetSelectNameList("selSakiGyotai","hidSakiGyotaiSelect","業態");
		asSetSelectNameList("selSakiTenpo","hidSakiTenpoSelect","店舗");
		asSetSelectNameList("selSakiBumon","hidSakiBumonSelect","部門");
		asSetSelectNameList("selSakiKamoku","hidSakiKamokuSelect","科目");			
		$("#hidFurikaeKbn").val($("#lblFurikaeKubun_" + $("*[name=FurikaeKubun]:checked").val()).text());		
	} else {
		if ($("#hidComType").val() != "<%=CON_TENPO %>") {
			asSetSelectNameList("selChiku","hidChikuSelect","地区");
			asSetSelectNameList("selGyotai","hidGyotaiSelect","業態");
			asSetSelectNameList("selTenpo","hidTenpoSelect","店舗");
		}
		asSetSelectNameList("selBumon","hidBumonSelect","部門");
	}
	if ($("#hidDataType").val() == "<%= P_CON_DATA_MODE_HAIKI%>") {
		$("#hidHaikiKbn").val($("#lblHaikiKubun_" + $("*[name=HaikiKubun]:checked").val()).text());
	}
	if ($("#hidDataType").val() == "<%= P_CON_DATA_MODE_FURIKAE%>" || $("#hidDataType").val() == "<%= P_CON_DATA_MODE_HAIKI%>" || $("#hidDataType").val() == "<%= P_CON_DATA_MODE_URIAGE%>") {
		asSetSelectNameList("selMenuGroup","hidMenuGroupSelect","メニューグループ");
		asSetSelectNameList("selMenuBumon","hidMenuBumonSelect","メニュー部門");
		asSetSelectNameList("idMenuBunrui1Selector","hidMenuBunrui1Select","メニュー分類1");
		asSetSelectNameList("idMenuBunrui2Selector","hidMenuBunrui2Select","メニュー分類2");
		<%'メニューコード取得'%>
		switch ($("*[name=rdoMenuCodeSitei]:checked").val()) {
		case "1":
			if ($("#txtMenuCodeFrom").val() == "") {
				$("#hidMenuCode").val("指定なし");
			} else {
				$("#hidMenuCode").val($("#txtMenuCodeFrom").val());
			}
			break;
		case "2":
			if ($("#txtMenuCodeMulti").val() == "") {
				$("#hidMenuCode").val("指定なし");
			} else {
				$("#hidMenuCode").val($("#txtMenuCodeMulti").val());
			}
			break;
		case "3":
			if ($("#txtMenuCodeFrom").val() == "") {
				$("#hidMenuCode").val("指定なし");
			} else {
				$("#hidMenuCode").val($("#txtMenuCodeFrom").val() + "から始まるメニューコード");
			}		
			break;
		case "4":
			if ($("#txtMenuCodeFrom").val() == "" && $("#txtMenuCodeTo").val() == "") {
				$("#hidMenuCode").val("指定なし");
			} else {
				$("#hidMenuCode").val($("#txtMenuCodeFrom").val() + "～" + $("#txtMenuCodeTo").val());
			}
			break;
		}	
		if ($("#txtMenuName").val() == "") {
			$("#hidMenuName").val("指定なし");
		} else {
			$("#hidMenuName").val($("#txtMenuName").val());
		}
	}
	if ($("#hidDataType").val() == "<%= P_CON_DATA_MODE_FURIKAE%>" || $("#hidDataType").val() == "<%= P_CON_DATA_MODE_HAIKI%>" || $("#hidDataType").val() == "<%= P_CON_DATA_MODE_HANSEIHIN%>") {
		$("#hidOpenRecipeChk").val($("#lblOpenRecipeChk_" + $("*[name=rdoOpenRecipeChk]:checked").val()).text());
	}
	asSetSelectNameList("idDaiChuBunruiSelector","hidDaiChuBunruiSelect","分類");
	<%'食材コード取得'%>
	switch ($("*[name=rdoShokuzaiCodeSitei]:checked").val()) {
	case "1":
		if ($("#txtShokuzaiCodeFrom").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeFrom").val());
		}
		break;
	case "2":
		if ($("#txtShokuzaiCodeMulti").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeMulti").val());
		}
		break;
	case "3":
		if ($("#txtShokuzaiCodeFrom").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeFrom").val() + "から始まるメニューコード");
		}		
		break;
	case "4":
		if ($("#txtShokuzaiCodeFrom").val() == "" && $("#txtShokuzaiCodeTo").val() == "") {
			$("#hidShokuzaiCode").val("指定なし");
		} else {
			$("#hidShokuzaiCode").val($("#txtShokuzaiCodeFrom").val() + "～" + $("#txtShokuzaiCodeTo").val());
		}
		break;
	}		
	if ($("#txtShokuzaiName").val() == "") {
		$("#hidShokuzaiName").val("指定なし");
	} else {
		$("#hidShokuzaiName").val($("#txtShokuzaiName").val());
	}	
	$("#hidHanSeihinKbn").val($("#lblHanSeihinKbn_" + $("*[name=rdoHanSeihinKubun]:checked").val()).text());		
	
    if ($("#chkSelectJissekizero_except").val() == "0") {
		$("#hidJissekiZero").val("含む");
    } else {
		$("#hidJissekiZero").val("含まない");
    }	
    
	frmConfig.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asDownloadChk
'*  機能概要    : ダウンロードボタン押下時入力チェック処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asDownloadChk() {
	<%'ダウンロードファイル名の入力チェック（空白は許可）'%>
	cfValidateSQL_ById("txtDLFileName");
	<%'日付チェック' %>
	var xDateFr;
	var xDateTo;
	var xDateHani;
	var $xFromY = $("#dateTargetDateFrom_Y");
	var $xFromM = $("#dateTargetDateFrom_M");
	var $xFromD = $("#dateTargetDateFrom_D");	
	var $xToY = $("#dateTargetDateTo_Y");
	var $xToM = $("#dateTargetDateTo_M");
	var $xToD = $("#dateTargetDateTo_D");
		
	xDateFr = $xFromY.val() + $xFromM.val() + $xFromD.val();
	xDateTo = $xToY.val() + $xToM.val() + $xToD.val();
	<%'出力対象日の必須チェック'%>
	if ($xFromY.val() == "") {
		alert("出力対象年を入力してください。")
		csFocus($xFromY);
		return false;
	}
	if ($("input[name=rdoDateMode]:checked").val() == 3) {
		if ($xToY.val() == "") {
			alert("出力対象年を入力してください。")
			csFocus($xToY);
			return false;		
		}
	}
	if ($("input[name=rdoDateMode]:checked").val() == 1) {
		$xFromD.val("01");
    }
	<%'出力対象日の入力チェック'%>
	if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
		if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
			return false;
		}
		if ($("input[name=rdoDateMode]:checked").val() == 3){
			if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
				if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
					return false;
				}
				if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
					if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
						return false;
					}
				}
			}

			<%'範囲チェック'%>
			<%'１日～末日'%>
			if ($xFromD.val() == "01"){
				if ($xFromY.val() + $xFromM.val() !== $xToY.val()  + $xToM.val()){
					alert("一ヶ月以内を指定できます");
					$("#dateTargetDateTo_Y").get()[0].focus();
					return false;
				}
			}
			<%'１日以外はselDayFromの翌月の前日迄' %>
			else
			{
				//12月
				if ($xFromM.val() == "12"){
					xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
				}
				else{
					xDateHani = eval(eval(xDateFr) + 100 - 1);
				}
				if (eval(xDateTo) > eval(xDateHani)){
					alert("一ヶ月以内を指定できます");
					$("#dateTargetDateTo_Y").get()[0].focus();
					return false;
				}
			}			
		}
	}
		
	<%'セレクトボックスチェック' %>
	if (asCheckSearchConfig() == false) {
		return false;
	}
		
	<%'メニューコード・食材コードチェック' %>
	if (asCheckCodeConfig() == false) {
		return false;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asSetSelectNameList
'*  機能概要    : セレクトボックス内テキスト取得処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asSetSelectNameList(vSelList,vSelValue, vSelName) {

	var xSelectIdList;
	var xCount;
	xSelectIdList = $("*[name=" + vSelList + "]").val();
	if (xSelectIdList[0] == "0") {
		$("#" + vSelValue).val("選択無し");
	} else {
		$("#" + vSelValue).val($("*[name=" + vSelList +"] [value='" + xSelectIdList[0] + "']").text());
		if (xSelectIdList.length > 1) {
			xCount = xSelectIdList.length - 1;
			$("#" + vSelValue).val($("#" + vSelValue).val() + "　他" + xCount + vSelName);
		}
		switch (vSelList) {
		case "selMotoTenpo":
			if ($("*[name=chkSelectMotoTenpo_Reverse]:checked").val() == 1) {
				$("#" + vSelValue).val($("#" + vSelValue).val() + "　以外");
			}
			break;
		case "selSakiTenpo":
			if ($("*[name=chkSelectSakiTenpo_Reverse]:checked").val() == 1) {
				$("#" + vSelValue).val($("#" + vSelValue).val() + "　以外");
			}
			break;
		case "selTenpo":
			if ($("*[name=chkSelectTenpo_Reverse]:checked").val() == 1) {
				$("#" + vSelValue).val($("#" + vSelValue).val() + "　以外");
			}
			break;
		}
	}	
}


<%
'************************************************************************
'*  JS関数名    : asDownloadFile
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:エラーファイル)
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asDownloadFile(vShoriId, vFileType) {
	$("#hidUploadHistoryLayer_DownloadFile_ShoriId").val(vShoriId);
	$("#hidUploadHistoryLayer_DownloadFile_FileType").val(vFileType);
	frmUploadHistoryLayer_DownloadFile.submit();
}

<%
'************************************************************************
'*  JS関数名    : asChangePatternType
'*  機能概要    : データ種別変更時処理
'*  引数        : vDataType : データ種別
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asChangePatternType(vVal) {

	var xDataMap = {intPatternType : vVal};
	asDebugShowMap(xDataMap, "asMeisaiSearch");
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#divMeisai").load
		(  "../tgf460/meisai_ajax_redisplay.asp"
		  , xDataMap
		  , function(text, status) {asChangePatternType_CallBack(text, status);}
		);
}

function asChangePatternType_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			asInitialize(false);	
			<%'明細Div・コマンドボタンを表示 '%>
			$("#divMeisai").show();
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			afShowMessage("");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asChangeDownloadPattern
'*  機能概要    : ダウンロードパターン変更時処理
'*  引数        : vPatternCd : ﾊﾟﾀｰﾝCD
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22  新規作成 by 末永
'************************************************************************
%>
function asChangeDownloadPattern(vPatternCd) {
	
	var xDataMap = {
			intPatternType	: $("*[name=rdoDataType]:checked").val()
		,	intPatternCd	: vPatternCd	
		,	intPatternCd_Idx: $("#selDownLoadPattern").prop("selectedIndex")}
	asDebugShowMap(xDataMap, "asMeisaiSearch");
	<%' 明細Divをクリア '%>
	$("#divMeisai").html("");
	$("#divMeisai").load
		(  "../tgf460/meisai_ajax_redisplay.asp"
		  , xDataMap
		  , function(text, status) {asChangeDownloadPattern_CallBack(text, status);}
		);
}

function asChangeDownloadPattern_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		switch ($("#hidMeisaiSearchResult").val() - 0) {
		case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
			asInitialize(false);
			<%'明細Div・コマンドボタンを表示 '%>		
			$("#divMeisai").show();
			<%'明細ParameterObjの初期化 '%>
			asConsoleLog("明細ParameterObjの初期化");
			afShowMessage("");
			break;
		case <% = G_CON_RESULT_CODE_NO_DATA %>:
			<%' データ無し '%>
			afShowMessage("<%= MSG_INF007 %>");
			break;
		default:
			<%' エラー '%>
			afShowMessage("<%= MSG_ERR001 %>");
			break;
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容を明細部に表示 '%>
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asChangeZaikoControl
'*  機能概要    : 企業セレクタ変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeZaikoControl(vObj) {
	var xCurrentKigyoCd = vObj.value;

	$("#hidZaikoKikanFrom").val($("#hidZaikoKikanFrom_" + xCurrentKigyoCd).val());
	$("#hidZaikoKikanTo").val($("#hidZaikoKikanTo_" + xCurrentKigyoCd).val());
}


// -->
</script>
<%
End Sub
%>
