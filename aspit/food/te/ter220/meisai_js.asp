<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintFcMode = G_CON_FC_MODE_SEE OR apintFcMode = G_CON_FC_MODE_SER Then
	'FCジー・FCザーログイン
		'企業セレクトを使用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
	End If
	
	If apintWkComType <> CON_TENPO Then
	'店舗ログイン以外
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
		'店舗検索レイヤーを利用
		Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	End If
	
	'部署セレクトボックスを利用
	Call csIncludeBushoSelectHeader_Param("idBushoSelector", apblnConst_DebugMode)
	'従業員レイヤーを利用
	Call csIncludeJugyoinSearchHeader_Param(False, apblnConst_DebugMode, True, False)
%>

<script type="text/javascript">
<!--


<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼'%>

var apKensakuParameter;
var apstrKikanDateFrom;

$(function(){
	<%'ParameterObj取得 '%>
	apKensakuParameter = cfCreateParameterObj("frmKensaku");
	apKensakuParameter.addCookieDef("intKikanShiteiMethod");
	apKensakuParameter.addCookieDef("intJugyoinKbnMethod");
	apKensakuParameter.addCookieDef("intShiftHyojiKbnMethod");
	apKensakuParameter.addCookieDef("intSyukeiHyoji_Busho");
	apKensakuParameter.addCookieDef("intSyukeiHyoji_Tenpo");
	<%'DateObj取得 '%>
	<% If apstrComType = CON_ASPIT Then 
	'管理者ログイン%>
		apstrKikanDateFrom = cfCreateDateObj("dateKikanDateFrom", "期間指定(From)");
	<%Else%>
		apstrKikanDateFrom = cfCreateDateObj("dateKikanDateFrom", "期間指定(From)", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
	<%End If%>
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("img.img_button").live("click", function(){
		
		<%'全画像ボタンをdisabled化 '%>
		$(".img_button").prop("disabled", true);
		
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdPreview":	<%'『プレビュー』（コマンド） '%>
				<%'一番上にスクロールさせる '%>
				$(window).scrollTop(0);
				
				<%'入力検索条件を検証する '%>
				if (!afValidateInput()) {
					break;
				}
				
				<%'クッキー値保存 '%>
				apKensakuParameter.saveCookie();
				
				<%'プレビュー実行 '%>
				asPreview();
				break;

			case "imgUpdateDateFrom_Calender":	<%' 『更新日付(From)』（カレンダー） '%>
				apstrKikanDateFrom.showCalendar();
				break;
			case "imgReset":	<%' 『入力リセット』（ボタン） '%>
				if (confirm(MSG_COMF016)) {
					asInitialize(true);
				}
				break;
		}
		
		<%'全画像ボタンのDisabled解除 '%>
		$(".img_button").prop("disabled", false);
		
	});

	<%'カレンダーの設定 '%>
	$("#dateKikanDateFrom_Y, #dateKikanDateFrom_M, #dateKikanDateFrom_D").change(function() {
	    apstrKikanDateFrom.setWeekName();
	    asSetKijunDateForSearchJugyoin();
	});
	$("#dateKikanDateFrom_Y, #dateKikanDateFrom_M, #dateKikanDateFrom_D, #dateKikanDateFrom_Kikan").change(asGetKikanShiteiTo);
	$("#divCalender").click(asGetKikanShiteiTo);
	
	<%'対象期間の表示 '%>
	$("input[name=intKikanShiteiMethod]").change(afTaisyoKikanDisp);
	
	<%'従業員CD変更時処理%>
	$("#txtJyugyoin").change(function(){asEmployeeChange()});
	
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
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asInitialize(vResetFlg) {
	if (vResetFlg) {
		<%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
		frmKensaku.reset();
	}
	<%'クッキー値の適用 '%>
	$("#intKikanShiteiMethod_" + csLoadCookie("intKikanShiteiMethod", <% = apintKikanShiteiMethod %>)).attr("checked","checked");
	$("#intJugyoinKbnMethod_" + csLoadCookie("intJugyoinKbnMethod", <% = apintJugyoinKbnMethod %>)).attr("checked","checked");
	$("#intShiftHyojiKbnMethod_" + csLoadCookie("intShiftHyojiKbnMethod", <% = apintShiftHyojiKbnMethod %>)).attr("checked","checked");
	var xintSyukeiHyoji_Tenpo = csLoadCookie("intSyukeiHyoji_Tenpo", <% = apintSyukeiHyoji_Tenpo %>)
	var xintSyukeiHyoji_Busho = csLoadCookie("intSyukeiHyoji_Busho", <% = apintSyukeiHyoji_Busho %>)
	if(xintSyukeiHyoji_Tenpo == "1" ){
		$("#intSyukeiHyoji_Tenpo").attr("checked","checked");
	}
	if(xintSyukeiHyoji_Busho == "1"){
		$("#intSyukeiHyoji_Busho").attr("checked","checked");
	}
	
	<%'表示制御 '%>
	apstrKikanDateFrom.setWeekName();
	asToggleDivKensaku(true);
	afTaisyoKikanDisp();
	asGetKikanShiteiTo();
	
	<%'従業員名ラベルの非表示%>
	asEmployeeChange();
	
	if (!vResetFlg) {
		<%'コマンドボタンの表示制御 '%>
		$("img[name=imgCmdPreview]").show();
		$("img[name=imgPdfBase]").show();
		
		<%'コマンド部の横幅調整 '%>
		csSetCommandWidth();
	}
}


<%'
'************************************************************************
'*  JS関数名    : asEmployeeBlur
'*  機能概要    : 従業員名称ラベル削除
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asEmployeeChange(){

	//従業員名削除
	$("#idJyugyoinName").text("");
}

<%'
'************************************************************************
'*  JS関数名    : afTaisyoKikanDisp
'*  機能概要    : 対象期間の表示制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function afTaisyoKikanDisp() {
	if($("input[name=intKikanShiteiMethod]:checked").val() == 0){
		$("#divTaisyoKikan_Gatudo").css("display","block")
		$("#divTaisyoKikan_Kikan").css("display","none")
	}else{
		$("#divTaisyoKikan_Gatudo").css("display","none")
		$("#divTaisyoKikan_Kikan").css("display","block")
	}
	asSetKijunDateForSearchJugyoin();
}
<%
'************************************************************************
'*  JS関数名    : asSetKijunDateForSearchJugyoin
'*  機能概要    : 従業員検索用の基準日の設定処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function asSetKijunDateForSearchJugyoin() {
    if ($("input[name=intKikanShiteiMethod]:checked").val() == "0") {
        $("#idKijunDate").val("");
    } else {
        $("#idKijunDate").val($("#dateKikanDateFrom_Y").val() + "/" + $("#dateKikanDateFrom_M").val() + "/" + $("#dateKikanDateFrom_D").val());
    }
}

<%'
'************************************************************************
'*  JS関数名    : asGetKikanShiteiTo
'*  機能概要    : 対象期間：期間指定(To)の取得
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asGetKikanShiteiTo() {
	var xKikanshitei_From
	var xKikanshitei_To
	var xBaseDate
	var xDayKikan
	
	xKikanshitei_From = $("#dateKikanDateFrom_Y").val() + "/" + $("#dateKikanDateFrom_M").val() + "/" + $("#dateKikanDateFrom_D").val()
	xDayKikan = $("#dateKikanDateFrom_Kikan").val() - 1

	xKikanshitei_To = cfDateAdd("d", xDayKikan, xKikanshitei_From)
	xBaseDate = new String(xKikanshitei_To);
	
	$("#dateKikanDateTo_Y").val(xBaseDate.slice(0,4));
	$("#dateKikanDateTo_M").val(xBaseDate.slice(5,7));
	$("#dateKikanDateTo_D").val(xBaseDate.slice(8,10));
	$("#dateKikanDateTo").val(xBaseDate.slice(0,10));
	$("#lbldateKikanDateTo").text($("#dateKikanDateTo_Y").val() + "年" + $("#dateKikanDateTo_M").val() + "月" + $("#dateKikanDateTo_D").val() + "日");
	
	cfSetWeekdayName_ById("dateKikanDateTo_Y", "dateKikanDateTo_M", "dateKikanDateTo_D","dateKikanDateTo_W");
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function afValidateInput(){
	if($("input[name=intKikanShiteiMethod]:checked").val() == <% = P_CON_KIKAN_SHITEI%>){
	<%'期間指定：日付妥当性チェック'%>
		var $xFromY = $("#dateKikanDateFrom_Y");
		var $xFromM = $("#dateKikanDateFrom_M");
		var $xFromD = $("#dateKikanDateFrom_D");
		$xObj = $("#dateKikanDateFrom_Y");

		if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
			if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
				return false;
			}
		}
	}else{
	<%'月度指定'%>
		$xObj = $("#dateGatudoDateFrom_Y");
	}
	
	<% If apstrComType = CON_ASPIT Then 
   '管理者ログイン%>
		<%'対象期間：桁数チェック%>
		cfValidateSQL_jQueryObj($xObj);
		if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
			return false;
		}
		
		<%'対象期間：数字チェック%>
		if (!cfValidateIsNumeric_jQueryObj($xObj)) {
			return false;
		}
		
		<%'対象期間：最小年・最大年のチェック%>
		if (!cfValidateYearRange_jQueryObj($xObj)) {
			return false;
		}
	<%End If%>
	
	<%'従業員：桁数チェック%>
	$xObj = $("#txtJyugyoin");
	cfValidateSQL_jQueryObj($xObj);
	if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
		return false;
	}
	
	<%'従業員：コードチェック(数字のみ許可)%>
	if (!cfValidateIsCode_ById("txtJyugyoin",0)) {
		return false;
	}
	return true;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asChangeKensakuDisplay() {
	asToggleDivKensaku($("#divKensaku").css("display") !== "block");

}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
	$("#divKensaku").toggle(vFlg);
	<%'画像を変更 '%>
	if (vFlg) {
		$("#idSearchLayer").attr("title","検索条件を閉じる")
						   .attr("alt","検索条件を閉じる")
						   .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>");
						   
	} else {
		$("#idSearchLayer").attr("title","検索条件を開く")
						   .attr("alt","検索条件を開く")
						   .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB%>");
	}
}

<%
'************************************************************************
'*  JS関数名    : asDownloadFile
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vShoriId  : 処理ID
'*              : vFileType : ファイル種別(1:バックアップファイル、2:エラーファイル)
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asDownloadFile(vShoriId, vFileType) {
	$("#hidUploadHistoryLayer_DownloadFile_ShoriId").val(vShoriId);
	$("#hidUploadHistoryLayer_DownloadFile_FileType").val(vFileType);
	frmUploadHistoryLayer_DownloadFile.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : プレビュー前処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asPreview() {
	<%' 帳票Divをクリア・非表示 '%>
	$("#divReport").html("");
	$("#divReport").hide();

    <%'帳票設定 '%>
	$("#hidPage").val(csLoadCookie('hidPage'));
    $("#hidDate").val(csLoadCookie('hidDate'));
    $("#hidTime").val(csLoadCookie('hidTime'));

	<%' ajaxWait画像を表示 '%>
	afAjaxWaitShow()
	<%' Ajax実行 '%>
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	<%'パラメータ取得 '%>
	var xDataMap = apKensakuParameter.getDataMap();
	if($("input[name=intShiftHyojiKbnMethod]:checked").val() == "<% = P_CON_TIME_SHITEI%>"){
		//時間表示
		xDataMap["strPdfType"] = "<% = P_CON_PDF_TYPE_TER220_1 %>";
	}else{
		//ｼﾌﾄﾊﾟﾀｰﾝ略称表示
		xDataMap["strPdfType"] = "<% = P_CON_PDF_TYPE_TER220_2 %>";
	}
	asDebugShowMap(xDataMap, "asPreview")
	$("#divReport").load
		(  "../ter220/preview_ajax.asp"
		  , xDataMap
		  , function(text, status) {asPreview_CallBack(text, status);}
		);
}
<%
'************************************************************************
'*  JS関数名    : asPreview_CallBack
'*  機能概要    : 帳票出力後処理(コールバック)
'*  引数        : text:応答テキスト
'*              : status:結果ステータス
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
'************************************************************************
%>
function asPreview_CallBack(text, status) {
	<%' セッション切れチェック '%>
	if (!csSessionCheck_Ajax(text)) {return;}
	<%' 処理結果確認 '%>
	if (status === "success") {
		try {
			var xResult = $.parseJSON(text);
			if (xResult.strMessage === "") {
				<%'従業員名称表示%>
				$("#idJyugyoinName").text(xResult.strJugyoinName);
				
				<%' 帳票表示 '%>
				var xUrl = "";
				xUrl = xUrl + "../ter220/pop_pdf.asp";
				xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
				xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
				var xOption = ""
				xOption = xOption + "width=900,height=600,left=50,top=50";
				xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
				window.open(xUrl, "", xOption)
			} else {
				<%' エラーメッセージ表示 '%>
				afShowMessage(xResult.strMessage);
				asToggleDivKensaku(false);
			}
		} catch (e) {
			afShowMessage("<%= MSG_ERR001%>");
			asToggleDivKensaku(false);
			if (window.console) {
				window.console.log(e);
			}
		}
	} else {
		<%' ajaxエラー '%>
		afShowMessage("<%= MSG_ERR001%>");
		asToggleDivKensaku(false);
		<%If apblnConst_DebugMode Then%>
		<%'エラー内容をメッセージ部に表示 '%>
		$("#divReport").html(text);
		$("#divReport").show();
		<%End If%>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
	}
	<%' ajaxWait画面非表示化 '%>
	afAjaxWaitHide();
}
// -->
</script>
<%
End Sub
%>
