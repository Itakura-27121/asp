<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 警告者一覧：JavaScript出力asp
'*  備考        : 
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応　by 高木
'*              : Rev 12.10.18 画面遷移修正など by 吉村
'*              : Rev 12.11.19 iOS6,Android4対応 by 高木
'*              : Rev 14.11.13 勤怠シフト改善（４次）対応 by 安田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*	            : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************

Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForSearch
'*  機能概要    : 検索部用JavaScript定義
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.9.10  新規作成 by 佐藤
'*              : Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応 by 高木
'*              : Rev 12.10.18 画面遷移修正など by 吉村
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'************************************************************************
%>
<script type="text/javascript" language="JavaScript">
<!--
	history.forward();
	
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
	$("#Ajax_divWait").hide();
}
<%'JS関数afAjaxSearch_EscapeSJISの追加'%>
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});
<%
'************************************************************************
'*	Javascript関数名: -
'*	機能概要		: 関数割り当て初期処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'************************************************************************
%>
$(function () {
	<%' 出力条件指定(出力条件変更)押下時処理 %>
	$("#idSearchLayer").click(function () {
		$("#divKensaku").toggle();
		if ($("#divKensaku").is(':visible')){
			$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>");
			$("#idSearchLayer").attr("alt","出力条件を非表示にします");
			<%' 企業ｾﾚｸﾄを表示する %>
			if ($("#idKigyoSelector").length > 0){
				$("#idKigyoSelector").css("display","");
			}
			<%' 店舗ｾﾚｸﾄを表示する %>
			if ($("#idTenpoSelector_c").length > 0){
				$("#idTenpoSelector_c").css("display","");
			}
		} else {
			$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
			$("#idSearchLayer").attr("alt","出力条件を表示します");
		}
	});
	
	<%' 検索条件のラジオボタン変更時処理 %>
	$("*[name=rdoSearch]").click(function() {
		var xDateF;
		var xDateT;
		switch ($(this).val()) {
		case "0":
			<%' 対象日付指定 %>
			$("#idTargetKikanArea_To").css("display","none");
			$("#idTargetKikanArea_From_Gatsudo").css("display","none");
			$("#idTargetKikanArea_From_Day").css("display","");
			
			<%' 対象期間の日付を初期値に戻す %>
			xDateF = frmKensaku.hidselDate.value;
			frmKensaku.selFromYear.value = xDateF.substring(0, 4);
			frmKensaku.selFromMonth.value = xDateF.substring(5, 7);
			frmKensaku.selFromDay.value = xDateF.substring(8, 10);
			
			if (frmKensaku.hidPageMove.value != "") {
				<%' 画面遷移の場合はデフォルト日付に戻す %>
				frmKensaku.hidselDate.value = frmKensaku.hidSysDate.value;
			}
			<%' 曜日取得 %>
			afGetYoubi_F();
			break;
		case "1":
			<%' 対象月度指定 %>
			$("#idTargetKikanArea_To").css("display","none");
			$("#idTargetKikanArea_From_Gatsudo").css("display","");
			$("#idTargetKikanArea_From_Day").css("display","none");
			
			<%' 対象期間の日付を初期値に戻す %>
			xDateF = frmKensaku.hidselGetudo.value;
			frmKensaku.selFromYear.value = xDateF.substring(0, 4);
			frmKensaku.selFromMonth.value = xDateF.substring(5, 7);
			frmKensaku.selFromDay.value = "01";
			
			if (frmKensaku.hidPageMove.value != "") {
				<%' 画面遷移の場合はデフォルト日付に戻す %>
				frmKensaku.hidselGetudo.value = frmKensaku.hidGetudoDate.value;
			}
			
			<%' 曜日取得 %>
			afGetYoubi_F();
			break;
		case "2":
			<%' 範囲指定 %>
			$("#idTargetKikanArea_To").css("display","");
			$("#idTargetKikanArea_From_Gatsudo").css("display","none");
			$("#idTargetKikanArea_From_Day").css("display","");
			
			<%' 対象期間の日付を初期値に戻す %>
			if ($("input[name=rdoDispKbn]:checked").val() == 0) {
				<%' シフト：当日～月度末 %>
				xDateF = frmKensaku.hidselDate.value;
				xDateT = frmKensaku.hidselGetudoDateT.value;
				
				if (frmKensaku.hidPageMove.value != "") {
					<%' 画面遷移の場合はデフォルト日付に戻す %>
					frmKensaku.hidselDate.value = frmKensaku.hidSysDate.value;
					frmKensaku.hidselGetudoDateT.value = frmKensaku.hidGetudoDateT.value;
				}
			} else {
				<%' 勤怠・エラー：月度初～システム日付 %>
				xDateF = frmKensaku.hidselGetudoDateF.value;
				xDateT = frmKensaku.hidselDate.value;
				
				if (frmKensaku.hidPageMove.value != "") {
					<%' 画面遷移の場合はデフォルト日付に戻す %>
					frmKensaku.hidselGetudoDateF.value = frmKensaku.hidGetudoDateF.value;
					frmKensaku.hidselDate.value = frmKensaku.hidSysDate.value;
				}
			}
			frmKensaku.selFromYear.value  = xDateF.substring(0, 4);
			frmKensaku.selFromMonth.value = xDateF.substring(5, 7);
			frmKensaku.selFromDay.value   = xDateF.substring(8, 10);
			
			frmKensaku.selToYear.value  = xDateT.substring(0, 4);
			frmKensaku.selToMonth.value = xDateT.substring(5, 7);
			frmKensaku.selToDay.value   = xDateT.substring(8, 10);
			
			<%' 曜日取得 %>
			afGetYoubi_F()
			afGetYoubi_T();
			break;
		}
	});
	
    // 表示区分のラジオボタン変更時処理 
    $("*[name=rdoDispKbn]").click(function(){
		
		var xDateF;
		var xDateT;
		
		switch ($(this).val()) {
		case "0": // シフト：当日～月度末
			if ($("input[name=rdoSearch]:checked").val() == 2) {
				
				// 対象期間の日付を初期値に戻す
				xDateF = frmKensaku.hidselDate.value;
				xDateT = frmKensaku.hidselGetudoDateT.value;
				
				frmKensaku.selFromYear.value  = xDateF.substring(0, 4);
				frmKensaku.selFromMonth.value = xDateF.substring(5, 7);
				frmKensaku.selFromDay.value   = xDateF.substring(8, 10);
				
				frmKensaku.selToYear.value  = xDateT.substring(0, 4);
				frmKensaku.selToMonth.value = xDateT.substring(5, 7);
				frmKensaku.selToDay.value   = xDateT.substring(8, 10);
				
				// 曜日取得
				afGetYoubi_F();
				afGetYoubi_T();
			}
			
			break;
		default: // 勤怠・エラー：月度初～システム日付
			
			if ($("input[name=rdoSearch]:checked").val() == 2) {
				
				// 対象期間の日付を初期値に戻す
				xDateF = frmKensaku.hidselGetudoDateF.value;
				xDateT = frmKensaku.hidselDate.value;
				
				frmKensaku.selFromYear.value  = xDateF.substring(0, 4);
				frmKensaku.selFromMonth.value = xDateF.substring(5, 7);
				frmKensaku.selFromDay.value   = xDateF.substring(8, 10);
				
				frmKensaku.selToYear.value  = xDateT.substring(0, 4);
				frmKensaku.selToMonth.value = xDateT.substring(5, 7);
				frmKensaku.selToDay.value   = xDateT.substring(8, 10);
				
				// 曜日取得
				afGetYoubi_F();
				afGetYoubi_T();
			}
			
			break;
		}
    });
    
    
    $("img.img_button").live("click", function(){
		<%'name属性からどの画像ボタンが押下されたかを判断 '%>
		var xName = $(this).attr("name");
		switch (xName) {
			case "btnAllSelect":	<%'「全て」選択 '%>
				$("select[name=selWarningDisp]").val("<% = P_CON_ALL_VALUE%>")
				$("select[name=selWarningDisp]").change()
				break;
			case "btnSelectNonSelect":	<%'「未選択」選択 '%>
				 $("select[name=selWarningDisp]").val("<% = P_CON_NONSELECT_VALUE%>")
				 $("select[name=selWarningDisp]").change()
				break;
			case "btnShowAllJoken":	<%'警告表示条件全て表示 '%>
				$("td.field_switch").show();
				//画像はCLOSEの画像に
				$("img[name=btnMinimize]").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_TB%>");
				break;
			case "btnHideAllJoken":	<%'警告表示条件全て非表示 '%>
				$("td.field_switch").hide();
				//画像はOPENの画像に
				$("img[name=btnMinimize]").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_TB%>");
				break;
		}
	});
	<%'警告表示条件：初期値表示%>
	$("select[name=selWarningDisp]").change()
	
	// 従業員CD変更処理
	$("#txtJyugyoin").change(function(){
		$("#idJyugyoinName").text("");
	})
})

<%
'************************************************************************
'*	Javascript関数名: afSelectWarning
'*	機能概要		: 警告表示条件ｾﾚｸﾄ選択
'*	引数			: vCategoryCD:カテゴリCD
'*	備考			:
'*	更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function afSelectWarning(vCategoryCD) {
	var xSelectlength = 0
	if($("#selWarningDisp_" + vCategoryCD + " option:selected").eq(0).val() == "<%= P_CON_ALL_VALUE%>"){
		$("#lblWarningDisp_" + vCategoryCD).text("(全て選択)")
		return;
	}
	
	xSelectlength = $("#selWarningDisp_" + vCategoryCD + " option:selected").length
	
	if($("#selWarningDisp_" + vCategoryCD + " option:selected").eq(0).val() == "<% = P_CON_NONSELECT_VALUE%>"){
		xSelectlength = xSelectlength - 1
	}
	
	$("#lblWarningDisp_" + vCategoryCD).text("(" + xSelectlength + "件選択)")
}

<%
'************************************************************************
'*	Javascript関数名: afChangeWarningFieldDisp
'*	機能概要		: 警告表示条件の表示設定
'*	引数			: vTaishoIdx:どの行の変更か
'*	備考			:
'*	更新履歴		:: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function afChangeWarningFieldDisp(vTaishoIdx) {
	if($("td.field_switch_" + vTaishoIdx).css("display")=="none"){
		$("td.field_switch_" + vTaishoIdx).show();
		//画像はOPENの画像に
		$("#btnMinimize_" + vTaishoIdx).attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_TB%>");
	}else{
		$("td.field_switch_" + vTaishoIdx).hide();
		//画像はCLOSEの画像に
		$("#btnMinimize_" + vTaishoIdx).attr("src","<%=G_CON_IMG_BTN_MINIMIZE_TB%>");
	}
}
<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_F
'*	機能概要		: 曜日名表示(対象期間From)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'************************************************************************
%>
function afGetYoubi_F() {
	$("#hidJyugyoinDefaultYear").val($("#idFromYear").val());
	$("#hidJyugyoinDefaultMonth").val($("#idFromMonth").val());
	
	if ($('input[name=rdoSearch]:checked').val() == 0 | $('input[name=rdoSearch]:checked').val() == 2) {
		<%' 日付指定・範囲指定 %>
		$("#hidJyugyoinDefaultDay").val($("#idFromDay").val());
	} else {
		<%' 月度指定 %>
		$("#hidJyugyoinDefaultDay").val("01");
	}
	cfSetWeekdayName_ById("idFromYear","idFromMonth","idFromDay","idFromYoubi");
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: afGetYoubi_T
'*	機能概要		: 曜日名表示(対象期間To)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'************************************************************************
%>
function afGetYoubi_T() {
	cfSetWeekdayName_ById("idToYear","idToMonth","idToDay","idToYoubi");
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjSetImgKensakuDisplay
'*	機能概要		: ｺﾏﾝﾄﾞ(検索実行・プレビュー)ﾎﾞﾀﾝ表示切替
'*	引数			: jFlg：0:非表示にする、1:表示する
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'*          		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function asjSetImgKensakuDisplay(jFlg) {
	if (jFlg == 0) {
		$("#imgSearch").hide();
		$("#imgPreview").hide();
	} else {
		$("#imgSearch").show();
		$("#imgPreview").show();
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjSetImgKeisanDisplay
'*	機能概要		: ｺﾏﾝﾄﾞ(警告再計算)ﾎﾞﾀﾝ表示切替
'*	引数			: jFlg：0:非表示にする、1:表示する
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'************************************************************************
%>
function asjSetImgKeisanDisplay(jFlg) {
	if (jFlg == 0) {
		$("#imgCalc").hide();
	} else {
		$("#imgCalc").show();
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjSetImgDownLoadDisplay
'*	機能概要		: ｺﾏﾝﾄﾞ(ダウンロード)ﾎﾞﾀﾝ表示切替
'*	引数			: jFlg：0:非表示にする、1:表示する
'*	備考			:
'*	更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function asjSetImgDownLoadDisplay(jFlg) {
	if (jFlg == 0) {
		$("#imgCmdDownload").hide();
	} else {
		$("#imgCmdDownload").show();
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjPrepareExecute
'*	機能概要		: コマンドボタン押下時処理
'*	引数			: jExeMode：0:検索実行、1:警告再計算、6:ﾌﾟﾚﾋﾞｭｰ
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'*          		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function asjPrepareExecute(jExeMode){
	
	if (jExeMode == 1) {
	<%	' 再計算時のﾁｪｯｸ処理	 %>
		
		<%	If apintFcKbn = 1 OR apintFcKbn = 2 Then %>
		<%	' FCｼﾞｰ、ｻﾞｰﾛｸﾞｲﾝ時は企業必須 %>
			if ($("#idKigyoSelector").val() == 0) {
				alert("企業を指定して下さい。")
				return false;
			}
		<%	End If %>
	
		if ($("#idTenpoSelector").val() == 0) {
			<%	If apintFcKbn = 3 Then %>
			<%	' SVRﾛｸﾞｲﾝ時は店舗必須 %>
			alert("店舗を指定して下さい。")
			return false;
			<%	End If %>
		}
	}
	<%' 入力チェック %>
	if (!afItemChk()) {
		return false;
	}
	
	<%' 警告表示条件取得(選択なしチェックを含む)%>
	if(!afGetWarningCD()){
		return false;
	}
	
	<%	' 日付ﾁｪｯｸ（実行可能：２ヶ月前まで） %>
	if (jExeMode == 1) {
		<%	' 再計算時のﾁｪｯｸ処理	 %>
		var jDateFrom	= "";
		var jDateFrom2	= "";
		var jObj		= "";
	
		<%	' 指定日From（月度） %>
		jDateFrom	= frmKensaku.selFromYear.value + frmKensaku.selFromMonth.value + frmKensaku.selFromDay.value;
		<%	' 指定日From（月度）の２ヶ月前日 %>
		if ($("input[name=rdoSearch]:checked").val() == 1) {
			<%	' 月度 %>
			jObj		= $("*[name=hidselGetudo]");
			jDateFrom2	= cfDateAdd("m", "-2", jObj.val() + "/01");
		}else{
			<%	' 日付 %>
			jObj		= $("*[name=hidSysDate]");
			jDateFrom2	= cfDateAdd("m", "-2", jObj.val());
		}
		jDateFrom2  = jDateFrom2.substr(0, 4) + jDateFrom2.substr(5, 2) + jDateFrom2.substr(8, 2)
		
		if (jDateFrom < jDateFrom2) {
			if ($("#idTenpoSelector").val() == 0) {
			<%	' 店舗選択なしの場合、アラート表示 %>
				alert("処理開始日が２ヶ月より過去となる場合は店舗を選択してください。");
				return false;
			}else{
			<%	' 店舗選択なしの場合、アラート表示 %>
				if (!confirm("再計算の対象期間により処理に時間がかかることがありますが\nよろしいですか？")){
					return false;
				}
			}
		}else{
			<%	' 処理実行確認 %>
			if ($("#idTenpoSelector").val() == 0) {
				<%	' 店舗選択なしの場合、アラート表示 %>
				if (!confirm("店舗が選択なしの場合、警告再計算処理に時間がかかる事がありますがよろしいですか？")){
					return false;
				}
			} else {
				if (!confirm("警告再計算処理実行します。よろしいですか？")) {
					return false;
				}
			}
		}
	}

	<%' クッキーに保存 %>
	csSetCookie("kKensakuJoken",$("input[name=rdoSearch]:checked").val());
	csSetCookie("kHyojiJun",$("input[name=rdoHyojiJun]:checked").val());
	
	<%' 表示制御 - ボタン、検索条件エリアを非表示に %>
	asjSetImgKensakuDisplay(0);	<%' 検索実行ボタン %>
	asjSetImgKeisanDisplay(0);	<%' 警告再計算ボタン %>
	asjSetImgDownLoadDisplay(0);<%' ダウンロードボタン %>
	
	asjExecute(1,jExeMode);
}

<%
'************************************************************************
'*	Javascript関数名: asjOutputDataExecute
'*	機能概要		: データ出力ボタン(明細)押下時処理
'*	引数			: jExeMode：6:全データ出力・データ出力、7:選択データ出力
'*	備考			:
'*	更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function asjOutputDataExecute(jExeMode){
	
	<%'全画像ボタンをdisabled化 '%>
	$(".img_button").attr("disabled", true);
	
	asjExecute(0,jExeMode);
}

<%
'************************************************************************
'*	Javascript関数名: asjDownload
'*	機能概要		: ﾀﾞｳﾝﾛｰﾄﾞ処理
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function asjDownload() {
	$("input[name='hidPhase']").val("CSV");
	$("input[name=hidWkCreateDate_DL]").val($("input[name=hidWkCreateDate]").val());
	$("input[name=hidHyojijun_DL]").val($("#hidHyojiJun").val());
	$("#frmDownload").submit();
}

<%
'************************************************************************
'*	Javascript関数名: asjExecute
'*	機能概要		: 明細表示処理実行
'*	引数			: jWkCreateFlg：0:Wkを作成しない、1:Wkを作成する
'*					: jExeMode：0:検索実行、
'*					:           1:警告再計算（集計）、    2:バッチ処理中（集計）、
'*					:           3:警告再計算（チェック）、4:バッチ処理中（チェック）
'*					:           5:警告再計算（処理終了）、6:プレビュー・全データ出力・データ出力
'*					:           7:選択データ出力
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'*					: Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応　by 高木
'*					: Rev 12.10.18 画面遷移修正 by 吉村
'************************************************************************
%>
function asjExecute(jWkCreateFlg, jExeMode) {
var jWkCreateDate = '';		// ワーク作成日付
var jTenpoCd = '';			// 検索対象店舗CD
var jJugyoinCd = '';		// 検索対象店舗CD

var jNextIdx = '0';
var jBackIdx = '0';

var jSessionId = '';		//-- ｾｯｼｮﾝID
var jStatusCreateDate = '';	//-- 処理状況作成日時
var jCurrentTenpo = '';		<%' 現在店舗INDEX %>
var jCurrentShainCd = '';	<%' 現在従業員CD %>
var jDateFromCommand = '';
var jDateToCommand = '';
var jPdfType = '' //pdftype
var jLoadSpace = '' //Loadする場所
	
	if(jExeMode == 7){
		frmMeisai.hidselMeisaiTenpo.value = frmMeisai.selTenpoMeisai.value;
		if($("#hidHyojiJun").val() == <%= P_CON_JUGYOINJUN%>){
			frmMeisai.hidselMeisaiJugyoin.value = frmMeisai.selJugyoin.value;
		}
	}
	
	if(jExeMode == 6 || jExeMode == 7){
		if($("input[name=rdoHyojiJun]:checked").val() == "<% = P_CON_JUGYOINJUN%>"){
			jPdfType = 'tbr250_1'
		}else{
			jPdfType = 'tbr250_2'
		}
	}
	
	if (jWkCreateFlg == 0) {
		<%' Wkを作成しない時 %>
		jTenpoCd = frmMeisai.hidselMeisaiTenpo.value;
		jJugyoinCd = frmMeisai.hidselMeisaiJugyoin.value;
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
		jNextIdx = frmMeisai.hidWkCreateDate.value;
		jBackIdx = frmMeisai.hidWkCreateDate.value;
	} else {
		<%' Wk作成時・初回だけ画面遷移パラメータ引き継ぐ %>
		jCurrentTenpo = $("#hidCurrentTenpo").val();
		jCurrentShainCd = $("#hidCurrentShainCd").val();
		$("#hidCurrentTenpo").val("");
		$("#hidCurrentShainCd").val("");
		$("#hidHyojiJun").val($("input[name=rdoHyojiJun]:checked").val())
		$("#hidDispKbn").val($("input[name=rdoDispKbn]:checked").val())
		$("#hidShainKbn").val($("input[name=rdoJugyoin]:checked").val())
		$("#hidCheckSearchJoken").val($("input[name=rdoSearch]:checked").val())
		$("#hidYearF").val(frmKensaku.selFromYear.value)
		$("#hidMonthF").val(frmKensaku.selFromMonth.value)
		$("#hidDayF").val(frmKensaku.selFromDay.value)
		$("#hidYearT").val(frmKensaku.selToYear.value)
		$("#hidMonthT").val(frmKensaku.selToMonth.value)
		$("#hidDayT").val(frmKensaku.selToDay.value)
	}
	
	<%' jExeModeに応じた、ﾊﾟﾗﾒｰﾀの設定 %>
	if(jExeMode == 1 || jExeMode == 2 || jExeMode == 3 || jExeMode == 4){
		jSessionId			= $("#hidSessionId").val();
		jStatusCreateDate	= $("#hidStatusCreateDate").val();
		jDateFromCommand	= $("#hidDateFromCommand").val();
		jDateToCommand		= $("#hidDateToCommand").val();
	}

	<%' Wait画像表示 %>
	$("#Ajax_divWait").show();
	
	<%' Ajax処理実行  timeoutの設定は5分 %>
	$.ajaxSetup({timeout:300000, type:"GET"});
	
	<%'検索条件部・明細部表示制御%>
	if((jExeMode == 6  || jExeMode == 7) && jWkCreateFlg == 0 ){
	//帳票出力 AND Wkを作成しない場合
		jLoadSpace = "#divReport"
	}else{
		jLoadSpace = "#divMeisai"
		<%' 検索条件非表示 %>
		$("#divKensaku").hide();
		$("#divError").hide();
	}
	$("#divReport").html('');
	$(jLoadSpace).html('');

	<%' 出力条件ボタン制御 %>
	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
	$(jLoadSpace).load
		(  "../tbr250/crw.asp"
		, {
			YearF				: $("#hidYearF").val()
		   ,MonthF				: $("#hidMonthF").val()
		   ,DayF				: $("#hidDayF").val()
		   ,YearT				: $("#hidYearT").val()
		   ,MonthT				: $("#hidMonthT").val()
		   ,DayT				: $("#hidDayT").val()
		   ,selTenpoList		: frmKensaku.selTenpo.value
		   ,selKigyoList		: frmKensaku.selKigyoList.value
		   ,rdoSearch			: $("#hidCheckSearchJoken").val()
		   ,rdoJugyoin			: $("#hidShainKbn").val()
		   ,JyugyoinCd			: frmKensaku.txtJyugyoin.value
		   ,rdoDispKbn			: $("#hidDispKbn").val()
		   ,tenpoKbn            : frmKensaku.hidTenpoKbn.value
		   ,Kitenbi			    : frmKensaku.hidKitenbi.value 
		   ,searchTenpoCd       : jTenpoCd
		   ,searchJugyoinCd     : jJugyoinCd
		   ,wkCreateFlg         : jWkCreateFlg
		   ,wkCreateDate        : jWkCreateDate
		   ,ExeMode				: jExeMode
		   ,hidSessionId		: jSessionId
		   ,hidStatusCreateDate	: jStatusCreateDate
		   ,hidDateFromCommand	: jDateFromCommand
		   ,hidDateToCommand	: jDateToCommand
		   ,CurrentTenpo		: jCurrentTenpo
		   ,CurrentShainCd		: jCurrentShainCd
		   ,strPdfType			: jPdfType
		   ,strSourceId			: "Preview_Keikoku"
		   ,intHyojijun			: $("#hidHyojiJun").val()
		   ,strWarningCd		: $("#hidSelectWarningCD").val()
		   ,strSelectWarningName: EscapeSJIS($("#hidSelectWarningName" ).val())
		  }
		, function(text, status) {asjExecute_CallBack(text, status, jExeMode, jWkCreateFlg);}
		);
}
<%
'************************************************************************
'*	Javascript関数名: asjExecute_CallBack
'*	機能概要		: 明細表示後処理(コールバック)
'*	引数			: text:応答テキスト
'*					: status:結果ステータス
'*					: jExeMode：0:検索実行、
'*					:           1:警告再計算（集計）、    2:バッチ処理中（集計）、
'*					:           3:警告再計算（チェック）、4:バッチ処理中（チェック）
'*					:           5:警告再計算（処理終了）、6:プレビュー・全データ出力・データ出力
'*					:           7:選択データ出力
'*					: jWkCreateFlg：0:Wkを作成しない、1:Wkを作成する
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'*					: Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応　by 高木
'*	                : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
%>
function asjExecute_CallBack(text, status, jExeMode, jWkCreateFlg) {
	<%' Wait画像非表示 %>
	if (jExeMode == 0 || jExeMode == 6 || jExeMode == 7) {
		$("#Ajax_divWait").hide();
	}
	
	if (!csSessionCheck_Ajax(text)) {
	    return;
	} else {
		if (status == "success") {
			<%' 通信成功：状態チェック %>
			var jPhase = "";
			if (jExeMode == 6 || jExeMode == 7) {
				if($("#hidErr").val() != ""){
					return;
				}
				<%' 帳票表示 '%>
				var xUrl = "";
				xUrl = xUrl + "../tbr250/pop_pdf.asp";
				xUrl = xUrl + "?hidPdfFileName=" + $("#hidPdfName").val();
				xUrl = xUrl + "&hidPdfType=" + $("#hidPdfType").val();
				var xOption = ""
				xOption = xOption + "width=900,height=600,left=50,top=50";
				xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
				window.open(xUrl, "", xOption)
				
				if(jWkCreateFlg == 1){
					asjSetImgKensakuDisplay(1);
					asjSetImgKeisanDisplay(1);	<%' 警告再計算ボタン %>
					asjSetImgDownLoadDisplay(0);<%' ダウンロードボタン %>
				}
			}else if ($("#ExeMode").val() >= "1" && $("#ExeMode").val() <= "5" ) {
				if ($("#ExeMode").val() == "5") {
					jPhase = "0";
				}else{
					jPhase = $("#ExeMode").val();
				}

				if($("#ExeMode").val() == "1"){
					if($("#hidErr").val() != ""){
						$("#Ajax_divWait").hide();
						$(".img_button").attr("disabled", false);
						return;
					}
				}
				<%' 実行中の場合は、10秒後に再読込 %>
				setTimeout( function() {
					asjExecute(1, jPhase);
				}, 10000);
			} else {
				<%' ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可 %>
				asjSetImgKensakuDisplay(1);
				asjSetImgKeisanDisplay(1);	<%' 警告再計算ボタン %>
				if($("#hidErr").val() == ""){
					asjSetImgDownLoadDisplay(1);
				}

				<%	If (InStr(cfNullToDefault(Request("hidBackUrl"), ""), "tbr02") = 0) Then %>
                    if ($("#hidLinkVisible").val() - 0  == 1) {
                        //[M_勤怠基本].[勤怠使用区分]が1(勤怠2018以前)の場合のみ、画面遷移リンク表示
                        $("#idLinkTBR020").show();
                    }
				<%	End If %>
			}	
		} else if (status == "timeout") {
			<%' ﾀｲﾑｱｳﾄ %>
			asjSetTimeOutHtml();
			
			<%' 表示制御 %>
			$("#Ajax_divWait").hide();
			<%' ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可 %>
			asjSetImgKensakuDisplay(1);
			asjSetImgKeisanDisplay(1);		<%' 警告再計算ボタン %>
			asjSetImgDownLoadDisplay(0);	<%' ダウンロードボタン %>
		} else {
			<%' 通信失敗 %>
			alert("非同期通信に失敗しました");
			<%' Response.Write "alert(text.substring(text.length - 1000));" %>
		}
	}
	<%' ie6で画面遷移から戻ってきた時に店舗selectが残るので開いて閉じる %>
	// $("#divKensaku").toggle();
	// $("#divKensaku").toggle();

	<%'全画像ボタンのDisabled解除 '%>
	$(".img_button").attr("disabled", false);
}
<%
'************************************************************************
'*	Javascript関数名: afItemChk
'*	機能概要		: 入力チェック
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'************************************************************************
%>
function afItemChk() {

var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;

var xDateFr;
var xDateTo;
var xDateHani;
	
	xDateFr = frmKensaku.selFromYear.value + frmKensaku.selFromMonth.value + frmKensaku.selFromDay.value;
	xDateTo = frmKensaku.selToYear.value  + frmKensaku.selToMonth.value +  frmKensaku.selToDay.value;
	
	<%' 対象期間From ： 年の入力チェック %>
	if (!cfValidateIsBlank_ById("idFromYear", '対象期間From')){ return false; }
	
	<%' 対象期間From ： 全角文字から半角文字へ変換 %>
	cfConvertToHankaku_ById("idFromYear");
	
	<%' 対象期間From ： 最小年のチェック %>
	if ($("#idFromYear").val() < J_MIN_YEAR) {
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}
	
	<%' 対象期間From ： 最大年のチェック %>
	if (J_MAX_YEAR < $("#idFromYear").val()){
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}
	
	<%' 対象期間From ： 日付の妥当性チェック %>
	if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}
	
	<%' 対象期間To： 範囲指定を選択している場合のみTOのチェック %>
	if ($("input[name=rdoSearch]:checked").val() == "2") {
		<%' 対象期間To ： 年の入力チェック %>
		if (!cfValidateIsBlank_ById("idToYear", '対象期間To')){ return false; }
		
		<%' 対象期間To ： 全角文字から半角文字へ変換 %>
		cfConvertToHankaku_ById("idToYear");
		
		<%' 対象期間To ： 最小年のチェック %>
		if ($("#idToYear").val() < J_MIN_YEAR) {
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}
		
		<%' 対象期間To ： 最大年のチェック %>
		if (J_MAX_YEAR < $("#idToYear").val()){
			$("#idToYear").focus();
			alert(MSG_ERR012);
			return false;
		}
		
		<%' 対象期間To ： 日付の妥当性チェック %>
		if (!cfValidateIsDate_ById("idToYear","idToMonth","idToDay")) {return false;}
		
		<%' 対象期間From-対象期間To ： 大小チェック %>
		if (!cfValidateDateCompare_ById("idFromYear","idFromMonth","idFromDay","idToYear","idToMonth","idToDay")) {
			return false;
		}
		
		<%' 対象期間From-対象期間To ： 範囲チェック（１日～末日） %>
		if ($("#idFromDay").val() == "01"){
			if ($("#idFromYear").val() + $("#idFromMonth").val() !== $("#idToYear").val() + $("#idToMonth").val()){
				alert("一ヶ月以内を指定できます");
				$("#idToYear").focus();
				return false;
			}
			
		}else{
			<%' 対象期間From-対象期間To ： 範囲チェック（１日以外はselFromDayの翌月の前日迄） %>
			if ($("#idFromMonth").val() == "12"){
				xDateHani = eval(eval(xDateFr) + 10000 - 1100 - 1);
			}else{
				xDateHani = eval(eval(xDateFr) + 100 - 1);
			}
			
			if (eval(xDateTo) > eval(xDateHani)){
				alert("一ヶ月以内を指定できます");
				$("#idToYear").focus();
				return false;
			}
		}
	}
	
	<%' 従業員 %>
	if ($("#txtJyugyoin").val() != ""){
		if ($("#idKigyoSelector").size() > 0) {
			if (cfIsSelectBox("idKigyoSelector") && $("#idKigyoSelector").val() == "0") {
				alert("従業員指定時は企業を選択してください。");
				return false;
			}
		}
	}
	
	<%' 従業員 ： 全角文字から半角文字へ変換 %>
	cfConvertToHankaku_ById("txtJyugyoin");
	
	<%' 従業員 ： 数値、正数、整数チェック %>
	if (!cfValidateIsCode_ById("txtJyugyoin")) {return false;}
	
	return true;
}
<%
'************************************************************************
'*	Javascript関数名: asjCookieLoad
'*	機能概要		: Cookieからの初期設定値ロード
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'*					: Rev 14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function asjCookieLoad() {
var xValue;
	
	<%' 検索条件 %>
	if($("input[name=hidPageMove]").val() == "1"){
		xValue = "<%= apintKikanJyoken%>"
	}else{
		xValue = csGetCookie("kKensakuJoken");
	}
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoSearch]").val([xValue]);
	frmKensaku.rdoSearch[xValue].click();
	
	<%' 表示順 %>
	xValue = csGetCookie("kHyojiJun");
	if (xValue == "") {
		xValue = "<%= P_CON_JUGYOINJUN%>";
	}
	$("input[name=rdoHyojiJun]").val([xValue]);
	frmKensaku.rdoHyojiJun[xValue].click();
}
<%
'************************************************************************
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	frmKensaku.reset();
	afGetYoubi_F();
	afGetYoubi_T();
	$("img[name=btnAllSelect]").click()
	$("img[name=btnShowAllJoken]").click()
	
	$("#idJyugyoinName").text("");
	
	asjCookieLoad();
	
	if (frmKensaku.hidPageMove.value == "1") {
		<%' 画面遷移の場合は、引継ぎデータを初期表示される %>
		frmKensaku.selFromYear.value = "<% = Request("hidFromY") %>";
		frmKensaku.selFromMonth.value = "<% = Request("hidFromM") %>";
		frmKensaku.selFromDay.value = "<% = Request("hidFromD") %>";
		
		frmKensaku.selToYear.value = "<% = Request("hidToY") %>";
		frmKensaku.selToMonth.value = "<% = Request("hidToM") %>";
		frmKensaku.selToDay.value = "<% = Request("hidToD") %>";
		
		$("input[name=rdoDispKbn]").val([$("#hidDispKbn").val()]);
		$("input[name=rdoJugyoin]").val([$("#hidShainKbn").val()]);
	}
}
<%
'************************************************************************
'*	Javascript関数名: asjSetTimeOutHtml
'*	機能概要		: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'************************************************************************
%>
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span  class="forMessage"><% = MSG_ERR001%></span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}
<%
'************************************************************************
'*	Javascript関数名: asjOnLoad
'*	機能概要		: Body onload時処理
'*	引数			: vErrCd：エラーコード
'*	備考			:
'*	更新履歴		: Rev 12.9.10  新規作成 by 佐藤
'*					: Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応 by 高木
'*					: Rev 12.10.18 画面遷移修正など by 吉村
'*					: Rev 12.11.19 iOS6,Android4対応(画面遷移時の対象期間表示制御) by 高木
'************************************************************************
%>
function asjOnLoad(vErrCd) {
	<%' 初期表示にエラーが発生している場合、コマンドボタンや出力条件指定ボタンを非表示にする %>
	
	if (vErrCd != 0) {
		<%' ｺﾏﾝﾄﾞﾎﾞﾀﾝ表示制御 %>
		asjSetImgKensakuDisplay(0);
		asjSetImgKeisanDisplay(0);	<%' 警告再計算ボタン %>
		asjSetImgDownLoadDisplay(0);<%' ダウンロードボタン %>

		<%' ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ %>
		$("#idSearchLayer").hide();
	} else {

		afGetYoubi_F();	
		afGetYoubi_T();
		
		<%' クッキー値の呼び出し %>
		asjCookieLoad();
	}
	<%' hidPageMoveに応じた初期処理 %>
	
	<% If (cfTryCInt(Trim(CStr(Request("hidPageMove"))), 0) = 1) Then %>
	<%' 戻るボタン有効化 %>
	$("#imgBackToPreUrl").show();
	$("#imgBackToPreUrl").click(function(){
		frmBackToPrePage.submit();
	});
	<% End If %>
	<% If (cfTryCInt(Trim(CStr(Request("hidPageMove"))), 0) = 1) or (cfTryCInt(Trim(CStr(Request("hidPageMove"))), 0) = 2) Then %>
		$("input[name=rdoSearch]").val(['<% = apintKikanJyoken %>']);
		$("input[name=rdoJugyoin]").val(['<% = apintShowShainKbn %>']);
		$("input[name=rdoDispKbn]").val(['<% = apintDispKbn %>']);
	<%	If (apintKikanJyoken = 0) then %>
			frmKensaku.hidselDate.value = '<% = apstrSelDateF %>';
			$("#idFromYear").val("<% = LEFT(apstrSelDateF,4) %>");
			$("#idFromMonth").val("<% = MID(apstrSelDateF,6,2) %>");
			$("#idFromDay").val("<% = RIGHT(apstrSelDateF,2) %>");
	
	<%	Elseif (apintKikanJyoken = 1) then %>
			frmKensaku.hidselGetudo.value = '<% = apstrSelGetudo %>';
			$("#idFromYear").val("<% = LEFT(apstrSelGetudo,4) %>");
			$("#idFromMonth").val("<% = MID(apstrSelGetudo,6,2) %>");
	<%	Else %>
			$("#idTargetKikanArea_To").css("display","");
			$("#idTargetKikanArea_From_Gatsudo").css("display","none");
			$("#idTargetKikanArea_From_Day").css("display","");

			$("#idFromYear").val("<% = LEFT(apstrSelDateF,4) %>");
			$("#idFromMonth").val("<% = MID(apstrSelDateF,6,2) %>");
			$("#idFromDay").val("<% = RIGHT(apstrSelDateF,2) %>");
			$("#idToYear").val("<% = LEFT(apstrSelDateT,4) %>");
			$("#idToMonth").val("<% = MID(apstrSelDateT,6,2) %>");
			$("#idToDay").val("<% = RIGHT(apstrSelDateT,2) %>");
	<%		If (apintDispKbn = 0) then %>
				frmKensaku.hidselDate.value = '<% = apstrSelDateF %>';
				frmKensaku.hidselGetudoDateT.value = '<% = apstrSelDateT %>';
	<%		Else %>
				frmKensaku.hidselGetudoDateF.value = '<% = apstrSelDateF %>';
				frmKensaku.hidselDate.value = '<% = apstrSelDateT %>';
	<%		End If %>
			<%' 曜日取得 %>
			afGetYoubi_F()
			afGetYoubi_T();
	<%	End If %>
		$("#txtJyugyoin").val('<% = agintJugyoinCd %>');
	
		<%' 初期処理用検索処理 %>
		setTimeout(afDelaySearch, 100);
	
	<% End If %>
}
<%
'************************************************************************
'*	Javascript関数名: afDelaySearch
'*	機能概要		: 初期処理用検索処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.10.18 画面遷移修正など by 吉村
'************************************************************************
%>
var xDelaySearchCount = 0;
function afDelaySearch() {


	if (frmKensaku.hidTenpoKbn.value == 4) {
		<%'店舗%>
		asjPrepareExecute(0);
		return;
	} else {
		<%'店舗以外%>
		<% If (apintFcKbn = 1) or (apintFcKbn = 2) then %>
		if ($("#idKigyoSelector").val() == "<%= aplngselKigyoCd %>") {
			if ($("#idTenpoSelector").val() == "<%= aplngselTenpoCd %>") {
				asjPrepareExecute(0);
				return;
			}
		}
		<% Else %>
		if ($("#idTenpoSelector").val() == "<%= aplngselTenpoCd %>") {
			asjPrepareExecute(0);
			return;
		}
		<% End If%>
	}
	if (xDelaySearchCount < 10) {
		setTimeout(afDelaySearch, 100);
		xDelaySearchCount++;
	}
}
<%
'************************************************************************
'*	Javascript関数名: afMoveKintaiIchiranhyou
'*	機能概要		: 勤怠一覧表リンク押下時処理(画面遷移)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 12.9.10  勤怠ﾎﾟｰﾀﾙからの画面遷移の対応 by 高木
'*					: Rev 12.10.18 画面遷移修正など by 吉村
'************************************************************************
%>
function afMoveKintaiIchiranhyou(){
	frmMovePage.submit();
}

<%
'************************************************************************
'*	Javascript関数名: afGetWarningCD
'*	機能概要		: 警告CDの取得
'*	引数			: 
'*	備考			:
'*	更新履歴		: Rev14.11.13 勤怠シフト改善（４次）対応 by 安田
'************************************************************************
%>
function afGetWarningCD(){
	var xstrWarningCDList = new Array();
	var xCategoryCD
	var xSelectWarningName = ""
	
    for (var xIdx_Category = 0 ;xIdx_Category <= $("#hidCategoryListIdxCnt").val(); xIdx_Category++){
		xCategoryCD = $("#hidCategoryCD_" + xIdx_Category).val()
		
		if($("#selWarningDisp_" + xCategoryCD + " option:selected").eq(0).val() == "<% = P_CON_ALL_VALUE%>"){
	   //【全て】選択あり
			var $xObj = $("#selWarningDisp_" + xCategoryCD ).children()
			for (var xIdx = 2 ;xIdx < $xObj.length ; xIdx++){
				xstrWarningCDList.push($xObj.eq(xIdx).val()); 
			}
		}else{
			var $xObj = $("#selWarningDisp_" + xCategoryCD + " option:selected")
			for (var xIdx = 0 ;xIdx < $xObj.length ; xIdx++){
				if($("#selWarningDisp_" + xCategoryCD + " option:selected").eq(0).val() != "<% = P_CON_NONSELECT_VALUE%>"){
					if(xSelectWarningName==""){
						xSelectWarningName = $xObj.eq(xIdx).text()
					}
					xstrWarningCDList.push($xObj.eq(xIdx).val()); 
				}
			}
		}
	}
	
	if(xstrWarningCDList == ""){
		alert("<% = P_CON_MSG_WAENING_SELECT%>")
		return false;
	}

	$("#hidSelectWarningName").val(xSelectWarningName) //警告表示条件（絞り込み名）
	$("#hidSelectWarningCD").val(xstrWarningCDList)    //警告表示条件（警告CD）

	return true;
}
-->
</script>
<%
End Sub
%>

