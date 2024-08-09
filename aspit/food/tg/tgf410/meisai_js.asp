<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : meisai_js.asp
'*  機能概要    : 
'*  備考        : 
'*  更新履歴    : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************

Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
	
	'--------------------------------------------------
	' 明細画面JS関数
	' (必要な関数を追加・削除してください)
	'--------------------------------------------------
	If apintFcMode <> G_CON_FC_MODE_NORMAL Or apstrComType <> CON_TENPO Then
		'-- 店舗セレクト
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
	End If
	'-- 部門セレクト
	Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
	'-- 大分類セレクト
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	'-- 中分類セレクト
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
	'-- 発注分類セレクトボックスを利用
	Call csIncludeHacchuBunrui_tg_SelectHeader_Param("idHacchuBunruiSelector", apblnConst_DebugMode)
	

	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
	
%>

<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
		
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgCmdSearch":	// 『検索実行』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				csSetCookie("selKensu", $("#idSelKensu").val());
				csSetCookie("rdoInputType", $("input[name=rdoInputType]:checked").val());
				csSetCookie("rdoSort", $("input[name=rdoSort]:checked").val());
				csSetCookie("rdoZeihyoji", $("input[name=rdoZeihyoji]:checked").val());

				// 入力検索条件をチェック
				if (!afValidate_Search(<%= P_CON_SHORI_MODE_MEISAI %>)) {
					break;
				}
				
				// 検索実行
				asMeisaiSearch(<%= P_CON_SHORI_MODE_MEISAI %>);
				break;
				
			case "imgPreview": // 『プレビュー』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// クッキー値保存
				csSetCookie("selKensu", $("#idSelKensu").val());
				csSetCookie("rdoInputType", $("input[name=rdoInputType]:checked").val());
				csSetCookie("rdoSort", $("input[name=rdoSort]:checked").val());
				csSetCookie("rdoZeihyoji", $("input[name=rdoZeihyoji]:checked").val());
				
				// 入力検索条件をチェック
				if (!afValidate_Search(<%= P_CON_SHORI_MODE_PREVIEW %>)) {
					break;
				}
				
				// プレビュー
				asMeisaiSearch(<%= P_CON_SHORI_MODE_PREVIEW %>);
				break;

			case "imgUpdate":	// 『更新』（コマンド）
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
												
				// 実行確認
				if (!confirm(MSG_COMF003)) {
					break;
				}
				
				// 検索実行
				asUpdate(<%= P_CON_SHORI_MODE_UPDATE %>);
				break;
				
			case "imgReset":
			
				asReset(true);
				break;

		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})
    
	//-- 発注分類選択時に処理をバインド
	$("#idHacchuBunruiSelector").change(function(){
		asRadioCtrl($(this).val());
	}).change();
	
	<%' 食材コードのラジオボタン変更時処理 %>
	$("input[name=rdoShokuzai]").click(asChangeSyokuzaiCodeShiteiMethod);
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdSearch]").css("display", "block");
	$("img[name=imgPreview]").css("display", "block");
	$("img[name=imgPdfBase]").css("display", "block");
	$("img[name=imgUpdate]").css("display", "none");
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	// divJyoken内要素の表示制御
	asReset(false);
	
	if ($("#hidTransitFlag").val() == "<%=P_CON_SHORI_MODE_TRANSIT %>"){
		// 在庫照会リンク時処理
		$("#txtSyokuzaiCode_From").val($("#hidShokuzaiCd").val());

    }
    		
    //遷移フラグ初期化
	$("#hidTransitFlag").val("");		
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function asChangeKensakuDisplay() {
	if (document.getElementById('divJyoken').style.display == 'none'){
		//表示させる
		asSetKensakuDisplay(1);
	} else {
		//非表示にする
		asSetKensakuDisplay(0);
	}
}

<%
'************************************************************************
'*	JS関数名    : asSetKensakuDisplay
'*	機能概要    : 検索条件入力部の表示設定
'*	引数        : 0:非表示化、0以外:表示化
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divJyoken').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#idMainWrapper").css("display","");
		$("#idTenpoSelector").css("display","");
		$("#idKigyoSelector").css("display","");
		$("#divJyoken").toggle()
		document.getElementById('divJyoken').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}
<%
'************************************************************************
'*	JS関数名    : asRadioCtrl
'*	機能概要    : 発注分類選択処理
'*	引数        : xValue	: 選択発注分類Value値
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function asRadioCtrl(xValue) {
	
	//-- 表示順[ＯＢ優先順]の制御
	if (xValue == 0){
		//非活性
		$("#rdoSort_<%= P_CON_MEISAI_SORT_OB_ORDER %>").attr("disabled", true);
		if ($("input[name=rdoSort]:checked").val() == <%= P_CON_MEISAI_SORT_OB_ORDER %>) {
			$("input[name=rdoSort]").val([<%= P_CON_RAD_SORT_DEFAULT %>]);
		}
	} else {
		//非表示にする
		$("#rdoSort_<%= P_CON_MEISAI_SORT_OB_ORDER %>").attr("disabled", false);
	}

}
<%
'************************************************************************
'*	JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShokuzai]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUE %>":
	case "<%= P_CON_MEISAI_SYOKUZAI_FRONTMATCH %>":

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

	
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		
		
		break;
		
	//【範囲指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_FANGE %>": 

		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');


		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【複数指定】
	case "<%= P_CON_MEISAI_SYOKUZAI_VALUES %>": 

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").hide();
		$("#txtSyokuzaiCode").show();
		
		break;
	}
}
<%
'************************************************************************
'*	JS関数名    : asReset
'*	機能概要    : リセット処理（入力リセット・初期表示）
'*	引数        : vResetFlg : 入力リセット押下時はtrue、初期表示時はfalse
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*			    : Rev 15.2.5  在庫照会からの遷移機能追加 by 末永
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
%>
function asReset(vResetFlg) {
	if (vResetFlg) {
	    apPreTenpoData = "";
		frmJyoken.reset();
	    <%' 店舗セレクト連動 %>
	    $("#idTenpoSelector").change();
	}else{
	    //初期表示時
	    if ($("#hidTransitFlag").val() == "4"){
	        //前画面からリンク遷移時
	        //廃棄日
	        var intYear     = $('#hidSeisanbi').val().substring(0, 4)
	        var intMonth    = $('#hidSeisanbi').val().substring(5, 7)
	        var intDay      = $('#hidSeisanbi').val().substring(8, 10)
	    
	        $('#idSelYearFrom').val(intYear).trigger('selected');
	        $('#idSelMonthFrom').val(intMonth).trigger('selected');
	        $('#idSelDayFrom').val(intDay).trigger('selected');

	    }
	}
	
	<%' Cookie値で初期化 %>
	var xValue;
	<%' 表示件数 %>
	xValue = asGetCookieWithDefault("selKensu", "<%= P_CON_SEL_COUNT_DEFAULT %>");
	$("#idSelKensu").val(xValue);
	<%' 生産数入力方法 %>
	xValue = asGetCookieWithDefault("rdoInputType", "<% = P_CON_RAD_INPUTTYPE_DEFAULT %>");
	$("input[name=rdoInputType]").val([xValue]);
	<%' 表示順 %>
	xValue = asGetCookieWithDefault("rdoSort", "<% = P_CON_RAD_SORT_DEFAULT %>");
	if (xValue == <%= P_CON_MEISAI_SORT_OB_ORDER %>){
		xValue = <% = P_CON_RAD_SORT_DEFAULT %>;
	}
	$("input[name=rdoSort]").val([xValue]);
	$("#rdoSort_<%= P_CON_MEISAI_SORT_OB_ORDER %>").attr("disabled", true);
	<%' 税表示区分 %>
	xValue = asGetCookieWithDefault("rdoZeihyoji", "<%= P_CON_RAD_ZEIHYOJI_DEFAULT %>");
	$("input[name=rdoZeihyoji]").val([xValue]);
	
	<%' 食材コード %>
	asChangeSyokuzaiCodeShiteiMethod();
	<%' 大分類、中分類 %>
	$("#idDaiBunruiSelector").val(0);
	$("#idChuBunruiSelector").val(0);
	
	<%' PDF出力設定 %>
	xValue = csGetCookie("hidPage");
	$("#hidPage").val(xValue);
	xValue = csGetCookie("hidDate");
	$("#hidDate").val(xValue);
	xValue = csGetCookie("hidTime");
	$("#hidTime").val(xValue);	
	
	afGetYoubiFrom();
}
function asGetCookieWithDefault(vKey, vDefault) {
	var xValue = csGetCookie(vKey);
	return ((xValue == "" || xValue == "undefined") ? vDefault : xValue);
}

<%
'************************************************************************
'*	JS関数名    : afGetYoubiFrom
'*	機能概要    : 生産日の曜日取得
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
// 開始日の曜日取得
function afGetYoubiFrom() {
	<% csGetDayname "$('#idSelYearFrom')[0]", "$('#idSelMonthFrom')[0]", "$('#idSelDayFrom')[0]","idYoubiFrom" %>
}

<%
'************************************************************************
'*	JS関数名    : afValidate_Search
'*	機能概要    : 入力チェック処理
'*	引数        : vFlg	：処理ﾌﾗｸﾞ(0：検索実行(明細表示)、1：PDFプレビュー)
'*	備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function afValidate_Search(vFlg) {
	
	var xValues;

	//部門チェック
	if(($("#hidExistBumonFlg").val() == "True" || $("#hidTanaoroshiJisshiKbn").val() == <%=P_CON_TANAOROSHI_JISSHI_KBN_TENPO %>) && $("#idBumonSelector").val() == 0 && $("#idBumonSelector").children().length != 1) {
    	alert(cfReplaceMessage(MSG_ERR001,"部門"));
	    $("#idBumonSelector").focus();
	    return false;
	}	
	if (vFlg == 0) {
		<%' 検索実行時 %>
		<%' 生産日：妥当性チェック、未来日チェック%>
		if ($("#idSelYearFrom").val() != "    " || $("#idSelMonthFrom").val() != "  " || $("#idSelDayFrom").val() != "  ") {
			if (!cfValidateIsDate_ById("idSelYearFrom", "idSelMonthFrom", "idSelDayFrom")) {
				return false;
			}
		}

		var xDate	= new Date($("#idSelYearFrom").val(), $("#idSelMonthFrom").val() -1, $("#idSelDayFrom").val())
		var xNow	= new Date()
		if (xNow < xDate){
			<%'生産日に未来日は入力できません。%>
			alert(cfReplaceMessage(MSG_ERR009_1, "生産日"));
			$("#idSelYearFrom").focus();
			return false;
		}
	}

	if ($("input[name=rdoShokuzai]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>) {
	<%'食材コード（複数指定）：英数値チェック、大小比較チェック%>

		<%'改行ごとに配列化して各要素に対してチェックを行う%>
		var xShokuzaiF =  $("#txtSyokuzaiCode_From").val()
		xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(",,", ",");	
	
		var xTempArray = xShokuzaiF.split(",");
		for (var i in xTempArray) {
			if (xTempArray[i] != "") {
				$("#hidSyokuzaiCodeTmp").val( $.trim(xTempArray[i]) );
				<%'桁数チェック%>
				if (!cfValidateLength_ById("hidSyokuzaiCodeTmp",13)) {
					$("#txtSyokuzaiCode").focus();
					return false;
				}
				<%'英数値チェック(かつ必須チェック)%>
				if (!cfValidateIsSyokuzaiCd_ById('hidSyokuzaiCodeTmp','食材コード',true)){
					$("#txtSyokuzaiCode").focus();
					return false;
				}
			} else {
				xTempArray.splice(i, 1);
			}
		}
		if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
			alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
			$("#txtSyokuzaiCode").focus();
			return false;
		}		
	} else {
	<%'食材コード（複数指定以外）：英数値チェック、大小比較チェック%>
		cfValidateSQL_ById('txtSyokuzaiCode_From');
		if (!(cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_From','食材コードFrom',true))){
			return false;
		}
		cfValidateSQL_ById('txtSyokuzaiCode_To');
		if ($("input[name=rdoShokuzai]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_FANGE %>) {
			if (!(cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_To','食材コードTo',true))){
				return false;
			}
			if (!(cfValidateNumCompare_ById('txtSyokuzaiCode_From', 'txtSyokuzaiCode_To'))) {
				return false;
			}	
		}
	}

	<%'食材名称：SQLチェック、桁数チェック%>
	cfValidateSQL_ById('txtSyokuzaiNm');
	if (cfValidateZenkakuLength_ById('txtSyokuzaiNm', 50)==false){
		return false;
	}	
	
	<%'食材大分類：必須チェック%>
	xValues = $("#idDaiBunruiSelector").val() || [];
	if (xValues.length == 0) {
		<%'食材大分類を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "食材大分類"));
		$("#idDaiBunruiSelector").focus();
		return false;
	}
	<%'食材中分類：必須チェック%>
	xValues = $("#idChuBunruiSelector").val() || [];
	if (xValues.length == 0) {
		<%'食材中分類を選択してください%>
		alert(cfReplaceMessage(MSG_ERR001, "食材中分類"));
		$("#idChuBunruiSelector").focus();
		return false;
	}
	
	return true;	
}

<%
'************************************************************************
'*	JS関数名    : afSeisansuChk
'*	機能概要    : 生産数入力チェック処理
'*	引数        : vObj		: 生産数入力オブジェクト（{レシピ登録単位/在庫単位}）
'*		        : vObj2		: 生産数再計算オブジェクト（{在庫単位/レシピ登録単位}）
'*		        : vhidObj	: 生産数入力値保持用hidden項目（{在庫単位/レシピ登録単位}）
'*		        : vFlg		: 入力対象フラグ（1:レシピ登録単位、2:在庫単位）
'*		        : vRow		: 入力行
'*	備考        : true:入力チェックOK、false:入力チェックNG
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function afSeisansuChange(vObj, vObj2, vhidObj, vFlg, vRow) {

	var xType		= $("#hidInputType").val();
	var xBase		= $("#hidRecipBase_" + vRow).val();
	var xObjVal		= $("#"+vObj).val();
	var xObj2Val	= "";
	var xhidObjVal	= $("#"+vhidObj).val();
	var xValue		= 0;
	var xValue2		= 0;
	
	xObjVal = xObjVal.replace(/\s/g,"");
	if (xObjVal == "" && xhidObjVal == 0) {xhidObjVal = "";}

	if (xObjVal != "") {
		<%' カンマ除去（以下入力チェックのため　※引数がオブジェクト） %>
		if (cfChgStrToNum(xObjVal.split(",").join("")) == null) {
			xObjVal = $("#"+vObj).val();
		}else{
			xObjVal = cfChgStrToNum(xObjVal.split(",").join(""));
			$("#"+vObj).val(xObjVal);
		}
	}

	<%' 入力に変更がない場合は以下の処理を行わない %>
	if (xObjVal == xhidObjVal) {
		<%' カンマ編集で表示 %>
		$("#"+vObj).val(cfChgNumToStr(xObjVal));
		return;
	}
		
	<%' マイナスチェック %>
	if (!cfValidateMinus_ById(vObj)) {
		return false;
	}
	<%' 整数桁指定,小数桁指定を含んだ数値チェック %>
	if(!cfValidateIsNumeric2_ById(vObj,<%= P_CON_MEISAI_TEXT_INT %>, <%= P_CON_MEISAI_TEXT_DEC %>)){
		$("#"+vObj).focus();
		return false;
	}
	
	<%' 入力値から対象項目の数量を計算しセット %>
	if (!(xBase == 0 || xObjVal == 0)) {
		<%' 入力された生産数に応じて単位違いの生産数の値を変更する
		  '	 ＜レシピ登録単位生産数を変更した場合＞
		  '		在庫単位生産数を変更 ⇒ レシピ登録単位生産数 ÷ レシピ登録量
		  '	 ＜在庫単位生産数を変更した場合＞
		  '		レシピ登録単位生産数を変更 ⇒	在庫単位生産数 × レシピ登録量
		  ' ※計算値は小数4位を四捨五入
		%>
		if (vFlg == 1) {
			xObj2Val = xObjVal * xBase;
		}else{
			xObj2Val = xObjVal / xBase;
		}
		xObj2Val = xObj2Val * 1000;
		xObj2Val = Math.round(xObj2Val)
		
		xValue2 = xObj2Val / 1000;
		xObj2Val = xObj2Val / 1000;

		<%' 計算結果の整数桁数チェック %>
		if ((""+Math.floor(xObj2Val)).length > <%= P_CON_MEISAI_TEXT_INT %>) {
			alert("計算結果が規定以上の数値となります");
			$("#"+vObj).focus();
			return false;
		}
	}
	
	if (xObjVal == "") {xObjVal = 0;}
	if (xObj2Val == "") {xObj2Val = 0;}

	<%' 値保持のためhidden項目にセット %>
	if (vFlg == 1) {
		xObj2Val = xObjVal / xBase;
		$("#hidInput_Recip_" + vRow).val(xObjVal);
		$("#hidInput_Zaiko_" + vRow).val(xValue2);	
	}else{
		xObj2Val = xObjVal * xBase;
		$("#hidInput_Recip_" + vRow).val(xValue2);
		$("#hidInput_Zaiko_" + vRow).val(xObjVal);	
	}

	<%' 値セット（入力項目、計算項目　※カンマ編集） %>

	xValue = cfChgNumToStr(xObjVal);
	$("#"+vObj).val(xValue);
	xValue = cfChgNumToStr(xValue2);
	switch (xType) {
	case "<%= P_CON_MEISAI_INPUTTYPE_RECIPE %>":
	case "<%= P_CON_MEISAI_INPUTTYPE_ZAIKO %>":
		$("."+vObj2).html(xValue);		
		$("#"+vObj2).val(xValue);		
		break;
	case "<%= P_CON_MEISAI_INPUTTYPE_ALL %>":
		$("#"+vObj2).val(xValue);		
		break;
	}
}

<%
'************************************************************************
'*	JS関数名    : afChgTab
'*	機能概要    : Enterキーによるフォーカス移動
'*	引数        : vRow		：対象行
'*		        : vColId	：対象列
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function afChgTab(vRow,vColId)
{
	var xColumn		= "";
	var xCount		= $("#selMeisaiDispCnt").val() - 1;
	var xExitFlg	= 0;

	do{
		if(vColId=="Recipe"){
			xColumn = "txtInput_Zaiko_" + vRow;
			vColId = "Zaiko";
		}else{
			if(vRow==xCount){
				xColumn = "txtInput_Recip_0";
				vColId = "Recipe";
				vRow = 0;
			}else{
				xColumn = "txtInput_Recip_" + (vRow + 1);
				vColId = "Recipe";
				vRow = vRow + 1;
			}
		}

		if($("#" + xColumn).attr("type") == "text"){
			$("#" + xColumn).focus();
			xExitFlg = 1;
		}
	}while(xExitFlg==0)
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行、プレビュー(ajax)
'*  引数        : xSearchMode       処理ﾌﾗｸﾞ(0：検索実行(明細表示)、1：PDFプレビュー、4：遷移からの検索実行)
'*  備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.2.5 在庫照会からの遷移追加 by 末永
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
%>
function asMeisaiSearch(xSearchMode) {
    if (xSearchMode == <% = P_CON_SHORI_MODE_TRANSIT %>) {
        // 変数セット
        //-- 生産日
        var xProductionDate = $("#hidSeisanbi").val();

        // 引継ぎデータ作成
        var xDataMap = {
              strLogName            : $("#idLogName").val()
            , hidKessanDay          : $("#hidKessanDay").val()
            , hidGatsudoFlg         : $("#hidGatsudoFlg").val()
            , strKitenDay           : $("#idKitenDay").val()
			
            , intOutputPDFFlg       : xSearchMode
            , strStartUpDateTime    : $("#idStartUpDateTime").val()
			
            , intTenpo              : $("#hidtempo").val()
            , intBumon              : $("#hidbumon").val()
            , strProductionDate     : xProductionDate

            , strShokuzaiCd_From    : $("#hidShokuzaiCd").val()
            , strShokuzaiCd_To      : ""
            , intShokuzaiKbn        : $("input[name=rdoShokuzai]:checked").val()
            , strShokuzaiNm         : ""
            , intHacchuBunrui       : "0"
            , strDaiBunrui          : "0"
            , strChuBunrui          : "0"
            , intInputData          : $("input[name=rdoInput]:checked").val()
			
            , intSelKensu           : "20"
            , intInputType          : $("input[name=rdoInputType]:checked").val()
            , intSort               : $("input[name=rdoSort]:checked").val()
            , intZeihyojiKbn        : $("input[name=rdoZeihyoji]:checked").val()
			
            , lngDispPage           : 1
            , lngMeisaiDispCnt      : "20"
            , lngHanseihinAllCnt    : 0
        }	
    } else { 
        // 変数セット
        //-- 生産日
        var xProductionDate = $("#idSelYearFrom").val() + "/" + $("#idSelMonthFrom").val() + "/" + $("#idSelDayFrom").val();
        //-- 食材コード
        var xShokuzaiCd_From
        if($("input[name=rdoShokuzai]:checked").val() == <%= P_CON_MEISAI_SYOKUZAI_VALUES %>){
            // 複数選択時
            xShokuzaiCd_From = $("#txtSyokuzaiCode").val();
            xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r\n/g, ",");
            xShokuzaiCd_From = xShokuzaiCd_From.replace(/\r/g, ",");
            xShokuzaiCd_From = xShokuzaiCd_From.replace(/\n/g, ",");
            xShokuzaiCd_From = xShokuzaiCd_From.replace(",,", ",");
			
        }else{
            // 複数選択以外
            xShokuzaiCd_From = $("#txtSyokuzaiCode_From").val();
        }

        // 引継ぎデータ作成
        var xDataMap = {
              strLogName            : $("#idLogName").val()
            , hidKessanDay          : $("#hidKessanDay").val()
            , hidGatsudoFlg         : $("#hidGatsudoFlg").val()
            , strKitenDay           : $("#idKitenDay").val()
			
            , intOutputPDFFlg       : xSearchMode
            , strStartUpDateTime    : $("#idStartUpDateTime").val()
			
            , intTenpo              : $("#idTenpoSelector" ).val()
            , intBumon              : $("#idBumonSelector" ).val()
            , strProductionDate     : xProductionDate

            , strShokuzaiCd_From    : xShokuzaiCd_From
            , strShokuzaiCd_To      : $("#txtSyokuzaiCode_To").val()	
            , intShokuzaiKbn        : $("input[name=rdoShokuzai]:checked").val()
            , strShokuzaiNm         : afAjaxSearch_EscapeSJIS($("#txtSyokuzaiNm").val())
            , intHacchuBunrui       : $("#idHacchuBunruiSelector" ).val()
            , strDaiBunrui          : $("#idDaiBunruiSelector").val().join(",")
            , strChuBunrui          : $("#idChuBunruiSelector").val().join(",")
            , intInputData          : $("input[name=rdoInput]:checked").val()
			
            , intSelKensu           : $("#idSelKensu" ).val()
            , intInputType          : $("input[name=rdoInputType]:checked").val()
            , intSort               : $("input[name=rdoSort]:checked").val()
            , intZeihyojiKbn        : $("input[name=rdoZeihyoji]:checked").val()
			
            , lngDispPage           : 1
            , lngMeisaiDispCnt      : $("#idSelKensu" ).val()
            , lngHanseihinAllCnt    : 0
        }
        if (xSearchMode == <% = P_CON_SHORI_MODE_PREVIEW %>) {
            xDataMap["hidPage"] = csLoadCookie("hidPage");
            xDataMap["hidDate"] = csLoadCookie("hidDate");
            xDataMap["hidTime"] = csLoadCookie("hidTime");
        }
	}
//	asDebugShowMap(xDataMap);
	asMeisaiDisplay(xDataMap, xSearchMode);
}

<%
'************************************************************************
'*  JS関数名    : afPageMove
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 処理ﾌﾗｸﾞ(2：更新処理)
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
%>
function afPageMove(vObj) {
	//-- 現在のページセット
	var xDispPage = $("#selPage").val();

	switch (vObj.id) {
	case "imgPagePrev2":
		xDispPage = 1;						//-- 先頭ページ
		break;
	case "imgPagePrev":
		xDispPage = xDispPage - 1;			//-- 現在のページ - 1
		break;
	case "selPage":
//		xDispPage = vObj.value;				//-- 現在のページ
		break;
	case "imgPageNext":
		xDispPage = eval(xDispPage) + 1;	//-- 現在のページ + 1
		break;
	case "imgPageNext2":
		xDispPage = $("#hidPageMax").val();	//-- 最終ページ
		break;
	case "selMeisaiDispCnt":
		xDispPage = 1;						//-- 先頭ページ
		break;
	}

	var xstrDataList_SyokuzaiCd		= new Array();
	var xstrDataList_Input_Recip	= new Array();
	var xstrDataList_Input_Zaiko	= new Array();

	$(".hidRowCnt").each(function() {

		xstrDataList_SyokuzaiCd.push($("#lblSyokuzaiCd_" + $(this).val()).val());
		xstrDataList_Input_Recip.push($("#txtInput_Recip_" + $(this).val()).val());
		xstrDataList_Input_Zaiko.push($("#txtInput_Zaiko_" + $(this).val()).val());
	});
	

	// 引継ぎデータ作成
	var xDataMap = {
          strLogName                : afAjaxSearch_EscapeSJIS($("#idLogName").val())
        , hidKessanDay              : $("#hidKessanDay").val()
        , hidGatsudoFlg             : $("#hidGatsudoFlg").val()
        , strKitenDay               : $("#idKitenDay").val()
        , hidZaikoShimeYM           : $("#hidZaikoShimeYM").val()
        , hidMZaikoCtrlFlg          : $("#hidMZaikoCtrlFlg").val()
        , hidNextZaikoShimeDay      : $("#hidNextZaikoShimeDay").val()
        
        , intOutputPDFFlg           : <%= P_CON_SHORI_MODE_PAGEMOVE %>
        , strStartUpDateTime        : afAjaxSearch_EscapeSJIS($("#idStartUpDateTime").val())
        
        , hidTenpoID                : $("#hidTenpoID").val()
        , intTenpo                  : $("#hidTenpoCd").val()
        , strTenpoNm                : afAjaxSearch_EscapeSJIS($("#hidTenpoNm").val())
        , intBumon                  : $("#hidBumonCd").val()
        , strBumonNm                : afAjaxSearch_EscapeSJIS($("#hidBumonNm").val())
        , strProductionDate         : afAjaxSearch_EscapeSJIS($("#hidProductionDate").val())
        , intInputType              : $("input[name=rdoInputType]:checked").val()
        
        , lngDispPage               : xDispPage
        , lngMeisaiDispCnt          : $("#selMeisaiDispCnt").val()
        , lngHanseihinAllCnt        : $("#hidHanseihinAllCnt").val()
        , intSort                   : $("#hidSort").val()
        , intZeihyojiKbn            : $("#hidZeihyojiKbn").val()
        
        , strDataList_SyokuzaiCd    : xstrDataList_SyokuzaiCd.join("\n")
        , strDataList_Input_Recip   : xstrDataList_Input_Recip.join("\n")
        , strDataList_Input_Zaiko   : xstrDataList_Input_Zaiko.join("\n")
        
        , hidZaikoShimeJyokyoYM     : $("#hidZaikoShimeJyokyoYM").val()
        , hidZaikoShimeJyokyoStatus : $("#hidZaikoShimeJyokyoStatus").val()
    }
//	asDebugShowMap(xDataMap);
    asMeisaiDisplay(xDataMap, <%= P_CON_SHORI_MODE_PAGEMOVE %>);
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiDisplay
'*	機能概要    : 明細画面表示(ajax)
'*	引数        : vDataMap	: キーと値の組み合わせデータ
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiDisplay(vDataMap, vOutputPDFFlg) {

	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	csAspitLoad({
		selector   : "#divMeisai"
        ,name       : "asMeisaiDisplay"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf410/meisai_ajax_search.asp"
        ,data       : vDataMap
        ,success    : function(text, vOutputPDFFlg) { // 正常系処理
        	var xstrResult 		= $(text).find("#idResult").val();
        	var xstrReturnItems = $(text).find("#idReturnItems").val();

        	switch (xstrResult) {
        	    case 'timeout':		// タイムアウト
        	        $("img[name=imgUpdate]").css("display", "none");
        			afShowMessage("<%= MSG_ERR001%>");
        			break;
        	    case 'err':			// エラー
        	        $("img[name=imgUpdate]").css("display", "none");
        			afShowMessage("<%= MSG_ERR057%>");
        			break;
        	    case 'data_none':	// 検索データ無し
        	        $("img[name=imgUpdate]").css("display", "none");
        			afShowMessage("<%= MSG_INF007%>");
        			break;
        		case 'shimezumi':	// 在庫締済みの場合
        		    // （返却値の月度）月度の在庫が締処理済みです。
        		    $("img[name=imgUpdate]").css("display", "none");
        			afShowMessage(xstrReturnItems);
        			break;
        		case 'mishime':		// 在庫締が未締めの場合
        		    // （返却値の月度）月度の在庫締処理が行われていません。
        		    $("img[name=imgUpdate]").css("display", "none");
        			afShowMessage(xstrReturnItems);
        			break;
				case 'shime_processing':	// 在庫締処理中
					$("img[name=imgUpdate]").css("display", "none");
					afShowMessage("在庫締処理中のため検索結果を表示できません。時間をおいて再度実行してください。");
					break;
        		default:	// 正常終了
        			// 明細Divを表示化
        			$("#divMeisai").show();
        			if (!(vOutputPDFFlg == <%= P_CON_SHORI_MODE_PREVIEW %>)) {
        				// 更新ﾎﾞﾀﾝ表示
        				$("img[name=imgUpdate]").css("display", "block");
        			}else{
        				$("img[name=imgUpdate]").css("display", "none");
        			}
        			break;
        	}
        }
        ,error    : function(text) { // 通信タイムアウト時処理
        	// ajaxエラー
        	afShowMessage("<%= MSG_ERR057%>");
        	<%If apblnConst_DebugMode Then%>
        	// エラー内容をHTML表示
			$("#divMeisai").html(text);
        	$("#divMeisai").show();
        	<%End If%>
        }
        ,complete   : function(text) { // 共通後処理
        	// 検索条件入力部非表示化
        	asSetKensakuDisplay(0);
        	// ajaxWait画面非表示化
        	afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : asUpdate
'*	機能概要    : 更新(ajax)
'*	引数        : 
'*	備考        : 処理ﾌﾗｸﾞ(2：更新処理)
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'************************************************************************
%>
function asUpdate() {

	var xstrDataList_SyokuzaiCd		= new Array();
	var xstrDataList_Input_Recip	= new Array();
	var xstrDataList_Input_Zaiko	= new Array();

	$(".hidRowCnt").each(function() {
		xstrDataList_SyokuzaiCd.push($("#lblSyokuzaiCd_" + $(this).val()).val());
		xstrDataList_Input_Recip.push($("#txtInput_Recip_" + $(this).val()).val());
		xstrDataList_Input_Zaiko.push($("#txtInput_Zaiko_" + $(this).val()).val());
	});

	var xDataMap = {
		  strLogName				: $("#idLogName").val()
		, hidKessanDay				: $("#hidKessanDay").val()
		, hidGatsudoFlg				: $("#hidGatsudoFlg").val()
		, hidZaikoShimeYM			: $("#hidZaikoShimeYM").val()
		, hidMZaikoCtrlFlg			: $("#hidMZaikoCtrlFlg").val()
		, hidNextZaikoShimeDay		: $("#hidNextZaikoShimeDay").val()

		, intOutputPDFFlg			: <%= P_CON_SHORI_MODE_UPDATE %>
		, strStartUpDateTime		: $("#idStartUpDateTime").val()
		
		, hidTenpoCd				: $("#hidTenpoCd" ).val()
		, hidBumonCd				: $("#hidBumonCd" ).val()
		, hidProductionDate			: $("#hidProductionDate" ).val()

		, strDataList_SyokuzaiCd	: xstrDataList_SyokuzaiCd.join("\n")
		, strDataList_Input_Recip	: xstrDataList_Input_Recip.join("\n")
		, strDataList_Input_Zaiko	: xstrDataList_Input_Zaiko.join("\n")
		
		, hidZaikoShimeJyokyoYM		: $("#hidZaikoShimeJyokyoYM").val()
		, hidZaikoShimeJyokyoStatus	: $("#hidZaikoShimeJyokyoStatus").val()
	}
//	asDebugShowMap(xDataMap);
	asMeisaiDisplay_Update(xDataMap);

}

<%
'************************************************************************
'*	JS関数名    : asMeisaiDisplay_Update
'*	機能概要    : 更新(ajax)
'*	引数        : vDataMap	: キーと値の組み合わせデータ
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiDisplay_Update(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	csAspitLoad({
		selector   : "#divMeisai"
        ,name       : "asMeisaiDisplay_Update"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf410/meisai_ajax_update.asp"
        ,data       : vDataMap
        ,success    : function(text) { // 正常系処理
        	var xstrResult 		= $(text).find("#idResult").val();

        	switch (xstrResult) {
        		case 'timeout':		// タイムアウト
        			afShowMessage("<%= MSG_ERR001%>");
        			break;
        		case 'err':			// エラー
        			afShowMessage("<%= MSG_ERR057%>");
        			break;
        		case 'data_none':	// 更新データ無し
        			afShowMessage("<%= MSG_INF016%>");
        			break;
        		default:	// 正常終了
        			var xstrReturnItems = $(text).find("#idReturnItems").val();
			
        			if (xstrReturnItems == "") {
        				afShowMessage("<%= MSG_INF001%>");
        			}else{
        				afShowMessage(xstrReturnItems);
        			}
        			break;
        	}
        }
        ,error    : function(text) { // 通信タイムアウト時処理
        	// ajaxエラー
        	afShowMessage("<%= MSG_ERR057%>");
        	<%If apblnConst_DebugMode Then%>
        	// エラー内容をHTML表示
			$("#divMeisai").html(text);
        	$("#divMeisai").show();
        	<%End If%>
        }
        ,complete   : function(text) { // 共通後処理
        	// 更新ﾎﾞﾀﾝ非表示
        	$("img[name=imgUpdate]").css("display", "none");
        	// 検索条件入力部非表示化
        	asSetKensakuDisplay(0);
        	// ajaxWait画面非表示化
        	afAjaxWaitHide();
        }
	});

}

<%
'************************************************************************
'*	JS関数名    : afRecipeInfoLayer
'*	機能概要    : レシピ情報をレイヤー表示(ajax)
'*	引数        : vMenuKbn			:メニュー区分（1:半製品）
'*		        : vSyokuzaiCd		:食材CD
'*		        : vSansyoFlg		:参照フラグ（1:閲覧のみ）
'*		        : vRecipeTenpoCD	:レシピ情報表示用店舗CD
'*	備考        : hidHanseihinRecipeTani（0:企業単位、1:店舗単位）
'*		        : hidLogName（ログファイル名）
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'************************************************************************
%>
function afRecipeInfoLayer(vMenuKbn, vSyokuzaiCd, vSansyoFlg, vRecipeTenpoCD) {

    var xDataMap = {
          hidMenuPhase              : vMenuKbn
        , hidSelTenpoCd             : $("#hidTenpoID").val()
        , hidSelMenuCd              : vSyokuzaiCd
        , hidReferenceFlg           : vSansyoFlg
        , hidTaisyobi               : $("#hidProductionDate").val()
        , hidZeihyojiKbn            : $("#hidZeihyojiKbn").val()
        , hidHanseihinRecipeTani    : vRecipeTenpoCD
        , hidLogName                : $("#idLogName").val()
    }
//	asDebugShowMap(xDataMap);
    asMeisaiDisplay_RecipeLayer(xDataMap);

}

<%
'************************************************************************
'*	JS関数名    : asMeisaiDisplay_RecipeLayer
'*	機能概要    : レシピ情報をレイヤー表示(ajax)
'*	引数        : vDataMap	: キーと値の組み合わせデータ
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiDisplay_RecipeLayer(vDataMap) {

	// 明細Divをクリア
	$("#divRecipeLayer").html("");
	$("#idMeisaiLayer").hide();

	// ajaxWait画像を表示
	afAjaxWaitShow()

	// Ajax実行
	csAspitLoad({
		selector   : "#divRecipeLayer"
        ,name       : "asMeisaiDisplay_RecipeLayer"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../../tm/tmf310/recipe_ajax_search.asp"
        ,data       : vDataMap
        ,success    : function(text) { // 正常系処理
        	switch (text) {
        		case 'err':	// エラー
        			cfClosePopup();
        			break;
        		case 'data_none':	// 検索データ無し
        			cfClosePopup();
        			break;
        		default:	// 正常終了
        			// レイヤーを表示
        			asMathTotalKingaku(0,1);
        			asMathTotalKingaku(0,2);
        			afShowLayer("idMeisaiLayer");
        			break;
        	}	
        }
        ,error    : function(text) { // 通信タイムアウト時処理
        	// ajaxエラー
        	<%If apblnConst_DebugMode Then%>
        	// エラー内容をHTML表示
			$("#divMeisai").html(text);
        	$("#divMeisai").show();
        	<%End If%>
        }
        ,complete   : function(text) { // 共通後処理
        	// 検索条件入力部非表示化
        	asSetKensakuDisplay(0);
        	// ajaxWait画面非表示化
        	afAjaxWaitHide();
        }
	});

}

// -->
</script>
<%
End Sub
%>
