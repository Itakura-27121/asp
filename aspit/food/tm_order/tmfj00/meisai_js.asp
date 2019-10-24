<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
	
	'共通使用DIV
	Call csCommonDivHtml()
	'仕入先検索レイヤーを利用
	Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)

	'大分類セレクトボックスを利用
	Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
	'中分類セレクトボックスを利用
	Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
	'仕入先セレクトボックスを利用
	Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
	'科目セレクトボックスを利用
	Call csIncludeKamokuSelectHeader_Param("idKamokuSelector", apblnConst_DebugMode)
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
				asjSetCookie();
				
				// 入力検索条件をチェック
				if (asCheckInput() == false) {break;};
				
				// 検索実行
				asMeisaiSearch();
				break;
				
			case "imgCmdUpdate":	// 『 更新  』（コマンド）
				if (confirm("更新してよろしいですか？")) {
				
				// 一番上にScrollTopさせる
				$(window).scrollTop(0);
				
				// 更新実行
				asMeisaiUpdate();
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
		
	})

    <%' 食材コードのラジオボタン変更時処理 %>
	$("input[name=rdoShokuzai]").click(asChangeSyokuzaiCodeShiteiMethod);
    
	// コマンドボタンの表示制御
	$("img[name=imgCmdUpdate]").css("display", "none");	
	$("img[name=imgCmdSearch]").css("display", "block");
	
	frmKensaku.rdoShokuzai[0].click();
	
	// コマンド部の横幅調整
	csSetCommandWidth();
	
	asjLoadCookie();
	
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*	JS関数名    : asCheckInput
'*	機能概要    : 検索条件入力部の入力チェック
'*	引数        : 無し
'*	備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asCheckInput(){
	
	// ◆大分類選択ﾁｪｯｸ
	if (frmKensaku.selDaiBunruiList.value==''){
		alert(cfReplaceMessage(MSG_ERR001, '大分類'));
		return false;
	}

	// ◆中分類選択ﾁｪｯｸ
	if (frmKensaku.idChuBunruiList.value==''){
		alert(cfReplaceMessage(MSG_ERR001, '中分類'));
		return false;
	}

	// ◆仕入先選択ﾁｪｯｸ
	if (frmKensaku.selShiiresaki.value==''){
		alert(cfReplaceMessage(MSG_ERR001, '仕入先名'));
		return false;
	}
	
	// ◆食材コード
	if ($("input[name=rdoShokuzai]:checked").val() == "1") {
	//複数指定	
		// 改行ごとに配列化して各要素に対してチェックを行う
		var xShokuzaiF =  $("#txtSyokuzaiCode").val()
		xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
		xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
		xShokuzaiF = xShokuzaiF.replace(",,", ",");	
	
		var xTempArray = xShokuzaiF.split(",");
		
		for (var i in xTempArray) {
			if (xTempArray[i] != "") {
				$("#hidSyokuzaiCodeTmp").val( $.trim(xTempArray[i]) );
				
				//桁数チェック
				if (!cfValidateLength_ById("hidSyokuzaiCodeTmp",13)) {
					$("#txtSyokuzaiCode").focus();
					return false;
				}
				
				//英数値チェック(かつ必須チェック)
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
	
		//英数値チェック
		if ( cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_From','食材コードFrom',true)==false ){return false;}
	
		if ($("input[name=rdoShokuzai]:checked").val() == "3") {
		//範囲指定
			//英数値チェック
			if ( cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_To','食材コードTo',true)==false ){return false;}
		
			// 大小比較チェック
			if (!cfValidateNumCompare_ById('txtSyokuzaiCode_From', 'txtSyokuzaiCode_To')) {return false;}	
		
		}
	}
	

	//  ◆食材名称	
	//名称SQLチェック
	cfValidateSQL_ById('txtSyokuzaiNm');
	
	//桁数チェック
	if (cfValidateZenkakuLength_ById('txtSyokuzaiNm', 50)==false){return false;}
	

	var jYear  = $("#idFromYear").val();
	var jMonth = $("#idFromMonth").val();
    var jDay   = $("#idFromDay").val();
    
    // ◆更新日
    if ((jYear == '0' || jYear == "" ) && jMonth == '0' && jDay == '0'){
		//ﾁｪｯｸ無し
	}else{
		
		//全角文字から半角文字へ変換
		cfConvertToHankaku_ById("idFromYear");
		
		//日付の妥当性チェック
		if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}

		//最小年・最大年のチェック
		if (!cfValidateYearRange_ById("idFromYear")){ return false; }
	}
}
<%
'************************************************************************
'*	JS関数名    : asChangeKensakuDisplay
'*	機能概要    : 検索条件入力部の表示切替
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asChangeKensakuDisplay() {

	if (document.getElementById('divKensaku').style.display == 'none'){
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
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asSetKensakuDisplay(vFlg) {
	if (vFlg == 0){
		document.getElementById('divKensaku').style.display = 'none';
		//画像はOPENの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を表示します'
	}else{
		$("#divKensaku").toggle()
		document.getElementById('divKensaku').style.display = 'block';
		//画像はCLOSEの画像に
		document.imgSearchLayer.src = '<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>'
		document.imgSearchLayer.alt = '出力条件を非表示にします'
	}
}

<%
'************************************************************************
'*	JS関数名    : asMeisaiSearch
'*	機能概要    : 検索実行(ajax)
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asMeisaiSearch() {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	
	//食材コード:複数選択時
	if($("input[name=rdoShokuzai]:checked").val() == 1){

		jShokuzaiF =  $("#txtSyokuzaiCode").val()
		jShokuzaiF = jShokuzaiF.replace(/\r\n/g, ",");
		jShokuzaiF = jShokuzaiF.replace(/\r/g, ",");
		jShokuzaiF = jShokuzaiF.replace(/\n/g, ",");
		jShokuzaiF = jShokuzaiF.replace(",,", ",");
		
	}else{
		//複数選択以外
		jShokuzaiF =  $("#txtSyokuzaiCode_From" ).val();
	}
	
	//表示件数
	var  xOnePageKensu = frmKensaku.sel_MaxCount.options[frmKensaku.sel_MaxCount.selectedIndex].text;

	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	// ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
	// ⇒英数字のみの項目をエスケープするべきではありません
	var xDataMap = {
		strLogName              : "<% = apstrLogName %>"		 
		 ,strKamokuSelector     : $("#idKamokuSelector" ).val()
		 , strDaiBunruiSelector : $("#idDaiBunruiSelector" ).val().join()
		 , strChuBunruiSelector : $("#idChuBunruiSelector" ).val().join()
		 , hidrdoShokuzai	    : $("input[name=rdoShokuzai]:checked").val()
		 , intHanseihin			: $("input[name=rdoHanseihin]:checked").val()
		 , intRosuKanri			: $("input[name=rdoRosuKanri]:checked").val()
		 , intselYearF			: $("#idFromYear" ).val()
		 , intselMonthF			: $("#idFromMonth" ).val()
		 , intselDayF			: $("#idFromDay" ).val()
		 , hidShokuzaiCdF	    : jShokuzaiF
		 , hidShokuzaiCdT	    : $("#txtSyokuzaiCode_To" ).val()
		 , strSyokuzaiNm        : afAjaxSearch_EscapeSJIS($("#txtSyokuzaiNm").val())
		 , strShiiresaki        : $("#idShiiresakiSelector" ).val().join()
		 , OnePageKensu	        : xOnePageKensu
	}
	asDebugShowMap(xDataMap)
	$("#divMeisai").load
		(  "../tmfj00/meisai_ajax_search.asp"
		  , xDataMap
		  , function(text, status) {asMeisaiSearch_CallBack(text, status);}
		);
}
function asMeisaiSearch_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	 //処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			$("img[name=imgCmdUpdate]").css("display", "none");
			afShowMessage("<%= MSG_ERR001%>");
			break;
		case 'data_none':	// 検索データ無し
			$("img[name=imgCmdUpdate]").css("display", "none");
			afShowMessage("<%= MSG_INF007%>");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("img[name=imgCmdUpdate]").css("display", "block");	
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// 検索条件入力部非表示化
	asSetKensakuDisplay(0);
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiUpdate
'*  機能概要    : 更新押下時の実行処理（ajax画面更新）
'*  引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asMeisaiUpdate() {
	var xstrCheckDataList = new Array();
	var xstrCheckDataList2 = new Array();
		
	afGamenSyutoku(xstrCheckDataList,xstrCheckDataList2);

	// divPatternMeisaiへのAjax呼出
	var xDataMap = {
		  strCheckDataList      : xstrCheckDataList.join(",")
		 , strCheckDataList2    : xstrCheckDataList2.join(",")
		 , strCheckDataList3    : $("#hidSESSIONID_0").val()
		 , strCheckDataList4    : $("#hidSAKUSEI_NITIJI_0").val()
		 , ModeFlug			    : <% =1 %>
		 , HyouziKensu	        : ($("#hidnDetailListCnt").val())
		 , strLogName      	   	: "<% = apstrLogName %>"

	}
	asReDisplay_Pattern(xDataMap);
}

<%
'************************************************************************
'*  JS関数名    : onChange_Pattern_MaxCount
'*  機能概要    : 明細部の表示件数変更時の実行処理（ajax画面更新）
'*  引数        : vintMaxCount : データ表示件数
'*  備考        : 無し
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function onChange_Pattern_MaxCount(vintMaxCount) {
	var xstrCheckDataList = new Array();
	var xstrCheckDataList2 = new Array();
		
	afGamenSyutoku(xstrCheckDataList,xstrCheckDataList2);
	
	var  xOnePageKensu = vintMaxCount;
	
	// divPatternMeisaiへのAjax呼出
	//HyouziKensu:表示されていた件数、OnePageKensu：次の１ページ最大件数、intMaxCount：前の1ページ最大件数
	var xDataMap = {
		  lngRcdNumber        	: 0
		 , strMethod           	: "asPageMove_Pattern"
		 , strLogName      	   	: "<% = apstrLogName %>"
		 , strCheckDataList    	: xstrCheckDataList.join(",")
		 , strCheckDataList2    : xstrCheckDataList2.join(",")
		 , strCheckDataList3    : $("#hidSESSIONID_0").val()
		 , strCheckDataList4    : $("#hidSAKUSEI_NITIJI_0").val()
		 , ModeFlug				: <% =2 %>
		 , HyouziKensu			: ($("#hidnDetailListCnt").val())
		 , OnePageKensu	        : xOnePageKensu
	}
	asReDisplay_Pattern(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asPageMove_Pattern
'*  機能概要    : 明細部のページ遷移時の実行処理（ajax画面更新）
'*  引数        : vObj : ページ遷移アクション起点オブジェクト
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asPageMove_Pattern(vObj) {
	var xstrCheckDataList = new Array();
	var xstrCheckDataList2 = new Array();

    var xintPageHoukou;
	var xlngRcdNumber = $("#hidPattern_RcdNumber").val();
	
	switch (vObj.id) {
	case "imgPattern_PagePrev2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * (-1);
		break;
	case "imgPattern_PagePrev":
		xintPageHoukou = 2;
		break;
	case "selPattern_Page":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * (vObj.value - 2);
		break;
	case "imgPattern_PageNext":
		xintPageHoukou = 1;
		break;
	case "imgPattern_PageNext2":
		xintPageHoukou = 1;
		xlngRcdNumber = ($("#hidPattern_MaxCount").val() - 0) * ($("#hidPattern_PageMax").val() - 2);
		break;
	}
	
	afGamenSyutoku(xstrCheckDataList,xstrCheckDataList2);
	
	var  xOnePageKensu = frmMeisai.selPattern_MaxCount.options[frmMeisai.selPattern_MaxCount.selectedIndex].text;

	// divPatternMeisaiへのAjax呼出
	var xDataMap = {
		 intPageHoukou       	: xintPageHoukou
		 , intMaxCount     		: $("#hidPattern_MaxCount").val()
		 , lngRcdNumber        	: xlngRcdNumber
		 , strMethod           	: "asPageMove_Pattern"
		 , strLogName      		: "<% = apstrLogName %>"
		 , strCheckDataList    	: xstrCheckDataList.join(",")
		 , strCheckDataList2    : xstrCheckDataList2.join(",")
		 , strCheckDataList3    : $("#hidSESSIONID_0").val()
		 , strCheckDataList4    : $("#hidSAKUSEI_NITIJI_0").val()
		 , ModeFlug				: <% =2 %>
		 , HyouziKensu			: ($("#hidnDetailListCnt").val())
		 , OnePageKensu	        : xOnePageKensu
	}
	asReDisplay_Pattern(xDataMap);
}
<%
'************************************************************************
'*  JS関数名    : asReDisplay_Pattern
'*  機能概要    : divPatternMeisaiの再表示（ajax画面更新）
'*  引数        : vDataMap : キーと値の組み合わせデータ
'*  備考        : 無し
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asReDisplay_Pattern(vDataMap) {
	// 明細Divをクリア
	$("#divMeisai").html("");
	$("#divMeisai").hide();
	// ajaxWait画像を表示
	afAjaxWaitShow()
	// Ajax実行
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	asDebugShowMap(vDataMap);
	$("#divMeisai").load
		(  "../tmfj00/meisai_ajax_search.asp"
		  , vDataMap
		  , function(text, status) {asReDisplay_Pattern_CallBack(text, status);}
		);
}
function asReDisplay_Pattern_CallBack(text, status) {
	// セッション切れチェック
	if (!csSessionCheck_Ajax(text)) {return;}
	
	// 処理結果確認
	if (status == "success") {
		switch (text) {
		case 'err':	// エラー
			afShowMessage("<%= MSG_ERR001%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		case 'data_none':	// 検索データ無し
			afShowMessage("<%= MSG_INF007%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		case 'kousin':	// 検索データ無し
			afShowMessage("<%= MSG_INF003%>");
			$("img[name=imgCmdUpdate]").css("display", "none");
			break;
		default:	// 正常終了
			// 明細Divを表示化
			$("#divMeisai").show();
			break;
		}
	} else {
		// ajaxエラー
		afShowMessage("<%= MSG_ERR001%>");
		<%If apblnConst_DebugMode Then%>
		// エラー内容をHTML表示
		$("#divMeisai").html(text);
		$("#divMeisai").show();
		<%End If%>
	}
	// ajaxWait画面非表示化
	afAjaxWaitHide();
}

<%
'************************************************************************
'*	Javascript関数名: afGetYoubi
'*	機能概要		: 曜日名表示(更新日)
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function afGetYoubi() {
	cfSetWeekdayName_ById("idFromYear","idFromMonth","idFromDay","idFromYoubi");
	return true;
}

<%
'************************************************************************
'*	JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*	機能概要    : 食材コード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
	var xMenuCodeShiteiMethod = $("input[name=rdoShokuzai]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "0":
	case "2":

		$("#txtSyokuzaiCode_To").attr("disabled", "disabled");
		$("#txtSyokuzaiCode_To").addClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');
	
		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		
		
		break;
		
	//【範囲指定】
	case "3": 

		$("#txtSyokuzaiCode_To").removeAttr("disabled");
		$("#txtSyokuzaiCode_To").removeClass("txtDisabled");
		$("#txtSyokuzaiCode_To").val('');

		$("#txtSyokuzaiCode_From").show();
		$("#txtSyokuzaiCode").hide();
		break;
		
	//【複数指定】
	case "1": 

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
'*	Javascript関数名: asjClearSubWin
'*	機能概要		: 入力リセット押下時の処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.8.29 新規作成 by安田
'************************************************************************
%>
function asjClearSubWin() {
	
	<%' 検索条件をクリア %>
	frmKensaku.reset();
	
	asjLoadCookie();
	
	afGetYoubi();
	$("#idDaiBunruiSelector").val(0);
	$("#idChuBunruiSelector").val(0);
	$("#idShiiresakiSelector").val(0);

	frmKensaku.rdoShokuzai[0].click();
}


// ==========================================
// 機能概要: 画面に表示されている値の取得
// ==========================================
function afGamenSyutoku(xstrCheckDataList,xstrCheckDataList2){
		var xItem;
		var xResult;

		
    for (var xIdx = 0 ;xIdx <= ($("#hidnDetailListCnt").val()); xIdx++){ 
		xItem = $("#hidSyokuzai_Code_" + xIdx).val(); //食材CD
		xstrCheckDataList.push(xItem); 
		
		xResult =  $("input[name=rdoRosuKanri_" + xIdx +"]:checked").val();  //ロス管理
			xstrCheckDataList2.push(xResult); 
	}

}


// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================
function asjLoadCookie(){
var xValue;

	//表示件数
	xValue = csGetCookie("tmfj00Hyouji");
	if (xValue == "" || xValue == "undefined") {
		xValue = "15";
	}
	$("#sel_MaxCount").val(xValue);
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================
function asjSetCookie(){

	csSetCookie("tmfj00Hyouji", $("#sel_MaxCount").val());	//表示件数
}
// -->
</script>
<%
End Sub
%>

