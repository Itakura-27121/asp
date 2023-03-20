<!-- default_js.asp -->
<%
'************************************************************************
'*	ファイル名		: default_js.asp
'*	機能概要		: 店舗別日次予実表：JavaScript定義asp
'*	備考			: 旧：common_js.asp、command_js.asp、kensaku_js.asp、title_js.aspを集約
'*					: 以下は変数依存が大きいため元aspに残存させる
'*					: （本来はhidden項目などを経由すればこちらへ移行できる）
'*					: ・kensaku.aspに残存
'*					:   →asDateInnerHtml()：対象期間HTML作成関数
'*					: ・crw.aspに残存
'*					:   →検索結果画面の初期処理（ボタン押下時処理含む）
'*					:   →asjGetMeisai()：明細ﾛｰﾄﾞ処理
'*					:   →asSetCookieForDrillDown()：DrillDown用Cookie保存
'*					:   →検索結果画面の色付け処理
'*					: ・error.aspに残存
'*					:   →エラー画面の初期処理
'*					: 旧：common_js.asp、command_js.asp、kensaku_js.asp、title_js.aspを集約
'*	更新履歴		: Rev 13.1.24  No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'*                  : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161) by 川上
'************************************************************************


Sub asTar280JavaScript()
'************************************************************************
'*	関数名		: Sub asTar280JavaScript
'*	機能概要	: JavaScript作成
'*	引数		: 無し
'*	更新履歴	: Rev 13.1.24  No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
	Call asOnloadJavaScript()
	Call asCommandJavaScript()
	Call asCommonJavaScript()
	Call asKensakuJavaScript()
	Call asTitleJavaScript()
End Sub

Sub asOnloadJavaScript()
'************************************************************************
'*	関数名		: Sub asOnloadJavaScript
'*	機能概要	: 画面ロード時のJavaScript作成
'*	引数		: 無し
'*	更新履歴	: Rev 13.1.24  No.12_043 虎コーポレーション 新規作成 by 吉村
'*              : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
%>
<script Language="JavaScript">
<!--
/** 画面ロード時 **/
var apKikanFrom;
var apKikanTo;

$(function () {
    <%'DateObject取得' %>
    apKikanFrom = cfCreateDateObj('idDateRangeFrom', '対象期間(From)', '', '<%=cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>', '<%=cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>');
	apKikanTo = cfCreateDateObj('idDateRangeTo', '対象期間(To)', '', '<%=cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>', '<%=cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>');
	
	<%'旧command_js.asp部%>

    //詳細分析非表示
    $("#imgDetail").hide();

    //------------------------------------------------
    // 検索実行押下時処理
    //------------------------------------------------
    $("#imgSearch").click(function () {

		if ($("input[name=nextSearchExecuteFlg]").val() != 1){
			//画面遷移でない場合
			//引継明細店舗CDをﾘｾｯﾄ
			$("input[name=selMeisaiTenpo]").val('');
		}

		asjload("#divMeisai_jouken",<%= P_CON_PHASE_SEARCH %>);

    });

    //------------------------------------------------
    // プレビュー押下時処理
    //------------------------------------------------
    $("#imgPreview").click(function () {
		asjload("#divMeisaiForPDF",<%= P_CON_PHASE_PREVIEW %>);
    });
    
    
	<%'旧kensaku_js.asp部%>
	//--- 各ﾗｼﾞｵﾎﾞﾀﾝｸﾘｯｸ時処理 ----------------------
	
	$("input[name=rdoPrintType]").click(function () {
		asDateInnerHtml();
	});
	
	$("input[name=rdoKikan]").click(function () {
		asOnChangeKikanRadio();
	});
	
	$("input[name=rdoDay]").click(function () {
		asOutputChkInnerHtml();
	});
	
	//--- カレンダー処理 ----------------------
    $("#DateRangeFrom_Calender").click(function () {
		apKikanFrom.showCalendar();
	});
    $("#DateRangeTo_Calender").click(function () {
		apKikanTo.showCalendar();
	});
	<%'カレンダーの設定 '%>
	$("#idDateRangeFrom_Y, #idDateRangeFrom_M, #idDateRangeFrom_D").change(apKikanFrom.setWeekName);
	$("#idDateRangeTo_Y, #idDateRangeTo_M, #idDateRangeTo_D").change(apKikanTo.setWeekName);


	//--- 読込時処理 --------------------------------

	if ($("input[name=nextSearchExecuteFlg]").val() != 1){
	//メニューから遷移した場合

		asDateInnerHtml();
		asOutputChkInnerHtml();

		asLoadCookieData();

		asDateInnerHtml();
		asOutputChkInnerHtml();
		asOnChangeKikanRadio();
		
		apKikanFrom.setWeekName();
		apKikanTo.setWeekName();

		//企業ｾﾚｸﾄを表示する
		if ($("#idKigyoSelector").length > 0){
			$("#idKigyoSelector").css("display","");
		}
		//店舗ｾﾚｸﾄを表示する
		if ($("#idTenpoSelector").length > 0){
			$("#idTenpoSelector").css("display","");
		}

    }else{
	//画面遷移してきた場合は、遷移Cookieをｾｯﾄ
		asSetDrillDownCookie();

		asDateInnerHtml();
		asOutputChkInnerHtml();
		asOnChangeKikanRadio();

		asSetDrillDownCookie();

		//検索実行処理
		$("#imgSearch").click();
    }
	
	<%'旧title_js.asp部%>
	//出力条件指定ﾎﾞﾀﾝｸﾘｯｸ時処理
	$("#imgSearchLayer").click(function () {
		$("#divKensaku").toggle()
		asSetSearchLayer();
	});
    
})


//-->
</script>
<%
End Sub

Sub asCommandJavaScript()
'************************************************************************
'*	関数名		: Sub asCommandJavaScript
'*	機能概要	: ｺﾏﾝﾄﾞ画面のJavaScript作成
'*	引数		: 無し
'*	更新履歴	: Rev 11.8.11  新規作成 by 神田
'*		        : Rev 13.1.24  crw.aspのasjControlButtondisplay()を移動＆改造 by 吉村
'*              : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
%>
<script Language="JavaScript">
<!--


//=================================================
// 検索処理
//=================================================
function asjload(vTarget,vPhase){

var jKigyoCd;
var jTenpoCd;
var jShuturyoku;
var jCheckRtio;
var jKingakuKbn;


	//企業CD・店舗CDのｾｯﾄ
	if ($("input[name=nextSearchExecuteFlg]").val() != 1){
		//画面遷移でない場合、入力ﾁｪｯｸ
		if (asChkKensaku(vPhase)==false){return false;}
		//企業CD・店舗CDをｾｯﾄ
		jKigyoCd = $("[name=selKigyo]").val();
		jTenpoCd = $("[name=selTenpo]").val();
	}else{
		//画面遷移時、ﾌﾗｸﾞをﾘｾｯﾄ
		$("input[name=nextSearchExecuteFlg]").val(0);
		//企業CD・店舗CDをｾｯﾄ
		jKigyoCd = $("input[name=hidCookieSelKigyo]").val();
		jTenpoCd = $("input[name=hidCookieSelTenpo]").val();
	}
	jTenpoCd = String(jTenpoCd);

	//出力内容のｾｯﾄ
	<%If Cstr(Session("wk_ComType")) <> CON_TENPO Then%>
		//店舗以外
		jShuturyoku = $("input[name=rdoShuturyoku]:checked").val();
	<%Else%>
		//店舗
		jShuturyoku = $("input[name=rdoShuturyoku]").val();
	<%End If%>

	//Cookie保存
	asSaveCookieData();

	 //ボタン非表示
	asDisplayProcessing(true,true,true);

	//対象年のｾｯﾄ
	var jSelYearFrom  = '';
	var jSelMonthFrom = '';
	if ( $("select[name=TaisyoYearFrom]").val() ) {jSelYearFrom  = $("select[name=TaisyoYearFrom]").val();}
	if ( $("input[name=TaisyoYearFrom]").val() )  {jSelYearFrom  = $("input[name=TaisyoYearFrom]").val();}
	if ( $("select[name=TaisyoMonthFrom]").val() ){jSelMonthFrom = $("select[name=TaisyoMonthFrom]").val();}
	
	//対象期間(From・To)のセット
	var jKikanFrom = cfGetDateByKey("idDateRangeFrom");
	var jKikanTo   = cfGetDateByKey("idDateRangeTo");

	if ($("input[name=chkOutputRatio]:checked").val()){
		jCheckRtio = $("input[name=chkOutputRatio]:checked").val();	
	}else{
		jCheckRtio = 0;
	}

	if ($("input[name=rdoKingakuKbn]:checked").val()){
		jKingakuKbn = $("input[name=rdoKingakuKbn]:checked").val();
	}else{
		jKingakuKbn = $("input[name=rdoKingakuKbn]").val();
	}
	
	//詳細分析ボタン表示判断ﾌﾗｸﾞをセット(対象期間：月度で検索実行時に表示)
	$("#hidDispDetailFlg").val(0);
	if (vPhase == <%= P_CON_PHASE_SEARCH %> && $("input[name=rdoKikan]:checked").val() == "<%=P_CON_KIKANSHITEI_GATSUDO %>"){
	    $("#hidDispDetailFlg").val(1)
	}

	 //Ajax処理
	 $(vTarget).load("../tar280/crw.asp"
	, {
	 processing      : vPhase
	,selKigyo        : jKigyoCd
	,selTenpo        : jTenpoCd
	,rdoPrintType    : $("input[name=rdoPrintType]:checked").val()	//出力種類(0:日次予実表(パターン1) , 2:日次予実表(パターン2) , 1:年間・月次予実表)
	,chkOutputRatio  : jCheckRtio								//出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
	,rdoDay          : $("input[name=rdoDay]:checked").val()	//前年対比(1:同日 2:同曜日)
	,rdoKikan        : $("input[name=rdoKikan]:checked").val()	//対象期間(1:月度 2:日付範囲指定)
	,TaisyoYearFrom  : jSelYearFrom								//対象年(年From)
	,TaisyoMonthFrom : jSelMonthFrom							//対象年(月From)
	,TaisyoKikanFrom : jKikanFrom                               //対象期間(From ※日付範囲指定時に使用)
	,TaisyoKikanTo   : jKikanTo                                 //対象期間(To ※日付範囲指定時に使用)
	,rdoUriage       : $("input[name=rdoUriage]:checked").val()	//表示条件(1:純売上(税込) , 2:純売上(税抜) , 3:総売上(税込) , 4:総売上(税抜) )
	,rdoWeekKbn      : $("input[name=rdoWeekKbn]:checked").val()//週計区分(0:週初日 , 1:月初)
	,rdoShuturyoku   : jShuturyoku								//出力内容(0:店舗明細 , 1:総合計 , 2:店舗明細+総合計)
	,hidShowKinKubun : ($("#rdoKingakuKbn_0").get(0) ? 1 : 0)	//金額表示区分の表示(0:非表示 , 1:表示)
	,rdoKingakuKbn   : jKingakuKbn								//金額表示区分(0:本部仕入金額 , 1:店舗仕入金額)
	,hidDefaultDate  : $("input[name=hidDefaultDate]").val()	//初期表示月(ｼｽﾃﾑ日付を含む年度)
	,selMeisaiTenpo  : $("input[name=selMeisaiTenpo]").val()
	,hidPage         : csGetCookie('hidPage')
	,hidDate         : csGetCookie('hidDate')
	,hidTime         : csGetCookie('hidTime')
	}
	, function(text, status) {
		asExecute_CallBack(text, status);
	})

}


//-->
</script>
<%
End Sub

Sub asCommonJavaScript()
'************************************************************************
'*  関数名　　　: Sub asCommonJavaScript()
'*  機能概要　　: 共通部のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.11 新規作成 by 神田
'*              : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
%>
<script Language="JavaScript">
<!--
//ボタン非表示
function asHideCommandButton(){
	$("#imgSearch").hide();
	$("#imgPreview").hide();
	$("#imgDetail").hide();
	$("#imgPdfBase").hide();
	$("#btnPDFAll").css("visibility", "hidden");
	$("#btnPDFSELECT").css("visibility", "hidden");
	$("#btnPrevData").css("visibility", "hidden");
	$("#btnNextData").css("visibility", "hidden");
	$("#selTenpo_meisai").css("visibility", "hidden");
}
//ボタン表示
function asShowCommandButton(vShowDetail){
	$("#imgSearch").show();
	$("#imgPreview").show();
	if (vShowDetail) {
		$("#imgDetail").show();
	}
	$("#imgPdfBase").show();
	$("#btnPDFAll").css("visibility", "visible");
	$("#btnPDFSELECT").css("visibility", "visible");
	$("#btnPrevData").css("visibility", "visible");
	$("#btnNextData").css("visibility", "visible");
	$("#selTenpo_meisai").css("visibility", "visible");
}

//画面非表示処理(Ajax開始処理)
function asDisplayProcessing(jHideMeisaiJouken,jHideMeisaimeisai){
	//ボタン非表示
	asHideCommandButton();
	
    //検索条件非表示
	$("#divKensaku").hide();
	asSetSearchLayer();

	$("#divMeisaiForPDF").html('');
	if (jHideMeisaiJouken){
		$("#divMeisai_jouken").html('');
	}
	if (jHideMeisaiJouken){
		$("#divMeisai_meisai").html('');
	}
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });
}

//Ajax終了処理
function asExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	//ボタン表示
	var xShowDetailBtnFlg = (status == "success" && $("#hidDispDetailFlg").val()=="1");
	asShowCommandButton(xShowDetailBtnFlg);
	asjControlButtondisplay();

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		<%	If apblnDebugMode Then %>
		alert(text.substring(text.length - 1000));
		<%	End If %>
		return false;
	}
}
//次へ前へボタン表示制御
function asjControlButtondisplay(){
	if ($("#selTenpo_meisai").get(0)) {
		switch ($("#selTenpo_meisai").get(0).selectedIndex){
		case 0:
			$("#btnPrevData").hide();
			$("#btnNextData").show();
			break;
		case $("#selTenpo_meisai").get(0).length-1:
			$("#btnPrevData").show();
			$("#btnNextData").hide();
			break;
		default:
			$("#btnPrevData").show();
			$("#btnNextData").show();
			break;
		}
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td class="forMessage" nowrap align="center">'
	jHtml = jHtml + '			処理がタイムアウトになりました<br>時間をおいて再度実行してください'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

//-->
</script>
<%
End Sub

Sub asKensakuJavaScript()
'************************************************************************
'*	関数名			: Sub asKensakuJavaScript()
'*	機能概要		: 検索画面のJavaScript作成
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.8.11  新規作成 by 神田
'*  				: Rev 13.1.24  No.12_043 虎コーポレーション 年度計算修正 by 吉村
'*                  : Rev 15.4.16  対象期間の日付範囲指定を追加  by 森川
'************************************************************************
%>
<script Language="JavaScript">
<!--


//出力内容のﾁｪｯｸﾎﾞｯｸｽ文言の内容変更処理
function asOutputChkInnerHtml(vZennenKbn) {
	if (vZennenKbn == undefined) {
		if ($("input[name=rdoPrintType]:checked").val()==1){
			vZennenKbn = 1;
		} else {
			vZennenKbn = $("input[name=rdoDay]:checked").val();
		}
	}
	if (vZennenKbn==1){
		$("#idOutputCheck").html('予算比(前年比)を昨日(前年同日)で算出する');
	}else{
		$("#idOutputCheck").html('予算比(前年比)を昨日(前年同曜日)で算出する');
	}
}

//対象期間のラジオボタン変更時処理
function asOnChangeKikanRadio(){
    var xDate;
    
    switch ($("input[name=rdoKikan]:checked").val()) {
        case "<%=P_CON_KIKANSHITEI_GATSUDO %>":
	        <%'月度指定時' %>
	        <%'対象期間の日付を初期値に戻す' %>
	        xDate = $("#hidDefaultDate").val();
	        $("#idToYear").val(xDate.substring(0, 4));
	        $("#idToMonth").val(xDate.substring(5, 7));
	        
	        <%'表示切替' %>
	        $(".DateRange").hide();
	        $("#idHyojiKikan").show();
	        break;
	    case "<%=P_CON_KIKANSHITEI_RANGE %>":
	        <%'日付範囲指定時' %>
	        <%'対象期間の日付を初期値に戻す' %>
	        xDate = $("#hidDefaultKikanFrom").val();
	        $("#idDateRangeFrom_Y").val(xDate.substring(0, 4));
	        $("#idDateRangeFrom_M").val(xDate.substring(5, 7));
	        $("#idDateRangeFrom_D").val(xDate.substring(8, 10));
	        
	        xDate = $("#hidDefaultKikanTo").val();
	        $("#idDateRangeTo_Y").val(xDate.substring(0, 4));
	        $("#idDateRangeTo_M").val(xDate.substring(5, 7));
	        $("#idDateRangeTo_D").val(xDate.substring(8, 10));
	        
	        apKikanFrom.setWeekName();
		    apKikanTo.setWeekName();
	        
	        
	        $("#idHyojiKikan").hide();
	        $(".DateRange").show();
	        break;
	}
}


//入力ﾘｾｯﾄ処理
function afKensakuReset(){

	asDateInnerHtml();
	asOutputChkInnerHtml();

	if ($("input[name=nextSearchExecuteFlg]").val() != 1){
	//メニューから遷移した場合
		asLoadCookieData();

		asDateInnerHtml();
		asOutputChkInnerHtml();
		asOnChangeKikanRadio();

	}else{
	//画面遷移してきた場合は、遷移Cookieをｾｯﾄ
		asSetDrillDownCookie();

		asDateInnerHtml();
		asOutputChkInnerHtml();
		asOnChangeKikanRadio();
			
		asSetDrillDownCookie();
	}
}

//検索項目入力ﾁｪｯｸ
function asChkKensaku(vPhase){
	
	//日付入力チェック(日付範囲指定時のみ)
	if ($("input[name=rdoKikan]:checked").val()=="<%=P_CON_KIKANSHITEI_RANGE %>") {
	    var $xFromY = $("#idDateRangeFrom_Y");
	    var $xFromM = $("#idDateRangeFrom_M");
	    var $xFromD = $("#idDateRangeFrom_D");
	    var $xToY = $("#idDateRangeTo_Y");
	    var $xToM = $("#idDateRangeTo_M");
	    var $xToD = $("#idDateRangeTo_D");
	    <%if apstrComType = CON_ASPIT Then %>
            <%'From年・数値チェック %>
	        if (!cfValidateIsNumeric_jQueryObj($xFromY)) {
	            return false;
	        }
	        <%'From年・範囲チェック %>
	        if (!cfValidateYearRange_jQueryObj($xFromY)) {
	            return false;
	        }
	        <%'To年・数値チェック %>
	        if (!cfValidateIsNumeric_jQueryObj($xToY)) {
	            return false;
	        }
	        <%'To年・範囲チェック %>
	        if (!cfValidateYearRange_jQueryObj($xToY)) {
	            return false;
	        }
	    <%End If %>
	    <%'From・妥当性チェック %>
	    if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
		    return false;
	    }
	    <%'To・妥当性チェック %>
	    if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
		    return false;
	    }
	    <%'日付大小チェック %>
	    if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
		    return false;
	    }
	    <%'FromTo範囲チェック(31日以内)' %>
	    var jTo;        //期間(To)の日付
	    var jTo_chk;    //期間(From)の31日後
	    jTo = new Date($xToY.val()*1, $xToM.val()*1-1, $xToD.val()*1);
	    jTo_chk = new Date($xFromY.val()*1, $xFromM.val()*1-1, $xFromD.val()*1+31);
	    if (jTo_chk <= jTo){
	        alert('対象期間は31日以内で入力してください');
	        csFocus($xFromY);
		    return false;
	    }
	}else{
	    //月度指定時→管理者の場合の年のﾁｪｯｸ
	    <%if apstrComType = CON_ASPIT Then %>
            <%'年・数値チェック %>
	        if (!cfValidateIsNumeric_jQueryObj($("#idToYear"))) {
	            return false;
	        }
	        <%'年・範囲チェック %>
	        if (!cfValidateYearRange_jQueryObj($("#idToYear"))) {
	            return false;
	        }
	    <%End If%>
	    
	}

	//店舗選択ﾁｪｯｸ
    if ($("#idTenpoSelector").is(':visible')){
		if ($("#idTenpoSelector").val() == null){
			alert("店舗名を選択してください");
			return false;
		}
	}

	return true;
}


//Cookie取得
function asLoadCookieData() {
var jValue;

	//出力種類
	jValue = csGetCookie('rdoPrintType');
	if (jValue==''){jValue = 0}
	$("#rdoPrintType_" + jValue).attr('checked', 'checked');

	//出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
	jValue = csGetCookie('idChkRatio');
	if (jValue==''){jValue = 1}
	if (jValue==1){
		$("#idChkRatio").attr('checked', 'checked');
	}else{
		$("#idChkRatio").attr('checked', '');
	}

	//週計区分
	jValue = csGetCookie('rdoWeekKbn');
	if (jValue==''){jValue = 1}
	$("#rdoWeekKbn_" + jValue).attr('checked', 'checked');

	//対象期間(月度・日付範囲)
	jValue = csGetCookie('rdoKikan');
	if (jValue==''){jValue = <%=P_CON_KIKANSHITEI_GATSUDO %>}
	$("#rdoKikan_" + jValue).attr('checked', 'checked');
	
	//前年対比(同日・同曜日)
	jValue = csGetCookie('rdoDay');
	if (jValue==''){jValue = 2}
	$("#rdoDay_" + jValue).attr('checked', 'checked');

	//表示条件(純売・総売)
	jValue = csGetCookie('rdoUriage');
	if (jValue==''){jValue = 1}
	$("#rdoUriage_" + jValue).attr('checked', 'checked');
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		jValue = csGetCookie('rdoShuturyoku');
		if (jValue==''){jValue = 2}
		$("#rdoShuturyoku_" + jValue).attr('checked', 'checked');
	}

	//金額表示区分
	if ($("input[name=rdoKingakuKbn]").is(':visible')){
		jValue = csGetCookie('rdoKingakuKbn');
		if (jValue==''){jValue = 0}
		$("#rdoKingakuKbn_" + jValue).attr('checked', 'checked');
	}
}

//Cookie保存
function asSaveCookieData() {

	//出力種類
	csSetCookie('rdoPrintType', $("input[name=rdoPrintType]:checked").val());

	//出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
	if ($("input[name=chkOutputRatio]:checked").val()){
		csSetCookie('idChkRatio', 1);
	}else{
		csSetCookie('idChkRatio', 0);
	}

	//週計区分
	csSetCookie('rdoWeekKbn', $("input[name=rdoWeekKbn]:checked").val());
    
    //対象期間(月度・日付範囲)
    csSetCookie('rdoKikan', $("input[name=rdoKikan]:checked").val());
    
	//前年対比(同日・同曜日)
	csSetCookie('rdoDay', $("input[name=rdoDay]:checked").val());

	//表示条件(純売・総売)
	csSetCookie('rdoUriage', $("input[name=rdoUriage]:checked").val());
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		csSetCookie('rdoShuturyoku', $("input[name=rdoShuturyoku]:checked").val());
	}
	
	//金額表示区分
	if ($("input[name=rdoKingakuKbn]").is(':visible')){
		csSetCookie('rdoKingakuKbn', $("input[name=rdoKingakuKbn]:checked").val());
	}
}

//画面遷移Cookie値設定(※初期表示・ﾘｾｯﾄ時使用)
function asSetDrillDownCookie(){

	//出力種類
	$("#rdoPrintType_" + $("input[name=hidCookieRdoPrintType]").val()).attr('checked', 'checked');

	//出力種類(ﾁｪｯｸﾎﾞｯｸｽ)
	if ($("input[name=hidCookieChkOutputRatio]").val()==1){
		$("#idChkRatio").attr('checked', 'checked');
	}else{
		$("#idChkRatio").attr('checked', '');
	}

	//週計区分
	$("#rdoWeekKbn_" + $("input[name=hidCookieRdoWeekKbn]").val()).attr('checked', 'checked');
    
    //対象期間(月度・日付範囲)
	$("#rdoKikan_" + $("input[name=hidCookieRdoKikan]").val()).attr('checked', 'checked');
    
	//前年対比(同日・同曜日)
	$("#rdoDay_" + $("input[name=hidCookieRdoDay]").val()).attr('checked', 'checked');

	//表示条件(純売・総売)
	$("#rdoUriage_" + $("input[name=hidCookieRdoUriage]").val()).attr('checked', 'checked');

	//対象期間
	$("[name=TaisyoYearFrom]").val( $("input[name=hidCookieYearFrom]").val() );
	$("select[name=TaisyoMonthFrom]").val( $("input[name=hidCookieMonthFrom]").val() );
	
	//出力内容
	if ($("input[name=rdoShuturyoku]").is(':visible')){
		$("#rdoShuturyoku_" + $("input[name=hidCookieRdoShuturyoku]").val()).attr('checked', 'checked');
	}

	//出力内容
	if ($("input[name=rdoKingakuKbn]").is(':visible')){
		$("#rdoKingakuKbn_" + $("input[name=hidCookieRdoKingakuKbn]").val()).attr('checked', 'checked');
	}
}

//-->
</script>
<%
End Sub

Sub asTitleJavaScript()
'************************************************************************
'*  関数名　　　: Sub asTitleJavaScript()
'*  機能概要　　: ﾀｲﾄﾙ画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 11.8.11 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--
function asSetSearchLayer(){

	if ($("#divKensaku").is(':visible')){
		$("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA %>");
		$("#imgSearchLayer").attr("alt","出力条件を非表示にします");
	}else{
		$("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA %>");
		$("#imgSearchLayer").attr("alt","出力条件を表示します");
	}
	
	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
	//店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}
}

//-->
</script>
<%
End Sub
%>
