<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 明細部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>

<%
Sub asJavaScript_MeisaiJoken()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_MeisaiJoken()
'*  機能概要　　: 明細画面(条件SELECT取得時)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'*  　　　　　　: Rev 24.11.22 V2A9-1014 小口現金管理機能のインボイス対応（s-1301） by 伊藤
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//検索条件引継項目をセットしておく
	document.frmCommon.hidKenDateFrom.value = '<%=apstrDateFrom%>';
	document.frmCommon.hidKenDateTo.value   = '<%=apstrDateTo%>';
	document.frmCommon.hidKenKigyoCd.value  = '<%=apstrSelKigyoCd%>';
	document.frmCommon.hidKenTenpoIdx.value = '<%=apstrSelTenpoIdx%>';
	document.frmCommon.hidKenName.value     = '<%=apstrKounyuNm%>';
	document.frmCommon.hidKenNumFrom.value  = '<%=apstrDenpyoNumFrom%>';
	document.frmCommon.hidKenNumTo.value    = '<%=apstrDenpyoNumTo%>';
	document.frmCommon.hidKenKakunin.value  = '<%=apstrKakunin%>';
	document.frmCommon.hidKenJigyosha.value  = '<%=apstrJigyosha%>';

	//選択した店舗データで明細を取得
	asExecuteMeisaiData('<%= P_CON_PHASE_MEISAI %>', false);

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑

//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓


	//店舗名変更時
	$("#selTenpo_meisai").change(function () {
		//選択した店舗データで明細を取得
		asExecuteMeisaiData('<%= P_CON_PHASE_MEISAI %>', true);
	}).bind('keyup keydown', function() {
		$("#selTenpo_meisai").change();
	});

	//前のデータボタン押下時
	$("#btnPrevData").click(function () {
		$('#selTenpo_meisai').get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex - 1;
		$('#selTenpo_meisai').change();
	});

	//次のデータボタン押下時
	$("#btnNextData").click(function () {
		$('#selTenpo_meisai').get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex + 1;
		$('#selTenpo_meisai').change();
	});

	//全データ出力ボタン押下時
	$("#btnPDFAll").click(function () {
		afOutputPDF('<%=P_CON_PHASE_PDFALL%>', false);
	});

	//選択データ出力ボタン押下時
	$("#btnPDFSELECT").click(function () {
		afOutputPDF('<%=P_CON_PHASE_PDFSELECT%>', true);
	});

	//データ出力ボタン押下時
	$("#btnPDFOutPut").click(function () {
		afOutputPDF('<%=P_CON_PHASE_PDFALL%>', false);
	});

//各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑

})


//明細画面の表示処理
function asExecuteMeisaiData(vPhase, vFlag){

	//入力チェック
	if (asCheck_Checkbox(vFlag)==false){return false;}

	//確定時メッセージ
	if (vPhase=='<%= P_CON_PHASE_KAKUTEI %>'){
		if (confirm(MSG_COMF015)==false){
			return false;
		}
	}

	var jTenpoCD
	if ($("#selTenpo_meisai").is(':visible')){
		//本部ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai option:selected").val();
	}else{
		//店舗ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai").val();
	}
	
	var jCsvKigyo  = '';
	var jCsvTenpo  = '';
	var jCsvDenpyo = '';
	var jCheckKbn  = '';
	var jChangeKbn = '';
	if ($('#hidCsvKigyoCode').length){jCsvKigyo  = $('#hidCsvKigyoCode').val()}
	if ($('#hidCsvTenpoCode').length){jCsvTenpo  = $('#hidCsvTenpoCode').val()}
	if ($('#hidCsvDenpyoNum').length){jCsvDenpyo = $('#hidCsvDenpyoNum').val()}
	if ($('#hidCheckKakunin').length){jCheckKbn = $('#hidCheckKakunin').val()}
	if ($('#hidChangeKubun').length) {jChangeKbn = $('#hidChangeKubun').val()}

	//コマンドボタン非表示
	$('.img_tff130').hide();
	//明細ボタン・セレクト使用不可
	asSetMeisaiButtonSelect_Disabled();

	//現在のフェーズをセット
	$('#idNowPhase').val(vPhase);

	//Ajax初期処理
	asExecute_Start();

	//Ajax処理
	$("#divMeisai_meisai").load("../tff130/meisai.asp"
		, {
		 processing      : vPhase
		,hidSessionId    : '<%= apstrSessionId %>'
		,hidCreateDate   : '<%= apstrCreateDate %>'
		,selMeisaiTenpo  : jTenpoCD
		,hidCsvKigyoCode : jCsvKigyo
		,hidCsvTenpoCode : jCsvTenpo
		,hidCsvDenpyoNum : jCsvDenpyo
		,hidCheckKakunin : jCheckKbn
		,hidChangeKubun  : jChangeKbn
		}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		}
	})
}


//明細ボタン・セレクト使用不可
function asSetMeisaiButtonSelect_Disabled(){

	//ボタン非表示
	$('#btnPrevData').css("visibility","hidden");
	$('#btnNextData').css("visibility","hidden");
	$('#btnPDFAll').css("visibility","hidden");
	$('#btnPDFSELECT').css("visibility","hidden");
	$('#btnPDFOutPut').css("visibility","hidden");
	//セレクト使用不可
	$('#selTenpo_meisai').attr('disabled','disabled');
}

//明細ボタン・セレクト表示制御
function asjControlButtondisplay(){
	var selTen = document.getElementById("selTenpo_meisai");
	var jSelTenMaxIdx;	//店舗セレクトMAXインデックス
	if ($("#selTenpo_meisai").is(':visible')){
		jSelTenMaxIdx = Number(selTen.length-1);
	}else{
		jSelTenMaxIdx = 0;
	}

	var jSelTenIdx;	//店舗セレクト選択インデックス
	if ($("#selTenpo_meisai").is(':visible')){
		jSelTenIdx = Number($("#selTenpo_meisai").get(0).selectedIndex);
	}else{
		jSelTenIdx = 0;
	}

	if ( jSelTenMaxIdx == 0 ){
		//複数データ無し
		$("#btnPrevData").css("visibility","hidden");
		$("#btnNextData").css("visibility","hidden");
		<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
 		$('#btnPrevData').hide();
 		$('#btnNextData').hide();
		<%	End If%>
 		//明細ボタン表示
 		$('#btnPDFAll').hide();
 		$('#btnPDFSELECT').hide();
		$('#btnPDFOutPut').css("visibility","visible");
	}else{
		//複数データ有り
		switch ( jSelTenIdx ){
		case 0:
			$("#btnPrevData").css("visibility","hidden");
			$("#btnNextData").css("visibility","visible");
			break;
		case jSelTenMaxIdx:
			$("#btnPrevData").css("visibility","visible");
			$("#btnNextData").css("visibility","hidden");
			break;
		default:
			$("#btnPrevData").css("visibility","visible");
			$("#btnNextData").css("visibility","visible");
			break;
		}
 		//明細ボタン表示
		$('#btnPDFAll').css("visibility","visible");
		$('#btnPDFSELECT').css("visibility","visible");
		$('#btnPDFOutPut').css("visibility","hidden");
	}

	//セレクト使用可
	$('#selTenpo_meisai').attr('disabled','');
}


//PDF出力処理
function afOutputPDF(vPhase, vSelectFlg){

	var jTenpoCD = '';
	if (vSelectFlg){
		if ($("#selTenpo_meisai").is(':visible')){
			jTenpoCD = $("#selTenpo_meisai option:selected").val()
		}else{
			jTenpoCD = $("#selTenpo_meisai").val()
		}
	}

	//コマンドボタン非表示
	$('.img_tff130').hide();
	//明細ボタン・セレクト使用不可
	asSetMeisaiButtonSelect_Disabled();

	//現在のフェーズをセット
	$('#idNowPhase').val(vPhase);

	//Ajax初期処理
	asExecute_Start();

	//Ajax処理
	$("#divMeisaiForPDF").load("../tff130/meisai.asp"
		, {
		processing		: vPhase
		,hidSessionId   : '<%= apstrSessionId %>'
		,hidCreateDate  : '<%= apstrCreateDate %>'
		,selMeisaiTenpo : jTenpoCD
		,KounyuDateText : EscapeSJIS($('#idtdKounyuDate').html().replace("<br>","").replace("<BR>",""))
		,hidPage		: csGetCookie('hidPage')
		,hidDate		: csGetCookie('hidDate')
		,hidTime		: csGetCookie('hidTime')
		}
	, function(text, status) {
		if (asExecute_CallBack(text, status)){
			//次へ前へボタン表示制御
			asjControlButtondisplay();
			//コマンドボタンの表示
			$('#imgInsert').show();
			$('#imgSearch').show();
			$('#imgPreview').show();
			$('#imgPdfBase').show();
			if (afCheck_MeisaiCheckIsAllDisabled()==false){
				$('#imgKakutei').show();
			}
		}
	})
}

//明細チェックボックスが全てdisabledかどうかチェック
function afCheck_MeisaiCheckIsAllDisabled(){

	var jFlag = false;

	if ($('input[name=chkKakunin]').length){
		//初めは、全てdisabledフラグ=trueに
		jFlag = true;
		$('input[name=chkKakunin]').each(function(i, elem){
			if (elem.disabled==false){
				//一つでも使用可能のチェックボックスが存在したら
				//全てdisabledフラグ=falseに
				jFlag = false;
			}
		})
	}else{
		//チェックが存在しない場合、全てdisabledと判断する
		jFlag = true;
	}
	return jFlag;
}

//-->
</script>
<%
End Sub
%>

<%
Sub asJavaScript_MeisaiMeisai()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_MeisaiMeisai()
'*  機能概要　　: 明細画面(明細画面取得時)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//次へ前へボタン表示制御
	asjControlButtondisplay();

	//コマンドボタンの表示
	$('#imgInsert').show();
	$('#imgSearch').show();
	$('#imgPreview').show();
	$('#imgPdfBase').show();
	if (afCheck_MeisaiCheckIsAllDisabled()==false){
		$('#imgKakutei').show();
	}

	//ジー・ザー時は企業名をセット
	$('#kigyoumei').html( $('#hidJokenKigyoName').val() );
	//現在残高をセット
	$('#meisaiZandaka').html('<%= FormatNumber(aplngZandaka, 0, -1, 0, -1) %>');
	$('#meisaiZandaka').css('color','black');
	if (Number('<%=aplngZandaka%>') < 0){
		$('#meisaiZandaka').css('color','red');
	}

	//変更フラグの値セット
	document.frmCommon.hidHenkouFlag.value = '<%=apstrMeisaiHenkouFlag%>';

	//明細項目を非表示にさせる(スマホのみ)
	$('.trDisabledSwitch > td').css('display','none');
	//DisabledSwitchボタンの表示非表示処理
	$('.disabledSwitchBtn').each(function(i, elem){
		var jIdName = elem.id;
		var jIdx = jIdName.replace("btnYajirushi_","");
		if ($('.trDisabledSwitch_' + jIdx).length){
			//明細が存在
		}else{
			//明細が存在しない
			elem.style.display = 'none';
		}
	})

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑

})

//伝票番号リンク押下時処理
function asClickDenpyouNumber(vIdx){

	//明細画面保持チェック
	if (asCheckMeisaiHenkou()==false){return false;}

	//伝票引継項目
	document.frmCommon.processing.value       = '<%= P_CON_PHASE_UPDATE %>';
	document.frmCommon.hidUpdKigyoCode.value  = $('#hidLinkKigyo_' + vIdx).val();
	document.frmCommon.hidUpdTenpoCode.value  = $('#hidLinkTenpo_' + vIdx).val();
	document.frmCommon.hidUpdDenpyoCode.value = $('#hidLinkDenpyoNum_' + vIdx).val();
	document.frmCommon.hidUpdKounyuDate.value = $('#hidLinkKounyuDate_' + vIdx).val();
	//明細条件引継項目
	var jTenpoCD
	if ($("#selTenpo_meisai").is(':visible')){
		//本部ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai option:selected").val();
	}else{
		//店舗ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai").val();
	}
	document.frmCommon.hidMeiSelectBox.value = jTenpoCD;
	//戻るボタン
	document.frmCommon.hidBackFlag.value = 'True';

	document.frmCommon.submit();
}


//明細情報表示処理(スマホのみ)
var openedIndex = ""
function asDisabledSwitch(vIdx){

	// 既に開いている食材詳細を閉じる
	if ((String(openedIndex) != "") && (openedIndex != vIdx)) {
		asDisabledSwitch(openedIndex);
	}

	if ($('.trDisabledSwitch_' + vIdx + ' > td').css('display')=='none'){
	//明細行表示
		$("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(0deg)");
		$('.trDisabledSwitch_' + vIdx + ' > td').css('display','');
		openedIndex = vIdx;
	}else{
	//明細行非表示
		$("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(-90deg)");
		$('.trDisabledSwitch_' + vIdx + ' > td').css('display','none');
		openedIndex = "";
	}
	return false;
}

//-->
</script>
<%
End Sub
%>