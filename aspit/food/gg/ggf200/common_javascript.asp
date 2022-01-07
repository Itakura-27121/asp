<!-- javascript.asp -->
<%
'************************************************************************
'*  ファイル名　　: javascript.asp
'*  機能概要　　　: 共通javascript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.9.8 新規作成 by 神田
'*				  : Rev 12.11.7 新iOS対応 by 高木
'*                : Rev 20.1.22  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<%
Sub asKensakuJavaScript()
'************************************************************************
'*  関数名　　　: Sub asKensakuJavaScript() 
'*  機能概要　　: 検索部のJavascript
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.9.8 新規作成 by 神田
'*				: Rev 11.12.8 単価洗替え対応 by 酒匂
'*				: Rev 12.11.7 新iOS対応(ﾊﾞｸﾞ修正) by 高木
'*              : Rev 20.1.22  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<script Language="JavaScript">
<!--

var apKensakuBtnFlg = false;
var apDevice
<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
	apDevice = "SmartPhone"
<%Else%>
	apDevice = "Tablet"
<%End If%>

/************************
  検索部JavaScript
************************/

//読込処理
$(function(){

	//初期値設定
	afSetDefault();

	//企業Change処理
//	if (cfIsSingleSelectBox("idKigyoSelector") == true) {
	if ($("#idKigyoSelector").length) {
		$("#idKigyoSelector").trigger("change");
		
		$("#idKigyoSelector").change(function(){
		    ajSetTanaorosi();
		    afGetYoubi();
		})
	}

	//再検索ﾎﾞﾀﾝ押下時処理
	$("#idKensakuDispBtn").click(function(){
		cfOpenPopup('idKensakuArea', 140);			//-- 表示位置を調整（Android 4.0 対応）

		$(".PopupBackgroundWrapper").height($(document).height());
		$(".PopupBackgroundWrapperSecond").height($(document).height());
	})

	// 再検索ボタン押下させる
	if (document.frmSearch){
		$("#idKensakuDispBtn").click();
	}

	//画面向き変更処理
	window.onorientationchange = function() {
		//位置を真ん中に
		asSetMiddle('Ajax_divWait');
	};

    // 店舗検索ボタン押下時処理
    $(".TenpoSearchAreaOpener").click(function(){
		asSetLayerScroll('idTenpoSearchArea');
    })

})

//終了確認
function askEnd()
{
	//プログラム終了確認
	<% csAskEnd "棚卸入力" %>
	return true;
}

//棚卸日の曜日取得
function afGetYoubi()
{
	if (document.frmSearch){
		<% csGetDayname "document.frmSearch.selYear", _
						"document.frmSearch.selMonth", _
						"document.frmSearch.selDay","lblYoubi" %>
	}
	return true;
}

//棚卸日の設定
function ajSetTanaorosi()
{
	if ($("input[name=hidDefY]").length > 1){
		document.frmSearch.selYear.value  = document.frmSearch.hidDefY[document.frmSearch.selKigyo.selectedIndex].value;
		document.frmSearch.selMonth.value = document.frmSearch.hidDefM[document.frmSearch.selKigyo.selectedIndex].value;
		document.frmSearch.selDay.value   = document.frmSearch.hidDefD[document.frmSearch.selKigyo.selectedIndex].value;
	}else{
		document.frmSearch.selYear.value  = document.frmSearch.hidDefY.value;
		document.frmSearch.selMonth.value = document.frmSearch.hidDefM.value;
		document.frmSearch.selDay.value   = document.frmSearch.hidDefD.value;
	}
}

//デフォルト表示順設定(Cookie取得)
function asSetKensu()
{
	if (document.frmSearch){
		var jchkNo
		jchkNo = csGetCookie("DefaultKensu");
		if (jchkNo==""){jchkNo=10}
		document.frmSearch.selKensu.value=jchkNo;
	}
}

//表示件数セット(Cookie保存)
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}

//初期値設定
function afSetDefault()
{
	afGetYoubi();
	asSetKensu();
	if ($("#idKigyoSelector").length){
		$("#idKigyoSelector").change();
	}
}

//入力ﾁｪｯｸ
function afErrorChk()
{
	if (apDevice == "Tablet"){
		//編集中の場合、編集内容を破棄するか確認
		if (document.frmSearch.hidUpFlg.value == "1"){
			if (confirm("変更された内容が無効になります。よろしいですか？")==false){
				return false;
			}
		}
	}

	//棚卸日の妥当性チェック
	if (document.frmSearch.selYear.value == '0000'){
		alert("日付の設定が誤っています");
		if(parent.fraCommand.afIsEnabled(document.frmSearch.selYear)){
			document.frmSearch.selYear.focus();
		}
		return false;
	}
	if (asChkDate(document.frmSearch.selYear,document.frmSearch.selMonth,document.frmSearch.selDay)==false){return false;}

var apstrDate = document.frmSearch.selYear.value + "/" + document.frmSearch.selMonth.value;
	apstrDate = apstrDate + "/" + frmSearch.selDay.value;

	//未来日付は指定できない
	if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
		alert("未来日付は指定できません");
		return false;
	}
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//検索実行
function afSearch(vFlg)
{
	//入力ﾁｪｯｸ
	if (afErrorChk() == false){return false;}

	//表示件数セット(Cookie保存)
	asSetDispCnt(document.frmSearch.selKensu.value);

	//値設定
	document.frmSearch.hidUpFlg.value=0;
	document.frmSearch.hidTankaUpdFlg.value=vFlg;

	//検索ﾚｲﾔｰ閉じる
	$("#idImgClose").click();

	if (apDevice == "Tablet"){
	//Tablet
		//検索ﾌﾗｸﾞを立てる
		apKensakuBtnFlg = true;

		//Ajaxで検索結果を表示
		asAjaxKensakuLoad();
	
		//検索ﾌﾗｸﾞをﾘｾｯﾄ
		apKensakuBtnFlg = false;
	}else{
	//SmartPhone
		//Submit処理
		document.frmSearch.submit();
	}
}

//Ajax Load処理
function asAjaxKensakuLoad()
{
	//Ajax設定・開始処理
	asStartAjax();

	var jUrl
	if (apDevice == 'Tablet'){
		jUrl = "../ggf200/meisai_tablet.asp"
	}else{
		jUrl = "../ggf200/meisai_smartphone.asp"
	}

	 //Ajax処理
	 $("#divMain").load(jUrl
	, {
	 selKigyo           : $("[name=selKigyo]").val()						//企業
	,selTenpo           : $("[name=selTenpo]").val()						//店舗
	,selBumon           : $("select[name=selBumon]").val()					//部門
	,selBunrui          : $("select[name=selBunrui]").val()					//発注分類
	,selDaiBunrui       : $("select[name=selDaiBunrui]").val()				//大分類
	,selChuBunrui       : $("select[name=selChuBunrui]").val()				//中分類
	,selKensu           : $("select[name=selKensu]").val()					//表示件数
	,radKensakuJyouken  : $("input[name=radKensakuJyouken]:checked").val()	//表示順
	,radKensakuJyouken2 : $("input[name=radKensakuJyouken2]:checked").val()	//出力条件
	,selYear            : $("select[name=selYear]").val()					//棚卸実施日(年)
	,selMonth           : $("select[name=selMonth]").val()					//棚卸実施日(月)
	,selDay             : $("select[name=selDay]").val()					//棚卸実施日(日)
	,radSyokuzaiCd      : '1'												//食材CD表示非表示(1:表示で固定)
	,hidKensakuHoukou   : 0													//検索方向(0で固定)
	,hidRcdNumber       : 0
	,hidUpFlg           : 0
	,hidTankaUpdFlg     : $("[name=hidTankaUpdFlg]").val()
	,selBunruiName      : EscapeSJIS($("select[name=selBunrui] option:selected").text())//発注分類名称
	}
	, function(text, status) {
	    asExecute_CallBack(text, status)
	})
}

// 明細から戻った場合の初期表示
function asSetBackDefaultValue(){

	if (document.frmSearch){
		if ($("input[name=hidBackradKensakuJyouken]").val()  != ''){$("input[name=radKensakuJyouken]")[$("input[name=hidBackradKensakuJyouken]").val()].checked=true;}
		if ($("input[name=hidBackradKensakuJyouken2]").val() != ''){$("input[name=radKensakuJyouken2]")[$("input[name=hidBackradKensakuJyouken2]").val()].checked=true;}
		if ($("input[name=hidBackselYear]").val()            != ''){$("select[name=selYear]").val($("input[name=hidBackselYear]").val())}
		if ($("input[name=hidBackselMonth]").val()           != ''){$("select[name=selMonth]").val($("input[name=hidBackselMonth]").val())}
		if ($("input[name=hidBackselDay]").val()             != ''){$("select[name=selDay]").val($("input[name=hidBackselDay]").val())}
	}
}

// selectﾘｾｯﾄ処理
function asReset(){

	$("input[name=radKensakuJyouken]")[0].checked=true;
	$("input[name=radKensakuJyouken2]")[2].checked=true;

	if ($("#idKigyoSelector").length){
		//先頭行を指定
		$("#idKigyoSelector option")[0].selected = true;
		$("#idKigyoSelector").change();
	}else{
		$("select[name=selYear]").val($("input[name=hidDefY]").val())
		$("select[name=selMonth]").val($("input[name=hidDefM]").val())
		$("select[name=selDay]").val($("input[name=hidDefD]").val())

		if (cfIsSelectBox("idTenpoSelector") == true){
			//先頭行を指定
			$("#idTenpoSelector option")[0].selected = true;
			$("#idTenpoSelector").change();
		}
		$("#idBumonSelector").val(0);
		$("#idHacchuBunruiSelector").val(0);
		if ($("#idDaiBunruiSelector").length){
			//先頭行を指定
			$("#idDaiBunruiSelector option")[0].selected = true;
			$("#idDaiBunruiSelector").change();
		}
		$("#idChuBunruiSelector").val(0);
	}
}

// ｶﾚﾝﾀﾞｰ・店舗検索ﾚｲﾔｰ表示位置ｾｯﾄ
// vObjectId:
function asSetLayerScroll(vObjectId){
var jheight
	jheight = $(window).scrollTop();
	jwidth = $(window).scrollLeft()
	$('html,body').animate({ scrollTop: jheight }, 'slow');
	$("#" + vObjectId).css("top", jheight);
}


/************************
  明細部JavaScript
************************/
var openedIndex = ""
//詳細disable制御
function disabledSwitch(vIdx)
{
    // 既に開いている食材詳細を閉じる
    if ((openedIndex != "") && (openedIndex != vIdx)) {
         disabledSwitch(openedIndex);
    }
    if ($("#divDenpyou_" + vIdx).css("display") == "none")
    {
        $("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(0deg)");
        $("#divDenpyou_" + vIdx).css("display", "block");
        openedIndex = vIdx;
    }else{
        $("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(-90deg)");
        $("#divDenpyou_" + vIdx).css("display", "none");
        openedIndex = "";
    }
}

//次のﾃﾞｰﾀ・前のﾃﾞｰﾀｸﾘｯｸ時処理
function afMeisaiNextPage(vFlg)
{
	//入力ﾁｪｯｸ
	if (afInputChk() == false){return false;}

	//検索方向をｾｯﾄ
	$("input[name=hidKensakuHoukou]").val(vFlg);

	if (apDevice == "Tablet"){
	//Tablet
		//検索ﾌﾗｸﾞを立てる
		apKensakuBtnFlg = true;

		//再読込
		asAjaxMeisaiLoad();

		//検索ﾌﾗｸﾞをﾘｾｯﾄ
		apKensakuBtnFlg = false;
	}else{
	//SmartPhone
		//Submit処理
		document.frmMeisai.submit();
	}
}

//入力ﾁｪｯｸ処理
function afInputChk()
{
var jFoodCound = $("input[name=hidFoodCnt]").val();
var jIdx

	for (jIdx=0;jIdx<=jFoodCound;jIdx++)
	{
		//棚卸数チェック
		if(asCngTanaoroshiSuu(jIdx,true)==false){return false;};
	}
	return true;
}

//更新処理
function afUpdateLoad()
{
	//入力ﾁｪｯｸ
	if (afInputChk() == false){return false;}
	//更新確認
	if ($("input[name=hidBunruiBetsuKbn]").val() == 1 && $("input[name=hidTankaUpdFlg]").val() == "1"){
		if (confirm("現在検索されている食材については、 \n指定した発注分類以外での入力も最新単価に更新されます。\n更新しますか？")== false){return;}
	}else{
		<% csAskEdit "document.getElementsByName('txtTanaoroshiSuu0')[0]" %>
	}
	//更新
	$("input[name=hidKensakuHoukou]").val('');
	$("input[name=hidUpFlg]").val(2);

	if (apDevice == "Tablet"){
	//Tablet
		//検索ﾌﾗｸﾞを立てる
		apKensakuBtnFlg = true;

		//再読込
		asAjaxMeisaiLoad();

		//検索ﾌﾗｸﾞをﾘｾｯﾄ
		apKensakuBtnFlg = false;
	}else{
	//SmartPhone
		//Submit処理
		document.frmMeisai.submit();
	}
}

// 確認ﾒｯｾｰｼﾞ
function afKakuninInformation(){

	//編集中の場合、編集内容を破棄するか確認
	if ($("input[name=hidUpFlg]").length){
		if ($("input[name=hidUpFlg]").val() == "1"){
			if (confirm("変更された内容が無効になります。よろしいですか？")==false){
				return false;
			}
		}
	}
}



/******************************
  検索・明細　共通JavaScript
*******************************/

//Ajax設定処理
function asStartAjax()
{
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	// Ajax開始処理
	$("#divMain").ajaxStart(function(){

		//検索ﾌﾗｸﾞが立っている時のみ
		if (apKensakuBtnFlg == true){
			//画面を非表示
			$("#divMeisaiHeader").hide();
			$("#tblBtnHeader").css("visibility","hidden");
			$("#divMeisaiFooter").hide();

			//ﾎﾞﾀﾝを非表示
			$("#idUpdateBtn").hide();

			//画面htmlのﾘｾｯﾄ
			$("#divMain").html('');

			// Wait画像表示
			$("#Ajax_divWait").show();
		}
	});
}

//Ajax終了処理
function asExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();

	//ﾎﾞﾀﾝ表示
	$("#tblBtnHeader").css("visibility","");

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
		return false;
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
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMain").html(jHtml);
	$("#footer").html('');
}

//Objectを真ん中に配置する
function asSetMiddle(vIdName){

	var jWinWidth;
	var jWinHeight;
	var jImgWidth;
	var jImgHeight;
	var jWidth;
	var jHeight;

	if($("#"+ vIdName).length == 0){
		//存在しない場合は処理終了
		return;
	}

	//ｳｨﾝﾄﾞｳｻｲｽﾞ取得
	jWinWidth  = $(window).width();
	jWinHeight = $(window).height();
	
	//Objectｻｲｽﾞ取得
	jImgWidth  = $("#" + vIdName).width();
	jImgHeight = $("#" + vIdName).height();

	//位置の設定
	jWidth  = (jWinWidth - jImgWidth) / 2;
	jHeight = (jWinHeight - jImgHeight) / 2;

	//ｺﾏﾝﾄﾞ部のwidth設定
	$("#" + vIdName).css("left",jWidth);
	$("#" + vIdName).css("top",jHeight)
}


-->
</script>
<%
End Sub
%>
