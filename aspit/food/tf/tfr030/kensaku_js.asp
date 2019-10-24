<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名   : kensaku_js.asp
'*  機能概要     : 検索部・コマンド部用JavaScript
'*  備考         :
'*  更新履歴     : Rev 13.4.23 新規作成 by 江崎
'*               : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'*               : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名     : Sub asCreateJavascriptForSearch() 
'*  機能概要   : 検索部用JavaScript関数
'*  備考       :
'*  更新履歴   : Rev 13.4.23 新規作成 by 江崎
'*             : Rev 15.10.30 No.15_063 検索条件『各比率計算対象』の追加 by 末永
'*             : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {
    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    
		    //企業ｾﾚｸﾄを表示する
			if ($("#idKigyoSelector").length > 0){
				$("#idKigyoSelector").css("display","");
			}

		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
})

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgKensakuDisplay(jFlg){
	if (jFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(ﾌﾟﾚﾋﾞｭｰ)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPrevDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPreview").hide();
	}else{
		$("#imgPreview").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(帳票設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPdfSetDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPdfBase").hide();
	}else{
		$("#imgPdfBase").show();
	}
}


// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){

	// 入力チェックを実施
	if (!afInputCheck()){
		return false;
	}
	
	// 検索条件のｸｯｷｰ保存
	asjSetCookie();
	
	// 表示制御 - ボタン、検索条件エリアを非表示に
	asjSetImgKensakuDisplay(0);		// 検索実行ボタン
	asjSetImgPrevDisplay(0);		// プレビューボタン
	asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
	
	// 処理開始
	asjExecute(jBtnMode, 1);

 }
 
 
 /***
 * 機能概要:: 明細表示処理実行
 ***/
 function asjExecute(jBtnMode, jWkCreateFlg, jAddKigyo){
 
	// jBtnMode:1 ････ 検索実行(明細表示)
	// jBtnMode:2 ････ PDFプレビュー
	
	// jWkCreateFlg:0 ････ Wkを作成しない
	// jWkCreateFlg:1 ････ Wkを作成する 

	// jAddKigyo:0 ････ 検索条件に企業CDを含めない
	// jAddKigyo:1 ････ 検索条件に店舗CDを含める	
	
	var jWkCreateDate = '';		// ワーク作成日付
	var jWkKigyoCd = '';		// 企業CD

	// Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
	if(jWkCreateFlg == 0){
		jWkCreateDate = frmMeisai.hidWkCreateDate.value;
	}
	
	if(jAddKigyo == 1){
		jWkKigyoCd = document.frmMeisai.hidselMeisaiKigyo.value;
	}else{
		jWkKigyoCd = document.frmKensaku.selKigyoList.value;
	}

	//明細画面をｸﾘｱ
	// PDF出力 かつ Wk未作成時は明細をクリアしない
	if(jBtnMode != 2 || jWkCreateFlg != 0){
		$("#divMeisai").html('');
	}
	
	$("#divMeisaiForPDF").html('');
	
	// Wait画像表示
	$("#Ajax_divWait").show();
	
	jLoad = "#divMeisai";

	if(jBtnMode == 2 && jWkCreateFlg == 0){
		jLoad = "#divMeisaiForPDF";
	}

	//検索条件非表示
    $("#divKensaku").hide();

    csAspitLoad({
        selector   : jLoad
        ,name       : "asjExecute"
        ,url        : "../tfr030/crw.asp"
        ,data       : {
                        dispMode          : jBtnMode
			            , Taisho_Year		: document.frmKensaku.Taisho_Year.value
			            , Taisho_Month		: document.frmKensaku.Taisho_Month.value
			            , Taisho_Day		: document.frmKensaku.Taisho_Day.value
			            , KensakuJoken		: $("input[name=rdoKensakuJoken]:checked").val()
			            , KeihiHyoujiKbn	: $("input[name=rdoKeihiHyoujiKbn]:checked").val()
			            , JinkenhiHyoujiKbn	: $("input[name=rdoJinkenhiHyoujiKbn]:checked").val()
			            , KingakuKbn		: frmKensaku.hidKingakuKbn.value
			            , Koutuuhi			: $("input[name=rdoKoutuuhi]:checked").val()
			            , CountMoney		: $("input[name=rdoCountMoney]:checked").val()
			            , FurikaeHyoji		: frmKensaku.hidFurikaeKbn.value
                        , Hiritsu           : $("input[name=rdoHiritsu]:checked").val()
			            , SelTenpo			: document.frmKensaku.hidSelTenpo.value
			            , SelKigyo			: jWkKigyoCd
			            , FcKbn 			: document.frmKensaku.hidFcKbn.value
			            , wkCreateDate      : jWkCreateDate
			            , WkCreateFlg       : jWkCreateFlg
			            , hidPage			: document.frmKensaku.hidPage.value
			            , hidDate			: document.frmKensaku.hidDate.value
			            , hidTime			: document.frmKensaku.hidTime.value
                    }
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ﾀｲﾑｱｳﾄ
            asjSetTimeOutHtml();
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();

            //ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
            asjSetImgKensakuDisplay(1);  // 検索実行ボタン
            asjSetImgPrevDisplay(1);	 // プレビューボタン
            asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
        }
    });
    
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<font color="red"><strong><% =MSG_ERR057%></strong></font>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}

// ==========================================
// 機能概要: 検索条件のCookie保存
// ==========================================

function asjSetCookie(){
	
	// 検索条件Cookie保存用hidden項目への値セット
	csSetCookie("tfr030KensakuJoken",$("input[name=rdoKensakuJoken]:checked").val());
	csSetCookie("tfr030KeihiHyoujiKbn",$("input[name=rdoKeihiHyoujiKbn]:checked").val());
	csSetCookie("tfr030JinkenhiHyoujiKbn",$("input[name=rdoJinkenhiHyoujiKbn]:checked").val());
	csSetCookie("tfr030KingakuKbn",frmKensaku.hidKingakuKbn.value);
	csSetCookie("tfr030Koutuuhi",$("input[name=rdoKoutuuhi]:checked").val());
	csSetCookie("tfr030CountMoney",$("input[name=rdoCountMoney]:checked").val());
	csSetCookie("tfr030FurikaeHyoji",frmKensaku.hidFurikaeKbn.value);
	csSetCookie("tfr030Hiritsu",$("input[name=rdoHiritsu]:checked").val());
	

	// PDF出力設定(Cookie値より取得)
	frmKensaku.hidPage.value = csGetCookie('hidPage');
	frmKensaku.hidDate.value = csGetCookie('hidDate');
	frmKensaku.hidTime.value = csGetCookie('hidTime');

}

// ==========================================
// 機能概要: 検索条件Cookie読込
// ==========================================

function asjLoadCookie(){
var xValue;
	

	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
	
	// 検索条件
	xValue = csGetCookie("tfr030KensakuJoken");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoKensakuJoken]").val([xValue]);
	
	// 経費表示区分
	xValue = csGetCookie("tfr030KeihiHyoujiKbn");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoKeihiHyoujiKbn]").val([xValue]);
	
	// 人件費表示区分
	xValue = csGetCookie("tfr030JinkenhiHyoujiKbn");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoJinkenhiHyoujiKbn]").val([xValue]);
	
	// 金額表示区分
	if (frmKensaku.hidKingakuKbnDisp.value == "1") {
		xValue = csGetCookie("tfr030KingakuKbn");
		if (xValue == "") {
			if (frmKensaku.hidKingakuKbn.value == "") {
				xValue = "0";
			} else {
				xValue = frmKensaku.hidKingakuKbn.value;
			}
		}
		$("input[name=rdoKingakuKbn]").val([xValue]);
		$("input[name=hidKingakuKbn]").val([xValue]);
	}
	
	// 交通費表示
	xValue = csGetCookie("tfr030Koutuuhi");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoKoutuuhi]").val([xValue]);
	
	// カウント金額
	xValue = csGetCookie("tfr030CountMoney");
	if (xValue == "") {
		xValue = "0";
	}
	$("input[name=rdoCountMoney]").val([xValue]);

    // 社内間振替金額
	if (frmKensaku.hidFurikaeKbn.value != -1) {
	    xValue = csGetCookie("tfr030FurikaeHyoji");
	    if (xValue == "" || xValue == "-1") {
	          xValue = "0";
	    }
	    $("input[name=rdoFurikae]").val([xValue]);
	    frmKensaku.rdoFurikae[xValue].click();
	}

    // 各比率計算対象
	xValue = csGetCookie("tfr030Hiritsu");
	if (xValue == "") {
	    xValue = "0";
	}
	$("input[name=rdoHiritsu]").val([xValue]);

}


// ==========================================
// 機能概要: 入力チェック
// ==========================================
//入力チェック(プレビューボタン押下時)
function afInputCheck()
{
<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncIsNumeric %>     //数値チェック

var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;
var xDate;

	
	//管理者の場合の年のチェック
	if (document.frmKensaku.Taisho_Year.value < J_MIN_YEAR){
		document.frmKensaku.Taisho_Year.focus();
		alert(MSG_ERR012);
		return false;
	}

	if (J_MAX_YEAR < document.frmKensaku.Taisho_Year.value){
		document.frmKensaku.Taisho_Year.focus();
		alert(MSG_ERR012);
		return false;
	}
	

	//年の入力チェック
	if (!csFuncIsBlank(document.frmKensaku.Taisho_Year, '年月')){ return false; }
	
	//全角文字から半角文字へ変換
	csFuncToHankaku(document.frmKensaku.Taisho_Year);
	
	//年の数値チェック
	if (!csFuncIsNumeric(document.frmKensaku.Taisho_Year, '年月')){ return false; }	

	//対象年月日妥当チェック
	<% csChkDate "frmKensaku.Taisho_Year", "frmKensaku.Taisho_Month", "frmKensaku.Taisho_Day" %>

	xDate = document.frmKensaku.Taisho_Year.value + '/' + document.frmKensaku.Taisho_Month.value + '/' + document.frmKensaku.Taisho_Day.value;
	if (document.frmKensaku.hidDay.value < xDate){
		alert("未来日付は指定できません");
		return false;
	}
	
	return true;
}


// ==========================================
// 機能概要: Body onload時処理
// ==========================================
function asjOnLoad(vErrCd)
{
	// 初期表示にエラーが発生している場合、
	// コマンドボタンや出力条件指定ボタンを非表示にする
	
	if (vErrCd != 0) {
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝ表示制御
		asjSetImgKensakuDisplay(0);
		asjSetImgPrevDisplay(0);
		asjSetImgPdfSetDisplay(0);
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();
		
	}else{
	
		//クッキー値の呼び出し
		asjLoadCookie();
		
		afGetYoubi();
	}
}

// ==========================================
// 機能概要: 曜日設定
// ==========================================
function afGetYoubi() {
	<% csGetDayname "document.frmKensaku.Taisho_Year", _
					"document.frmKensaku.Taisho_Month", _
					"document.frmKensaku.Taisho_Day","idYoubi" %>
}


// ==========================================
// 機能概要: 金額表示区分ラジオボタン選択値設定
// ==========================================
function asSetKingakuKbn(apValue)
{
	document.frmKensaku.hidKingakuKbn.value = apValue;
}

// ==========================================
// 機能概要: 社内間振替金額ラジオボタン選択値設定
// ==========================================
function asSetFurikaeKbn(apValue)

    {
        document.frmKensaku.hidFurikaeKbn.value = apValue;
    }
-->
</script>
<%
End Sub
%>

