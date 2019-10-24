<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 明細部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_MeisaiTenpo()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_MeisaiTenpo()
'*  機能概要　　: 明細画面(店舗セレクト取得時)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//検索部の氏名をセット
	$('#idJyugyoinName').html('<%= apstrJugyouinName %>');

	//従業員リストロード
	asGetJugyouinList();

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓

	//店舗名変更時
	$("#selTenpo_meisai").change(function () {
		//選択した店舗データを取得
		asGetJugyouinList();
	}).bind('keyup keydown', function() {
		$("#selTenpo_meisai").change();
	});

	//前のデータボタン押下時
	$("#btnPrevData").click(function () {
		if ($('#selJugyouin_meisai').get(0).selectedIndex == 0){
			$('#selTenpo_meisai').get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex - 1;
			$('#idhidPrevDataFlg').val('1');
			$('#selTenpo_meisai').change();
		}else{
			$('#selJugyouin_meisai').get(0).selectedIndex = $("#selJugyouin_meisai").get(0).selectedIndex - 1;
			$('#selJugyouin_meisai').change();
		}
	});

	//次のデータボタン押下時
	$("#btnNextData").click(function () {
		var selJu  = document.getElementById("selJugyouin_meisai");
		if ($('#selJugyouin_meisai').get(0).selectedIndex == Number(selJu.length-1)){
			$('#selTenpo_meisai').get(0).selectedIndex = $("#selTenpo_meisai").get(0).selectedIndex + 1;
			$('#selTenpo_meisai').change();
		}else{
			$('#selJugyouin_meisai').get(0).selectedIndex = $("#selJugyouin_meisai").get(0).selectedIndex + 1;
			$('#selJugyouin_meisai').change();
		}
	});

	//全データ出力ボタン押下時
	$("#btnPDFAll").click(function () {

		//各種ボタン・セレクト使用不可
		asSetMeisaiButtonSelect_Disabled();

		//Ajax処理
		$("#divMeisaiForPDF").load("../tbr180/meisai.asp"
			, {
			processing		: <%= P_CON_PHASE_PDFALL %>
			,SessionId      : '<%= apstrSessionId %>'
			,CreateDate     : '<%= apstrCreateDate %>'
			,hidPage		: csGetCookie('hidPage')
			,hidDate		: csGetCookie('hidDate')
			,hidTime		: csGetCookie('hidTime')
			}
		, function(text, status) {
			if (asExecute_CallBack(text, status)){
	 			//明細ボタン表示
				asjControlButtondisplay();
			}
		})
	});

	//選択データ出力ボタン押下時
	$("#btnPDFSELECT").click(function () {

		var jTenpoCD
		if ($("#selTenpo_meisai").is(':visible')){
			jTenpoCD = $("#selTenpo_meisai option:selected").val()
		}else{
			jTenpoCD = $("#selTenpo_meisai").val()
		}

		var jJugyouinCd
		if ($("#selJugyouin_meisai").is(':visible')){
			jJugyouinCd = $("#selJugyouin_meisai option:selected").val();
		}else{
			jJugyouinCd = $("#selJugyouin_meisai").val();
		}

		//各種ボタン・セレクト使用不可
		asSetMeisaiButtonSelect_Disabled();

		//Ajax処理
		$("#divMeisaiForPDF").load("../tbr180/meisai.asp"
			, {
			processing		: <%= P_CON_PHASE_PDFSELECT %>
			,SessionId      : '<%= apstrSessionId %>'
			,CreateDate     : '<%= apstrCreateDate %>'
			,selMeisaiTenpo : jTenpoCD
			,selJugyouinCd  : jJugyouinCd
			,hidPage		: csGetCookie('hidPage')
			,hidDate		: csGetCookie('hidDate')
			,hidTime		: csGetCookie('hidTime')
			}
		, function(text, status) {
			if (asExecute_CallBack(text, status)){
	 			//明細ボタン表示
				asjControlButtondisplay();
			}
		})
	});

	//データ出力ボタン押下時
	$("#btnPDFOutPut").click(function () {

		//各種ボタン・セレクト使用不可
		asSetMeisaiButtonSelect_Disabled();

		//Ajax処理
		$("#divMeisaiForPDF").load("../tbr180/meisai.asp"
			, {
			processing		: <%= P_CON_PHASE_PDFALL %>
			,SessionId      : '<%= apstrSessionId %>'
			,CreateDate     : '<%= apstrCreateDate %>'
			,hidPage		: csGetCookie('hidPage')
			,hidDate		: csGetCookie('hidDate')
			,hidTime		: csGetCookie('hidTime')
			}
		, function(text, status) {
			if (asExecute_CallBack(text, status)){
	 			//明細ボタン表示
				asjControlButtondisplay();
			}
		})
	});

//各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑


})


//明細ボタン・セレクト使用不可
function asSetMeisaiButtonSelect_Disabled(){

	//ボタン非表示
	$('#imgSearch').hide();
	$('#imgPreview').hide();
	$('#btnPrevData').css("visibility","hidden");
	$('#btnNextData').css("visibility","hidden");
	$('#btnPDFAll').css("visibility","hidden");
	$('#btnPDFSELECT').css("visibility","hidden");
	$('#btnPDFOutPut').css("visibility","hidden");
	//セレクト使用不可
	$('#selTenpo_meisai').attr('disabled','disabled');
	$('#selJugyouin_meisai').attr('disabled','disabled');
}

//明細ボタン・セレクト表示制御
function asjControlButtondisplay(){
	var selTen = document.getElementById("selTenpo_meisai");
	var selJu  = document.getElementById("selJugyouin_meisai");
	var jSelTenMaxIdx;	//店舗セレクトMAXインデックス
	var jSelJuMaxIdx;	//従業員セレクトMAXインデックス
	if ($("#selTenpo_meisai").is(':visible')){
		jSelTenMaxIdx = Number(selTen.length-1);
	}else{
		jSelTenMaxIdx = 0;
	}
	jSelJuMaxIdx = Number(selJu.length-1);

	var jSelTenIdx;	//店舗セレクト選択インデックス
	var jSelJuIdx;	//従業員セレクト選択インデックス
	if ($("#selTenpo_meisai").is(':visible')){
		jSelTenIdx = Number($("#selTenpo_meisai").get(0).selectedIndex);
	}else{
		jSelTenIdx = 0;
	}
	jSelJuIdx = Number($("#selJugyouin_meisai").get(0).selectedIndex);


	if ( jSelTenMaxIdx + jSelJuMaxIdx == 0 ){
		//複数データ無し
		$("#btnPrevData").css("visibility","hidden");
		$("#btnNextData").css("visibility","hidden");
 		//明細ボタン表示
 		$('#btnPDFAll').hide();
 		$('#btnPDFSELECT').hide();
		$('#btnPDFOutPut').css("visibility","visible");
	}else{
		//複数データ有り
		switch ( jSelTenIdx + jSelJuIdx ){
		case 0:
			$("#btnPrevData").css("visibility","hidden");
			$("#btnNextData").css("visibility","visible");
			break;
		case jSelTenMaxIdx + jSelJuMaxIdx:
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
	$('#selJugyouin_meisai').attr('disabled','');
}

//従業員リスト取得処理
function asGetJugyouinList(){

	var jTenpoCD

	if ($("#selTenpo_meisai").is(':visible')){
		//本部ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai option:selected").val();
	}else{
		//店舗ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai").val();
	}

	//各種ボタン・セレクト使用不可
	asSetMeisaiButtonSelect_Disabled();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	//Ajax処理
	$("#selJugyouin_meisai").load("../tbr180/meisai_Jugyouin.asp"
		, {
		SessionId       : '<%= apstrSessionId %>'
		,CreateDate     : '<%= apstrCreateDate %>'
		,selMeisaiTenpo : jTenpoCD
		,rdoKensakuType : '<%= apstrKensakuJouken %>'
		,btnPrevFlg     : $('#idhidPrevDataFlg').val()
		}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		}
	})
}


//従業員リスト変更時処理
function asGetMeisaiData(){

	var jTenpoCD
	if ($("#selTenpo_meisai").is(':visible')){
		//本部ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai option:selected").val();
	}else{
		//店舗ﾛｸﾞｲﾝ時
		jTenpoCD = $("#selTenpo_meisai").val();
	}

	var jJugyouinCd
	if ($("#selJugyouin_meisai").is(':visible')){
		jJugyouinCd = $("#selJugyouin_meisai option:selected").val();
	}else{
		jJugyouinCd = $("#selJugyouin_meisai").val();
	}

	//各種ボタン・セレクト使用不可
	asSetMeisaiButtonSelect_Disabled();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	//Ajax処理
	$("#divMeisai_meisai").load("../tbr180/meisai.asp"
		, {
		 processing           : '<%= P_CON_PHASE_CHANGEPAGE %>'
		,rdoKensakuType       : '<%= apstrKensakuJouken %>'	//検索条件[1:実績/2:打刻詳細(エラー含む)]
		,rdoSearch            : '<%= apstrHidukeShitei %>'	//日付指定[1:月度指定/2:日付指定範囲]
		,rdoJugyoinKbn        : '<%= apstrJugyouinKubun %>'	//従業員区分
		,rdoTaishou           : '<%= apstrTaishoType %>'	//表示対象データ
		,rdoKanriKbnType      : '<%= apstrKanriKubunType %>'//管理区分条件
		,KanriKubun2Selector  : '<%= apstrKanriKubunCSV %>'	//管理区分(multi)
		,KanriKubun2Selector1 : '<%= apstrKanriKubun1 %>'	//管理区分(single1)
		,KanriKubun2Selector2 : '<%= apstrKanriKubun2 %>'	//管理区分(single2)
		,KanriKubun2Selector3 : '<%= apstrKanriKubun3 %>'	//管理区分(single3)
		,SessionId            : '<%= apstrSessionId %>'
		,CreateDate           : '<%= apstrCreateDate %>'
		,selMeisaiTenpo       : jTenpoCD
		,selJugyouinCd        : jJugyouinCd
		}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
	 		//明細ボタン表示
			asjControlButtondisplay();
		}
	})
}


//-->
</script>
<%
End Sub
%>

<%
Sub asJavaScript_MeisaiJugyouin()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_MeisaiJugyouin()
'*  機能概要　　: 明細画面(従業員セレクト取得時)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//前へボタン値リセット
	$('#idhidPrevDataFlg').val('');

	//次へ前へボタン表示制御
	asjControlButtondisplay();

	//明細画面データ取得
	asGetMeisaiData();

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓

	//従業員名変更時
	$("#selJugyouin_meisai").change(function () {
		asjControlButtondisplay();
		//選択した明細データを取得
		asGetMeisaiData();
	}).bind('keyup keydown', function() {
		$("#selJugyouin_meisai").change();
	});


//各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑



})



//-->
</script>
<%
End Sub
%>