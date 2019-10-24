<!-- shainAdd_js.asp -->
<%
'************************************************************************
'*	ファイル名　: shainAdd_js.asp
'*  機能概要　　: 社員追加・入替画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　    : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>

<%
Sub asJavaScript_ShainAdd()
'************************************************************************
'*  関数名　　: Sub asJavaScript_ShainAdd()
'*  機能概要　: 社員追加・入替部のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  　　　　  : Rev 14.9.22 勤怠シフト改修三次 by 内田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//読込処理
$(function () {

//★読込時処理★
	asChangeSyainTextDisabled();

//★各種設定★
    // ポップアップ閉じるオブジェクト押下時処理
    $(".PopupCloser").click(function(){
        cfClosePopup();
    })

	//リセット処理
	$('#imgSubShainClear').click(function (){
		document.frmShainAdd.reset();
		asChangeSyainTextDisabled();
		if ($('.tr_hidden').css('display')=='none'){
			//検索画面が非表示
		}else{
			//検索画面が表示されている場合、明細画面をリセットさせる
			$('#divShainAdd_Meisai').html('');
		}
	});

	//戻るボタン押下処理
	$('#imgSubReturn').click(function (){
		$('.tr_hidden').show();
		$('#divShainAdd_Meisai').html('');
		$('#imgSubReturn').hide();
		$('#divSubKensakuTitle').attr('style','float:left;');
	});

	//検索実行ボタン押下処理
	$('#imgSubShainSearch').click(function (){
		$('#hidPhase').val(0);	        //ﾌｪｰｽﾞ
		$('#hidRcdNumber').val(0);	    //ﾚｺｰﾄﾞ位置
		$('#hidKensakuHoukou').val(0);	//検索方向
		$('#hidSearchFlg').val(0);      //検索ﾌﾗｸﾞ
		asShainAddExecute();
	});

})

//従業員CDラジオボタン変更時処理
function asChangeSyainTextDisabled() {

	if (document.frmShainAdd.rdoSubSyainCdSpanFlg[0].checked){
		$(document.frmShainAdd.txtSubSyainCdTo).attr('disabled','disabled');
		$(document.frmShainAdd.txtSubSyainCdTo).addClass('txtDisabled');
	}else{
		$(document.frmShainAdd.txtSubSyainCdTo).attr('disabled','');
		$(document.frmShainAdd.txtSubSyainCdTo).removeClass('txtDisabled');
	}
}

//入力チェック
function afCheckShainAdd(){

	//従業員CD(From)
	if (csFuncIsCode(document.frmShainAdd.txtSubSyainCdFrom)==false){return false;}

	if (document.frmShainAdd.rdoSubSyainCdSpanFlg[1].checked){
	//範囲指定の場合
		//従業員CD(To)
		if (csFuncIsCode(document.frmShainAdd.txtSubSyainCdTo)==false){return false;}
		if (document.frmShainAdd.txtSubSyainCdFrom.value != '' && document.frmShainAdd.txtSubSyainCdTo.value != ''){
			//従業員CD(From <= To)
			if ( Number(document.frmShainAdd.txtSubSyainCdFrom.value) > Number(document.frmShainAdd.txtSubSyainCdTo.value) ){
				alert('範囲指定が誤っています');
				document.frmShainAdd.txtSubSyainCdFrom.focus();
				return false;
			}
		}
	}

	//名称検索SQLチェック
	<% csChkSQL "document.frmShainAdd.txtSubSyainName" %>

	return true;
}

//検索実行処理
function asShainAddExecute(){

	if (afCheckShainAdd()==false){return false;}

	//検索部を隠す
	$('.tr_hidden').hide();
	
	//検索・リセットボタンを隠す
	$('#imgSubShainSearch').hide();
	$('#imgSubShainClear').hide();
	
	if($('#hidSearchFlg').val() == "0"){
	    //検索実行時は検索条件を設定
	    $('#hidSearchFlg').val("1");
	    $('#hidHyoujiKensuList').val(document.frmShainAdd.selHyoujiKensuList.value);
	    $('#hidSubBirthDay').val($("input[name=rdoSubBirthDay]:checked").val());
	    $('#hidSubSyainCdFrom').val(document.frmShainAdd.txtSubSyainCdFrom.value);
	    $('#hidSubSyainCdTo').val(document.frmShainAdd.txtSubSyainCdTo.value);
	    $('#hidSubSyainCdSpanFlg').val($("input[name=rdoSubSyainCdSpanFlg]:checked").val());
	    $('#hidSubSyainName').val(document.frmShainAdd.txtSubSyainName.value);
	    $('#hidSubSyainSearch').val($("input[name=rdoSubSyainSearch]:checked").val());
	    $('#hidSubKanriKubun_1').val(document.frmShainAdd.selSubKanriKubun_1.value);
	    $('#hidSubKanriKubun_2').val(document.frmShainAdd.selSubKanriKubun_2.value);
	    $('#hidSubKanriKubun_3').val(document.frmShainAdd.selSubKanriKubun_3.value);
	    $('#hidSubSyainTaisyou').val($("input[name=rdoSubSyainTaisyou]:checked").val());
	}

	//Wait画像を表示
	$("#Ajax_divWait_Second").show();

	$.ajaxSetup({ timeout: 180000, type: "POST" });

	 //Ajax処理
	 $("#divShainAdd_Meisai").load("../tef060/shain_add/shainAddMeisai.asp"
	, {
	 hidShainCode       : $('#hidShainCode').val()		//社員CD(0:従業員追加 1～:従業員入替)
//検索部
	,selHyoujiKensuList   : $('#hidHyoujiKensuList').val()		//表示件数
	,rdoSubBirthDay       : $('#hidSubBirthDay').val()		    //年齢
	,txtSubSyainCdFrom    : $('#hidSubSyainCdFrom').val()		//社員CDFrom
	,txtSubSyainCdTo      : $('#hidSubSyainCdTo').val()			//社員CDTo
	,rdoSubSyainCdSpanFlg : $('#hidSubSyainCdSpanFlg').val()	//値範囲or範囲指定
	,txtSubSyainName      : EscapeSJIS($('#hidSubSyainName').val())
	,rdoSubSyainSearch    : $('#hidSubSyainSearch').val()	    //氏名検索種類
	,selSubKanriKubun_1   : $('#hidSubKanriKubun_1').val()		//管理区分1
	,selSubKanriKubun_2   : $('#hidSubKanriKubun_2').val()		//管理区分2
	,selSubKanriKubun_3   : $('#hidSubKanriKubun_3').val()		//管理区分3
	,rdoSubSyainTaisyou   : $('#hidSubSyainTaisyou').val()	    //表示対象
//引継項目
	,hidKensaku         : $('#hidKensaku').val()		//検索条件
	,selKigyo           : $('#selKigyo').val()			//選択企業CD
	,selTenpoCd         : $('#selTenpoCd').val()		//選択店舗CD
	,selBusyo           : $('#selBusyo').val()			//選択部署CD
	,hidDate            : $('#hidDate').val()			//選択日付(From)
	,hidDateCopyTo      : $('#hidDateCopyTo').val()		//複写先選択日付(From)
	,hidBaseDate        : $('#hidBaseDate').val()		//基点日
	,hidSessionId       : $('#hidSessionId').val()		//ﾜｰｸ作成時SESSIONID
	,hidCreateDate      : $('#hidCreateDate').val()		//ﾜｰｸ作成日時
	,hidSubcel          : $('#hidSubcel').val()			//選択時間配列
	,hidKaisiTime       : $('#hidKaisiTime').val()		//ｼﾌﾄ開始時間
//明細用
	,hidPhase           : $('#hidPhase').val()			//ﾌｪｰｽﾞ
	,hidRcdNumber       : $('#hidRcdNumber').val()		//ﾚｺｰﾄﾞ位置
	,hidKensakuHoukou   : $('#hidKensakuHoukou').val()	//検索方向
	,hidClickShainCd    : $('#hidClickShainCd').val()	//選択した社員
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
		}
	})

}

//-->
</script>
<%
End Sub
%>