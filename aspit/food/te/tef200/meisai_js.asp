<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Meisai_Jouken()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Meisai_Jouken()
'*  機能概要　　: 明細画面(検索条件)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	$('#divMeisaiJouken').hide();

	//処理実行
	asLoadExecute("#divMeisai",<%= P_CON_PHASE_MEISAI %>);


//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


	//------------------------------------------------
	// 前週ボタン押下時処理
	//------------------------------------------------
	$("#btnPrevWeek").click(function () {

		//各値をセット
		asSetWeekHiddenValue(-1);

		//ボタン非表示
		asSetVisibleMeisaiButton(false);

		//処理実行
		asLoadExecute("#divMeisai",<%= P_CON_PHASE_PAGEMOVE %>);

	});

	//------------------------------------------------
	// 翌週ボタン押下時処理
	//------------------------------------------------
	$("#btnNextWeek").click(function () {

		//各値をセット
		asSetWeekHiddenValue(+1);

		//ボタン非表示
		asSetVisibleMeisaiButton(false);

		//処理実行
		asLoadExecute("#divMeisai",<%= P_CON_PHASE_PAGEMOVE %>);
	});

	//------------------------------------------------
	// コメント入力ボタン押下時処理
	//------------------------------------------------
	$("#btnComment").click(function () {

		//処理実行
		asShinseiExecute('<%= P_CON_PHASE_COMMENT_INPUT %>', 0)
	});

})


//前週・翌週ボタン表示制御
function asSetEnabledPrevNextButton(){

	if ($('#idhidWeekPageNum').val()==0){
		$('#btnPrevWeek').css('visibility', 'hidden');
	}else{
		$('#btnPrevWeek').css('visibility', 'visible');
	}

	if ($('#idhidWeekPageNum').val()==$('#idhidWeekUbound').val()){
		$('#btnNextWeek').css('visibility', 'hidden');
	}else{
		$('#btnNextWeek').css('visibility', 'visible');
	}
}

//明細ボタンの表示・非表示制御
function asSetVisibleMeisaiButton(vFlag){

	if (vFlag){
		$('#btnPrevWeek').css('visibility', 'visible');
		$('#btnNextWeek').css('visibility', 'visible');
		$('#btnComment').css('visibility', 'visible');
	}else{
		$('#btnPrevWeek').css('visibility', 'hidden');
		$('#btnNextWeek').css('visibility', 'hidden');
		$('#btnComment').css('visibility', 'hidden');
	}
}

//前週・翌週ボタン押下時の、hidden項目セット
function asSetWeekHiddenValue(vAddVal){

	//各値の算出
	var jPageNum = $('#idhidWeekPageNum').val();
	jPageNum = Number(jPageNum) + vAddVal;
	var jFrom = $('#idhidWeekFrom_' + jPageNum).val();
	var jTo   = $('#idhidWeekTo_' + jPageNum).val();

	//値の設定
	$('#idhidWeekPageNum').val(jPageNum);
	$('#idhidWeekFrom').val(jFrom);
	$('#idhidWeekTo').val(jTo);
}


//=================================================
// 検索処理
//=================================================
function asShinseiExecute(vPhase, vIdx){

	//画面のリセット
	$('#divShinsei').html('');

	//ボタン非表示
	asDisplayCommandImage(false);
	asSetVisibleMeisaiButton(false);

	//Wait画像表示
	$("#Ajax_divWait").show();

	//Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $('#divShinsei').load("shinsei.asp"
	, {
	 processing    : vPhase
	,KigyoCode     : $('#idhidKigyoCode').val()		//企業CD
	,ShainCode     : $('#idhidShainCode').val()		//社員CD
	,SelDateFrom   : $('#idhidSelDateFrom').val()	//選択年月日From
	,SelDateTo     : $('#idhidSelDateTo').val()		//選択年月日To
	//明細部
	,hidSessionId  : afGetValue('idhidSessionId')	//SESSIONID
	,hidCreateDate : afGetValue('idhidCreateDate')	//作成日時
	,hidClickDate  : afGetValue('idhidClickDate_' + vIdx)	//選択した年月日
	,hidChangeEnabled : afGetValue('idhidChangeEnabled_' + vIdx)	//修正可否
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
			//レイヤー表示
			cfOpenPopup('divShinsei');
			//ボタン表示
			asDisplayCommandImage(true);
			asSetVisibleMeisaiButton(true);
			asSetEnabledPrevNextButton();
			asSetAllButton(false);
		}
	})

}


//-->
</script>
<%
End Sub
%>

<%
Sub asJavaScript_Meisai_Meisai()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Meisai_Meisai()
'*  機能概要　　: 明細画面(明細画面)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	$('#divMeisaiJouken').show();

	//明細ボタン表示
	asSetVisibleMeisaiButton(true);

	//前週・翌週ボタン表示制御
	asSetEnabledPrevNextButton();

	//全ての行の背景色セット
	asSetAllTdClass();

<%	If apstrPhase = P_CON_PHASE_TO_SHINSEI Then%>
		asShinseiExecute('<%= P_CON_PHASE_SHINSEI_INPUT %>', $('#idhidClickIndex').val());
<%	End If%>

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑

})


//全ての行の背景色(class)の設定
function asSetAllTdClass(){

	var jIdx;
	for (jIdx=0; jIdx<=$('#idhidMeisaiDataUbound').val(); jIdx++){
		//背景色を削除
		$('#trClass_' + jIdx + ' > td').removeClass('tdShukkin');
		$('#trClass_' + jIdx + ' > td').removeClass('tdRest');
		$('#trClass_' + jIdx + ' > td').removeClass('tdHenkou');

		if ( $('#idhidChangeEnabled_' + jIdx).val()=='1' ){
			//修正不可
			$('#trClass_' + jIdx + ' > td').addClass('tdDisabled');
		}else{
			switch ($('#idhidButtonFlag_' + jIdx).val()){
				case '<%=P_CON_BTN_REST%>':
				//休
					$('#trClass_' + jIdx + ' > td').addClass('tdRest');
					break;
				case '<%=P_CON_BTN_HENKOU%>':
				//変更
					$('#trClass_' + jIdx + ' > td').addClass('tdHenkou');
					break;
				default:
				//出・任意
					$('#trClass_' + jIdx + ' > td').addClass('tdShukkin');
					break;
			}
		}
	}
}


//各ボタン押下処理
function asSetButtonClick(vBtnFlag, vIdx){

	if (vBtnFlag != '<%=P_CON_BTN_HENKOU%>'){
		if ( $('#idhidChangeEnabled_' + vIdx).val()=='1' ){
			//修正不可
			alert('申請期限が過ぎているので、変更できません。');
			return false;
		}
	}

	if (vBtnFlag != '<%=P_CON_BTN_HENKOU%>'){
	//変更以外の場合
		//全てのボタンを背景灰色に
		$('#imgNinni_' + vIdx).attr('src','<%=P_CON_IMG_NINNI_DIS%>');
		$('#imgShukkin_' + vIdx).attr('src','<%=P_CON_IMG_SHUKKIN_DIS%>');
		$('#imgHenkou_' + vIdx).attr('src','<%=P_CON_IMG_HENKOU_DIS%>');
		$('#imgRest_' + vIdx).attr('src','<%=P_CON_IMG_REST_DIS%>');
		//背景色を削除
		$('#trClass_' + vIdx + ' > td').removeClass('tdShukkin');
		$('#trClass_' + vIdx + ' > td').removeClass('tdRest');
		$('#trClass_' + vIdx + ' > td').removeClass('tdHenkou');
	}

	switch (vBtnFlag){
		case '<%=P_CON_BTN_REST%>':
		//休
			$('#idSpnShinseiContent_' + vIdx).html('');
			$('#imgRest_' + vIdx).attr('src','<%=P_CON_IMG_REST%>');
			$('#trClass_' + vIdx + ' > td').addClass('tdRest');
			$('#idhidKinmuKubun_' + vIdx).val( $('#idhidHanneiKinmuKubunRest_' + vIdx).val() );
			//出勤OKフラグのリセット
			$('#idhidShukkinOKFlag_' + vIdx).val('0');
			break;
		case '<%=P_CON_BTN_SHUKKIN%>':
		//出
			$('#idSpnShinseiContent_' + vIdx).html( $('#idhidHanneiData_' + vIdx).val() );
			$('#imgShukkin_' + vIdx).attr('src','<%=P_CON_IMG_SHUKKIN%>');
			$('#trClass_' + vIdx + ' > td').addClass('tdShukkin');
			$('#idhidKinmuKubun_' + vIdx).val( $('#idhidHanneiKinmuKubunShukkin_' + vIdx).val() );
			//出勤OKフラグのリセット
			$('#idhidShukkinOKFlag_' + vIdx).val('0');
			break;
		case '<%=P_CON_BTN_NINNI%>':
		//任意
			$('#idSpnShinseiContent_' + vIdx).html( 'お任せ' );
			$('#imgNinni_' + vIdx).attr('src','<%=P_CON_IMG_NINNI%>');
			$('#trClass_' + vIdx + ' > td').addClass('tdShukkin');
			$('#idhidKinmuKubun_' + vIdx).val( $('#idhidHanneiKinmuKubunShukkin_' + vIdx).val() );
			//出勤OKフラグのセット
			$('#idhidShukkinOKFlag_' + vIdx).val('1');
			break;
		case '<%=P_CON_BTN_HENKOU%>':
		//変更
			$('#idhidClickIndex').val(vIdx);
			//ボタン非表示
			asSetVisibleMeisaiButton(false);
			//処理実行
			asLoadExecute("#divMeisai",<%= P_CON_PHASE_TO_SHINSEI %>);
			break;
	}

	$('#idhidButtonFlag_' + vIdx).val(vBtnFlag);

	return false;
}


//-->
</script>
<%
End Sub
%>
