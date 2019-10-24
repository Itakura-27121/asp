<!-- touroku_js.asp -->
<%
'************************************************************************
'*  ファイル名: touroku_js.asp
'*  機能概要　: 登録画面
'*  備考　　　:
'*  更新履歴　: Rev 11.10.12 新規作成 by 高木
'************************************************************************

Sub asCreateJavascriptForTouroku()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptForTouroku() 
'*  機能概要　: 検索部用JavaScript関数
'*  備考　　　:
'*  更新履歴　: Rev 11.10.12 新規作成 by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%	Call csFuncIsBlank %>       //必須チェック
<%	Call csFuncChkZenkaku %>    //全角チェック
<%	Call csFuncIsNumeric %>     //数値チェック
<%	Call csFuncIsNumeric2 %>    //数値チェック
<%	Call csFuncChkLength %>     //桁数チェック
<%	Call csFuncChkSQL %>        //SQL文チェック(禁則文字チェック)
<%	Call csFuncNumcompare %>    //数値大小比較チェック
<%	Call csFuncToHankaku %>     //全角文字から半角文字へ変換
<%	Call csFuncChkDate %>     　//日付の妥当チェック

$(function () {
	
    //------------------------------------------------
    // 更新ﾓｰﾄﾞ切替ボタン押下時処理
    //------------------------------------------------
		$("#imgUpdateMode").click(function () {
			asjMordChange();
		});    

	//------------------------------------------------
	// 登録ボタン押下時処理
	//------------------------------------------------
		$("#imgRegistration").click(function(){
			asjUpdate();	
		});

	//------------------------------------------------
	// 更新ボタン押下時処理
	//------------------------------------------------
		$("#imgSubUpdate").click(function(){
			asjUpdate();
		});

	//------------------------------------------------
	// 削除ボタン押下時処理
	//------------------------------------------------
		$("#imgSubDelete").click(function(){
			asjDelete();
		});

	//------------------------------------------------
	// 閉じる(サブウィンドウ)ボタン押下時処理
	//------------------------------------------------
		$(".btnSubClose").click(function(){

		    cfClosePopup();
		});

})

// ====================================================
// 機能概要: 更新ﾓｰﾄﾞ切替ボタン押下時の画面表示の切替（価格設定）
// ====================================================
function asjMordChange(){

	//--- 更新ﾓｰﾄﾞ 変更
	if (frmTouroku.hidUpdateMode.value == 0){
	    frmTouroku.hidUpdateMode.value = 1;
		//--- 更新ﾓｰﾄﾞと設定ﾃﾞｰﾀの判断をｾｯﾄ
		if (frmTouroku.hidDataFlg.value == 1){
			frmTouroku.hidDataModeFlg.value = 2;
		}else if (frmTouroku.hidDataFlg.value == 2){
			frmTouroku.hidDataModeFlg.value = 3;
		}
	}else{
		frmTouroku.hidUpdateMode.value = 0;
		//--- 更新ﾓｰﾄﾞと設定ﾃﾞｰﾀの判断をｾｯﾄ
			frmTouroku.hidDataModeFlg.value = 1;
	}

	// Wait画像表示
//	$("#idAjaxWaitGif").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});
	
	//明細画面をｸﾘｱ
	$("divTouroku").html('');
			
	$("#divTouroku").load
		(  "../tmfg20/touroku.asp"
		 , {
		    hidPhase			: "<%= P_CON_PHASE_DISPLAY %>"
			,hidDispMode		: frmTouroku.hidDispMode.value
			,hidSetteiTaniFlg	: frmTouroku.hidSetteiTaniFlg.value
			,hidUpdateMode		: frmTouroku.hidUpdateMode.value
			,hidDataFlg			: frmTouroku.hidDataFlg.value
			,hidDataModeFlg		: frmTouroku.hidDataModeFlg.value
			
			,hidKakakuSetteiTaniFlg	: frmTouroku.hidKakakuSetteiTaniFlg.value
			
			,hidKigyoCd			: frmTouroku.hidKigyoCd.value
			,hidFCOwnerCd		: frmTouroku.hidFCOwnerCd.value
			,hidTenpoCd			: frmTouroku.hidTenpoCd.value
			,hidShiireCd		: frmTouroku.hidShiireCd.value
			,hidDaibunruiCd		: frmTouroku.hidDaibunruiCd.value
			,hidSyokuzaiCd		: frmTouroku.hidSyokuzaiCd.value
										 
			,hidSetteiKbn_Now	: frmTouroku.hidSetteiKbn_Now.value
			,hidKakaku_Now		: frmTouroku.hidKakaku_Now.value
			,hidSetteiKbn_New	: frmTouroku.hidSetteiKbn_New.value
			,hidKakaku_New		: frmTouroku.hidKakaku_New.value
			,hidYoyakuDay		: frmTouroku.hidYoyakuDay.value
										 						 
			,hidNew_SetteiKbn_Now	: $("#selSetteiKbn_Now").val()
			,hidNew_Kakaku_Now		: $("#txtKakaku_Now").val()
			,hidNew_SetteiKbn_New	: $("#selSetteiKbn_New").val()
			,hidNew_Kakaku_New		: $("#txtKakaku_New").val()
			,hidNew_YoyakuDay		: $("#idToYear").val()+"/"+$("#idToMonth").val()+"/"+$("#idToDay").val()
			
			,hidRowIndex			: frmTouroku.hidRowIndex.value
							 
			,hidSelSetteiFlg		: frmTouroku.hidSelSetteiFlg.value
			,hidSelCode				: frmTouroku.hidSelCode.value
			,hidName				: EscapeSJIS(frmTouroku.hidName.value)
			,hidTopCnt				: frmTouroku.hidTopCnt.value
			,hidTopCode				: frmTouroku.hidTopCode.value
			,hidSelTopTaniName		: EscapeSJIS(frmTouroku.hidSelTopTaniName.value)
			,hidSelTopDataName		: EscapeSJIS(frmTouroku.hidSelTopDataName.value)
			,hidSelLev				: frmTouroku.hidSelLev.value
				   
	           }
	     , function(text, status) {asjExecute_CallBack(text, status);}
	    );
}
//=================================================
// 価格設定のﾌｫｰｶｽﾛｽﾄ時の処理
//=================================================
function ajCheckTxtKakaku(vObjct) {
	var xTmp = vObjct.value;

	if (!vObjct.value == ""){
		vObjct.value = cfChgStrToNum(vObjct.value);
	}
	
	//--- 入力文字がｽﾍﾟｰｽの場合
	if (vObjct.value == "NaN") {
		vObjct.value = "";
	}
	
	if (vObjct.value == "null") {
		vObjct.value = xTmp;
	} else {
		vObjct.value = cfChgNumToStr(vObjct.value, 1);
	}
}

//=================================================
// 入力チェック
//=================================================
function asCheck_Touroku(textBox,jChkKeta_Sei,jChkKeta_Sho,Name,chkIsBlank,chkZenkaku,chkIsNumeric,chkLength,chkSQL,ToHankaku,chkIsNumeric2,chkMinus) {

    //全角文字から半角文字へ変換
    if (ToHankaku) {
        csFuncToHankaku(textBox)
    }
	//SQL文チェック(禁則文字チェック)
    if (chkSQL) {
	    csFuncChkSQL(textBox)
    }
    //必須チェック
    if (chkIsBlank) {
        if (!csFuncIsBlank(textBox,Name)){return false};    
    }
	//全角チェック
    if (chkZenkaku) {
	    if (!csFuncChkZenkaku(textBox)){return false};
    }
	//数値チェック
    if (chkIsNumeric) {
	    if (!csFuncIsNumeric(textBox)){return false};
    }
	//数値チェック（小数桁込み）
    if (chkIsNumeric2) {
	    if (!csFuncIsNumeric2(textBox,jChkKeta_Sei,jChkKeta_Sho)){return false};
    }
	//桁数チェック
    if (chkLength) {
	    if (!csFuncChkLength(textBox,(textBox.maxLength))){return false};
    }
    //ﾏｲﾅｽチェック
	if (chkMinus){
		if(textBox.value < 0){
			alert("0以上を入力して下さい");
			if(textBox.disabled == false){
				textBox.focus();
			}
			return false;
		}
	}

    return true;
}

//=================================================
// 入力チェック(日付)
//=================================================
function csjTaisyobiChk() {

	var jFromDate	= frmTouroku.hidYoyakuDay.value;
	var jFromYear	= jFromDate.substr(0, 4);
	var jFromMonth	= jFromDate.substr(5, 2);
	var jFromDay	= jFromDate.substr(8, 2);

	var J_MIN_YEAR = 1900;
	var J_MAX_YEAR = 2999;
	

	//年の入力チェック(ﾌﾞﾗﾝｸ、数値)
	if (!csFuncIsBlank(frmTouroku.txtToYear, '対象年')){ return false; }
	if (!csFuncIsNumeric(frmTouroku.txtToYear, '対象年')){ return false; }
		
	//--- 対象年月日(From,To)妥当チェック
	<% csChkDate "frmTouroku.txtToYear", "frmTouroku.selToMonth", "frmTouroku.selToDay" %>
	
	if ($("#idToYear").val() < J_MIN_YEAR){
		$("#idToYear").focus();
		alert(MSG_ERR012);
		return false;
	}
	if (J_MAX_YEAR < $("#idToYear").val()){
		$("#idToYear").focus();
		alert(MSG_ERR012);
		return false;
	}
		
	//対象年月日(From,To)大小比較チェック
	if (frmTouroku.hidDataModeFlg.value == 1){
		var dayF
		var dayT
	
		if (jFromDate != "9999/99/99"){

			dayT = frmTouroku.txtToYear.value + "/" + frmTouroku.selToMonth.value + "/" + frmTouroku.selToDay.value;
			if(jFromDate > dayT){
				// 「現在の設定日より未来日を入力してください。」
				frmTouroku.txtToYear.focus();
				alert(cfReplaceMessage(MSG_ERR001_1, '現在の設定日より未来日'));
				return false;
			}
		}
	}
    return true;
}

//=================================================
// 更新処理（登録）
//=================================================
function asjUpdate() {
	
	if (frmTouroku.hidDispMode.value == 0){
	// ■入力チェック
		//--- 予約日
		if (frmTouroku.hidDataModeFlg.value == 1 || frmTouroku.hidDataModeFlg.value == 3){
			if (!csjTaisyobiChk()){
				return false;
			}
		}

		var jChkKeta_Sei;	//--- 入力条件による桁数の入力チェック制御(整数)
		var jChkKeta_Sho;	//--- 入力条件による桁数の入力チェック制御(小数)
		//--- 価格設定
		if (frmTouroku.hidDataModeFlg.value == 0 || frmTouroku.hidDataModeFlg.value == 2){
			if (!afCanmaFormat(frmTouroku.txtKakaku_Now)){return false};
			jChkKeta_Sei = 5;
			jChkKeta_Sho = 2;
			if ($("#selSetteiKbn_Now").val() == 1){
				jChkKeta_Sei = 3;
				jChkKeta_Sho = 1;
			}
			if (!asCheck_Touroku(frmTouroku.txtKakaku_Now,jChkKeta_Sei,jChkKeta_Sho,"価格設定",true,false,true,true,false,true,true,true)){return false};
		
		}else if (frmTouroku.hidDataModeFlg.value == 1){
			if (!afCanmaFormat(frmTouroku.txtKakaku_New)){return false};
			jChkKeta_Sei = 5;
			jChkKeta_Sho = 2;
			if ($("#selSetteiKbn_New").val() == 1){
				jChkKeta_Sei = 3;
				jChkKeta_Sho = 1;
			}
			if (!asCheck_Touroku(frmTouroku.txtKakaku_New,jChkKeta_Sei,jChkKeta_Sho,"価格設定",true,false,true,true,false,true,true,true)){return false};

		}else{
			if (!afCanmaFormat(frmTouroku.txtKakaku_Now)){return false};
			jChkKeta_Sei = 5;
			jChkKeta_Sho = 2;
			if ($("#selSetteiKbn_Now").val() == 1){
				jChkKeta_Sei = 3;
				jChkKeta_Sho = 1;
			}
			if (!asCheck_Touroku(frmTouroku.txtKakaku_Now,jChkKeta_Sei,jChkKeta_Sho,"価格設定",true,false,true,true,false,true,true,true)){return false};
			if (!afCanmaFormat(frmTouroku.txtKakaku_New)){return false};
			jChkKeta_Sei = 5;
			jChkKeta_Sho = 2;
			if ($("#selSetteiKbn_New").val() == 1){
				jChkKeta_Sei = 3;
				jChkKeta_Sho = 1;
			}
			if (!asCheck_Touroku(frmTouroku.txtKakaku_New,jChkKeta_Sei,jChkKeta_Sho,"価格設定",true,false,true,true,false,true,true,true)){return false};
		}
	}
		
	//確認メッセージ
	if (!confirm(MSG_COMF003)){
		return;
	}

	// Wait画像表示
	$("#idAjaxWaitGif").show();

	var jRowIndex = frmTouroku.hidRowIndex.value;


    //更新実行
	if (frmTouroku.hidDispMode.value == 0){
		//--- 価格設定
		$("#divKoushin_Area").load
				("koushin_kakaku.asp"
					,{hidPhase			: "<%= P_CON_PHASE_UPDATE %>"
					 ,hidDispMode		: frmTouroku.hidDispMode.value
					 ,hidSetteiTaniFlg	: frmTouroku.hidSetteiTaniFlg.value
					 ,hidUpdateMode		: frmTouroku.hidUpdateMode.value
					 ,hidDataFlg		: frmTouroku.hidDataFlg.value
					 ,hidDataModeFlg	: frmTouroku.hidDataModeFlg.value

					 ,hidKakakuSetteiTaniFlg	: frmTouroku.hidKakakuSetteiTaniFlg.value
							 
					 ,hidKigyoCd		: frmTouroku.hidKigyoCd.value
					 ,hidFCOwnerCd		: frmTouroku.hidFCOwnerCd.value
					 ,hidTenpoCd		: frmTouroku.hidTenpoCd.value
					 ,hidShiireCd		: frmTouroku.hidShiireCd.value
					 ,hidDaibunruiCd	: frmTouroku.hidDaibunruiCd.value
					 ,hidSyokuzaiCd		: frmTouroku.hidSyokuzaiCd.value
							 
					 ,hidSetteiKbn_Now	: frmTouroku.hidSetteiKbn_Now.value
					 ,hidKakaku_Now		: frmTouroku.hidKakaku_Now.value
					 ,hidSetteiKbn_New	: frmTouroku.hidSetteiKbn_New.value
					 ,hidKakaku_New		: frmTouroku.hidKakaku_New.value
					 ,hidYoyakuDay		: frmTouroku.hidYoyakuDay.value
							 						 
					 ,hidNew_SetteiKbn_Now	: $("#selSetteiKbn_Now").val()
					 ,hidNew_Kakaku_Now		: $("#txtKakaku_Now").val()
					 ,hidNew_SetteiKbn_New	: $("#selSetteiKbn_New").val()
					 ,hidNew_Kakaku_New		: $("#txtKakaku_New").val()
					 ,hidNew_YoyakuDay		: $("#idToYear").val()+"/"+$("#idToMonth").val()+"/"+$("#idToDay").val()

					 ,hidRowIndex		: jRowIndex
							 
					 ,hidSelSetteiFlg	: frmTouroku.hidSelSetteiFlg.value
					 ,hidSelCode		: frmTouroku.hidSelCode.value
					 ,hidName			: EscapeSJIS(frmTouroku.hidName.value)
					 ,hidTopCnt			: frmTouroku.hidTopCnt.value
					 ,hidTopCode		: frmTouroku.hidTopCode.value
					 ,hidSelLev			: frmTouroku.hidSelLev.value
							 
					 }
					,function(text, status){afAjax_Execute_Display_CallBack_Kakaku(text,status,jRowIndex);}
				);
		
	}else{
		//--- 端数設定
		
		var jHasuKeta = $("input[name=rdoHasuKeta]:checked").val();
		var jHasuKbn  = $("input[name=rdoHasuKbn]:checked").val();

		$("#divKoushin_Area").load
				("koushin_hasu.asp"
					,{hidPhase			:"<%= P_CON_PHASE_UPDATE %>"
					 ,hidDispMode		:frmTouroku.hidDispMode.value
					 ,hidSetteiTaniFlg	:frmTouroku.hidSetteiTaniFlg.value

					 ,hidKigyoCd		:frmTouroku.hidKigyoCd.value
					 ,hidFCOwnerCd		:frmTouroku.hidFCOwnerCd.value
					 ,hidHasuKeta		:jHasuKeta
					 ,hidHasuKbn		:jHasuKbn
					 ,hidRowIndex		:jRowIndex
					 }
					,function(text, status){afAjax_Execute_Display_CallBack_Hasu(text,status,jRowIndex);}
				);
	}
}

//=================================================
// 削除処理
//=================================================
function asjDelete() {
    //確認メッセージ
    if (!confirm(MSG_COMF004)){
        return;
    }

	// Wait画像表示
	$("#idAjaxWaitGif").show();

	var jRowIndex = frmTouroku.hidRowIndex.value;

    //更新実行
	if (frmTouroku.hidDispMode.value == 0){
		//--- 価格設定
    	$("#divKoushin_Area").load
    			("koushin_kakaku.asp"
					,{hidPhase			: "<%= P_CON_PHASE_DELETE %>"
					 ,hidDispMode		: frmTouroku.hidDispMode.value
					 ,hidSetteiTaniFlg	: frmTouroku.hidSetteiTaniFlg.value
					 ,hidUpdateMode		: frmTouroku.hidUpdateMode.value
					 ,hidDataFlg		: frmTouroku.hidDataFlg.value
					 ,hidDataModeFlg	: frmTouroku.hidDataModeFlg.value
							 
					 ,hidKigyoCd		: frmTouroku.hidKigyoCd.value
					 ,hidFCOwnerCd		: frmTouroku.hidFCOwnerCd.value
					 ,hidTenpoCd		: frmTouroku.hidTenpoCd.value
					 ,hidShiireCd		: frmTouroku.hidShiireCd.value
					 ,hidDaibunruiCd	: frmTouroku.hidDaibunruiCd.value
					 ,hidSyokuzaiCd		: frmTouroku.hidSyokuzaiCd.value
							 
					 ,hidRowIndex		:jRowIndex

					 ,hidSelSetteiFlg	: frmTouroku.hidSelSetteiFlg.value
					 ,hidSelCode		: frmTouroku.hidSelCode.value
					 ,hidName			: EscapeSJIS(frmTouroku.hidName.value)
					 ,hidTopCnt			: frmTouroku.hidTopCnt.value
					 ,hidTopCode		: frmTouroku.hidTopCode.value
					 ,hidSelLev			: frmTouroku.hidSelLev.value

					 }
					,function(text, status){afAjax_Execute_Display_CallBack_Kakaku(text,status,jRowIndex);}
				);
		
	}else{
		//--- 端数設定

		$("#divKoushin_Area").load
				("koushin_hasu.asp"
					,{hidPhase			:"<%= P_CON_PHASE_DELETE %>"
					 ,hidDispMode		:frmTouroku.hidDispMode.value
					 ,hidSetteiTaniFlg	:frmTouroku.hidSetteiTaniFlg.value

					 ,hidKigyoCd		:frmTouroku.hidKigyoCd.value
					 ,hidFCOwnerCd		:frmTouroku.hidFCOwnerCd.value
					 ,hidRowIndex		:jRowIndex
							 
					 }
					,function(text, status){afAjax_Execute_Display_CallBack_Hasu(text,status,jRowIndex);}
				);
	}
}

//=================================================
// コールバック
//=================================================
function asjCallBack(text,status) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)){return;}
	if (status == "success") {
		// 通信成功
		$(".btnSubClose").click();	//--- レイヤー画面を閉じる
		return true;
	} else {
		// 通信失敗
		alert(MSG_ERR010);
		return false;
	}
}

//=================================================
// コールバック（価格設定用）
//=================================================
function afAjax_Execute_Display_CallBack_Kakaku(text, status, jRowIndex) {

	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)) {return;}

	if (status == "success") {
		// 通信成功
		var xReturnCode	= $(text).find("#hidReturnCode").val();

		if (xReturnCode == 0) {
			// 正常終了
			$("#divKakaku_" + jRowIndex).html(text);			//--- 画面表示入換え
			
		} else {
			if (xReturnCode == 98) {
				// 適用後単価取得失敗
				alert("「適用後単価」の取得に失敗しました。");
				$("#divKakaku_" + jRowIndex).html(text);		//--- 設定は更新済みのため画面表示入換え
			}else{
				// エラー
				alert("処理がタイムアウトになりました。\n　　時間をおいて再度実行してください。");
			}
		}
		
	} else {
		// ajaxエラー
		alert(MSG_ERR010);
	}
	$(".btnSubClose").click();	//--- レイヤー画面を閉じる
}

//=================================================
// コールバック（端数設定用）
//=================================================
function afAjax_Execute_Display_CallBack_Hasu(text,status,jRowIndex) {
//alert(text);
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(text)){return;}
	
	if (status == "success") {
		// 通信成功
		var xReturnCode	= $(text).find("#hidReturnCode").val();

		if (xReturnCode == 0) {
			// 正常終了
			$("#idHasu_" + jRowIndex).html(text);			//--- 画面表示入換え

		} else {
			if (xReturnCode == 98) {
				// 名称取得失敗
				alert("「名称」の取得に失敗しました。");
				$("#idHasu_" + jRowIndex).html(text);		//--- 設定は更新済みのため画面表示入換え
			}else{
				// エラー
				alert("処理がタイムアウトになりました。\n　　時間をおいて再度実行してください。");
			}
		}

	} else {
		// ajaxエラー
		alert(MSG_ERR010);
	}
	$(".btnSubClose").click();	//--- レイヤー画面を閉じる
}

//=================================================
// 数値のｶﾝﾏ編集
//=================================================
function afCanmaFormat(vObjct){
	var xTmp = vObjct.value;

	if (!vObjct.value == ""){
		vObjct.value = cfChgStrToNum(vObjct.value);
	}
	
	if (vObjct.value == "null") {
		vObjct.value = xTmp;
	}
	return true;

}

//=================================================
// 開始日の曜日取得
//=================================================
function cfGetToYoubi() {
	if ($('#idToYear').length != 0) {
		<% csGetDayname "$('#idToYear')[0]", "$('#idToMonth')[0]", "$('#idToDay')[0]","idToYoubi" %>
	}
}

//=================================================
// 設定区分変更時の例表示の切替
//=================================================
function afOnChangeSetteiKbn_Now(xBrFlag) {
	var xStr = "　";
	if (xBrFlag == true) { xStr = "<br>"; }
	if ($("#selSetteiKbn_Now").length != 0) {
		switch ($("#selSetteiKbn_Now").val()) {
			case "1": $("#spanKakakuExsample_Now").html("％UP" + xStr + "（例）10％UP"); break;
			case "2": $("#spanKakakuExsample_Now").html("円UP" + xStr + "（例）50円UP"); break;
			case "3": $("#spanKakakuExsample_Now").html("円" + xStr + "（例）9999.99円"); break;
		}
	}
}
function afOnChangeSetteiKbn_New(xBrFlag) {
	var xStr = "　";
	if (xBrFlag == true) { xStr = "<br>"; }
	if ($("#selSetteiKbn_New").length != 0) {
		switch ($("#selSetteiKbn_New").val()) {
			case "1": $("#spanKakakuExsample_New").html("％UP" + xStr + "（例）10％UP"); break;
			case "2": $("#spanKakakuExsample_New").html("円UP" + xStr + "（例）50円UP"); break;
			case "3": $("#spanKakakuExsample_New").html("円" + xStr + "（例）9999.99円"); break;
		}
	}
}

//=================================================
// リセットボタン押下時の処理
//=================================================
function afOnclickReset() {
	frmTouroku.reset();
	cfGetToYoubi();
	if ($("#selSetteiKbn_New").length != 0) {
		$("#selSetteiKbn_New").trigger("change");
	}
	if ($("#selSetteiKbn_Now").length != 0) {
		$("#selSetteiKbn_Now").trigger("change");
	}
}

-->
</script>
<%
End Sub
%>

