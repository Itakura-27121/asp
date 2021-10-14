<!-- command_js.asp -->
<%
'************************************************************************
'*	ファイル名  : command_js.asp
'*  機能概要    : コマンド画面のJavaScript関数
'*  備考        :
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*              : Rev 14.9.22 勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16 勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24 №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名      : Sub asJavaScript_Command()
'*  機能概要    : コマンド部のJavaScript関数
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*              : Rev 14.9.22  勤怠シフト改修三次 by 内田
'*              : Rev 15.1.16  勤怠シフト改修５次 by 内田
'*              : Rev 15.8.24  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 21.10.14 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--


//●○●実行処理●○●

//検索実行
function afKensakuExecute(){

var jShozokuTanni_Ten = 0;
var jShozokuTanni_Bus = 0;
var jShinseiYotei = 0;
var jJinkenhi = 0;
var jHituyoNinzu = 0;
var jKeikokusha = 0;

	//入力ﾁｪｯｸ処理
	if (afKensakuCheck()==false){
		return false;
	}
	
	//検索実行確認メッセージ
	if ($('#divMeisai_Header').length){
		if ($('#divMeisai_Header').html() != ''){
			//一度検索実行されている
			if (confirm('変更内容はクリアされます。よろしいですか？')==false){
				return false;
			}
		}
	}

	//Cookie設定
	asSetCookieKensaku();

	//Ajax開始処理
	asExexute_AjaxStart();

	//値の設定
	if ($("input[name=chkShozokuTanni_Tenpo]").attr('checked')){
		jShozokuTanni_Ten = 1;
	}
	if ($("input[name=chkShozokuTanni_Busho]").attr('checked')) {
	    jShozokuTanni_Bus = 1;
	}
	if ($("input[name=chkShinseiYotei]").attr('checked')) {
	    jShinseiYotei = 1;
	}
	if ($("input[name=chkJinkenhi]").attr('checked')) {
	    jJinkenhi = 1;
	}
	if ($("input[name=chkHituyoNinzu]").attr('checked')) {
	    jHituyoNinzu = 1;
	}
	if ($("input[name=radKensakuJyouken]:checked").val() == 1) {
	    if ($("input[name=chkKeikokusha]").attr('checked')) {
	        jKeikokusha = 1;
	    }
    }

	//シフト時間設定レイヤーのリセット
	$('#divShiftSet').html('');
	//社員追加・入替レイヤーのリセット
	$('#divShainAdd').html('');

	//明細HTMLをｸﾘｱにするように値ｾｯﾄ
	$("#idMeisaiHtmlClearFlg").val('1');

	//社員追加入替ﾌﾗｸﾞをリセット
	$('#idShainAddChangeFlg').val('');
	 //Ajax処理
	 $("#divMeisai").load("../tef060/meisai.asp"
	, {
	 radKensakuJyouken : $("input[name=radKensakuJyouken]:checked").val()	//検索条件(1:シフトを作成する 2:シフトを作成する(複写) 3:警告者を表示する 4:メールを送信する)
	,radHyojiJyouken   : $("input[name=radHyojiJyouken]:checked").val()	    //表示条件(1:日付指定 2:従業員指定)
	,selKigyo          : $("#idKigyoSelector").val()						//選択企業CD
	,selTenpo          : $("#idTenpoSelector").val()						//選択店舗INDEX
	,selBusyo          : $("select[name=selBusyo]").val()					//選択部署CD
	,rdoSyainKbn       : $("input[name=rdoSyainKbn]:checked").val()			//従業員区分(0:社員 1:ＰＡ 2:全員)
	,txtSyainCd        : document.frmSearch.txtSyainCd.value				//従業員CD
	,rdoBirthDay       : $("input[name=rdoBirthDay]:checked").val()			//年齢(0:18歳以上 1:18歳未満 2:全員)
	,hidDateFrom       : document.frmSearch.hidDateFrom.value				//対象日付(from)
	,hidDateTo         : document.frmSearch.hidDateTo.value					//対象日付(to)
	,hidDateCopyS      : document.frmSearch.hidDateCopyS.value				//対象先対象日付(from)
	,hidDateCopyE      : document.frmSearch.hidDateCopyE.value				//複写先対象日付(to)
	,selKanriKubun_1   : $("select[name=selKanriKubun_1]").val()			//管理区分1
	,selKanriKubun_2   : $("select[name=selKanriKubun_2]").val()			//管理区分2
	,selKanriKubun_3   : $("select[name=selKanriKubun_3]").val()			//管理区分3
	,txtTimeFrom       : $("input[name=txtTimeFrom]").val()					//警告条件 時間(from)
	,txtTimeTo         : $("input[name=txtTimeTo]").val()					//警告条件 時間(to)
	,txtWorkTimeFrom   : $("input[name=txtWorkTimeFrom]").val()				//警告条件 労働時間(from)
	,txtWorkTimeTo     : $("input[name=txtWorkTimeTo]").val()				//警告条件 労働時間(to)
	,txtRestTime       : $("input[name=txtRestTime]").val()					//警告条件 休憩時間
	,chkShinseiYotei   : jShinseiYotei								        //申請/予定を表示する
	,chkJinkenhi       : jJinkenhi								            //人件費予算/予測を表示する
	,chkHituyoNinzu    : jHituyoNinzu								        //必要合計人数を表示する
	,chkKeikokusha     : jKeikokusha								        //警告者のみ表示する
	,chkShozokuTanni_Tenpo: jShozokuTanni_Ten								//所属単位表示(店舗)
	,chkShozokuTanni_Busho: jShozokuTanni_Bus								//所属単位表示(部署)
	,rdoNyuryoku       : $("input[name=rdoNyuryoku]:checked").val()	        //入力方法(0:シフトパターン選択 1:時間入力 2:シフトパターン順＋時間入力)
	,rdoCopyToDisplay  : $("input[name=rdoCopyToDisplay]:checked").val()	//複写先表示内容(0:複写元表示情報 1:複写先情報を優先 2:複写先申請情報（休暇のみ）を優先 3:複写先申請情報を優先)
	,hidSort           : $("input[name=rdoSort]:checked").val()				//ソート順(0:シフトパターン順 1:入力順 2:部署順)
	,hidShiftRestCheck : $("input[name=hidShiftRestCheck]").val()			//ｼﾌﾄ可能時間
	,hidKitenbi        : $("input[name=hidKitenbi]").val()					//基点日
    ,hidUseAppApply    : document.frmSearch.hidUseAppApply.value            //アプリ申請機能の利用企業の場合に1
	,hidStartMode      : '<%=CStr(Request("hidStartMode"))%>'
	,hidPageMove       : $('#hidPageMove').val()		                    //画面遷移モード
	,hidFlagManageBusho : $("#idBushoSelector_FlagManageBusho").val()		//部署管理単位
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
			//処理正常

		}
	})
}


//更新処理
function afKoushinClick(){

    var jColHour;
    var jColMin;
    var jHidCelVal;
    var jShiftSum = new Array(<%=P_CON_DAY_HOURS %>);
    var jConfirmMsgFlg = true;
    var jShiftTotal = 0;
    var xIdx

	//ﾌｪｰｽﾞの設定
	document.frmTime.hidPhase.value = 2;

	var jRow
	//入力ﾁｪｯｸ
	for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		if (afCheckKinmuKubun(jRow)==false){return false;}

		if (($('#hidTaishokusha' + jRow).val() != '' || $('#hidOuenNG' + jRow).val() != '') && $('#hidKinmuKubun' + jRow).val() != 'O2') {
		    alert('以下の従業員はシフト配置できません。\n　・退職者\n　・応援不可');
		    return false;
		}
    }

    if ($('#hidKensakuJouken_ForCheck').val() == 2 && $('#hidHyojiJouken_ForCheck').val() == 1) {
        //複写時かつ日付指定の場合、複写元と表示のシフト合計人数を比較
	    for (jColHour = 0; jColHour <= <%=P_CON_DAY_HOURS %>; jColHour++) {
		    jShiftSum[jColHour] = 0;
		    if ($('#hidShiftSumNinzuKubun').val() == 0){
		        //総時間数換算
	            for (jColMin = 0; jColMin <= <%=P_CON_QUARTER_HOURS %>; jColMin++) {
            	    for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		                jHidCelVal = document.getElementsByName('hidcel' + jRow)[jColMin + jColHour * 4].value;
		                if (jHidCelVal == '1' || (jHidCelVal == '2' && $('#hidselBusyo').val() == 'NOSELECT')) {
		                    //自店舗データか、他部署データ(部署選択無し時のみ)
		                    jShiftSum[jColHour] = jShiftSum[jColHour] + 1;
		                }
		            }
		        }
		        jShiftSum[jColHour] = Math.round(jShiftSum[jColHour] / 4 + 0.49);
		    }else{
		        //'総人数換算
        	    for(jRow=0; jRow<=document.frmTime.hidMaxRow.value; jRow++){
		            for (jColMin = 0; jColMin <= <%=P_CON_QUARTER_HOURS %>; jColMin++) {
		                jHidCelVal = document.getElementsByName('hidcel' + jRow)[jColMin + jColHour * 4].value;
		                if (jHidCelVal == '1' || (jHidCelVal == '2' && $('#hidselBusyo').val() == 'NOSELECT')) {
		                    //自店舗データか、他部署データ(部署選択無し時のみ)
		                    jShiftSum[jColHour] = jShiftSum[jColHour] + 1;
		                    break;
		                }
		            }
    		    }
		    }
	    }

        //各時間帯のｼﾌﾄ時間を合計
        for(jIdx = 0; jIdx <= <%=P_CON_DAY_HOURS %>; jIdx++){
            jShiftTotal = jShiftTotal + jShiftSum[jIdx];
        }

        if ($('#hidCopyFromSum').val() != jShiftTotal) {
            //複写時かつ日付指定の場合、複写元と表示のシフト合計人数が違えば確認メッセージ内容変更
            jConfirmMsgFlg = false;
        }
    }
    
	//24時間ﾁｪｯｸ
	if (afCheck24HourAll()==false){return false;}

	//休憩最大回数チェック⇒処理OKの後、更新確認メッセージ＆更新処理を行う
	afCheckRestMax_ByAjax(jConfirmMsgFlg);

//↓↓↓↓↓↓↓↓↓↓↓↓checkrest_max.aspに移動
//	//更新確認メッセージ
//	if (confirm(MSG_COMF003)==false){return false;}
//
//	//更新処理
//	afMeisaiExecute();
}


//メール送信処理
function afMailClick(){

	//入力チェック
	if ($('input[name=chkMailSend]:checked').length==0){
		alert(MSG_ERR008_1);
		return false;
	}

	//Ajax開始処理
	asExexute_AjaxStart();

	 //Ajax処理
	 $("#divMailSend").load("../tef060/mail.asp"
	, {
     hidUseAppApply : document.frmSearch.hidUseAppApply.value //アプリ申請機能の利用企業の場合に1
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
			//Android2.x 対応
			agOpenPopupHideIdName = 'idDivMain';
			//画面表示
			cfOpenPopup('divMailSend');
		}
	})

}



//-->
</script>
<%
End Sub
%>