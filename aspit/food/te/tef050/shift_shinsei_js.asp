<!-- shift_shinsei_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: shift_shinsei_js.asp
'*  機能概要　　　: 申請設定画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'*				  : Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*                : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                : Rev 20.6.15  No.159 シフト入力で2桁の勤務区分を対応（s-1068） by 吉村み
'************************************************************************
%>

<%
Sub asJavaScript_Shift_Shinsei()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Shift_Shinsei()
'*  機能概要　　: シフト申請設定画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓


	//勤務区分セレクトの作成
	if ($("#idSelShinseiShain").length){
		asExecuteKinmuKubunList();
	}

<%	Select Case apstrPhase
		Case P_CON_SHINSEI_TOUROKU, P_CON_SHINSEI_KOUSHIN, P_CON_SHINSEI_SAKUJO
			If apintErrCd <> P_CON_ERR_DB_ERROR Then %>
				//明細画面再読込
				if ($('#divMeisai').html()!=''){

					//従業員名称のリセット
					$('#idSyainNm').html('');

					//再読込フラグをセット
					$('#idhidReLoadFlag').val('1');

					if ( afGetValue('idhidPhaseToMeisaiFlag')=='1' ){
						//確認画面から申請明細へ遷移
						<%if apstrPhase = P_CON_SHINSEI_TOUROKU Then  
						'新規登録時は「apstrShinseiShainCd」が空になるので現在表示されている社員CDのデータを再読み込みする%>
						    asLinkClick_ShiftKakunin($('#idhidClickShainCode').val());
						<%Else %>
						    asLinkClick_ShiftKakunin('<%=apstrShinseiShainCd%>');
						<%End If %>
					}else{
						//処理実行
						asLoadExecute("#divMeisaiJouken",<%= P_CON_PHASE_SEARCH %>);
					}
				}

<%			End If
	End Select%>


//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


	//------------------------------------------------
	// 閉じる押下時処理
	//------------------------------------------------
	$('#imgSubClose').click(function(){
	    cfClosePopup();
	})

	//------------------------------------------------
	// リセット押下時処理
	//------------------------------------------------
	$("#imgSubReset").click(function () {
		//リセット処理
		document.frmShinsei.reset();
		//各データ取得
		asExecuteKinmuKubunList();
		//disabled制御
		asSetShinseiDisabled();
	});


	//------------------------------------------------
	// 社員CD変更時処理
	//------------------------------------------------
	$("#idSelShinseiShain").change(function () {

		//先頭行を表示する
		$('#idSelShinseiBusho').val('0');
		//各データ取得
		asExecuteKinmuKubunList();
	});

	//------------------------------------------------
	// 勤務区分変更時処理
	//------------------------------------------------
	$("#idSelShinseiKinmu").change(function () {

		var jShubetu
		jShubetu = $('#idSelShinseiKinmu').val();
		jShubetu = jShubetu.substr(0,1);	//[種別 0:出勤/1:欠勤]
		if (String(jShubetu) == '0'){
			//出勤
		}else{
			//休暇なので先頭行へ
			$('#idSelShinseiTenpo').val('0');
			$('#idSelShinseiBusho').val('0');
		}
		asSetShinseiDisabled();
	});
	
	//------------------------------------------------
	// 店舗CD変更時処理
	//------------------------------------------------
	$("#idSelShinseiTenpo").change(function () {
	    //各データ取得
	    if( $("#idhidOnlyKigyoBusho").val() == "<% = P_CON_BUSHO_RENDO_TENPO_BUSHO %>" ){
	        asExecuteMakeList('busho', 'idSelShinseiBusho');
	    }
	});

	//------------------------------------------------
	// 保存押下時処理
	//------------------------------------------------
	$("#imgSubSave").click(function () {

		//入力チェック
		if (afCheckShiftShinsei()==false){return false;}

		//Ajax入力チェック
		asShinseiLoadExecute('#divShiftShinsei_Check', '<%= P_CON_SHINSEI_CHECK %>');

	});

	//------------------------------------------------
	// 削除押下時処理
	//------------------------------------------------
	$("#imgSubDelete").click(function () {

		//確認メッセージ
		if (confirm(MSG_COMF004)==false){return false;}

		//処理実行
		asShinseiLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_SAKUJO %>');

	});



})


//勤務区分セレクトの取得
function asExecuteKinmuKubunList(){

	asExecuteMakeList('kintai', 'idSelShinseiKinmu');
}

//リスト作成の実行処理
function asExecuteMakeList(vPhase, vTarget){

	$('#' + vTarget).attr('disabled','disabled')

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $('#' + vTarget).load('shift_list.asp'
	, {
		 phase        : vPhase
		,selShainCode : $('#idSelShinseiShain').val()	//社員CD
		,selDate      : $('#idSelShinseiDate').val()	//日付
		,DefaultValue : $('#idhidShinseiKinmuDefault').val()	//初期値
		,DefaultTenpo : $('#idhidShinseiTenpoDefault').val()	//初期値(店舗CD)
        ,selTenpoCode : $('#idSelShinseiTenpo').val()   //店舗CD
		,DefaultBusho : $('#idhidShinseiBushoDefault').val()	//初期値(部署CD)
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
	        $('#' + vTarget).attr('disabled','');
	        switch(vPhase){
	            case 'kintai':
	                asExecuteMakeList('tenpo', 'idSelShinseiTenpo');
	                break;
	            case 'tenpo':
	                asExecuteMakeList('busho', 'idSelShinseiBusho');
	                break;
	            default:
	                //disabled制御
	                setTimeout( function() { asSetShinseiDisabled(); }, 100);
	                break;
	        }
		}
	})
}

var apShubetu = '';

//時間・店舗・部署のdisabled制御
function asSetShinseiDisabled(){

	var jShubetu
	jShubetu = $('#idSelShinseiKinmu').val();
	jShubetu = jShubetu.substr(0,1);	//[種別 0:出勤/1:欠勤]
	var jShukkinOKFlg = false;
	var jTimeDisableFlg = false;
	if (String($('#idSelShinseiKinmu').val().substr(1,1))=='a'){
		//オマカセの場合、時間、店舗・部署の入力不可
		jShukkinOKFlg = true;
		jTimeDisableFlg = true;
	}
	if (String(jShubetu) == '1'){
		//欠勤の場合、時間の入力不可
		jTimeDisableFlg = true;
	}

	//店舗・部署のdisabled制御
	if (String(jShubetu) == '0'){
		//出勤
		if ( afGetValue('idhidShinseiOuenEnabled')=='0' ){
			//応援不可なので、使用不可
			$('#idSelShinseiTenpo').attr('disabled','disabled');
			$('#idSelShinseiBusho').attr('disabled','disabled');
			//新規作成時、店舗・部署は所属に自動的にセット
			if (cfIsSelectBox('idSelShinseiDate')==true){
				$('#idSelShinseiTenpo').val(0);
				$('#idSelShinseiBusho').val(0);
			}
		}else{
			//応援可能なので、使用可
			$('#idSelShinseiTenpo').attr('disabled','');
			$('#idSelShinseiBusho').attr('disabled','');
			//新規作成時、部署は初期値にセット
			if (cfIsSelectBox('idSelShinseiDate')==true && apShubetu!=jShubetu){
				$('#idSelShinseiTenpo').val($('#idhidShinseiTenpoDefault').val());
				$('#idSelShinseiBusho').val('<%=apstrShinseiBushoCd%>');
			}
		}
	}else{
		//欠勤なので店舗・部署を使用不可
		$('#idSelShinseiTenpo').attr('disabled','disabled');
		$('#idSelShinseiBusho').attr('disabled','disabled');
	}
	if (jShukkinOKFlg==true){
		//オマカセの場合、所属店舗・所属部署で使用不可
		$('#idSelShinseiTenpo').val(0);
		$('#idSelShinseiBusho').val(0);
		$('#idSelShinseiTenpo').attr('disabled','disabled');
		$('#idSelShinseiBusho').attr('disabled','disabled');
	}

	//時間のdisabled制御
	if (jTimeDisableFlg==true){
		//使用不可
		$('#idSelShinseiShukkinHour').val('99');
		$('#idSelShinseiShukkinMinute').val('99');
		$('#idSelShinseiTaikinHour').val('99');
		$('#idSelShinseiTaikinMinute').val('99');
		$('#idSelShinseiShukkinHour').attr('disabled','disabled');
		$('#idSelShinseiShukkinMinute').attr('disabled','disabled');
		$('#idSelShinseiTaikinHour').attr('disabled','disabled');
		$('#idSelShinseiTaikinMinute').attr('disabled','disabled');
	}else{
		//使用可
		$('#idSelShinseiShukkinHour').attr('disabled','');
		$('#idSelShinseiShukkinMinute').attr('disabled','');
		$('#idSelShinseiTaikinHour').attr('disabled','');
		$('#idSelShinseiTaikinMinute').attr('disabled','');
	}
	
	//種別の保持
	apShubetu = jShubetu;
}


//入力チェック
function afCheckShiftShinsei(){

//出勤時間・退勤時間
	//妥当性チェック
	if (afCheckTime('idSelShinseiShukkinHour', 'idSelShinseiShukkinMinute')==false){return false;}
	if (afCheckTime('idSelShinseiTaikinHour', 'idSelShinseiTaikinMinute')==false){return false;}

	//出勤・退勤チェック
	var jShubetu
	jShubetu = $('#idSelShinseiKinmu').val();
	jShubetu = jShubetu.substr(0,1);	//[種別 0:出勤/1:欠勤]
	if (String(jShubetu) == '0'){
		if ($('#idSelShinseiKinmu').val()!='0a'){
			//出勤(オマカセ以外)なので時間必須
			if ($('#idSelShinseiShukkinHour').val()=='99' || $('#idSelShinseiTaikinHour').val()=='99'){
				alert('勤務区分が出勤の場合は、時間を入力して下さい。');
				if ($('#idSelShinseiShukkinHour').val()=='99'){
					$('#idSelShinseiShukkinHour').focus();
				}else{
					$('#idSelShinseiTaikinHour').focus();
				}
				return false;
			}
		}
	}else{
		//欠勤なので時間は空白
		if ($('#idSelShinseiShukkinHour').val()!='99' || $('#idSelShinseiTaikinHour').val()!='99'){
			alert('勤務区分が休暇の場合は、時間を入力できません。');
			if ($('#idSelShinseiShukkinHour').val()!='99'){
				$('#idSelShinseiShukkinHour').focus();
			}else{
				$('#idSelShinseiTaikinHour').focus();
			}
			return false;
		}
	}

//コメント
	if ($('#idSelShinseiComment').length){
		//SQLチェック
		cfValidateSQL_ById('idSelShinseiComment');
		//桁数チェック	
		if ( cfValidateLength_ById('idSelShinseiComment', 100)==false ){return false;}
	}

	return true;
}



//時間の妥当性チェック
function afCheckTime(idHour, idMinute){

	if ($('#' + idHour).val()=='99' && $('#' + idMinute).val()!='99'){
		alert('時間を入力して下さい');
		$('#' + idHour).focus();
		return false;
	}else if($('#' + idHour).val()!='99' && $('#' + idMinute).val()=='99'){
		alert('時間を入力して下さい');
		$('#' + idMinute).focus();
		return false;
	}
	return true;
}


//保存ボタン・削除ボタン押下処理
function asShinseiLoadExecute(vTarget, vPhase){


	//各種値
    var jKinmuKbn = $('#idSelShinseiKinmu').val();
	var jShubetu  = jKinmuKbn.substr(0,1);
	jKinmuKbn = jKinmuKbn.substr(1,2);
	var jShukkin = '';
	var jTaikin = '';
	if ( $('#idSelShinseiShukkinHour').val()!='' ){
		jShukkin = $('#idSelShinseiShukkinHour').val() + ':' + $('#idSelShinseiShukkinMinute').val();
	}
	if ( $('#idSelShinseiTaikinHour').val()!='' ){
		jTaikin = $('#idSelShinseiTaikinHour').val() + ':' + $('#idSelShinseiTaikinMinute').val();
	}
	var jComment = '';
	if ($('#idSelShinseiComment').length){
		jComment = $('#idSelShinseiComment').val();
	}
	

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load('shift_shinsei.asp'
	, {
	 processing  : vPhase
	,hidShinseiType : $('#idhidShinseiType').val()	//[0:単日ｺﾒﾝﾄ/1:範囲ｺﾒﾝﾄ]
	//明細部引継項目
	,hidShinseiDate    : afGetValue('idhidShinseiDate')
	,hidShinseiShukkin : afGetValue('idhidShinseiShukkin')
	,hidShinseiShukkinOKFlg : afGetValue('idhidShinseiShukkinOKFlg')
	,hidShinseiShain   : afGetValue('idhidShinseiShain')
	//申請画面引継項目
	,hidPhase : afGetValue('idhidPhase')
	//入力した値
	,ShinseiDate    : $('#idSelShinseiDate').val()	//日付[yyyy/mm/dd]
	,ShinseiShukkin : jShukkin	//出勤時間
	,ShinseiTaikin  : jTaikin	//退勤時間
	,ShinseiShain   : $('#idSelShinseiShain').val()	//社員CD
	,ShinseiKinmu   : jKinmuKbn	//勤務区分
	,ShinseiShubetu : jShubetu	//勤務種別[0:出勤 / 1:休暇]
	,ShinseiTenpo   : $('#idSelShinseiTenpo').val()	//店舗CD
	,ShinseiBusho   : $('#idSelShinseiBusho').val()	//部署CD
	,ShinseiComment : EscapeSJIS(jComment)	//コメント
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
		}
	})
}


//-->
</script>
<%
End Sub
%>

<%
Sub asJavaScript_Shift_Shinsei_Check()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Shift_Shinsei_Check()
'*  機能概要　　: シフト申請設定画面の入力チェックJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

<%	If apintErrCd = P_CON_ERR_START_TIME Then %>
	//シフト時間跨ぎエラー
		alert('時間設定は、シフト開始時間(<%=apstrShiftStartTime%>)をまたがない範囲を入力してください');

<%	ElseIf apintErrCd = P_CON_ERR_JUFUKU Then %>
	//重複エラー
		alert('重複する時間は入力できません。\n\n既に登録されている\n<%=apstrShinseiJufukuErrText%>\nの時間に重複しないように入力してください。');

<%	ElseIf apintErrCd = P_CON_ERR_KINMU_REST Then %>
	//勤務区分エラー【休暇が存在(既に休暇データが存在)】
		alert('既に休暇のデータが存在するため、出勤は登録できません。');

<%	ElseIf apintErrCd = P_CON_ERR_KINMU_SHUKKIN Then %>
	//勤務区分エラー【種別が異なる(既に出勤データが存在)】
		alert('既に出勤のデータが存在するため、休暇は登録できません。');

<%	ElseIf apintErrCd = P_CON_ERR_KINMU_KUBUN Then %>
	//勤務区分エラー【区分が異なる】
		if (confirm('他店舗でシフト申請されていますが、勤務区分を上書きしてよろしいですか？')==false){
			return false;
		}
		if ($('#idhidPhase').val()=='<%= P_CON_SHINSEI_NEW %>'){
			//新規登録
			if (confirm(MSG_COMF002)==false){return false;}
			asShinseiLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_TOUROKU %>');
		}else{
			//更新処理
			if (confirm(MSG_COMF003)==false){return false;}
			asShinseiLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_KOUSHIN %>');
		}
<%	ElseIf apintErrCd = P_CON_ERR_TENPO_BUSHO_NONE Then %>
    //店舗部署設定マスタが無し
		alert('店舗部署設定マスタが設定されていません。');

<%	ElseIf aplngShinseiRegisterdCount > 0 And apstrShinseiType = "0" Then %>
	//コメント更新メッセージ
		var jMessage = '申請済の<%=apstrShinseiRegisterdData%>さんのシフトは、\n入力したコメントで上書されます。\n\n';
		if ($('#idhidPhase').val()=='<%= P_CON_SHINSEI_NEW %>'){
			//新規登録
			if (confirm(jMessage + MSG_COMF002)==false){return false;}
			asShinseiLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_TOUROKU %>');
		}else{
			//更新処理
			if (confirm(jMessage + MSG_COMF003)==false){return false;}
			asShinseiLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_KOUSHIN %>');
		}

<%	Else %>
	//エラー無し
		if ($('#idhidPhase').val()=='<%= P_CON_SHINSEI_NEW %>'){
			//新規登録
			if (confirm(MSG_COMF002)==false){return false;}
			asShinseiLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_TOUROKU %>');
		}else{
			//更新処理
			if (confirm(MSG_COMF003)==false){return false;}
			asShinseiLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_KOUSHIN %>');
		}

<%	End If %>

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


})



//-->
</script>
<%
End Sub
%>