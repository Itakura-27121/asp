<!-- timeRecorder_js.asp -->
<%
'************************************************************************
'*  ファイル名  : timeRecorder_js.asp
'*  機能概要    : タイムレコーダー画面のJavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 12.8.2 ボタン名称改善＆800×600サイズ対応 by 神田
'*              : Rev 12.11.21 iOS6,Android4対応 by 高木
'*              : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 15.6.22 デバイス判定対応 by 吉村
'*              : Rev 17.9.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 吉村み
'*              : Rev 18.2.11 No.17_053  -ボタン長押しによるスクロール対応 by 高木
'*              : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>

<%
Sub asJavaScript_timeRecorder()
'************************************************************************
'*  関数名      : Sub asJavaScript_timeRecorder()
'*  機能概要    : タイムレコーダー部のJavaScript関数
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.2.6 新規作成 by 神田
'*              : Rev 12.11.21 iOS6,Android4対応 by 高木
'*              : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 15.6.22 デバイス判定対応（cfGetDeviceType→cfEqDeviceType） by 吉村
'*              : Rev 18.2.11 No.17_053  -ボタン長押しによるスクロール対応 by 高木
'*              : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%	Call csFuncIsCode()
	Call csFuncChkLength()
	Call csFuncIsBlank() %>

//JavaScript用変数
var J_SHUKKIN     = '<%= G_CON_TB_DAKOKU_KUBUN_SHUKKIN %>';		//出勤[1]
var J_TAIKIN      = '<%= G_CON_TB_DAKOKU_KUBUN_TAIKIN %>';		//退勤[2]
var J_NYUTEN      = '<%= G_CON_TB_DAKOKU_KUBUN_NYUTEN %>';		//入店[3]
var J_SHUTEN      = '<%= G_CON_TB_DAKOKU_KUBUN_SHUTEN %>';		//出店[4]
var J_REST_START  = '<%= G_CON_TB_DAKOKU_KUBUN_REST_START %>';	//休憩開始[5]
var J_REST_END    = '<%= G_CON_TB_DAKOKU_KUBUN_REST_END %>';	//休憩終了[6]
var J_REST_MINUTE = '<%= G_CON_TB_DAKOKU_KUBUN_REST_MINUTE %>';	//休憩(分数指定)[7]
var J_COUNT1      = '<%= G_CON_TB_DAKOKU_KUBUN_COUNT1 %>';		//カウント1[8]
var J_COUNT2      = '<%= G_CON_TB_DAKOKU_KUBUN_COUNT2 %>';		//カウント2[9]
var J_COUNT3      = '<%= G_CON_TB_DAKOKU_KUBUN_COUNT3 %>';		//カウント3[10]

var apSearchFlag = true;	//検索フラグ[true:検索可能 false:検索不可]

var J_COUNT_RELOAD = 6;     //画面再表示間隔(6H)
var apCountHour = 0;

$(function(){
//初期表示処理

	//初めに、ローカルサーバー日付差分を取得
	asGetDeltaLocalServerTime();

	// 初期化処理
	asSetClock();

	//出勤者一覧取得処理
	asSearchShukkinList();

	//GPS取得処理
	asSetGPS_OnLoad();

	//ボタン背景色設定
	asSetButtonBackGroundColor();
	
	//従業員CDが存在する場合、フォーカスセット
	if (document.frmMain.txtSearchJugyouin){
		document.frmMain.txtSearchJugyouin.focus();
	}

	//800×600の場合
	//従業員一覧スクロール縦幅セット
	asJugyouinScrollSet();
	//ボタンmarginの横幅セット
	asInputButtonMarginSet();



//各イベント処理
	/* 各ボタンfocus blur処理 */
	//出勤
	$('#btnShukkin').mouseout( function (){
		$('#btnShukkin').removeClass('Button_Shukkin_on');
		$('#btnShukkin').addClass('Button_Shukkin_off');
	});
	$('#btnShukkin').mouseover( function (){
		$('#btnShukkin').removeClass('Button_Shukkin_off');
		$('#btnShukkin').addClass('Button_Shukkin_on');
	});
	//休憩開始
	$('#btnRestStart').mouseout( function (){
		$('#btnRestStart').removeClass('Button_RestStart_on');
		$('#btnRestStart').addClass('Button_RestStart_off');
	});
	$('#btnRestStart').mouseover( function (){
		$('#btnRestStart').removeClass('Button_RestStart_off');
		$('#btnRestStart').addClass('Button_RestStart_on');
	});
	//休憩終了
	$('#btnRestEnd').mouseout( function (){
		$('#btnRestEnd').removeClass('Button_RestEnd_on');
		$('#btnRestEnd').addClass('Button_RestEnd_off');
	});
	$('#btnRestEnd').mouseover( function (){
		$('#btnRestEnd').removeClass('Button_RestEnd_off');
		$('#btnRestEnd').addClass('Button_RestEnd_on');
	});
	//退勤
	$('#btnTaikin').mouseout( function (){
		$('#btnTaikin').removeClass('Button_Taikin_on');
		$('#btnTaikin').addClass('Button_Taikin_off');
	});
	$('#btnTaikin').mouseover( function (){
		$('#btnTaikin').removeClass('Button_Taikin_off');
		$('#btnTaikin').addClass('Button_Taikin_on');
	});
	//確定
	$('#btnKakutei').mouseout( function (){
		$('#btnKakutei').removeClass('Button_Kakutei_on');
		$('#btnKakutei').addClass('Button_Kakutei_off');
	});
	$('#btnKakutei').mouseover( function (){
		$('#btnKakutei').removeClass('Button_Kakutei_off');
		$('#btnKakutei').addClass('Button_Kakutei_on');
	});
	//入店
	$('#btnNyuten').mouseout( function (){
		$('#btnNyuten').removeClass('Button_Nyuten_on');
		$('#btnNyuten').addClass('Button_Nyuten_off');
	});
	$('#btnNyuten').mouseover( function (){
		$('#btnNyuten').removeClass('Button_Nyuten_off');
		$('#btnNyuten').addClass('Button_Nyuten_on');
	});
	//退店
	$('#btnTaiten').mouseout( function (){
		$('#btnTaiten').removeClass('Button_Taiten_on');
		$('#btnTaiten').addClass('Button_Taiten_off');
	});
	$('#btnTaiten').mouseover( function (){
		$('#btnTaiten').removeClass('Button_Taiten_off');
		$('#btnTaiten').addClass('Button_Taiten_on');
	});
	//XX休憩1
	$('#btnRestTime_1').mouseout( function (){
		$('#btnRestTime_1').removeClass('Button_RestTime_on');
		$('#btnRestTime_1').addClass('Button_RestTime_off');
	});
	$('#btnRestTime_1').mouseover( function (){
		$('#btnRestTime_1').removeClass('Button_RestTime_off');
		$('#btnRestTime_1').addClass('Button_RestTime_on');
	});
	//XX休憩2
	$('#btnRestTime_2').mouseout( function (){
		$('#btnRestTime_2').removeClass('Button_RestTime_on');
		$('#btnRestTime_2').addClass('Button_RestTime_off');
	});
	$('#btnRestTime_2').mouseover( function (){
		$('#btnRestTime_2').removeClass('Button_RestTime_off');
		$('#btnRestTime_2').addClass('Button_RestTime_on');
	});
	//ｶｳﾝﾄ1
	$('#btnCount_1').mouseout( function (){
		$('#btnCount_1').removeClass('Button_Count_on');
		$('#btnCount_1').addClass('Button_Count_off');
	});
	$('#btnCount_1').mouseover( function (){
		$('#btnCount_1').removeClass('Button_Count_off');
		$('#btnCount_1').addClass('Button_Count_on');
	});
	//ｶｳﾝﾄ2
	$('#btnCount_2').mouseout( function (){
		$('#btnCount_2').removeClass('Button_Count_on');
		$('#btnCount_2').addClass('Button_Count_off');
	});
	$('#btnCount_2').mouseover( function (){
		$('#btnCount_2').removeClass('Button_Count_off');
		$('#btnCount_2').addClass('Button_Count_on');
	});
	//ｶｳﾝﾄ3
	$('#btnCount_3').mouseout( function (){
		$('#btnCount_3').removeClass('Button_Count_on');
		$('#btnCount_3').addClass('Button_Count_off');
	});
	$('#btnCount_3').mouseover( function (){
		$('#btnCount_3').removeClass('Button_Count_off');
		$('#btnCount_3').addClass('Button_Count_on');
	});

	//従業員CDテキストEnter押下処理
	if (document.frmMain.txtSearchJugyouin){
		$('#idTxtSearchJugyouin').keydown(function(e){
			if (cfIsKeyPressEnter(event)){
				//Enter押下時
				if (document.frmMain.txtSetPassWord){
					//パスワードが存在する場合、パスワードにフォーカスセット
					document.frmMain.txtSetPassWord.focus();
				}else{
					//パスワードが存在しない場合、検索実行
					$('#idImgJugyouinSearch').click();
				}
			}
		});
	}

	//パスワードテキストEnter押下処理
	if (document.frmMain.txtSetPassWord){
		$('#idTxtSetPassWord').keydown(function(e){
			if (cfIsKeyPressEnter(event)){
				//Enter押下時、検索実行
				$('#idImgJugyouinSearch').click();
			}
		});
	}

	//windowのリサイズ時処理
	if (cfEqDeviceType(G_CON_DEVICE_PC)) {
		$(window).resize(function(){
			//出勤者一覧・出勤予定者一覧スクロール縦幅セット
			asTableScrollSet();
			//800×600の場合
			//従業員一覧スクロール縦幅セット
			asJugyouinScrollSet();
		});
	}

	//flickableできるように
	if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
		//PC以外(iOS Android)
		var jUserAgent = navigator.userAgent;
		if (jUserAgent.indexOf('Android 2') > 0 || jUserAgent.indexOf('OS 4') > 0 || jUserAgent.indexOf('OS 5') > 0){
			//Android 2、iOS 4、iOS 5 であれば
			$('#divJugyouinList').width(321);
			$('#divFlickableSpace').show();
			$('#divJugyouinList').flickable();
			
		}
	}

    //従業員一覧が５件以内の場合、[▲][▼]ボタンは非表示
	if($("#hidJugyouinIchiranDataCnt").val()-0 <= 5){
	    $("#idSearchShainPrev").hide();
	    $("#idSearchShainNext").hide();
	}

});



/*************************
  画面表示系の関数
 *************************/

//ローカル日付とサーバー日付の差分を取得[秒数で取得]
function asGetDeltaLocalServerTime(){

	var jLocalTime = new Date();
	var jLocalSec  = jLocalTime.getTime();
	var jServerTime = new Date( $('#IDhidServerNowTime').val() );
	var jServerSec  = jServerTime.getTime();
	var jDelta = (jServerSec - jLocalSec) / 1000;
	$('#IDhidDeltaLocalServerTime').val(jDelta);
}

//時計関数
function asSetClock(){

	var jTime = $('#IDhidServerNowTime').val();
	var jLocalNow = new Date();
	var Lyear  = jLocalNow.getFullYear();
	var Lmonth = jLocalNow.getMonth() + 1;
	    Lmonth = cfRight('0' + Lmonth, 2)
	var Ldate  = jLocalNow.getDate();
	    Ldate  = cfRight('0' + Ldate, 2)
	var Lday   = jLocalNow.getDay();
	var Lhour   = jLocalNow.getHours();
	    Lhour   = cfRight('0' + Lhour, 2)
	var Lminute = jLocalNow.getMinutes();
	    Lminute = cfRight('0' + Lminute, 2)
	var Lsecond = jLocalNow.getSeconds();
	    Lsecond = cfRight('0' + Lsecond, 2)
	    jLocalNow = Lyear + '/' + Lmonth + '/' + Ldate + ' ' + Lhour + ':' + Lminute + ':' + Lsecond
	$('#IDhidServerNowTime').val( cfTimeAdd('s', $('#IDhidDeltaLocalServerTime').val(), jLocalNow) )

	today = new Date( $('#IDhidServerNowTime').val() );
	var dayArray = new Array("日曜日","月曜日","火曜日","水曜日","木曜日","金曜日","土曜日");
	var year  = today.getFullYear();
	var month = today.getMonth() + 1;
	    month = cfRight('0' + month, 2)
	var date  = today.getDate();
	    date  = cfRight('0' + date, 2)
	var day   = today.getDay();
	var hour   = today.getHours();
	    hour   = cfRight('0' + hour, 2)
	var minute = today.getMinutes();
	    minute = cfRight('0' + minute, 2)
	var second = today.getSeconds();
	    second = cfRight('0' + second, 2)

	//デジタル時計のセット
	//年月日
	$('#title_year').text(year);
	$('#title_month').text(month);
	$('#title_date').text(date);
	$('#title_day').text(dayArray[day]);
	//時間
	$('#title_hour').text(hour);
	$('#title_minute').text(minute);
	$('#title_second').text(second);

	//アナログ時計のセット
	$('#clock_hours_hand').rotate(hour*30+minute/2);
	$('#clock_minutes_hand').rotate(minute*6+second/10);
	$('#clock_seconds_hand').rotate(second*6);
	setTimeout("asSetClock()",1000);

	//XX:00:00 になったとき
	if (minute == '00' && second == '00'){
//	//本日日付・前日日付の判断		←※従業員検索時に本日日付を再取得するので、処理削除 2012/06/08
//		var jTimeVal = hour + ':00'
//		if (jTimeVal == document.frmMain.hidChangeoverTime.value){
//			//日付切替時間の場合、本日日付・前日日付を変更
//			var jToDay   = cfDateAdd('d', 1, document.frmMain.hidToDay.value);
//			    jToDay   = jToDay.substr(0, 10);
//			var jZenjitu = document.frmMain.hidToDay.value;
//			document.frmMain.hidToDay.value   = jToDay
//			document.frmMain.hidZenjitu.value = jZenjitu
//		}

        if(apCountHour == J_COUNT_RELOAD){
            //画面再表示処理
	        document.frmReload.submit();
        }else{
    	    //予定者一覧の表示・非表示セット
		    var hourOff
		    var hourOn
		    //非表示にする時間
		    if (hour == '00'){
			    hourOff = 23;
		    }else{
			    hourOff = cfRight('0' + (today.getHours() - 1), 2);
		    }
		    //表示する時間
		    hourOn = today.getHours() + 3;
		    if (hourOn > 23){
			    hourOn = hourOn - 24
		    }
		    hourOn = cfRight('0' + hourOn, 2);
		    //表示・非表示処理
		    $('.tdHour_' + hourOff).addClass('nodisp');
		    $('.tdHour_' + hourOn).removeClass('nodisp');

		    //予定者を従業員ごとに表示・非表示処理
		    asShowYoteiListRowInformation();
	    }
	}else if(minute == '59' && second == '59'){
        //経過時間をカウント(再表示直後にカウントされるのでこのタイミングで行う)
        apCountHour = apCountHour + 1;
	}
}


//従業員一覧の縦幅セット
//※800×600の場合のみ使用※
function asJugyouinScrollSet(){

	if ($('#IDhidDisplaySizeFlg').val()=='1'){

		if ( $('#divJugyouinList').length > 0 ){
			//従業員一覧テーブルが存在
			var jListHeight = $('#tblInputButton').height() - 55;
			$('#divJugyouinList').height(jListHeight);

		}else{
			//従業員CD検索の場合
			var jListHeight = $('#tblInputButton').height() - 10;
			$('#tblJugyouinCode').height(jListHeight);
		}

	}
}

//ボタンmarginの横幅セット
//※800×600の場合のみ使用※
function asInputButtonMarginSet(){

	if ($('#IDhidDisplaySizeFlg').val()=='1'){

		if ( $('#divJugyouinList').length > 0 ){
			//従業員一覧テーブルが存在

		}else{
			//従業員CD検索の場合
			var jWinWidth = $(window).width();
			var jCodeWidth = $('#tblJugyouinCode').width();
			var jButtonWidth = $('#tblInputButton').width();
			var jMargin = jWinWidth - jCodeWidth - jButtonWidth - 15;
			$('#divInputButton').css('padding-left',jMargin);
		}
	}
}


//スクロールテーブル縦幅セット
function asTableScrollSet(){

	//高さリセット
	$('#divScrollShukkinList').height('auto');
	$('#divScrollShukkinList').width('auto');
	$('#divScrollYoteiList').height('auto');
	$('#divScrollYoteiList').width('auto');

	//出勤者一覧・出勤予定者一覧のMAX高さを設定
	var jListHeight = $(window).height() - $('.divHeader').height() - 10;
	if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
//		jListHeight = jListHeight - 55;
		//-- $(window).height()では端末により表示が狭くなるため、
		//-- 画面左側の高さに合わせるように変更
		jListHeight = $("#idViewHeight").height() + $("#imgButtonBackGround").height() - 55;
	}

	//出勤者一覧の各高さ(画面読込時)
	var jShukkinHeight = $('#divShukkinList').height();
	var jShukkinTitleHeight = $('#divShukkinListTitle').height() + $('#tblShukkinListInfo').height() + $('#tblShukkinListHeader').height();
	//出勤予定者一覧の各高さ(画面読込時)
	var jYoteiHeight      = $('#divYoteiList').height();
	var jYoteiTitleHeight = $('#divYoteiListTitle').height() + $('#tblYoteiListHeader').height();

	if (jShukkinHeight + jYoteiHeight > jListHeight){
	//スクロールが発生している

		//flickableを解除
		if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
			//PC以外(iOS Android)
			var jUserAgent = navigator.userAgent;
			if (jUserAgent.indexOf('Android 2') > 0 || jUserAgent.indexOf('OS 4') > 0 || jUserAgent.indexOf('OS 5') > 0){
				//Android 2、iOS 4、iOS 5 であれば
				$('#divScrollShukkinList').flickable('disable');
				$('#divScrollYoteiList').flickable('disable');
			}
		}

		if ( jShukkinHeight > jListHeight*0.6 ){
			//6割以上が出勤者一覧の場合
			//最低でも画面の4割は予定者一覧を表示させる
			var jHeight = jListHeight*0.6 - jShukkinTitleHeight - 40;
			var jWidth  = $('#divScrollShukkinList').width() + 18;
			$('#divScrollShukkinList').height( jHeight );
			$('#divScrollShukkinList').width( jWidth );

			//出勤予定者
			var jHeight = jListHeight*0.4 - jYoteiTitleHeight - 25;
			var jWidth  = $('#tblYoteiListHeader').width() + 18;
			if ($('#divScrollYoteiList').height() > jHeight){
				//Scroll発生
				$('#divScrollYoteiList').height( jHeight );
				$('#divScrollYoteiList').width( jWidth );
			}else{
				//Scroll無し
				$('#divScrollYoteiList').height('auto');
				$('#divScrollYoteiList').width('auto');
			}
		}else{
			//出勤予定者のみスクロール
			var jHeight = jListHeight - jShukkinHeight - jYoteiTitleHeight - 25;
			var jWidth  = $('#tblYoteiListHeader').width() + 18;
			$('#divScrollYoteiList').height( jHeight );
			$('#divScrollYoteiList').width( jWidth );
		}

		//flickableできるように
		if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
			//PC以外(iOS Android)
			var jUserAgent = navigator.userAgent;
			if (jUserAgent.indexOf('Android 2') > 0 || jUserAgent.indexOf('OS 4') > 0 || jUserAgent.indexOf('OS 5') > 0){
				//Android 2、iOS 4、iOS 5 であれば
				$('#divScrollShukkinList').flickable('refresh');
				$('#divScrollYoteiList').flickable('refresh');
				$('#divScrollShukkinList').flickable('enable');
				$('#divScrollYoteiList').flickable('enable');
			}
		}
	}else{
	//スクロールが発生していない
		$('#divScrollShukkinList').height('auto');
		$('#divScrollShukkinList').width('auto');

		$('#divScrollYoteiList').height('auto');
		$('#divScrollYoteiList').width('auto');

		//flickableを解除
		if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
			//PC以外(iOS Android)
			var jUserAgent = navigator.userAgent;
			if (jUserAgent.indexOf('Android 2') > 0 || jUserAgent.indexOf('OS 4') > 0 || jUserAgent.indexOf('OS 5') > 0){
				//Android 2、iOS 4、iOS 5 であれば
				$('#divScrollShukkinList').flickable('disable');
				$('#divScrollYoteiList').flickable('disable');
			}
		}
	}
}

//ボタン背景色設定
function asSetButtonBackGroundColor(){

	jHeight = 125
	$('#imgButtonBackGround').height(jHeight);
}



/*************************
  従業員検索系の関数
 *************************/

//従業員検索処理
function asSearchJugyouin(vCode){

	//打刻中は検索できない
	if (apSearchFlag==false){return false;}

	//従業員情報リセット
	asResetJugyouinInfomation();
	//打刻情報リセット
	asResetDakokuTextValue();
	asResetNowTime();
	//ボタンdisabled制御
	asAllDisabledDakokuButton();

	//入力チェック
	if (afCheckJugyouinSearch()==false){return false;}

var jPassWord = '';
var jPassWordFlg = '';

	//値のセット
	document.frmMain.hidJugyouinCode.value = vCode;
	if (document.frmMain.txtSetPassWord){
		jPassWord = document.frmMain.txtSetPassWord.value;
		jPassWordFlg = 1;
	}

	//選択従業員の背景を変更
	if ($('#trJugyouin_' + vCode).length){
		$('#trJugyouin_' + vCode + ' td').addClass('SelectJugyouin');
	}

	//リセット
	$("#divMessage").html('');

	 //Ajax処理
	 $("#divMessage").load("checkZenjitu.asp"
	, {
	 hidKigyoCode      : document.frmMain.hidKigyoCode.value	//企業CD
	,hidTenpoCode      : document.frmMain.hidTenpoCode.value	//店舗CD
	,hidToDay          : document.frmMain.hidToDay.value		//本日日付
	,txtSearchJugyouin : document.frmMain.hidJugyouinCode.value	//検索従業員CD
	,txtSetPassWord    : jPassWord
	,hidPassWordFlg    : jPassWordFlg	//パスワードを表示しているかどうか[1:パスワード使用]
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
		}
	})
}

//従業員検索時入力チェック
function afCheckJugyouinSearch(){

	if (document.frmMain.txtSearchJugyouin){
		//数値チェック
		if (csFuncIsCode(document.frmMain.txtSearchJugyouin)==false){return false;}
		//必須チェック
		if (csFuncIsBlank(document.frmMain.txtSearchJugyouin, '従業員コード')==false){return false;}
	}
	if (document.frmMain.txtSetPassWord){
		//桁数チェック
		if (csFuncChkLength(document.frmMain.txtSetPassWord,8)==false){return false;}
	}

	return true;
}

//従業員情報をリセット
function asResetJugyouinInfomation(){

var jCode = document.frmMain.hidJugyouinCode.value;

	//選択従業員の背景を変更
	if ($('#trJugyouin_' + jCode).length){
		$('#trJugyouin_' + jCode + ' td').removeClass('SelectJugyouin');
	}

	document.frmMain.hidJugyouinCode.value = ""	//検索従業員CD
	document.frmMain.hidDakokuTime.value   = ""	//打刻日時
	document.frmMain.hidDakokuKubun.value  = ""	//打刻区分
	document.frmMain.hidMarumeTime.value   = ""	//まるめ時刻
	document.frmMain.hidCountNum.value     = ""	//ｶｳﾝﾄ数
}



/*************************
  出退勤ボタン系の関数
 *************************/

//出退勤クリック時間反映
function asSetNowTime(vTdIdName, vKubun){

//表示するtd・区分の初期値セット
var jTdIdName = vTdIdName;
var jKubun    = vKubun;

	//表示するtdをセット
	switch (jKubun){
		case J_REST_START:
		//○休憩開始○
			if ($('#IDhidTdRestStart_1').val()!='' || $('#IDhidTdRestEnd_1').val()!=''){
				//休憩2開始
				jTdIdName = 'tdRestStart_2';
				if ($('#IDhidTdRestStart_2').val()!='' || $('#IDhidTdRestEnd_2').val()!=''){
					//休憩3開始
					jTdIdName = 'tdRestStart_3';
				}
			}
			break;

		case J_REST_END:
		//○休憩終了○
			if ($('#IDhidTdRestEnd_1').val()!='' || $('#IDhidTdRestStart_2').val()!=''){
				//休憩2終了
				jTdIdName = 'tdRestEnd_2';
				if ($('#IDhidTdRestEnd_2').val()!='' || $('#IDhidTdRestStart_3').val()!=''){
					//休憩3終了
					jTdIdName = 'tdRestEnd_3';
				}
			}
			break;
	}

	//変更チェック処理
	switch (vKubun){
		case J_REST_START:
		case J_REST_END:
		//○休憩開始・休憩終了○
			if ($('#IDhidNowDakokuKubun').val()==jKubun){
				//同じボタン押下時
				if (confirm('時間を上書きしますが、よろしいですか？')==false){
					return false;
				}
			}else{
				//XX休憩押下後
				if ($('#IDhidNowDakokuKubun').val()==J_REST_MINUTE){
					if (confirm('時間を上書きしますが、よろしいですか？')==false){
						return false;
					}
				}
			}
			break;

		case J_COUNT1:
		case J_COUNT2:
		case J_COUNT3:
		//○カウント1～3○
			break;

		default:
		//○出勤・退勤・出店・退店○
			if ($('#IDhidNowDakokuKubun').val()==jKubun){
				if (confirm('時間を上書きしますが、よろしいですか？')==false){
					return false;
				}
			}
	}


	//現在打刻している区分をセット
	$('#IDhidNowDakokuKubun').val(jKubun);

	//時間をリセット
	asResetNowTime();

	//確定ボタン使用可
	$('#btnKakutei').attr('disabled','');
	$('#btnKakutei').removeClass('Button_Disabled_Kakutei');
	$('#btnKakutei').addClass('Button_Kakutei_off');

	//時間をセット
	today = new Date( $('#IDhidServerNowTime').val() );
	var year   = today.getFullYear();
	var month  = today.getMonth() + 1;
	var date   = today.getDate();
	var hour   = today.getHours();
	var minute = today.getMinutes();
	var second = today.getSeconds();
	var time   = cfRight('0' + hour, 2) + ':' + cfRight('0' + minute, 2);

	//各値をセット
	switch (jKubun){
		case J_COUNT1:
		case J_COUNT2:
		case J_COUNT3:
		//○カウント1～3○
			//値の取得
			var jDefault = $('#' + jTdIdName).text();
			if (jDefault==''){jDefault=0}
			//値のセット
			var jValue = Number(jDefault) + 1;
			$('#' + jTdIdName).text(jValue);
			break;

		default:
			$('#' + jTdIdName).text(time);
	}

	//背景色のセット
	$('#' + jTdIdName).addClass('SelectField');

	//打刻日時・打刻区分・まるめ時刻・ｶｳﾝﾄ数のセット
	var dakokutime = year + '/' + cfRight('0' + month, 2) + '/' + cfRight('0' + date, 2) + ' ' + 
	                 cfRight('0' + hour, 2) + ':' + cfRight('0' + minute, 2) + ':' + cfRight('0' + second, 2);
	var marumetime = afSetMarumeTime(time, jKubun);
	var count = 0;
	$('#IDhidDakokuTime').val(dakokutime);
	$('#IDhidDakokuKubun').val(jKubun);
	$('#IDhidMarumeTime').val(marumetime);
	$('#IDhidCountNum').val(count);


	//メッセージ表示
	var jHtml = '';
	jHtml = jHtml + '<span class="forMessage" id="spnMessage">';
	jHtml = jHtml + '未確定です！確定ボタンを押下してください！';
	jHtml = jHtml + '</span>';
	$('#divMessage').html(jHtml);
	//点滅処理
	if (apBlinkFlg != true){
		apBlinkFlg=true;
		asSetBlink();
	}
}

//XX休憩クリック時間反映
var apintRestTimeSum = 0;
function asSetRestTime(vMinute){

	//表示するtd・区分の初期値セット
	var jTdIdNameStart = 'tdRestStart_1';
	var jTdIdNameEnd   = 'tdRestEnd_1';
	var jKubun = J_REST_MINUTE;

	//表示するtd・区分をセット
	if ($('#IDhidTdRestStart_1').val()!='' || $('#IDhidTdRestEnd_1').val()!=''){
		//休憩2開始
		jTdIdNameStart = 'tdRestStart_2';
		jTdIdNameEnd   = 'tdRestEnd_2';
		if ($('#IDhidTdRestStart_2').val()!='' || $('#IDhidTdRestEnd_2').val()!=''){
			//休憩3開始
			jTdIdNameStart = 'tdRestStart_3';
			jTdIdNameEnd   = 'tdRestEnd_3';
		}
	}

	//変更チェック処理
	switch ($('#IDhidNowDakokuKubun').val()){
		case J_REST_START:
		case J_REST_END:
		//○休憩開始・休憩終了○
			if (confirm('時間を上書きしますが、よろしいですか？')==false){
				return false;
			}
	}

	//複数回押下しているか
	if ($('#IDhidNowDakokuKubun').val()!=J_REST_MINUTE){
		//他のボタンからきた場合、リセット
		apintRestTimeSum = 0
	}
	//休憩時間の累計
	apintRestTimeSum = apintRestTimeSum + vMinute;

	//現在打刻している区分をセット
	$('#IDhidNowDakokuKubun').val(J_REST_MINUTE);

	//時間をリセット
	asResetNowTime();

	//確定ボタン使用可
	$('#btnKakutei').attr('disabled','');
	$('#btnKakutei').removeClass('Button_Disabled_Kakutei');
	$('#btnKakutei').addClass('Button_Kakutei_off');

	//時間をセット
	today = new Date( $('#IDhidServerNowTime').val() );
	var year   = today.getFullYear();
	var month  = today.getMonth() + 1;
	var date   = today.getDate();
	var hour   = today.getHours();
	var minute = today.getMinutes();
	var second = today.getSeconds();
	var time   = cfRight('0' + hour, 2) + ':' + cfRight('0' + minute, 2);
	//打刻時間
	var dakokutime = year + '/' + cfRight('0' + month, 2) + '/' + cfRight('0' + date, 2) + ' ' + 
	                 cfRight('0' + hour, 2) + ':' + cfRight('0' + minute, 2) + ':' + cfRight('0' + second, 2);
	var adddakokutime = cfTimeAdd('n', apintRestTimeSum, dakokutime);

	//各値をセット
	$('#' + jTdIdNameStart).text(time);
	var addtime = adddakokutime.substr(11, 5);
	$('#' + jTdIdNameEnd).text(addtime);

	//背景色のセット
	$('#' + jTdIdNameStart).addClass('SelectField');
	$('#' + jTdIdNameEnd).addClass('SelectField');

	//打刻日時・打刻区分・まるめ時刻・ｶｳﾝﾄ数のセット
	var marumetime    = afSetMarumeTime(time, jKubun);
	var count = apintRestTimeSum;
	$('#IDhidDakokuTime').val(dakokutime);
	$('#IDhidDakokuKubun').val(jKubun);
	$('#IDhidMarumeTime').val(marumetime);
	$('#IDhidCountNum').val(count);


	//メッセージ表示
	var jHtml = '';
	jHtml = jHtml + '<span class="forMessage" id="spnMessage">';
	jHtml = jHtml + '未確定です！確定ボタンを押下してください！';
	jHtml = jHtml + '</span>';
	$('#divMessage').html(jHtml);
	//点滅処理
	if (apBlinkFlg != true){
		apBlinkFlg=true;
		asSetBlink();
	}
}

//全出退勤をリセット処理
function asResetNowTime(){

	//値のリセット
	$('#tdShukkin').text( $('#IDhidTdShukkin').val() );			//出勤時刻
	$('#tdNyuten').text( $('#IDhidTdNyuten').val() );			//入店時刻
	$('#tdRestStart_1').text( $('#IDhidTdRestStart_1').val() );	//休憩1開始
	$('#tdRestStart_2').text( $('#IDhidTdRestStart_2').val() );	//休憩2開始
	$('#tdRestStart_3').text( $('#IDhidTdRestStart_3').val() );	//休憩3開始
	$('#tdTaikin').text( $('#IDhidTdTaikin').val() );			//退勤
	$('#tdTaiten').text( $('#IDhidTdTaiten').val() );			//退店
	$('#tdRestEnd_1').text( $('#IDhidTdRestEnd_1').val() );		//休憩1終了
	$('#tdRestEnd_2').text( $('#IDhidTdRestEnd_2').val() );		//休憩2終了
	$('#tdRestEnd_3').text( $('#IDhidTdRestEnd_3').val() );		//休憩3終了
	if ($('#IDhidNowDakokuKubun').val()!=J_COUNT1){$('#tdCount_1').text( $('#IDhidTdCount_1').val() );}	//カウント1
	if ($('#IDhidNowDakokuKubun').val()!=J_COUNT2){$('#tdCount_2').text( $('#IDhidTdCount_2').val() );}	//カウント2
	if ($('#IDhidNowDakokuKubun').val()!=J_COUNT3){$('#tdCount_3').text( $('#IDhidTdCount_3').val() );}	//カウント3

	//背景色リセット
	$('#tdShukkin').removeClass('SelectField');		//出勤時刻
	$('#tdNyuten').removeClass('SelectField');		//入店時刻
	$('#tdRestStart_1').removeClass('SelectField');	//休憩1開始
	$('#tdRestStart_2').removeClass('SelectField');	//休憩2開始
	$('#tdRestStart_3').removeClass('SelectField');	//休憩3開始
	$('#tdTaikin').removeClass('SelectField');		//退勤
	$('#tdTaiten').removeClass('SelectField');		//退店
	$('#tdRestEnd_1').removeClass('SelectField');	//休憩1終了
	$('#tdRestEnd_2').removeClass('SelectField');	//休憩2終了
	$('#tdRestEnd_3').removeClass('SelectField');	//休憩3終了
	$('#tdCount_1').removeClass('SelectField');		//カウント1
	$('#tdCount_2').removeClass('SelectField');		//カウント2
	$('#tdCount_3').removeClass('SelectField');		//カウント3
}

//まるめ処理
function afSetMarumeTime(vTime, vKubun){

var jReturn = vTime;
var xKiriage = 0; //切上
var xKiriste = 1; //切捨

	switch (vKubun){
		case J_SHUKKIN:
		case J_NYUTEN:
			//○出勤・入店○
			jReturn = cfRoundTime(vTime, $('#IDhidShukkinMarumeFun').val(), 0);
			break;

		case J_TAIKIN:
		case J_SHUTEN:
			//○退勤・退店○
//Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta
//			jReturn = cfRoundTime(vTime, $('#IDhidShukkinMarumeFun').val(), 1);
			jReturn = cfRoundTime(vTime, $('#IDhidTaikinMarumeFun').val(), 1);
//Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end
			break;

		case J_REST_START:
		case J_REST_MINUTE:
			//○休憩1開始・休憩2開始・休憩3開始・XX休憩○
				jReturn = cfRoundTime(vTime, $('#IDhidRestMarumeFun').val(), 1);
			break;

		case J_REST_END:
			//○休憩1終了・休憩2終了・休憩3終了○
				jReturn = cfRoundTime(vTime, $('#IDhidRestMarumeFun').val(), 0);
			break;
	}

	return jReturn;
}

//点滅処理
var apBlinkFlg;	//点滅処理ﾌﾗｸﾞ
function asSetBlink(){

	if ($("#spnMessage").css('opacity')==0){
		$("#spnMessage").css('opacity',1);
	}else{
		$("#spnMessage").css('opacity',0);
	}

	if (apBlinkFlg == true){
		//点滅させる
		setTimeout("asSetBlink()", 400);
	}else{
		//点滅解除
		$("#spnMessage").css('opacity',1);
	}
}


//打刻確定処理
function asDakokuKakutei(){

var jCount_1;
var jCount_2;
var jCount_3;
var jDate;

	//点滅処理解除
	apBlinkFlg = false;

	//入力チェック
	if (afCheckKakutei()==false){return false;}

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	//カウントの計算
	jCount_1 = Number(asSetNullToZero($('#tdCount_1').text())) - Number(asSetNullToZero($('#IDhidTdCount_1').val()));
	jCount_1 = asSetZeroToNull(jCount_1);
	jCount_2 = Number(asSetNullToZero($('#tdCount_2').text())) - Number(asSetNullToZero($('#IDhidTdCount_2').val()));
	jCount_2 = asSetZeroToNull(jCount_2);
	jCount_3 = Number(asSetNullToZero($('#tdCount_3').text())) - Number(asSetNullToZero($('#IDhidTdCount_3').val()));
	jCount_3 = asSetZeroToNull(jCount_3);	

	//本日日付か前日日付かをセット
	jDate = document.frmMain.hidToDay.value;
	if ($('#IDhidZenjituCheckFlg').val()=='1'){
		//前日日付をセット
		jDate = document.frmMain.hidZenjitu.value;
	}

	//引数の入力ﾁｪｯｸ処理
	if (asCheckKakuteiHikisuu(document.frmMain.hidKigyoCode.value, document.frmMain.hidTenpoCode.value, jDate,
	                          document.frmMain.hidJugyouinCode.value, document.frmMain.hidDakokuKubun.value)==false){
		alert('従業員情報または打刻情報が不正です。\nもう一度従業員検索からやり直してください。');
		return false;
	}

	//検索ボタンを押せなくする
	apSearchFlag = false;

	//各ボタンのdisabled制御
	asAllDisabledDakokuButton();

	//リセット
	$("#divMessage").html('');
    //勤怠データ移行中フラグの初期化
	$("#hidKintaiDataConvert").val("0");
    //勤怠データ移行後フラグの初期化
	$("#hidKintaiDataConverted").val("0");

	 //Ajax処理
	 $("#divMessage").load("dakoku.asp"
	, {
	 hidKigyoCode      : document.frmMain.hidKigyoCode.value	//企業CD
	,hidTenpoCode      : document.frmMain.hidTenpoCode.value	//店舗CD
	,hidUserId         : document.frmMain.hidUserId.value		//ﾕｰｻﾞID
	,hidToDay          : jDate		//本日日付
	,txtSearchJugyouin : document.frmMain.hidJugyouinCode.value	//検索従業員CD
	,hidDakokuTime     : document.frmMain.hidDakokuTime.value	//打刻日時
	,hidDakokuKubun    : document.frmMain.hidDakokuKubun.value	//打刻区分
	,hidMarumeTime     : document.frmMain.hidMarumeTime.value	//まるめ時刻
	,hidCountNum       : document.frmMain.hidCountNum.value		//ｶｳﾝﾄ数
	,hidCountNum_1to3  : jCount_1 + "," + jCount_2 + "," + jCount_3	//ｶｳﾝﾄ数1～3
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常

			//従業員情報リセット
			asResetJugyouinInfomation();
			//従業員CDリセット
			if (document.frmMain.txtSearchJugyouin){
				document.frmMain.txtSearchJugyouin.value = '';
			}
			//従業員PWリセット
			if (document.frmMain.txtSetPassWord){
				document.frmMain.txtSetPassWord.value = '';
			}
			//打刻情報リセット
			asResetDakokuTextValue();
			asResetNowTime();
			//出勤一覧を取得
			asSearchShukkinList();

	        //移行中の場合、アラートメッセージ表示
			if ($("#hidKintaiDataConvert").val() === "1"){
                alert("<%cwStr(P_CON_ERR_MSG_KINTAI_DATA_CONVERT)%>");
			}
	        //移行後の場合、アラートメッセージ表示
			if ($("#hidKintaiDataConverted").val() === "1"){
			    alert("<%cwStr(P_CON_ERR_MSG_KINTAI_DATA_CONVERTED)%>");
			}

		}
		//検索ボタンを押せるようにする
		apSearchFlag = true;
	})
}

//確定時入力チェック
function afCheckKakutei(){

	if ($('#IDhidTdNyuten').val()!=''){
		//既に入店情報が登録済み
		if (document.frmMain.hidDakokuKubun.value == J_SHUTEN){
			//登録する区分が"退店"
			
			var jNyuten = $('#IDhidCheckNyutenTime').val();
			var jTaiten = document.frmMain.hidDakokuTime.value;
			jTaiten = jTaiten.substr(0, 10);
			jTaiten = jTaiten + ' ' + document.frmMain.hidMarumeTime.value;

			if (jNyuten > jTaiten){
				//入店時間 > 退店時間の場合
				alert('時刻のまるめにより、開始終了時刻が逆転しています。');
				return false;
			}
		}
	}
	return true;
}

//出退勤ボタンのDisabled制御(使用不可にする)
function asAllDisabledDakokuButton(){

	//ボタンを使用不可に
	$('#btnShukkin').attr('disabled','disabled');	//出勤
	$('#btnRestStart').attr('disabled','disabled');	//休憩開始
	$('#btnRestEnd').attr('disabled','disabled');	//休憩終了
	$('#btnTaikin').attr('disabled','disabled');	//退勤
	$('#btnNyuten').attr('disabled','disabled');	//入店
	$('#btnRestTime_1').attr('disabled','disabled');//XX分休憩
	$('#btnRestTime_2').attr('disabled','disabled');//XX分休憩
	$('#btnTaiten').attr('disabled','disabled');	//退店
	$('#btnCount_1').attr('disabled','disabled');	//カウント1
	$('#btnCount_2').attr('disabled','disabled');	//カウント2
	$('#btnCount_3').attr('disabled','disabled');	//カウント3
	$('#btnKakutei').attr('disabled','disabled');	//確定
	
	//ボタンの画像を変更
	$('#btnShukkin').removeClass('Button_Disabled_Long');
	$('#btnShukkin').removeClass('Button_Shukkin_off');
	$('#btnRestStart').removeClass('Button_Disabled_Short');
	$('#btnRestStart').removeClass('Button_RestStart_off');
	$('#btnRestEnd').removeClass('Button_Disabled_Short');
	$('#btnRestEnd').removeClass('Button_RestEnd_off');
	$('#btnTaikin').removeClass('Button_Disabled_Long');
	$('#btnTaikin').removeClass('Button_Taikin_off');
	$('#btnNyuten').removeClass('Button_Disabled_Long');
	$('#btnNyuten').removeClass('Button_Nyuten_off');
	$('#btnRestTime_1').removeClass('Button_Disabled_Short');
	$('#btnRestTime_1').removeClass('Button_RestTime_off');
	$('#btnRestTime_2').removeClass('Button_Disabled_Short');
	$('#btnRestTime_2').removeClass('Button_RestTime_off');
	$('#btnTaiten').removeClass('Button_Disabled_Long');
	$('#btnTaiten').removeClass('Button_Taiten_off');
	$('#btnCount_1').removeClass('Button_Disabled_Long');
	$('#btnCount_1').removeClass('Button_Count_off');
	$('#btnCount_2').removeClass('Button_Disabled_Long');
	$('#btnCount_2').removeClass('Button_Count_off');
	$('#btnCount_3').removeClass('Button_Disabled_Long');
	$('#btnCount_3').removeClass('Button_Count_off');
	$('#btnKakutei').removeClass('Button_Kakutei_off');
	$('#btnKakutei').removeClass('Button_Kakutei_on');
	$('#btnKakutei').removeClass('Button_Disabled_Kakutei');
	
	$('#btnShukkin').addClass('Button_Disabled_Long');
	$('#btnRestStart').addClass('Button_Disabled_Short');
	$('#btnRestEnd').addClass('Button_Disabled_Short');
	$('#btnTaikin').addClass('Button_Disabled_Long');
	$('#btnNyuten').addClass('Button_Disabled_Long');
	$('#btnRestTime_1').addClass('Button_Disabled_Short');
	$('#btnRestTime_2').addClass('Button_Disabled_Short');
	$('#btnTaiten').addClass('Button_Disabled_Long');
	$('#btnCount_1').addClass('Button_Disabled_Long');
	$('#btnCount_2').addClass('Button_Disabled_Long');
	$('#btnCount_3').addClass('Button_Disabled_Long');
	$('#btnKakutei').addClass('Button_Disabled_Kakutei');
}

//打刻情報のリセット処理
function asResetDakokuTextValue(){

	//氏名
	$('#tdName').text('');

	//出勤まるめ分
	$('#IDhidShukkinMarumeFun').val('');
//Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta
	$('#IDhidTaikinMarumeFun').val('');
//Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end
	//休憩まるめ分
	$('#IDhidRestMarumeFun').val('');

	//チェック用の値をリセット
	$('#IDhidNowDakokuKubun').val('');

	//値(text)のセット
	$('#tdShukkin').text('');		//出勤時刻
	$('#tdNyuten').text('');		//入店時刻
	$('#tdRestStart_1').text('');	//休憩1開始
	$('#tdRestStart_2').text('');	//休憩2開始
	$('#tdRestStart_3').text('');	//休憩3開始
	$('#tdTaikin').text('');		//退勤
	$('#tdTaiten').text('');		//退店
	$('#tdRestEnd_1').text('');		//休憩1終了
	$('#tdRestEnd_2').text('');		//休憩2終了
	$('#tdRestEnd_3').text('');		//休憩3終了
	$('#tdCount_1').text('');		//カウント1
	$('#tdCount_2').text('');		//カウント2
	$('#tdCount_3').text('');		//カウント3
	//値(hidden)のセット
	$('#IDhidTdShukkin').val('');		//出勤時刻
	$('#IDhidTdNyuten').val('');		//入店時刻
	$('#IDhidTdRestStart_1').val('');	//休憩1開始
	$('#IDhidTdRestStart_2').val('');	//休憩2開始
	$('#IDhidTdRestStart_3').val('');	//休憩3開始
	$('#IDhidTdTaikin').val('');		//退勤
	$('#IDhidTdTaiten').val('');		//退店
	$('#IDhidTdRestEnd_1').val('');		//休憩1終了
	$('#IDhidTdRestEnd_2').val('');		//休憩2終了
	$('#IDhidTdRestEnd_3').val('');		//休憩3終了
	$('#IDhidTdCount_1').val('');		//カウント1
	$('#IDhidTdCount_2').val('');		//カウント2
	$('#IDhidTdCount_3').val('');		//カウント3
}



/*************************
  レイヤー表示系の関数
 *************************/

//パスワード変更画面(従業員)表示
function asOpenPassWordWindow_Jugyouin(){

	//従業員情報リセット
	asResetJugyouinInfomation();
	//打刻情報リセット
	asResetDakokuTextValue();
	asResetNowTime();
	//ボタンdisabled制御
	asAllDisabledDakokuButton();

	//入力チェック
	if (afCheckJugyouinSearch()==false){return false;}

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	 //Ajax処理
	 $("#divPassWord").load("setPassword.asp"
	, {
	 hidKigyoCode      : document.frmMain.hidKigyoCode.value		//企業CD
	,hidTenpoCode      : document.frmMain.hidTenpoCode.value		//店舗CD
	,hidToDay          : document.frmMain.hidToDay.value			//本日日付
	,txtSearchJugyouin : document.frmMain.txtSearchJugyouin.value	//検索従業員CD
	,txtSetPassWord    : document.frmMain.txtSetPassWord.value		//パスワード
	,hidUserId         : document.frmMain.hidUserId.value			//ﾕｰｻﾞID
	,hidExeFlg         : 1	//実行ﾌﾗｸﾞ(1:従業員ﾊﾟｽﾜｰﾄﾞ / 2:GPSﾊﾟｽﾜｰﾄﾞ)
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
			cfOpenPopupSecond('divPassWord');
		}
	})
}



//GPS設定画面表示
function asOpenSetGPSWindow(){

	//GPS範囲チェック
	if (afCheckGPSPotion()==false){return false;}

	 //Ajax処理
	 $("#divSetGPS").load("setGPSMaster.asp"
	, {
	 hidKigyoCode : document.frmMain.hidKigyoCode.value		//企業CD
	,hidTenpoCode : document.frmMain.hidTenpoCode.value		//店舗CD
	,hidUserId    : document.frmMain.hidUserId.value		//ﾕｰｻﾞID
	,hidNowLatitude     : $('#IDhidGPS_NowLatitude').val()		//現在の緯度
	,hidNowLongitude    : $('#IDhidGPS_NowLongitude').val()		//現在の経度
	,hidNowAccident     : $('#IDhidGPS_NowAccident').val()		//誤差
	,hidMasterLatitude  : $('#IDhidGPS_MasterLatitude').val()	//マスタの緯度
	,hidMasterLongitude : $('#IDhidGPS_MasterLongitude').val()	//マスタの経度
	,hidMasterRange     : $('#IDhidGPS_MasterRange').val()		//マスタの許可範囲(半径○m)
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
			cfOpenPopup('divSetGPS');
		}
	})
}

//出勤一覧画面表示
function asSearchShukkinList(){

	 //Ajax処理
	 $("#divShukkinList").load("shukkinList.asp"
	, {
	 hidKigyoCode : document.frmMain.hidKigyoCode.value	//企業CD
	,hidTenpoCode : document.frmMain.hidTenpoCode.value	//店舗CD
	,hidToDay     : document.frmMain.hidToDay.value		//本日日付
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
		}
	})
}


/*GPS*/

//初期読込時設定
function asSetGPS_OnLoad(){

	if (navigator.geolocation == undefined) {
		$('#IDhidGPS_SupportFlg').val(false);	//使用ﾌﾗｸﾞ
		if (cfEqDeviceType(G_CON_DEVICE_PC)) {
		//PCログイン時
		}else{
		//PC以外
			alert('現在地の取得ができませんでした');
		}
		return;
	}
	navigator.geolocation.watchPosition(update);
}

// 位置が検出されたら緯度、経度、誤差と時間を表示
function update(position){
	var lat = position.coords.latitude;
	var lng = position.coords.longitude;
	var acc = position.coords.accuracy;

	$('#IDhidGPS_SupportFlg').val(true);	//使用ﾌﾗｸﾞ
	$('#IDhidGPS_NowLatitude').val(lat);	//緯度
	$('#IDhidGPS_NowLongitude').val(lng);	//経度
	$('#IDhidGPS_NowAccident').val(acc);	//誤差
}

//GPSの範囲チェック
function afCheckGPSPotion(){

	//GPSマスタの値が設定されてない場合は処理スルー
	if ($('#IDhidGPS_MasterRange').val()==''){
		return true;
	}

	//GPSの設定がされてない場合
	if ($('#IDhidGPS_SupportFlg').val()!='true'){
		//GPSマスタの値が設定されている場合は、メッセージ表示
		if ($('#IDhidGPS_MasterRange').val()!=''){
			var jHtml = '';
			jHtml = jHtml + '<span class="forMessage" id="spnMessage">';
			jHtml = jHtml + '現在地の取得ができませんでした。';
			jHtml = jHtml + '</span>';
			$('#divMessage').html(jHtml);
			return false;
		}else{
			return true;
		}
	}

	//現在地とマスタの位置の距離を取得
	var jLat1 = $('#IDhidGPS_NowLatitude').val();		//緯度1
	var jLng1 = $('#IDhidGPS_NowLongitude').val();		//経度1
	var jLat2 = $('#IDhidGPS_MasterLatitude').val();	//緯度2
	var jLng2 = $('#IDhidGPS_MasterLongitude').val();	//経度2
	var jLength;	//2点間の距離
	jLength = asGetGeolocationSpan(jLat1, jLng1, jLat2, jLng2)

	var jAccident = $('#IDhidGPS_NowAccident').val();	//誤差
	var jRange    = $('#IDhidGPS_MasterRange').val();	//許可範囲

	if ( jAccident > jLength ){
	// 誤差 > 2点間の距離 の場合、比較しない
		return true;
	}else{
		if ( (jLength - jAccident) <= jRange ){
		// (2点間の距離 - 誤差)[マスタ地点から一番近い距離となる] <= 許可範囲 の場合、更新可
			return true;
		}else{
			alert('現在地は使用許可された範囲外です。');
			return false;
		}
	}
	
	
	return true;
}


///////////////////////////////////////////
///////// tbf230独自の入力ﾁｪｯｸ関数 ////////
///////////////////////////////////////////

//確定時、引数入力ﾁｪｯｸ
function asCheckKakuteiHikisuu(vKigyo, vTenpo, vToDay, vShain, vKubun){

	//企業CD
	if (afIsNumeric(vKigyo)==false){return false}
	if (afIsLength(vKigyo, 8)==false){return false;}
	if (vKigyo==0){return false;}

	//店舗CD
	if (afIsNumeric(vTenpo)==false){return false}
	if (afIsLength(vTenpo, 4)==false){return false;}
	if (vTenpo==0){return false;}

	//本日日付
	if (afIsDate(vToDay)==false){return false}
	if (vToDay==''){return false;}

	//社員CD
	if (afIsNumeric(vShain)==false){return false}
	if (afIsLength(vShain, 8)==false){return false;}
	if (vShain==0){return false;}

	//打刻区分
	if (afIsNumeric(vKubun)==false){return false}
	if (afIsLength(vKubun, 2)==false){return false;}

	return true;
}


//桁数ﾁｪｯｸ関数
function afIsLength(vValue, vLength){

	if (String(vValue).length > vLength){
		return false;
	}
	return true;
}

//数値ﾁｪｯｸ関数(0123456789のみOK)
function afIsNumeric(vValue){

var jIdx;
var jValue = String(vValue);

	for (jIdx=0; jIdx<jValue.length; jIdx++){
		if ("0123456789".indexOf(jValue.charAt(jIdx),0) < 0){
			return false;
		}
	}
	return true;
}

//日付妥当性ﾁｪｯｸ関数(yyyy/mm/dd形式のみOK)
function afIsDate(vValue){

	var jYear  = vValue.substr(0,4);
	var jMonth = vValue.substr(5,2);
	var jDate  = vValue.substr(8,2);
	
	//日付の間は"/"かどうか
	if (vValue.substr(4,1)!='/'){return false;}
	if (vValue.substr(7,1)!='/'){return false;}
	
	//年・月・日の数値ﾁｪｯｸ
	if (afIsNumeric(jYear)==false){return false;}
	if (afIsNumeric(jMonth)==false){return false;}
	if (afIsNumeric(jDate)==false){return false;}

	//年・月・日の妥当性ﾁｪｯｸ
	if (afIsDateYMD(jYear, jMonth, jDate)==false){return false;}

	//桁数ﾁｪｯｸ
	if (afIsLength(vValue, 10)==false){return false;}

	return true;
}

//日付妥当性ﾁｪｯｸ(年・月・日が正しいかどうか)
function afIsDateYMD(vYear, vMonth, vDate) {

	var jDate = new Date(vYear, vMonth - 1, vDate);
	var jChkMonth = jDate.getMonth();

	if (vMonth - 1 != jChkMonth){
		return false;
	}
	return true;
}

//************************************************************************
//*  JS関数名    : asShainListScrollStart、asShainListScrollStop、asScroll
//*  機能概要    : 従業員一覧の上下スクロール
//*  引数        : vObj_Id : イベント発生元オブジェクトID
//*  備考        : ボタン長押しスクロール
//*  更新履歴    : Rev 17.9.11 No.17_053 iPadタイムレコーダー利用時の揺れ防止(s-745) by 吉村み
//*              : Rev 18.2.11 No.17_053  -ボタン長押しによるスクロール対応 by 高木
//************************************************************************

var tmrExecte;				// 繰り返し処理のタイマーオブジェクト
var intTmrInterval = 200;	// 繰り返し処理の時間間隔（ミリ秒）
var intTouchTime = 0;		// タッチ制御

function asShainListScrollStart(vObj_Id){
    clearInterval(tmrExecte);
	
    // スクロールの繰り返し
    tmrExecte = setInterval( function(){
        intTouchTime += 100;
        if (intTouchTime >= 200) {
            asScroll(vObj_Id);
        }
    }, intTmrInterval);
}

function asShainListScrollStop(vObj_Id){
    if (intTouchTime < 200) {
        asScroll(vObj_Id);
    }
    intTouchTime=0;
    clearInterval(tmrExecte);
}

function asScroll(vObj_Id) {

    //表示する高さを取得
    var xHeight = document.getElementById("divJugyouinList").offsetHeight-1;

    //移動先を数値で取得
    var xPosition = $("#divJugyouinList").scrollTop();

    switch(vObj_Id){
        case "imgSearchShainPrev":
            xPosition = xPosition - xHeight
            break;
        case "imgSearchShainNext":
            xPosition = xPosition + xHeight
            break;
    }

    //スムーススクロール
    $("#divJugyouinList").animate({"scrollTop":xPosition},200);

    switch(vObj_Id){
        case "imgSearchShainPrev":
            //スクロール最上部ならば[▲]ボタンは非表示
            if(xPosition <= 0){
                $("#imgSearchShainPrev").hide();
            }else{
                $("#imgSearchShainPrev").show();
            }
            $("#imgSearchShainNext").show();
            break;
        case "imgSearchShainNext":
            //スクロール最下部ならば[▼]ボタンは非表示
            var xScrollHeight = document.getElementById("divJugyouinList").scrollHeight-1;  //スクロールの高さを取得
            if(xScrollHeight - xPosition <= xHeight){
                $("#imgSearchShainNext").hide();
            }else{
                $("#imgSearchShainNext").show();
            }
            $("#imgSearchShainPrev").show();
            break;
    }
}

//-->
</script>
<%
End Sub
%>