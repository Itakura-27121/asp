<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: kensaku_js.asp
'*  機能概要　　　: 検索部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Kensaku()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Kensaku()
'*  機能概要　　: 検索画面のJavaScript作成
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

	//曜日設定
	afGetYoubi();

	//初期表示時は、検索実行させる
	$("#imgSearch").click();

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


	//------------------------------------------------
	// リセットボタン押下時処理
	//------------------------------------------------
	$("#imgReset").click(function () {
		//リセット処理
		document.frmKensaku.reset();
		//曜日設定
		afGetYoubi();
	});



})

//曜日取得関数(From日付・To日付)
function afGetYoubi(){

	//From
	cfSetWeekdayName_ById('idSelYearFrom','idSelMonthFrom','idSelDateFrom','fntYoubiFrom')
	//To
	cfSetWeekdayName_ById('idSelYearTo','idSelMonthTo','idSelDateTo','fntYoubiTo')
}

//入力チェック
function afKensakuCheck(){

	var jDateFrom = $('#idSelYearFrom').val() + '/' + $('#idSelMonthFrom').val() + '/' + $('#idSelDateFrom').val();
	var jDateTo   = $('#idSelYearTo').val() + '/' + $('#idSelMonthTo').val() + '/' + $('#idSelDateTo').val();

	//日付妥当性チェック
	if ( cfValidateIsDate_ById('idSelYearFrom','idSelMonthFrom','idSelDateFrom')==false ){return false;}
	if ( cfValidateIsDate_ById('idSelYearTo','idSelMonthTo','idSelDateTo')==false ){return false;}
	//日付大小チェック
	if ( cfValidateDateCompare_ById('idSelYearFrom','idSelMonthFrom','idSelDateFrom','idSelYearTo','idSelMonthTo','idSelDateTo')==false ){return false;}
	//範囲チェック(1ヶ月以内であること)
	var jStart = new Date(jDateFrom);
	var jEnd   = new Date(jDateTo);
	jStart.setMonth(jStart.getMonth()+1);	//一ヶ月たす
	jEnd.setDate(jEnd.getDate()-1);			//一ヶ月引く
	if ( jStart < jEnd ){
		alert('設定可能な日付の範囲を超えています。');
		$('#idSelYearFrom').focus();
		return false;
	}

	return true;
}


//-->
</script>
<%
End Sub
%>
