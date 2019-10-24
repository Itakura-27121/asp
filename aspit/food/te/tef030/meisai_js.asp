<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 明細部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.3 新規作成 by 神田
'*				  : Rev 12.11.21 iOS6,Android4対応 by 高木
'************************************************************************
%>

<%
Sub asJavaScript_Meisai()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Meisai()
'*  機能概要　　: 明細画面(検索実行後)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'*				: Rev 12.11.21 iOS6,Android4対応 by 高木
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//曜日名セット
	asGetYoubiFrom();
	asGetYoubiTo();


<%	If CInt(apstrZenkaiResult) = 1 Then%>
	//実行中の場合は、10秒後に再読込

		setTimeout( function() {
			asLoadExecute("#tdProcess",<%= P_CON_PHASE_RETRY %>);
		}, 10000);

<%	ElseIf apstrPhase = P_CON_PHASE_RETRY Then%>
	//実行終了の場合は、前回作成日時・前回作成対象日付を再表示

		$('#tdZenkaiCreate').html('<%=afMakeZenkaiCreateText()%>');
		$('#tdZenkaiTaisho').html('<%=afMakeZenkaiTaishoText()%>');

		//検索ボタン表示
<%		If Cstr(Session("wk_ComType")) = CON_HONBU Then%>
			$("#imgSearch").show();
<%		End If%>
		//人員配置ボタン表示
		$('#imgShift').show();

<%	ElseIf apstrPhase = P_CON_PHASE_CHECK Then%>
	//入力チェックの場合
<%		If CBool(apblnDataCheckFlg) Then%>
			//確認メッセージを表示
			if ( confirm('シフトが既に作成されていますが、人員配置を実行しますか？')==false ){

			//検索ボタン表示
<%			If Cstr(Session("wk_ComType")) = CON_HONBU Then%>
				$("#imgSearch").show();
<%			End If%>
				//人員配置ボタン表示
				$('#imgShift').show();
				return false;
			}

<%		End If%>
		//処理実行
		asLoadExecute("#tdProcess",<%= P_CON_PHASE_EXECUTE %>);


<%	Else%>

		//検索ボタン表示
<%		If Cstr(Session("wk_ComType")) = CON_HONBU Then%>
			$("#imgSearch").show();
<%		End If%>
		//人員配置ボタン表示
		$('#imgShift').show();

<%	End If%>

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


})



//●●カレンダー関数●●

//曜日設定関数
function asGetYoubi(vKubun){

	cfSetWeekdayName_ById('idYear' + vKubun, 'idMonth' + vKubun, 'idDate' + vKubun, 'idYoubi' + vKubun)
}

//曜日設定関数(カレンダー用)
function asGetYoubiFrom(){
	asGetYoubi('From')
}

function asGetYoubiTo(){
	asGetYoubi('To')
}


//●●入力チェック関数●●

//入力チェック
function afInputCheck(){

	//日付妥当性チェック
	if ( cfValidateIsDate_ById('idYearFrom','idMonthFrom','idDateFrom')==false ){return false;}
	if ( cfValidateIsDate_ById('idYearTo','idMonthTo','idDateTo')==false ){return false;}

	//日付大小チェック
	if ( cfValidateDateCompare_ById('idYearFrom','idMonthFrom','idDateFrom','idYearTo','idMonthTo','idDateTo')==false ){return false;}

	//過去日チェック
	//  システム日付を含む未来日であること
	if ( afCheckKakobiById('idYearFrom','idMonthFrom','idDateFrom')==false ){return false;}
}

//過去日チェック
//  引数の年月日<=本日 の場合true
function afCheckKakobiById(xIdYear, xIdMonth, xIdDay) {

	var jNow	= $("#hidSystemDate").val();
	var yy		= jNow.substr(0,4);
	var mm		= jNow.substr(5,2);
	var dd		= jNow.substr(8,2);

	if ( cfValidateDateCompare_ByVal(yy, mm, dd, $("#"+xIdYear).val(), $("#"+xIdMonth).val(), $("#"+xIdDay).val())==false ){
		alert('過去の日付は入力できません');
		$("#"+xIdYear).focus();
		return false;
	}
	return true;
}


//-->
</script>
<%
End Sub
%>
