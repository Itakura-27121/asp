<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<%
'************************************************************************
'*	ファイル名　: jugyouinSearch.asp
'*  機能概要　　: 従業員検索処理(Ajaxにて処理させる)
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*  　　        : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'************************************************************************
%>

<%
	'メイン
	Call asMain


Sub asMain()


	'エラーCD初期化
	aplngErrorCd = 0

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = P_CON_ERR_DB_ERROR
	Else
		'データ取得
		Call afGetData_JugyouinSearch_Main()

		'DB接続解除
		Call cfCloseDatabase
	End If

	If aplngErrorCd <> 0 Then
		Call asSetJugyouinMaster_Error()
	End If
	
	Call asSetJugyouinMaster_Information()


End Sub
%>

<%
Sub afGetData_JugyouinSearch_Main()
'************************************************************************
'*  関数名　　: Sub afGetData_JugyouinSearch_Main()
'*  機能概要　: 従業員検索時のデータ取得メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************


	'引継ぎ項目を取得
	aplngKigyoCd = Request("hidKigyoCode")	'企業CD
	aplngTenpoCd = Request("hidTenpoCode")	'店舗CD
	apstrToDay   = Request("hidToDay")		'本日日付
	aplngSearchJugyouinCode = CStr(Request("txtSearchJugyouin"))'検索用従業員CD
	apstrSearchPassWord     = CStr(Request("txtSetPassWord"))	'検索用ﾊﾟｽﾜｰﾄﾞ



	'①検索従業員情報を取得
	ReDim apstrJugyouinSearchData(G_CON_J_SEARCH_MAX, 0)
	Select Case cfGetJugyouinMaster_Search(aplngKigyoCd, aplngTenpoCd, CLng(aplngSearchJugyouinCode), apstrToDay, _
	                                       aplngJugyouinSearchCnt, apstrJugyouinSearchData, apstrCheckNyutenTime)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Sub
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_SHAIN_SEARCH_NONE
			Exit Sub
	End Select


End Sub
%>

<%
Sub asSetJugyouinMaster_Information()
'************************************************************************
'*  関数名　　: Function asSetJugyouinMaster_Information()
'*  機能概要　: 従業員マスタ情報を親画面の値にセット(JavaScriptでセット)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*  　　      : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'************************************************************************
Dim xRestTime_1_disabled
Dim xRestTime_2_disabled

	xRestTime_1_disabled = ""
	xRestTime_2_disabled = ""
	If apstrJugyouinSearchData(G_CON_J_SEARCH_REST_S_BTN, 0) <> "" _
	   Or _
	   apstrJugyouinSearchData(G_CON_J_SEARCH_REST_E_BTN, 0) <> "" Then
		xRestTime_1_disabled = "disabled"
		xRestTime_2_disabled = "disabled"
	End If
%>
<script Language="JavaScript">
<!--


	asSetJugyouinInfomation_JS();


//初期表示処理
function asSetJugyouinInfomation_JS(){

	//氏名
	$('#tdName').text('<%= apstrJugyouinSearchData(G_CON_J_SEARCH_NAME, 0) %>');

	//出勤まるめ分
	$('#IDhidShukkinMarumeFun').val('<%= apstrJugyouinSearchData(G_CON_J_SEARCH_S_MARUME, 0) %>')
	//Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta
	//退勤丸め分
	$('#IDhidTaikinMarumeFun').val('<%= apstrJugyouinSearchData(G_CON_J_SEARCH_T_MARUME, 0) %>')
	//Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end
	//休憩まるめ分
	$('#IDhidRestMarumeFun').val('<%= apstrJugyouinSearchData(G_CON_J_SEARCH_R_MARUME_FUN, 0) %>')
	
	//入力チェック用入店時間
	$('#IDhidCheckNyutenTime').val('<%= apstrCheckNyutenTime %>');

	//チェック用の値をリセット
	$('#IDhidNowDakokuKubun').val('');

	//値(text)のセット
	$('#tdShukkin').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_SHUKKIN, 0) %>' );		//出勤時刻
	$('#tdNyuten').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_NYUTTEN, 0) %>' );			//入店時刻
	$('#tdRestStart_1').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_1_S, 0) %>' );	//休憩1開始
	$('#tdRestStart_2').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_2_S, 0) %>' );	//休憩2開始
	$('#tdRestStart_3').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_3_S, 0) %>' );	//休憩3開始
	$('#tdTaikin').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_TAIKIN, 0) %>' );			//退勤
	$('#tdTaiten').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_TAITEN, 0) %>' );			//退店
	$('#tdRestEnd_1').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_1_E, 0) %>' );		//休憩1終了
	$('#tdRestEnd_2').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_2_E, 0) %>' );		//休憩2終了
	$('#tdRestEnd_3').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_3_E, 0) %>' );		//休憩3終了
	$('#tdCount_1').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_1, 0) %>' );		//カウント1
	$('#tdCount_2').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_2, 0) %>' );		//カウント2
	$('#tdCount_3').text( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_3, 0) %>' );		//カウント3
	//値(hidden)のセット
	$('#IDhidTdShukkin').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_SHUKKIN, 0) %>' );		//出勤時刻
	$('#IDhidTdNyuten').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_NYUTTEN, 0) %>' );			//入店時刻
	$('#IDhidTdRestStart_1').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_1_S, 0) %>' );	//休憩1開始
	$('#IDhidTdRestStart_2').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_2_S, 0) %>' );	//休憩2開始
	$('#IDhidTdRestStart_3').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_3_S, 0) %>' );	//休憩3開始
	$('#IDhidTdTaikin').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_TAIKIN, 0) %>' );			//退勤
	$('#IDhidTdTaiten').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_TAITEN, 0) %>' );			//退店
	$('#IDhidTdRestEnd_1').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_1_E, 0) %>' );		//休憩1終了
	$('#IDhidTdRestEnd_2').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_2_E, 0) %>' );		//休憩2終了
	$('#IDhidTdRestEnd_3').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_3_E, 0) %>' );		//休憩3終了
	$('#IDhidTdCount_1').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_1, 0) %>' );		//カウント1
	$('#IDhidTdCount_2').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_2, 0) %>' );		//カウント2
	$('#IDhidTdCount_3').val( '<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_3, 0) %>' );		//カウント3

	//ボタンの制御
	$('#btnShukkin').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_SHUKKIN_BTN, 0) %>');	//出勤
	$('#btnRestStart').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_S_BTN, 0) %>');	//休憩開始
	$('#btnRestEnd').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_REST_E_BTN, 0) %>');	//休憩終了
	$('#btnTaikin').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_TAIKIN_BTN, 0) %>');	//退勤
	$('#btnNyuten').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_NYUTTEN_BTN, 0) %>');	//入店
	$('#btnRestTime_1').attr('disabled','<%= xRestTime_1_disabled %>');									//XX分休憩
	$('#btnRestTime_2').attr('disabled','<%= xRestTime_2_disabled %>');									//XX分休憩
	$('#btnTaiten').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_TAITEN_BTN, 0) %>');	//退店
	$('#btnCount_1').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_BTN, 0) %>');	//カウント1
	$('#btnCount_2').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_BTN, 0) %>');	//カウント2
	$('#btnCount_3').attr('disabled','<%= apstrJugyouinSearchData(G_CON_J_SEARCH_COUNT_BTN, 0) %>');	//カウント3
	$('#btnKakutei').attr('disabled','disabled');	//確定
	//ボタンの背景色
	//①クラスを削除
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
	$('#btnKakutei').removeClass('Button_Disabled_Kakutei');
	$('#btnKakutei').removeClass('Button_Kakutei_off');
	//②クラスの設定;
	if ($('#btnShukkin').attr('disabled')!=true){
		$('#btnShukkin').addClass('Button_Shukkin_off');
	}else{
		$('#btnShukkin').addClass('Button_Disabled_Long');
	}
	if ($('#btnRestStart').attr('disabled')!=true){
		$('#btnRestStart').addClass('Button_RestStart_off');
	}else{
		$('#btnRestStart').addClass('Button_Disabled_Short');
	}
	if ($('#btnRestEnd').attr('disabled')!=true){
		$('#btnRestEnd').addClass('Button_RestEnd_off');
	}else{
		$('#btnRestEnd').addClass('Button_Disabled_Short');
	}
	if ($('#btnTaikin').attr('disabled')!=true){
		$('#btnTaikin').addClass('Button_Taikin_off');
	}else{
		$('#btnTaikin').addClass('Button_Disabled_Long');
	}
	if ($('#btnNyuten').attr('disabled')!=true){
		$('#btnNyuten').addClass('Button_Nyuten_off');
	}else{
		$('#btnNyuten').addClass('Button_Disabled_Long');
	}
	if ($('#btnRestTime_1').attr('disabled')!=true){
		$('#btnRestTime_1').addClass('Button_RestTime_off');
	}else{
		$('#btnRestTime_1').addClass('Button_Disabled_Short');
	}
	if ($('#btnRestTime_2').attr('disabled')!=true){
		$('#btnRestTime_2').addClass('Button_RestTime_off');
	}else{
		$('#btnRestTime_2').addClass('Button_Disabled_Short');
	}
	if ($('#btnTaiten').attr('disabled')!=true){
		$('#btnTaiten').addClass('Button_Taiten_off');
	}else{
		$('#btnTaiten').addClass('Button_Disabled_Long');
	}
	if ($('#btnCount_1').attr('disabled')!=true){
		$('#btnCount_1').addClass('Button_Count_off');
	}else{
		$('#btnCount_1').addClass('Button_Disabled_Long');
	}
	if ($('#btnCount_2').attr('disabled')!=true){
		$('#btnCount_2').addClass('Button_Count_off');
	}else{
		$('#btnCount_2').addClass('Button_Disabled_Long');
	}
	if ($('#btnCount_3').attr('disabled')!=true){
		$('#btnCount_3').addClass('Button_Count_off');
	}else{
		$('#btnCount_3').addClass('Button_Disabled_Long');
	}
	$('#btnKakutei').addClass('Button_Disabled_Kakutei');
}

//-->
</script>
<%
End Sub
%>

<%
Sub asSetJugyouinMaster_Error()
'************************************************************************
'*  関数名　　: Function asSetJugyouinMaster_Error()
'*  機能概要　: エラー時の処理結果を親画面の値にセット(JavaScriptでセット)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xIdx

	'従業員データのセット(ボタンdisabled用)
	For xIdx = G_CON_J_SEARCH_SHUKKIN_BTN To G_CON_J_SEARCH_COUNT_BTN
		apstrJugyouinSearchData(xIdx, 0) = "disabled"
	Next
%>
<script Language="JavaScript">
<!--

	//エラー時はメッセージ表示
	var jHtml = '';
	jHtml = jHtml + '<span class="forMessage">';
	jHtml = jHtml + '<%= asGetMessage_Error(aplngErrorCd) %>';
	jHtml = jHtml + '</span>';
	$('#divMessage').html(jHtml);

//-->
</script>
<%
End Sub
%>