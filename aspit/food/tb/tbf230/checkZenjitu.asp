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
'*	ファイル名　: checkZenjitu.asp
'*  機能概要　　: 前日判定処理(Ajaxにて処理させる)
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*              : Rev 13.12.20 打刻時まるめによる年月日バグ対応 by tamura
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
		Call afGetData_ZenjituCheck_Main()

		'DB接続解除
		Call cfCloseDatabase
	End If

	If aplngErrorCd <> 0 Then
		Call asSetZenjituCheck_Error()
		Exit Sub
	End If
	
	Call asJavaScript_ZenjituCheck()


End Sub
%>

<%
Sub afGetData_ZenjituCheck_Main()
'************************************************************************
'*  関数名　　: Sub afGetData_ZenjituCheck_Main()
'*  機能概要　: 前日退勤チェックのデータ取得メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*           : Rev 13.12.20 打刻時まるめによる年月日バグ対応 by tamura
'*  　　　　　: Rev 14.5.9 日付切替区分対応 by 樋野
'************************************************************************
Dim xIdxArray()
Dim xCnt

	'引継ぎ項目を取得
	aplngKigyoCd = Request("hidKigyoCode")	'企業CD
	aplngTenpoCd = Request("hidTenpoCode")	'店舗CD
'	apstrToDay   = Request("hidToDay")		'本日日付
	'--------------------------------------------
	'----- 日付関連の取得 -----------------------
	'--------------------------------------------
	'1.勤怠マスタ取得用企業CDを取得
	If Not cfSetFcKigyoCode(aplngKigyoCd, aplngTenpoCd, apintFcKubun, aplngFcKigyoCd) Then
		'DBｴﾗｰ
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Sub
	End If
	'2.日付切替時間・日付切替区分を取得
	Select Case cfGetKintaiMaster_ChangeoverTime(aplngFcKigyoCd, xCnt, xIdxArray)
		Case SQL_NG
		'DBｴﾗｰ
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Sub
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_KINTAI_MASTER_NON
			Exit Sub
	End Select
	apstrChangeoverTime = xIdxArray(0,0)
	apstrChangeoverKbn  = Cstr(xIdxArray(1,0))	
	'3.本日日付を取得
	Select Case  cfGetKintaiToday2(apstrChangeoverTime, apstrChangeoverKbn, apstrToDay)
	    Case SQL_NG         'DBｴﾗｰ
	        aplngErrorCd = P_CON_ERR_DB_ERROR
	        Exit Sub
	End Select
	'4.翌日日付を取得
	apstrTomorrowDate = DateAdd("d", 1, apstrToDay)
	apstrTomorrowDate = Format(apstrTomorrowDate,"yyyy/mm/dd")
	
	'年月日まるめ処理を行う (まるめによる年月日繰り越し対応)
	if cfGetMarumeDay(aplngKigyoCd,aplngTenpoCd,"","","",apstrToDay) = false then
		exit sub
	end if
	'--------------------------------------------

	aplngSearchJugyouinCode = CStr(Request("txtSearchJugyouin"))'検索用従業員CD
	apstrSearchPassWord     = CStr(Request("txtSetPassWord"))	'検索用ﾊﾟｽﾜｰﾄﾞ
	'前日日付
	apstrZenjituToday = DateAdd("d", -1, apstrToDay)
	apstrZenjituToday = Format(apstrZenjituToday,"yyyy/mm/dd")

	'0-0.サーバー日付を取得
	If Not csGetServerDate(apstrServerDate) Then
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Sub
	End If

	'●パスワードの確認
	If CStr(Request("hidPassWordFlg")) <> "" Then

		'①従業員が存在するか
		Select Case cfCheckTenpoJugyouin(aplngKigyoCd, aplngTenpoCd, aplngSearchJugyouinCode, apstrToDay)
			Case SQL_NG
			'DBｴﾗｰ
				aplngErrorCd = P_CON_ERR_DB_ERROR
				Exit Sub
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				aplngErrorCd = P_CON_ERR_SHAIN_SEARCH_NONE
				Exit Sub
		End Select

		'②パスワードが合っているか
		Select Case cfCheckJugyouinPassWord(aplngKigyoCd, aplngSearchJugyouinCode, apstrSearchPassWord)
			Case SQL_NG
			'DBｴﾗｰ
				aplngErrorCd = P_CON_ERR_DB_ERROR
				Exit Sub
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				aplngErrorCd = P_CON_ERR_PASSWORD_NONE
				Exit Sub
		End Select
	End If

	'●前日打刻の判定
	If Not cfGetTaikinDakoku(aplngKigyoCd, aplngSearchJugyouinCode, apstrZenjituToday, apblnZenjituCheck) Then
		'DBｴﾗｰ
		aplngErrorCd = P_CON_ERR_DB_ERROR
		Exit Sub
	End If


End Sub
%>

<%
Sub asJavaScript_ZenjituCheck()
'************************************************************************
'*  関数名　　: Function asJavaScript_ZenjituCheck()
'*  機能概要　: 前日退勤チェック処理のJavaScript処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*  　　　　　: Rev 14.5.9 日付切替区分対応 by 樋野
'************************************************************************
%>
<script Language="JavaScript">
<!--

	//--------------------------------------------
	//----- 日付関連の設定 -----------------------
	//--------------------------------------------
	document.frmMain.hidToDay.value   = '<%=apstrToDay%>';					//本日日付
	document.frmMain.hidZenjitu.value = '<%=apstrZenjituToday%>';			//前日日付
	document.frmMain.hidTomorrow.value = '<%=apstrTomorrowDate%>';			//翌日日付
	document.frmMain.hidChangeoverTime.value = '<%=apstrChangeoverTime%>';	//日付切替時間
	document.frmMain.hidChangeoverKbn.value = '<%=apstrChangeoverKbn%>';	//日付切替区分

	//現在のサーバ日付とローカルサーバー日付差分を取得
	$('#IDhidServerNowTime').val('<%= apstrServerDate %>');
	asGetDeltaLocalServerTime();

$(function(){

	//本日日付をDefaultに
	var jDate = '<%=apstrToDay%>';
	//日付ﾌﾗｸﾞをDefaultに
	$('#IDhidZenjituCheckFlg').val('0');

<%If apblnZenjituCheck = True Then%>

	var jToday = jDate.substr(5,5);
	var jZenjitu = '<%=apstrZenjituToday%>';
	jZenjitu = jZenjitu.substr(5,5);
	if (confirm(jZenjitu + 'の退勤が打刻されていません。\n' + jZenjitu + 'の打刻の場合はOKを\n' + jToday + 'の打刻の場合はキャンセルを押下してください。')==true){
		//日付を前日に
		jDate = '<%=apstrZenjituToday%>';
		//日付ﾌﾗｸﾞを前日に
		$('#IDhidZenjituCheckFlg').val('1');
	}

<%End If%>

	//リセット
	$("#divMessage").html('');

	 //Ajax処理
	 $("#divMessage").load("jugyouinSearch.asp"
	, {
	 hidKigyoCode      : <%=aplngKigyoCd%>	//企業CD
	,hidTenpoCode      : <%=aplngTenpoCd%>	//店舗CD
	,hidToDay          : jDate				//本日日付
	,txtSearchJugyouin : <%=aplngSearchJugyouinCode%>	//検索従業員CD
	,txtSetPassWord    : '<%=apstrSearchPassWord%>'
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
		//処理正常
		}
	})

});

//-->
</script>
<%
End Sub
%>

<%
Sub asSetZenjituCheck_Error()
'************************************************************************
'*  関数名　　: Function asSetZenjituCheck_Error()
'*  機能概要　: エラー時の処理結果を親画面の値にセット(JavaScriptでセット)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*  　　　　　: Rev 14.5.9 日付切替区分対応 by 樋野
'************************************************************************
%>
<script Language="JavaScript">
<!--

	//--------------------------------------------
	//----- 日付関連の設定 -----------------------
	//--------------------------------------------
	document.frmMain.hidToDay.value   = '<%=apstrToDay%>';					//本日日付
	document.frmMain.hidZenjitu.value = '<%=apstrZenjituToday%>'; 		    //前日日付
	document.frmMain.hidTomorrow.value = '<%=apstrTomorrowDate%>'; 		    //翌日日付
	document.frmMain.hidChangeoverTime.value = '<%=apstrChangeoverTime%>';  //日付切替時間
	document.frmMain.hidChangeoverKbn.value = '<%=apstrChangeoverKbn%>';    //日付切替区分

	//現在のサーバ日付とローカルサーバー日付差分を取得
	$('#IDhidServerNowTime').val('<%= apstrServerDate %>');
	asGetDeltaLocalServerTime();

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