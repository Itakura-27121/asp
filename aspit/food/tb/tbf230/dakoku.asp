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
'*	ファイル名　: dakoku.asp
'*  機能概要　　: 打刻処理(Ajaxにて処理させる)
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*              : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************
%>

<%
	'メイン
	Call asMain


Sub asMain()


	'エラーメッセージ初期化
	apstrErrorMsg = ""

	'DB接続するために必要
	SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		apstrErrorMsg = MSG_ERR001
	Else
		'データ取得
		Call asMain_Dakoku()

		'DB接続解除
		Call cfCloseDatabase
	End If

	'JavaScript処理
	Call asSetJavaScript_Dakoku()

End Sub
%>

<%
Sub asMain_Dakoku()
'************************************************************************
'*  関数名　　: Sub asMain_Dakoku()
'*  機能概要　: 打刻処理メイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*            : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************
Dim xReturn
Dim xInputCnt
Dim xDakokuTimeArray
Dim xDakokuKbnArray
Dim xMarumeTimeArray
Dim xInptCountArray
Dim xCountArray
Dim xIdx


	'引継ぎ項目を取得
	aplngKigyoCd = Request("hidKigyoCode")	'企業CD
	aplngTenpoCd = Request("hidTenpoCode")	'店舗CD
	apstrToDay   = Request("hidToDay")		'本日日付
	aplngSearchJugyouinCode = CStr(Request("txtSearchJugyouin"))'検索用従業員CD
	xCountArray  = Split(Request("hidCountNum_1to3"), ",")		'カウント１～３
    
	'勤怠データ移行中チェック
    '移行中の場合、タイムレコーダーは使用不可
	If Not afExistsKintaiMasterDataConvert(aplngKigyoCd) Then 
        If aplngErrorCd = P_CON_ERR_KINTAI_DATA_CONVERT OR aplngErrorCd = P_CON_ERR_KINTAI_DATA_CONVERTED Then
            apstrErrorMsg = ""
        Else
            apstrErrorMsg = MSG_ERR001
        End If 
        Exit Sub
    End If

	'登録情報を配列化
	xInputCnt = 0
	ReDim xDakokuTimeArray(0)
	ReDim xDakokuKbnArray(0)
	ReDim xMarumeTimeArray(0)
	ReDim xInptCountArray(0)
	xDakokuTimeArray(0) = Request("hidDakokuTime")
	xDakokuKbnArray(0)  = Request("hidDakokuKubun")
	xMarumeTimeArray(0) = Request("hidMarumeTime")
	xInptCountArray(0)  = Request("hidCountNum")

	'カウント情報を配列に追加
	For xIdx = 0 To Ubound(xCountArray)
		If CStr(xCountArray(xIdx)) <> "" Then
			'カウント情報がある場合
			xInputCnt = xInputCnt + 1
			ReDim Preserve xDakokuTimeArray(xInputCnt)
			ReDim Preserve xDakokuKbnArray(xInputCnt)
			ReDim Preserve xMarumeTimeArray(xInputCnt)
			ReDim Preserve xInptCountArray(xInputCnt)
			xDakokuTimeArray(xInputCnt) = xDakokuTimeArray(0)
			xDakokuKbnArray(xInputCnt)  = G_CON_TB_DAKOKU_KUBUN_COUNT1 + xIdx
			xMarumeTimeArray(xInputCnt) = ""
			xInptCountArray(xInputCnt)  = xCountArray(xIdx)
		End If
	Next

	'①打刻データ登録
	For xIdx = 0 To xInputCnt

		If Not cfInsertDakokuTime(aplngKigyoCd, aplngTenpoCd, aplngSearchJugyouinCode, apstrToDay, _
		                          xDakokuTimeArray(xIdx), xDakokuKbnArray(xIdx), xMarumeTimeArray(xIdx), _
		                          xInptCountArray(xIdx), Request("hidUserId"), xReturn, False) Then
			apstrErrorMsg = MSG_ERR001
			Exit Sub
		End If
		Select Case xReturn
			Case G_CON_TB_RETURN_VAL_SUCCESS
				'正常終了


			Case G_CON_TB_RETURN_VAL_SHIME_ZUMI
				'締済み
				apstrErrorMsg = "勤怠締済のため更新できません。"

			Case G_CON_TB_RETURN_VAL_KAKUNINZUMI
				'勤怠確認済み
				apstrErrorMsg = "確認済みのため更新できません。"

			Case G_CON_TB_RETURN_VAL_DAKOKUERR, G_CON_TB_RETURN_VAL_NODATA
				'打刻マージエラー
				apstrErrorMsg = ""

			Case Else
				'その他エラー
				apstrErrorMsg = MSG_ERR001

		End Select
		
		If apstrErrorMsg <> "" Then
			Exit Sub
		End If
	Next



End Sub
%>

<%
Sub asSetJavaScript_Dakoku()
'************************************************************************
'*  関数名　　: Function asSetJavaScript_Dakoku()
'*  機能概要　: 処理結果を親画面の値にセット(JavaScriptでセット)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*            : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************
%>
<script Language="JavaScript">
<!--

<%If CStr(apstrErrorMsg) <> "" Then%>
	//エラー時はメッセージ表示
	var jHtml = '';
	jHtml = jHtml + '<span class="forMessage">';
	jHtml = jHtml + '<%= apstrErrorMsg %>';
	jHtml = jHtml + '</span>';
	$('#divMessage').html(jHtml);

	//打刻情報リセット
//	asResetNowTime();

	//従業員検索後の画面に戻す
//	asSetJugyouinInfomation_JS();

<%Else%>
	//打刻処理正常終了

	//リセット
	$("#divMessage").html('');
    
    <%If aplngErrorCd = P_CON_ERR_KINTAI_DATA_CONVERT Then%>
    //勤怠データ移行中の場合、フラグをたてる

        $("#hidKintaiDataConvert").val("1");
    
    <%ElseIf aplngErrorCd = P_CON_ERR_KINTAI_DATA_CONVERTED Then%>
    //勤怠データ移行後の場合、フラグをたてる
    
        $("#hidKintaiDataConverted").val("1");
    <%End If%>

<%End If%>

//-->
</script>
<%
End Sub
%>