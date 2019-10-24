<!-- pattern_default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbf200/pattern_Control.asp"-->
<!--#INCLUDE FILE="../tbf200/pattern_View.asp"-->
<!--#INCLUDE FILE="../tbf200/pattern_View1.asp"-->
<!--#INCLUDE FILE="../tbf200/pattern_View2.asp"-->
<!--#INCLUDE FILE="../tbf200/pattern_View3.asp"-->
<!--#INCLUDE FILE="../tbf200/pattern_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: pattern_default.asp
'*	機能概要		: 勤怠データダウンロード：勤怠データパターン設定
'*	備考			: 
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.8.6   計算式設定で四則演算・優先順位・値の入力対応 by 内田
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'*				    : Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
Const P_CON_LABEL_INPUT = "(入力値)"
Const P_CON_LABEL_TANKA_KINGAKU = "単価1金額,単価2金額,単価3金額,単価4金額"

Dim apPatternListTbl()			'パターンリスト
Dim apPatternListCnt			'パターン数
Dim apPatternInfoTbl()			'パターン情報
Dim apPatternInfoCnt			'検索結果件数
Dim apColumnMotoListTbl()		'選択元項目リスト
Dim apColumnMotoListCnt			'選択元項目数
Dim apPatternDetailListTbl()	'パターン詳細リスト
Dim apPatternDetailListCnt		'パターン詳細数
Dim apFormatTextList2Tbl()		'フォーマット形式(日付)リスト
Dim apFormatTextList2Cnt		'フォーマット形式(日付)数
Dim apFormatTextList3Tbl()		'フォーマット形式(時間)リスト
Dim apFormatTextList3Cnt		'フォーマット形式(時間)数
Dim apCaluculateItemNameTbl()	'計算View項目リスト
Dim apCaluculateItemNameCnt		'計算View項目数
Dim apConvertKbnListTbl()		'変換区分リスト
Dim apConvertKbnListCnt			'変換区分数
Dim apSetItemName               'セット項目
	
	Select Case Request("hidStep")
	Case 2
		'ステップ２：項目選択画面
	    Call csCollectOperationLog("ステップ２：項目選択画面")
		Call asMainLogic_ChoiceColumn()
		
		'HTMLを作成
		Call asCreatePatternHtml(2)
	Case 3
		'ステップ３：詳細設定画面
	    Call csCollectOperationLog("ステップ３：詳細設定画面")
		Call asMainLogic_ConfigDetail()
		
		'HTMLを作成
		Call asCreatePatternHtml(3)
	Case Else
		'ステップ１：パターン選択画面（更新処理）
	    Call csCollectOperationLog("ステップ１：パターン選択画面（更新処理")
		Call asMainLogic_ChoicePattern()
		
		'HTMLを作成
		Call asCreatePatternHtml(1)
	End Select


Sub asMainLogic_ChoicePattern()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoicePattern
'*	機能概要		: パターン選択画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xPatternCd
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoicePattern(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	Select Case CStr(Request("hidShoriMode"))
	Case "1"
		'編集(Step3の更新ボタン押下)
		objConn.BeginTrans
		
		'給与連携DLﾊﾟﾀｰﾝデータの更新
		If Not(afUpdatePatternData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")
		
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'給与連携DLﾊﾟﾀｰﾝ詳細データの削除
		If Not(afDeletePatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'ワークを元に卸在庫DLﾊﾟﾀｰﾝ詳細データの追加
		If Not(afInsertPatternDetailList(Request("hidPatternCd"))) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'更新が終了しました。
		apstrMessage = MSG_INF003
	Case "2"
		'複写(Step3の更新ボタン押下)
		objConn.BeginTrans
		
		'パターンCDの取得
		If Not(afGetPatternCd(xPatternCd)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'給与連携DLﾊﾟﾀｰﾝデータの追加
		If Not(afInsertPatternData(xPatternCd)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")
		
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'ワークを元に給与連携DLﾊﾟﾀｰﾝ詳細データの追加
		If Not(afInsertPatternDetailList(xPatternCd)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'登録が終了しました。
		apstrMessage = MSG_INF001
	Case "3"
		'削除
		objConn.BeginTrans
		
		If Not(afDeletePatternData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		If Not(afDeletePatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		objConn.CommitTrans
		
		'削除が終了しました。
		apstrMessage = MSG_INF002
	End Select
	
	'パターンリスト取得
	Call afGetPatternList(apPatternListTbl, apPatternListCnt)
	
	Call cfCloseDatabase
	
End Sub

Sub asMainLogic_ChoiceColumn()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoiceColumn
'*	機能概要		: 項目選択画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xViewName
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoiceColumn(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	'パターン情報の取得
	If Not(afGetPatternInfoData(apPatternInfoTbl, apPatternInfoCnt, xViewName)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'選択元項目リストの取得
	If Not(afGetColumnMotoList(apColumnMotoListTbl, apColumnMotoListCnt, xViewName)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	objConn.BeginTrans
	
	If Request("hidBackFlg") = "1" Then
		'詳細設定画面にて戻る押下時
		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")
		
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	Else
		'パターン詳細ワーク作成
		
		If Not(afMakeWorkPatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
	End If
	
	objConn.CommitTrans
	
	'パターン詳細ワークリストの取得
	If Not(afGetWorkPatternDetailList(apPatternDetailListTbl, apPatternDetailListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call cfCloseDatabase
	
End Sub

Sub asMainLogic_ConfigDetail()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigDetail
'*	機能概要		: 詳細設定画面の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'************************************************************************
	
	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoiceColumn(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	
	objConn.BeginTrans
	
	'パターン詳細ワークリストの更新
	If Not(afUpdateWorkPatternDetailList()) Then
		objConn.RollbackTrans
		Call cfCloseDatabase
		Exit Sub
	End If
	
	objConn.CommitTrans
	
	'パターン詳細ワークリストの取得
	If Not(afGetWorkPatternDetailList(apPatternDetailListTbl, apPatternDetailListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'フォーマット形式リストの取得
	If Not(afGetFormatTextList(apFormatTextList2Tbl, apFormatTextList2Cnt, 2)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	If Not(afGetFormatTextList(apFormatTextList3Tbl, apFormatTextList3Cnt, 3)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'計算View項目リストの取得
	If Not(afGetCaluculateItemNameList(apCaluculateItemNameTbl, apCaluculateItemNameCnt, CStr(Request("hidViewName")))) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'変換区分リストの取得
	If Not(afGetConvertData(apConvertKbnListTbl, apConvertKbnListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'勤怠集計_全適用区分まとめ場合
	If CStr(Request("hidWorkType")) = P_CON_K_PATTERN_ZENTEKIYOKBN_M Then
	    'セット項目名の取得
	    If Not(afGetSetItemNameList(apSetItemName)) Then
		    Call cfCloseDatabase
		    Exit Sub
	    End If
	Else
	    apSetItemName = ""
	End If
	
	Call cfCloseDatabase
	
	Call asOutputDebugModeLogMessage(err.Description)
	
	'更新ボタン使用可
	apblnShowUpdateBtn = True
	
End Sub

%>
