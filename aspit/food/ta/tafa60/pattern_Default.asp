<!-- pattern_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tafa60/pattern_View.asp"-->
<!--#INCLUDE FILE="../tafa60/pattern_View1.asp"-->
<!--#INCLUDE FILE="../tafa60/pattern_View2.asp"-->
<!--#INCLUDE FILE="../tafa60/pattern_View3.asp"-->
<!--#INCLUDE FILE="../tafa60/pattern_js.asp"-->
<%
'************************************************************************
'*	ファイル名		: pattern_Default.asp
'*	機能概要		: 売上データダウンロード：パターン設定主処理
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  更新履歴		: Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218）by 藤本
'*	             	: Rev 24.3.8   V2A9-964 売上日報データにTEC専用項目を追加する件（s-1276） 新規作成 by 白水
'************************************************************************    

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

Dim apConvKbnListTbl()		'変換区分リスト
Dim apConvKbnListCnt		'変換区分数
Dim apTecPosUseFlg          'TECPOS利用フラグ（1：利用する　0：利用しない）
Dim apTorikomiKanriKobetuSetteiUseFlg  'M_売上ﾃﾞｰﾀ取込管理で店舗個別設定利用フラグ（1：利用する　0：利用しない）

Sub asPatternMain()
'************************************************************************
'*	関数名			: Sub asPatternMain
'*	機能概要		: ダウンロード画面主処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*	             	: Rev 24.3.8   V2A9-964 売上日報データにTEC専用項目を追加する件（s-1276） 新規作成 by 白水
'************************************************************************

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		apstrDetail = "asMainLogic_ChoicePattern(pattern_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If

    'ｻﾌﾞﾀｲﾄﾙ取得
	apstrSubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO_PATTERN, apstrPGID, apblnDebugMode)


    'M_売上ﾃﾞｰﾀ取込管理で店舗個別設定を利用しているかチェック
	If Not(afGetTorikomiKanriKobetuSetteiCheck(Session("WK_ComCd"), Session("WK_BrcCD"))) Then
		Call cfCloseDatabase
		Exit Sub
	End If

    'TECPOS利用かどうかをチェック
	If Not(afGetTecPosUseCheck(Session("WK_ComCd"), Session("WK_BrcCD"))) Then
		Call cfCloseDatabase
		Exit Sub
	End If

	Select Case Request("hidStep")
	Case 2
		'ステップ２：項目選択画面
		Call asMainLogic_ChoiceColumn()
	Case 3
		'ステップ３：詳細設定画面
		Call asMainLogic_ConfigDetail()
	Case Else
		'ステップ１：パターン選択画面（更新処理）
		Call asMainLogic_ChoicePattern()
	End Select
    
	Call cfCloseDatabase

	'HTMLを作成
	Call asCreatePatternHtml(cfNullToDefault(Trim(Request("hidStep")),1))

End Sub

Sub asMainLogic_ChoicePattern()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoicePattern
'*	機能概要		: パターン選択画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xPatternCd
	
	Select Case CStr(Request("hidShoriMode"))
	Case "1"
		'編集(Step3の更新ボタン押下)
		objConn.BeginTrans
		
		'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝの更新
		If Not(afUpdatePatternData()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")
	    apstrServerName = Request("hidServerName")
		
		'WM_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細の更新
		If Not(afUpdateWorkPatternDetailList_Detail()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細データの削除
		If Not(afDeletePatternDetailList()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'ワークを元に売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝデータの追加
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
		
		'売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝデータの追加
		If Not(afInsertPatternData(xPatternCd)) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		apstrSessionId = Request("hidSessionId")
		apstrCreateDate = Request("hidCreateDate")
	    apstrServerName = Request("hidServerName")
		
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList_Detail()) Then
			objConn.RollbackTrans
			Call cfCloseDatabase
			Exit Sub
		End If
		
		'ワークを元に売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細データの追加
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
	Call afGetDLPatternList(apPatternListTbl, apPatternListCnt)
	
End Sub

Sub asMainLogic_ChoiceColumn()
'************************************************************************
'*	関数名			: Sub asMainLogic_ChoiceColumn
'*	機能概要		: 項目選択画面用の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
Dim xViewName
	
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
	    apstrServerName = Request("hidServerName")
		
		'パターン詳細ワークリストの更新
		If Not(afUpdateWorkPatternDetailList_Summary()) Then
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
	
End Sub

Sub asMainLogic_ConfigDetail()
'************************************************************************
'*	関数名			: Sub asMainLogic_ConfigDetail
'*	機能概要		: 詳細設定画面の処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*  更新履歴		: Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218）by 藤本
'************************************************************************
	
	apstrSessionId = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")
	apstrServerName = Request("hidServerName")
	
	objConn.BeginTrans
	
	'パターン詳細ワークリストの更新
	If Not(afUpdateWorkPatternDetailList_Summary()) Then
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
	If Not(afGetConvertData(apConvKbnListTbl, apConvKbnListCnt)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call asOutputDebugModeLogMessage("asMainLogic_ConfigDetail(pattern_Default.asp):" & err.Description)
	
End Sub
%>
