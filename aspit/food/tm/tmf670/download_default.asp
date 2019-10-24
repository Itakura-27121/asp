<!-- default_Control.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf670/download_View.asp"-->
<!--#INCLUDE FILE="../tmf670/download_Control.asp"-->
<!--#INCLUDE FILE="../tmf670/download_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_default.asp
'*	機能概要		: 従業員ダウンロード：メイン処理
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 11.9.6 管理区分２，３追加対応  by 池松
'*					: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
'■変数宣言
'・制御関連
Dim apstrDownloadFlg	'ダウンロードフラグ（0:ダウンロード明細画面、1:ダウンロード実行、2:アップロード画面、"":初期画面）
Dim apstrResultUpload	'アップロード結果（0:正常終了、1:送信失敗、99:更新失敗）
Dim apstrKensakuDispFlg	'検索部表示フラグ（1:表示）
Dim apstrPhase			'明細部表示フラグ（1:表示）
Dim apblnKensakuInitFlg	'検索部エラー有無
Dim apblnMeisaiInitFlg	'明細部エラー有無

Dim apintFcMode			'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apstrKitenDay		'基点日
Dim apintShoninKbn		'本部承認区分

'・明細データ関連
Dim apintKensakuHoukou	'検索方向
Dim apintHyoujiCnt		'表示件数
Dim aplngRcdNumber		'レコード位置
Dim aplngSearchCnt		'検索データ件数
Dim apstrSearchTbl()	'検索データ収納配列
Dim apintResultFlg		'検索結果

'・検索条件
Dim apstrKigyo			'企業名
Dim apstrTenpo			'店舗名
Dim apintShowShainKbn	'表示従業員(0:社員,1:PA,2:全て)
Dim apstrKanriKbn1		'管理区分1
Dim apstrKanriKbn2		'管理区分2
Dim apstrKanriKbn3		'管理区分3
Dim apintHonbuShonin	'本部承認
Dim apstrShainCdFrom	'従業員コード(From)
Dim apstrShainCdTo		'従業員コード(To)
Dim apintShainCdKbn		'従業員コード(指定区分)
Dim apintTaishokuDisp	'退職者

	Call asMainLogic()
	
Sub asMainLogic()
'************************************************************************
'*	関数名			: Sub asMainLogic()
'*	機能概要		: メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'*                  : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	Dim xResult

    Call csCollectOperationLog("初期処理")

	'共通初期処理
	Call asInitialize()
	
	Select Case apstrDownloadFlg
	Case "1"
        Call csCollectOperationLog("ダウンロードページ遷移")
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("従業員ダウンロード（csv）")
        
        'DB接続
        If cfConnectDatabase Then
            
		    'ダウンロード処理
		    xResult = afGetField()
        
            'DB接続解除
            Call cfCloseDatabase
            
            If xResult Then
                '成功の場合、結果出力まで終了
		        Exit Sub
            End If
        Else
            'DB接続エラー
            Call csWriteErrorLog("asMainLogic(download_default.asp)", "DB接続エラー")
            Response.Clear()
            apstrMessage = MSG_ERR001
        End If

	Case "2"
		If apstrPhase = "1" Then
            Call csCollectOperationLog("アップロードページ遷移")
			'アップロード画面データ取得
			Call asMainLogic_GetUploadInfo()
		End If
	Case Else
		If apstrPhase = "1" Then
            Call csCollectOperationLog("検索開始")

			'明細データ取得
			Call asMainLogic_GetMeisai()

		End If
	End Select
	If apstrMessage = "" Then
		apblnMeisaiInitFlg = True
	End If
	
	If apstrDownloadFlg = "2" Or apstrResultUpload <> "" Then
		apstrTitle = "従業員アップロード"
	Else
		apstrTitle = "従業員ダウンロード"
	End If
	
	If apstrMessage = "" And apstrResultUpload <> "" Then
		Select Case apstrResultUpload
		Case 0
			apstrMessage="正常に送信されました<br><br><br>" & _ 
                         "所属区分、または人件費項目(交通費区分含む)、単価項目を変更された場合は<br>" & _
                         "変更前に人件費に関わるメニューにて更新処理を行っている場合など、<br>" & _
                         "計算結果が異なってくる場合がありますので、<br>" & _ 
                         "必要に応じて「違算人件費チェック/再計算」で再計算処理を行ってください<br><br><br>"
		Case 1
			apstrMessage="送信に失敗しました"
		Case 99
			apstrMessage="データの更新に失敗しました"
		Case Else
			apstrMessage=MSG_ERR001
		End Select
	End If
	
	Call asCreateDownloadHtml
	
End Sub

	
Sub asInitialize()
'************************************************************************
'*	関数名			: Sub asInitialize()
'*	機能概要		: 共通初期処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 11.5.17 新規作成 by oisi
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
	'・制御関連
	apstrDownloadFlg	= Trim(Cstr(Request("DownloadFlg")))
	apstrResultUpload	= Trim(Cstr(Request("resultUpload")))
	apstrKensakuDispFlg	= Trim(Cstr(Request("hidKensakuDisp")))
	apstrPhase			= Trim(Cstr(Request("hidPhase")))
	apintFcMode			= CLng(Right(Session("PROCID") ,1))
	apblnKensakuInitFlg	= False
	apblnMeisaiInitFlg	= False
	
	'・明細データ関連
	apintKensakuHoukou	= cfTryCLng(Trim(CStr(Request("hidKensakuHoukou"))), 0)
	apintHyoujiCnt		= cfTryCLng(Trim(CStr(Request("selHyoujiKensuList"))), Trim(CStr(csLoadCookie("DefaultKensu", 10))))
	aplngRcdNumber		= cfTryCLng(Trim(CStr(Request("hidRcdNumber"))), 0)
	
	'・検索条件
	apstrKigyo			= cfNullToDefault(Trim(CStr(Request("selKigyo"))), "0")
	apstrTenpo			= cfNullToDefault(Trim(CStr(Request("selTenpo"))), "0")
	apintShowShainKbn	= cfTryCLng(Trim(CStr(Request("rdoShain"))), Trim(CStr(csLoadCookie("DefaultShainKbn", 2))))
	apstrKanriKbn1		= cfNullToDefault(Trim(CStr(Request("selKanriKbn"))), "0")
	apstrKanriKbn2		= cfNullToDefault(Trim(CStr(Request("selKanriKbn2"))), "0")
	apstrKanriKbn3		= cfNullToDefault(Trim(CStr(Request("selKanriKbn3"))), "0")
	apintHonbuShonin	= cfTryCLng(Trim(CStr(Request("rdoHonbuShonin"))), Trim(CStr(csLoadCookie("DefaultHonbuShonin", 2))))
	apstrShainCdFrom	= cfNullToDefault(Trim(CStr(Request("txtFrom"))), "")
	apstrShainCdTo		= cfNullToDefault(Trim(CStr(Request("txtTo"))), "")
	apintShainCdKbn		= cfTryCLng(Trim(CStr(Request("rdoShainCd"))), Trim(CStr(csLoadCookie("DefaultShainCd", 0))))
	apintTaishokuDisp	= cfTryCLng(Trim(CStr(Request("rdoTaisya"))), Trim(CStr(csLoadCookie("DefaultTaisya", 1))))
	
	Call asInitializeDivKensaku()
	
End Sub
	
Sub asInitializeDivKensaku()
'************************************************************************
'*	関数名			: Sub asInitializeDivKensaku()
'*	機能概要		: 検索部の初期処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.5.17 新規作成 by oisi
'************************************************************************
Dim xShimeDay		'締日
Dim xGatsudoFlg		'月度フラグ
Dim xGetsudoYM		'月度
Dim xEndDay			'月度終了日
	
	'DB接続
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asInitializeDivKensaku(download_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	
	'締日・月度フラグ・月度・月度開始日・月度終了日の取得
	If Not(afGetGatsudoDay(Session("wk_ComCd"), cfSetDatetime(), 0, xShimeDay, xGatsudoFlg, xGetsudoYM, apstrKitenDay, xEndDay)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'本部承認区分の取得
	If Not(afGetShoninKbn(apstrKitenDay, apintShoninKbn)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	Call asOutputDebugModeLogMessage("apstrKitenDay=[" & apstrKitenDay & "]")
	Call asOutputDebugModeLogMessage("apintFcMode=[" & apintFcMode & "]")
	Call asOutputDebugModeLogMessage("apintShoninKbn=[" & apintShoninKbn & "]")
	
	'セレクト・検索レイヤ用共通必須処理
	If Not cfCheckSelectBoxMaster(apintFcMode, Session("wk_ComCd"), Session("LogonId"), False) Then
		'店舗マスタが登録されていません。
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	If apintFcMode = 1 Then
		'企業リストの存在チェック
		If Not cfIsExsistKigyoList(apintFcMode, Session("wk_ComCd"), Session("LogonId"), 1, apstrKitenDay, False) Then
			'企業マスタが登録されていません。
			apstrMessage = Replace(MSG_INF005, "{0}", "企業")
			Call cfCloseDatabase
			Exit sub
		End If
	End If
	
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, Session("wk_ComCd"), Session("LogonId"), 1, apstrKitenDay, False) Then
		'店舗マスタが登録されていません。
		apstrMessage = Replace(MSG_INF005, "{0}", "店舗")
		Call cfCloseDatabase
		Exit sub
	End If
	
	'データベース接続解除
	call cfCloseDatabase
	
	apblnKensakuInitFlg = True
	
End Sub

Sub asMainLogic_GetUploadInfo()
'************************************************************************
'*	関数名			: Sub asMainLogic_GetUploadInfo()
'*	機能概要		: アップロード画面データ取得
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'************************************************************************
Dim xUploadFileSavePath
	
	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic_GetUploadInfo(download_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	'ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽの取得
	If Not(afGetUploadFileSavePath(xUploadFileSavePath)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	Session("UploadFileSavePath") = xUploadFileSavePath
	'アップロードファイル名指定
	Session("UploadFileName") = "jugyoin"
	
	call cfCloseDatabase
	
End Sub

Sub asMainLogic_GetMeisai()
'************************************************************************
'*	関数名			: Sub asMainLogic_GetMeisai()
'*	機能概要		: 明細データ取得
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*                  : Rev 16.3.29  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
	
    'データ取得時アクセスログの出力
    If apintKensakuHoukou = 0 Then
        Call csWriteAccessLog("従業員ダウンロード")
    End If

	If cfConnectDatabase = False Then
		apstrMessage = MSG_ERR001
		apstrDetail = "asMainLogic_GetMeisai(download_default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Exit Sub
	End If
	'明細データ取得
	If Not(afGetJyugyoinList(apintKensakuHoukou, apintHyoujiCnt, aplngRcdNumber, aplngSearchCnt, apstrSearchTbl, apintResultFlg)) Then
		Call cfCloseDatabase
		Exit Sub
	End If
	
	call cfCloseDatabase

    'データ取得成功時アクセスログの出力
    If apintKensakuHoukou = 0 Then
        Call csWriteAccessLogSuccessCount("従業員ダウンロード", aplngSearchCnt)
    End If
	
End Sub
%>