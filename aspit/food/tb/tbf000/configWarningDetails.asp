<!-- configWarningDetails.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: configWarningDetails.asp
'*  機能概要	: 勤怠ポータル（環境設定（警告詳細設定））
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*          	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************

'■定数宣言
Const P_CON_WARNINGDETAILS_MAX = 43
Const P_CON_KIGYOKIHON = 0
Const P_CON_PATTERN = 1
'登録方法(ラジオボタン)
Const P_CON_NORMAL_TOUROKU = 0   '通常登録
Const P_CON_COPY_TOUROKU = 1     '複写登録
Const P_CON_KIHON_SETTING = 0    '基本設定
Const P_CON_NENDO_SETTING = 1    '年度設定

'■定数宣言(ﾒｯｾｰｼﾞ)
Const P_CON_MSG_COPYMOTO_DATANONE_IPPAN = "一般設定の複写元データがありません。"
Const P_CON_MSG_COPYMOTO_DATANONE_RYUGAKU = "留学設定の複写元データがありません。"
Const P_CON_MSG_COPYMOTO_SHORT_DELETE = "複写元情報が一時削除されています。"
Const P_CON_MSG_SHORT_FINISH = "月/労働時間 の一時保存内容は、<BR>勤怠管理環境設定(警告詳細設定) 登録時に本登録されます。"
Const P_CON_MSG_SAME_YEAR_CHECK = "複写元と複写先は、異なる設定を選択してください。"
Const P_CON_DISPNAIYOU_CHECK = "チェックボックスに１つ以上チェックしてください。"

'■定数宣言(imgボタン)
Const P_CON_IMG_PATTERN_TOUROKU	  		= "../tbf000/images/PatternTouroku.gif"			'『ﾊﾟﾀｰﾝ新規登録』ボタン
Const P_CON_IMG_WORKTIME_SETTING		= "../tbf000/images/WorkTimeSetting.gif"		'『労働時間設定』ボタン

'■変数宣言
'テーブル『M_企業変形詳細』の配列
'  列0 : シフト_社員労働時間_日
'	～
'  列43: シフト_残業時間_1年間
'  （『M_企業変形詳細』の項番3～項番46）
Dim apintWaningDetailsListCnt
Dim aparrWaningDetailsListTbl()
	
	
Dim apstrKigyoCD_Warn		'-- 引継ぎ企業CD
'Dim apstrTenpoCD_Warn		'-- 引継ぎ店舗CD
Dim apstrPatternCD_Warn		'-- 引継ぎﾊﾟﾀｰﾝCD
Dim apintConfigFlg			'-- 設定の有無ﾌﾗｸﾞ（0：設定なし、1：設定あり）
Dim apintKigyoSetFlg		'-- 企業設定の有無ﾌﾗｸﾞ（0：設定なし、1：設定あり）

Dim apintHenkeiWork			'-- 変形労働種別
Dim apstrYearStartDate		'-- 年初日
Dim apintRoukiGendoKbn		'-- 労基限度設定区分
Dim apstrCreateDate			'-- 作成日時
Dim apintWarningDetailsSelectFlg	'-- 警告詳細選択遷移ﾌﾗｸﾞ(1:遷移)

'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+2)
%>

<%
Function afGetWarningDetailsSettingData()
'************************************************************************
'*  関数名　　: Function afGetWarningDetailsSettingData() 
'*  機能概要　: 警告詳細設定データを取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'*            : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql
Dim xRoukigendoSetting()

	afGetWarningDetailsSettingData = False
	
	apintKigyoSetFlg = 1
	apintConfigFlg   = 0
	apintWarningDetailsSelectFlg = 0

	'■作成日時保持
	apstrCreateDate		= cfSetDatetime()
	'■警告詳細選択遷移ﾌﾗｸﾞ
	If Trim(CStr(Request("hidWarningDetailSelectToConfigSenniFlag"))) <> "" Then
		apintWarningDetailsSelectFlg = Request("hidWarningDetailSelectToConfigSenniFlag")
	End If
	
	'--------------------------------------------------------
	' 変形労働種別、年初日、各項目初期値取得
	'--------------------------------------------------------
	If Not afGetHenkeiWork(xRoukigendoSetting) Then
		Exit Function
	End If

	If Trim(Cstr(Request("hidShoriMode"))) = "1" Or apintWarningDetailsSelectFlg = "1" Then	
		'■引継ぎ情報
		apstrKigyoCD_Warn	= clng(Trim(CStr(Request("hidKigyoCd"))))
		apstrPatternCD_Warn	= Cint(Trim(CStr(Request("hidPatternCD"))))	
		'--------------------------------------------------------
		' 『M_企業変形詳細ﾊﾟﾀｰﾝ』を取得（選択データ）
		'--------------------------------------------------------
		xSql = ""
		xSql = xSql & " SELECT"
		xSql = xSql & "     シフト_社員労働時間_日"
		xSql = xSql & "     , シフト_社員労働時間_週"
		xSql = xSql & "     , シフト_社員労働時間_週_月年換算"
		xSql = xSql & "     , シフト_PA労働時間_日"
		xSql = xSql & "     , シフト_PA労働時間_週"
		xSql = xSql & "     , シフト_PA労働時間_週_月年換算"
		xSql = xSql & "     , シフト_年間労働日数_警告"
		xSql = xSql & "     , シフト_連続勤務日数_警告"
		xSql = xSql & "     , 勤怠_社員労働時間_日"
		xSql = xSql & "     , 勤怠_社員労働時間_週"
		xSql = xSql & "     , 勤怠_社員労働時間_週_月年換算"
		xSql = xSql & "     , 勤怠_PA労働時間_日"
		xSql = xSql & "     , 勤怠_PA労働時間_週"
		xSql = xSql & "     , 勤怠_PA労働時間_週_月年換算"
		xSql = xSql & "     , 勤怠_年間労働日数_警告"
		xSql = xSql & "     , 勤怠_連続勤務日数_警告"
		xSql = xSql & "     , 労基限度_社員労働時間_日"
		xSql = xSql & "     , 労基限度_社員労働時間_週"
		xSql = xSql & "     , 労基限度_社員労働時間_週_月年換算"
		xSql = xSql & "     , 労基限度_PA労働時間_日"
		xSql = xSql & "     , 労基限度_PA労働時間_週"
		xSql = xSql & "     , 労基限度_PA労働時間_週_月年換算"
		xSql = xSql & "     , 労基限度_年間労働日数_警告"
		xSql = xSql & "     , 労基限度_連続勤務日数_警告"
		xSql = xSql & "     , シフト_留学生労働時間_日"
		xSql = xSql & "     , シフト_留学生労働時間_週"
		xSql = xSql & "     , 勤怠_留学生労働時間_日"
		xSql = xSql & "     , 勤怠_留学生労働時間_週"
		xSql = xSql & "     , 労基限度_留学生労働時間_日"
		xSql = xSql & "     , 労基限度_留学生労働時間_週"
		xSql = xSql & "     , 勤怠_残業時間_1週間"
		xSql = xSql & "     , 勤怠_残業時間_2週間"
		xSql = xSql & "     , 勤怠_残業時間_4週間"
		xSql = xSql & "     , 勤怠_残業時間_1ヶ月"
		xSql = xSql & "     , 勤怠_残業時間_2ヶ月"
		xSql = xSql & "     , 勤怠_残業時間_3ヶ月"
		xSql = xSql & "     , 勤怠_残業時間_1年間"
		xSql = xSql & "     , シフト_残業時間_1週間"
		xSql = xSql & "     , シフト_残業時間_2週間"
		xSql = xSql & "     , シフト_残業時間_4週間"
		xSql = xSql & "     , シフト_残業時間_1ヶ月"
		xSql = xSql & "     , シフト_残業時間_2ヶ月"
		xSql = xSql & "     , シフト_残業時間_3ヶ月"
		xSql = xSql & "     , シフト_残業時間_1年間"
		xSql = xSql & "     , 変形詳細ﾊﾟﾀｰﾝ名称"
		xSql = xSql & " FROM"
		xSql = xSql & "		M_企業変形詳細ﾊﾟﾀｰﾝ"
		xSql = xSql & " WHERE"
		xSql = xSql & " 		企業CD = " & apstrKigyoCD_Warn
		xSql = xSql & "		AND 変形詳細ﾊﾟﾀｰﾝCD = " & apstrPatternCD_Warn
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, apintWaningDetailsListCnt, aparrWaningDetailsListTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetWarningDetailsSettingData(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintPortal_ErrorCd = 92
			Exit Function
		Case Else
			apintConfigFlg = 1	
		End Select
	End If
	
	If apintConfigFlg = 0 Then
		'--------------------------------------------------------
		' 企業基本設定存在確認
		'--------------------------------------------------------
		If Not afCheckKigyoKihonSetei() Then
			Exit Function
		End If
	
		'-- デフォルト値を配列格納
		redim preserve aparrWaningDetailsListTbl(P_CON_WARNINGDETAILS_MAX, 0)

		for xIdx = 0 to P_CON_WARNINGDETAILS_MAX
				aparrWaningDetailsListTbl(xIdx, 0) = xRoukigendoSetting(xIdx + 4, 0)
		next
	End If
	'正常終了
	afGetWarningDetailsSettingData = True
	
End Function
%>


<%
Function afGetHenkeiWork(rRoukigendoSetting)
'************************************************************************
'*  関数名　　: Function afGetHenkeiWork() 
'*  機能概要　: 変形労働種別、年初日、各項目初期値取得
'*  引数　　　: rRoukigendoSetting：結果格納配列
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql
Dim xResultCnt

	afGetHenkeiWork = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     IsNull(M_企業変形.変形労働,0) "
	xSql = xSql & "     , M_企業変形.年初日 "
	xSql = xSql & "     , IsNull(M_企業変形.労基限度設定区分,0) "
	xSql = xSql & "     , 労基限度_年間労働時間 "
	xSql = xSql & "     , シフト_社員労働時間_日"
	xSql = xSql & "     , シフト_社員労働時間_週"
	xSql = xSql & "     , シフト_社員労働時間_週_月年換算"
	xSql = xSql & "     , シフト_PA労働時間_日"
	xSql = xSql & "     , シフト_PA労働時間_週"
	xSql = xSql & "     , シフト_PA労働時間_週_月年換算"
	xSql = xSql & "     , シフト_年間労働日数_警告"
	xSql = xSql & "     , シフト_連続勤務日数_警告"
	xSql = xSql & "     , 勤怠_社員労働時間_日"
	xSql = xSql & "     , 勤怠_社員労働時間_週"
	xSql = xSql & "     , 勤怠_社員労働時間_週_月年換算"
	xSql = xSql & "     , 勤怠_PA労働時間_日"
	xSql = xSql & "     , 勤怠_PA労働時間_週"
	xSql = xSql & "     , 勤怠_PA労働時間_週_月年換算"
	xSql = xSql & "     , 勤怠_年間労働日数_警告"
	xSql = xSql & "     , 勤怠_連続勤務日数_警告"
	xSql = xSql & "     , 労基限度_社員労働時間_日"
	xSql = xSql & "     , 労基限度_社員労働時間_週"
	xSql = xSql & "     , 労基限度_社員労働時間_週_月年換算"
	xSql = xSql & "     , 労基限度_PA労働時間_日"
	xSql = xSql & "     , 労基限度_PA労働時間_週"
	xSql = xSql & "     , 労基限度_PA労働時間_週_月年換算"
	xSql = xSql & "     , 労基限度_年間労働日数_警告"
	xSql = xSql & "     , 労基限度_連続勤務日数_警告"
	xSql = xSql & "     , シフト_留学生労働時間_日"
	xSql = xSql & "     , シフト_留学生労働時間_週"
	xSql = xSql & "     , 勤怠_留学生労働時間_日"
	xSql = xSql & "     , 勤怠_留学生労働時間_週"
	xSql = xSql & "     , 労基限度_留学生労働時間_日"
	xSql = xSql & "     , 労基限度_留学生労働時間_週"
	xSql = xSql & "     , 勤怠_残業時間_1週間"
	xSql = xSql & "     , 勤怠_残業時間_2週間"
	xSql = xSql & "     , 勤怠_残業時間_4週間"
	xSql = xSql & "     , 勤怠_残業時間_1ヶ月"
	xSql = xSql & "     , 勤怠_残業時間_2ヶ月"
	xSql = xSql & "     , 勤怠_残業時間_3ヶ月"
	xSql = xSql & "     , 勤怠_残業時間_1年間"
	xSql = xSql & "     , シフト_残業時間_1週間"
	xSql = xSql & "     , シフト_残業時間_2週間"
	xSql = xSql & "     , シフト_残業時間_4週間"
	xSql = xSql & "     , シフト_残業時間_1ヶ月"
	xSql = xSql & "     , シフト_残業時間_2ヶ月"
	xSql = xSql & "     , シフト_残業時間_3ヶ月"
	xSql = xSql & "     , シフト_残業時間_1年間"
	xSql = xSql & " FROM"
	xSql = xSql & "     MNT_変形労働種別労基限度設定 "
	xSql = xSql & " LEFT JOIN M_企業変形 "
	xSql = xSql & "        ON M_企業変形.企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & " WHERE"
	xSql = xSql & "		   MNT_変形労働種別労基限度設定.変形労働 = ISNULL(M_企業変形.変形労働, 0)"

	'SQL実行
	Select Case cfMkArraySearchData(xSql, xResultCnt, rRoukigendoSetting, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetHenkeiWork(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case Else
		apintHenkeiWork    = rRoukigendoSetting(0,0)
		apstrYearStartDate = rRoukigendoSetting(1,0)
		apintRoukiGendoKbn = rRoukigendoSetting(2,0)
	End Select
	
	afGetHenkeiWork = True
	
End Function
%>

<%
Function afCheckKigyoKihonSetei()
'************************************************************************
'*  関数名　　: Function afCheckKigyoKihonSetei() 
'*  機能概要　: 企業基本設定存在確認
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xIdx
Dim xSql
Dim xResultTbl()
Dim xResultCnt

	afCheckKigyoKihonSetei = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     企業CD "
	xSql = xSql & " FROM"
	xSql = xSql & "		M_企業変形詳細ﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE"
	xSql = xSql & " 	企業CD = " & Trim(CStr(Session("wk_ComCd")))
	xSql = xSql & " AND	変形詳細ﾊﾟﾀｰﾝCD = 0 "
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xResultCnt, xResultTbl, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afCheckKigyoKihonSetei(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		apintPortal_ErrorCd = 99
		Exit Function
	Case SQL_DATA_NONE
		apintKigyoSetFlg = 0
	Case Else
		apintKigyoSetFlg = 1
	End Select
	
	afCheckKigyoKihonSetei = True
	
End Function
%>


<%
Function afRegistSettingWarningDetailsData()
'************************************************************************
'*  関数名　　: Function afRegistSettingWarningDetailsData() 
'*  機能概要　: 警告詳細設定設定を登録する
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 12.9.4 新規作成 by 高木
'*            : Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xSql
Dim xIdx
Dim xResultCnt
Dim xResultTbl()
Dim xSubPhase					'-- 処理ﾌｪｰｽﾞ（0:更新、1:削除、2:新規登録）
Dim xKigyoCD
Dim xPatternCD					'-- パターンCD(マスタ登録予定)
Dim xPatternCd_Warn_Syokichi	'-- パターンCD(ワークテーブル)
Dim xPatternName				'-- パターン名称
Dim xCreateDate					'-- ワークテーブル作成日付
	
On Error Resume Next
	
	afRegistSettingWarningDetailsData = False
	
	xSubPhase					= Cint(Trim(CStr(Request("hidSubPhase"))))
	xKigyoCD					= clng(Trim(CStr(Request("hidKigyoCd_Warn"))))
	xPatternCD					= Cint(Trim(CStr(Request("hidPatternCd_Warn"))))
	xPatternCd_Warn_Syokichi	= Trim(CStr(Request("hidPatternCd_Warn_Syokichi")))
	xPatternName				= Trim(CStr(Request("hidPatternName_Warn")))
	xCreateDate					= Trim(CStr(Request("hidCreateDate")))
	
	'■作成日時
	apstrCreateDate		= cfSetDatetime()
	
	if xSubPhase = 2 then
		'-----------------------------------
		' 『M_企業変形詳細ﾊﾟﾀｰﾝ』の存在チェック
		'-----------------------------------
		xSql = ""
		xSql = xSql & " SELECT"
		xSql = xSql & "     企業CD "
		xSql = xSql & " FROM"
		xSql = xSql & "		M_企業変形詳細ﾊﾟﾀｰﾝ "
		xSql = xSql & " WHERE"
		xSql = xSql & " 	企業CD = " & Trim(CStr(Session("wk_ComCd")))
		xSql = xSql & " AND	変形詳細ﾊﾟﾀｰﾝCD = "&  xPatternCD
		
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xResultCnt, xResultTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCheckKigyoKihonSetei(configSecurity.asp):" & err.description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
			apintPortal_ErrorCd = 99
			Exit Function
		Case SQL_SUCCESS
			apintPortal_ErrorCd = 42
			Exit Function
		End Select
	End If
	
	'トランザクション開始
	objConn.begintrans
	
	'-----------------------------------
	' 『M_企業変形詳細ﾊﾟﾀｰﾝ』の登録
	'-----------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_企業変形詳細ﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE"
	xSql = xSql & "			企業CD = " & xKigyoCD
	xSql = xSql & "		AND 変形詳細ﾊﾟﾀｰﾝCD = " & xPatternCD

	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingWarningDetailsData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
	
	if xSubPhase = 0 Or xSubPhase = 2 then
		'**** INSERT ****
		xSql = ""
		xSql = xSql & "INSERT INTO M_企業変形詳細ﾊﾟﾀｰﾝ"
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     , 変形詳細ﾊﾟﾀｰﾝCD"
		xSql = xSql & "     , 変形詳細ﾊﾟﾀｰﾝ名称"
		xSql = xSql & "     , シフト_社員労働時間_日"
		xSql = xSql & "     , シフト_社員労働時間_週"
		xSql = xSql & "     , シフト_社員労働時間_週_月年換算"
		xSql = xSql & "     , シフト_PA労働時間_日"
		xSql = xSql & "     , シフト_PA労働時間_週"
		xSql = xSql & "     , シフト_PA労働時間_週_月年換算"
		xSql = xSql & "     , シフト_年間労働日数_警告"
		xSql = xSql & "     , シフト_連続勤務日数_警告"
		xSql = xSql & "     , 勤怠_社員労働時間_日"
		xSql = xSql & "     , 勤怠_社員労働時間_週"
		xSql = xSql & "     , 勤怠_社員労働時間_週_月年換算"
		xSql = xSql & "     , 勤怠_PA労働時間_日"
		xSql = xSql & "     , 勤怠_PA労働時間_週"
		xSql = xSql & "     , 勤怠_PA労働時間_週_月年換算"
		xSql = xSql & "     , 勤怠_年間労働日数_警告"
		xSql = xSql & "     , 勤怠_連続勤務日数_警告"
		xSql = xSql & "     , 労基限度_社員労働時間_日"
		xSql = xSql & "     , 労基限度_社員労働時間_週"
		xSql = xSql & "     , 労基限度_社員労働時間_週_月年換算"
		xSql = xSql & "     , 労基限度_PA労働時間_日"
		xSql = xSql & "     , 労基限度_PA労働時間_週"
		xSql = xSql & "     , 労基限度_PA労働時間_週_月年換算"
		xSql = xSql & "     , 労基限度_年間労働日数_警告"
		xSql = xSql & "     , 労基限度_連続勤務日数_警告"
		xSql = xSql & "     , シフト_留学生労働時間_日"
		xSql = xSql & "     , シフト_留学生労働時間_週"
		xSql = xSql & "     , 勤怠_留学生労働時間_日"
		xSql = xSql & "     , 勤怠_留学生労働時間_週"
		xSql = xSql & "     , 労基限度_留学生労働時間_日"
		xSql = xSql & "     , 労基限度_留学生労働時間_週"
		xSql = xSql & "     , 勤怠_残業時間_1週間"
		xSql = xSql & "     , 勤怠_残業時間_2週間"
		xSql = xSql & "     , 勤怠_残業時間_4週間"
		xSql = xSql & "     , 勤怠_残業時間_1ヶ月"
		xSql = xSql & "     , 勤怠_残業時間_2ヶ月"
		xSql = xSql & "     , 勤怠_残業時間_3ヶ月"
		xSql = xSql & "     , 勤怠_残業時間_1年間"
		xSql = xSql & "     , シフト_残業時間_1週間"
		xSql = xSql & "     , シフト_残業時間_2週間"
		xSql = xSql & "     , シフト_残業時間_4週間"
		xSql = xSql & "     , シフト_残業時間_1ヶ月"
		xSql = xSql & "     , シフト_残業時間_2ヶ月"
		xSql = xSql & "     , シフト_残業時間_3ヶ月"
		xSql = xSql & "     , シフト_残業時間_1年間"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "     " & xKigyoCD
		xSql = xSql & "     , " & xPatternCD
		xSql = xSql & "     , '" & xPatternName & "'"
		for xIdx = 0 to P_CON_WARNINGDETAILS_MAX
			xSql = xSql & "	, '" & Trim(CStr(Request("txtValue_" & xIdx))) & "'"
		next
		xSql = xSql & "     , '" & apstrPortal_UserID & "'"
		xSql = xSql & "     , '" & apstrCreateDate & "'"
		xSql = xSql & ")"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
		    Call csOutputLogTxt(err.number, "afRegistSettingWarningDetailsData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		    apintPortal_ErrorCd = 99
		    'ロールバック
			objConn.RollBackTrans
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
			Exit Function
		Else
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
		End If
	end if
	
	
	'-----------------------------------
	' 『M_企業年変形月労働時間』の登録
	'-----------------------------------
	'**** DELETE ****
	xSql = ""
	xSql = xSql & "DELETE FROM M_企業年変形月労働時間"
	xSql = xSql & " WHERE"
	xSql = xSql & "			企業CD = " & xKigyoCD
	xSql = xSql & "		AND 変形詳細ﾊﾟﾀｰﾝCD = " & xPatternCD
	If xSubPhase = 0 Or xSubPhase = 2 Then
		xSql = xSql & "     AND EXISTS ( "
		xSql = xSql & "         SELECT * FROM WM_企業年変形月労働時間 "
		xSql = xSql & "         WHERE SESSIONID = '" & Session.sessionid & "'"
		xSql = xSql & "           AND 作成日時 = '" & xCreateDate & "'"
		xSql = xSql & "           AND M_企業年変形月労働時間.企業CD = WM_企業年変形月労働時間.企業CD"
		xSql = xSql & "           AND M_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD = WM_企業年変形月労働時間.変形詳細ﾊﾟﾀｰﾝCD"
		xSql = xSql & "           AND M_企業年変形月労働時間.年度 = WM_企業年変形月労働時間.年度"
		xSql = xSql & "           AND M_企業年変形月労働時間.月 = WM_企業年変形月労働時間.月"
		xSql = xSql & "           AND M_企業年変形月労働時間.留学生ﾌﾗｸﾞ = WM_企業年変形月労働時間.留学生ﾌﾗｸﾞ"
		xSql = xSql & "          ) "
	End If

	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
	    Call csOutputLogTxt(err.number, "afRegistSettingWarningDetailsData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
	    apintPortal_ErrorCd = 99
	    'ロールバック
		objConn.RollBackTrans
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
		Exit Function
	Else
		Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
	End If
		
	if xSubPhase = 0 Or xSubPhase = 2 then
		'**** INSERT ****
		xSql = ""
		xSql = xSql & "INSERT INTO M_企業年変形月労働時間"
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     ,変形詳細ﾊﾟﾀｰﾝCD"
		xSql = xSql & "     ,年度"
		xSql = xSql & "     ,月"
		xSql = xSql & "     ,留学生ﾌﾗｸﾞ"
		xSql = xSql & "     ,シフト_社員労働時間"
		xSql = xSql & "     ,シフト_PA労働時間"
		xSql = xSql & "     ,勤怠_社員労働時間"
		xSql = xSql & "     ,勤怠_PA労働時間"
		xSql = xSql & "     ,労基限度_社員労働時間"
		xSql = xSql & "     ,労基限度_PA労働時間"
		xSql = xSql & "     ,ﾕｰｻﾞID"
		xSql = xSql & "     ,更新日付"
		xSql = xSql & ") "
		xSql = xSql & " SELECT "
		xSql = xSql & "      企業CD"
		xSql = xSql & "     ," & xPatternCD
		xSql = xSql & "     ,年度"
		xSql = xSql & "     ,月"
		xSql = xSql & "     ,留学生ﾌﾗｸﾞ"
		xSql = xSql & "     ,シフト_社員労働時間"
		xSql = xSql & "     ,シフト_PA労働時間"
		xSql = xSql & "     ,勤怠_社員労働時間"
		xSql = xSql & "     ,勤怠_PA労働時間"
		xSql = xSql & "     ,労基限度_社員労働時間"
		xSql = xSql & "     ,労基限度_PA労働時間"
		xSql = xSql & "     , '" & apstrPortal_UserID & "'"
		xSql = xSql & "     , '" & apstrCreateDate & "'"
		xSql = xSql & " FROM WM_企業年変形月労働時間 "
		xSql = xSql & " WHERE SESSIONID = '" & Session.sessionid & "'"
		xSql = xSql & "   AND 作成日時 = '" & xCreateDate & "'"
		xSql = xSql & "   AND 企業CD = " & xKigyoCD & ""
		xSql = xSql & "   AND 変形詳細ﾊﾟﾀｰﾝCD = " & xPatternCd_Warn_Syokichi & ""
		xSql = xSql & "   AND 削除ﾌﾗｸﾞ = 0  "
		
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
		    Call csOutputLogTxt(err.number, "afRegistSettingWarningDetailsData(configSecurity.asp):" & err.Description & "【SQL】" & xSql, "Error", apstrPortal_SessionID)
		    apintPortal_ErrorCd = 99
		    'ロールバック
			objConn.RollBackTrans
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)
			Exit Function
		Else
			Call csInsLog(1 ,xSql, 1, err.number, err.Description, False)	  
		End If
	end if
	'コミット
	objConn.committrans
	
	'正常終了
	afRegistSettingWarningDetailsData = True
	
End Function
%>



