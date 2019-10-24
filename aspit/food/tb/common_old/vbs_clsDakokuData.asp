<!-- vbs_clsDakokuData.asp Rev 13.12.20 -->
<%

Class clsDakokuData
'************************************************************************
'*  クラス名    : clsDakokuData
'*  機能概要    : 打刻データクラス
'*  備考        : 
'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
'*              : Rev 12.4.26 カウント打刻は最新打刻チェックの対象としない by 鈴木
'*              : Rev 12.6.25 デッドロック対策 by 鈴木
'*              : Rev 12.7.4 開始時間・終了時間の比較基準を出勤時間に変更 by 神田
'*              : Rev 12.7.5 デッドロック対策 その２ by 鈴木
'*              : Rev 13.3.22  所属店舗異動に対応 by 吉村
'*              : Rev 13.10.4 退勤打刻(入力)済みチェック(IsTaikinDakokuZumi)を追加　by 高木
'*              : Rev 13.12.20 打刻時まるめによる年月日判断修正 by tamura
'************************************************************************	
	
	'------------------------------------------------------------
	' メンバ変数
	'------------------------------------------------------------
	'打刻データ
	Public KigyoCd			'企業CD
	Public ShainCd			'社員CD
	Public YMD				'年月日
	Public DakokuKubun		'打刻区分
	Public MotoDakokuTime	'打刻時間(YYYY/MM/DD HH:MM:SS)
	Public MarumeTime		'まるめ時間
	Public Count			'カウント、休憩分数
	Public DakokuTenpoCd	'打刻店舗CD
	'社員情報
	Public ShozokuTenpoCd	'所属店舗CD
	Public ShozokuBushoCd	'所属部署CD
	Public DateChangeTime	'日付切替時間
	'フラグ
	Public DeadLockFlag		'デッドロックフラグ
	
	'------------------------------------------------------------
	' プロパティ
	'------------------------------------------------------------
	'打刻時間(YYYY/MM/DD HH:MM)
	Public Property Get DakokuTime
        DakokuTime = Left(MotoDakokuTime, 16)
    End Property
    
    
	'------------------------------------------------------------
	' メソッド
	'------------------------------------------------------------
	Function SetDakokuData(xKigyoCd, xShainCd, xYMD, xDakokuKubun, xDakokuTime, xMarumeTime, xCount, xDakokuTenpoCd, xShozokuTenpoCd, xShozokuBushoCd, xDateChangeTime)
	'************************************************************************
	'*  関数名		: Function SetDakokuData() 
	'*  機能概要	: 打刻データセット
	'*  引数		: xKigyoCd        : 企業CD
	'*				: xShainCd        : 社員CD
	'*				: xYMD            : 年月日
	'*				: xDakokuKubun    : 打刻区分
	'*				: xDakokuTime     : 打刻時間
	'*				: xMarumeTime     : まるめ時間
	'*				: xCount          : カウント
	'*				: xDakokuTenpoCd  : 打刻店舗CD
	'*				: xShozokuTenpoCd : 所属店舗CD
	'*				: xShozokuBushoCd : 所属部署CD
	'*				: xDateChangeTime : 日付切替日
	'*  戻り値		: True:成功、False:失敗
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		
	On Error Resume Next
		
		SetDakokuData = False
		
		'メンバ変数に値をセット
		KigyoCd	       = cfKintaiCommon_CStr(xKigyoCd)
		ShainCd        = cfKintaiCommon_CStr(xShainCd)
		YMD            = cfKintaiCommon_CStr(xYMD)
		DakokuKubun    = cfKintaiCommon_CStr(xDakokuKubun)
		MotoDakokuTime = cfKintaiCommon_CStr(xDakokuTime)
		MarumeTime     = cfKintaiCommon_CStr(xMarumeTime)
		Count          = cfKintaiCommon_CStr(xCount)
		DakokuTenpoCd  = cfKintaiCommon_CStr(xDakokuTenpoCd)
		'社員情報
		ShozokuTenpoCd = xShozokuTenpoCd
		ShozokuBushoCd = xShozokuBushoCd
		DateChangeTime = cfKintaiCommon_CStr(xDateChangeTime)
		'フラグ
		DeadLockFlag   = False
		
		'正常終了
		SetDakokuData = True
		
	End Function
	
	
	Function IsNotShimeZumi()
	'************************************************************************
	'*  関数名		: Function IsNotShimeZumi() 
	'*  機能概要	: 勤怠締済みでは無いかどうかチェック
	'*  引数		: 無し
	'*  戻り値		: True:勤怠締済みではない、False:勤怠締済み
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		IsNotShimeZumi = False
		'B_勤怠締集計Fにデータが存在するかどうかチェック
		xSql = ""
		xSql = xSql & "SELECT TOP 1 B_勤怠締集計F.*"
		xSql = xSql & "  FROM B_勤怠締集計F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD"
		xSql = xSql & "             , B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD"
		xSql = xSql & "             , CASE WHEN VM_社員設定.新店舗開始日 <= B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日"
		xSql = xSql & "                    THEN dbo.fn_GetGetsudo(B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日, VM_社員設定.新締日, VM_社員設定.新月度ﾌﾗｸﾞ)"
		xSql = xSql & "                    ELSE dbo.fn_GetGetsudo(B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日, VM_社員設定.締日  , VM_社員設定.月度ﾌﾗｸﾞ)"
		xSql = xSql & "                END AS 年月"
		xSql = xSql & "          FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               VM_社員設定"
		xSql = xSql & "            ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = VM_社員設定.企業CD"
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = VM_社員設定.社員CD"
		xSql = xSql & "         WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD   =  " & KigyoCd
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD   =  " & ShainCd
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日   = '" & YMD & "'"
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時 = '" & MotoDakokuTime & "'"
		xSql = xSql & "       ) WK_TBL"
		xSql = xSql & "    ON B_勤怠締集計F.企業CD = WK_TBL.企業CD"
		xSql = xSql & "   AND B_勤怠締集計F.社員CD = WK_TBL.社員CD"
		xSql = xSql & "   AND B_勤怠締集計F.年月 >= WK_TBL.年月"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "IsNotShimeZumi(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				Exit Function
		End Select
		'B_勤怠締Fにデータが存在するかどうかチェック
		xSql = ""
		xSql = xSql & "SELECT TOP 1 B_勤怠締F.*"
		xSql = xSql & "  FROM B_勤怠締F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD"
		xSql = xSql & "             , VM_社員設定.社員区分"
		xSql = xSql & "             , B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD"
		xSql = xSql & "             , CASE WHEN VM_社員設定.新店舗開始日 <= B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日"
		xSql = xSql & "                    THEN VM_社員設定.新店舗CD"
		xSql = xSql & "                    ELSE VM_社員設定.店舗CD"
		xSql = xSql & "                END AS 店舗CD"
		xSql = xSql & "             , CASE WHEN VM_社員設定.新店舗開始日 <= B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日"
		xSql = xSql & "                    THEN dbo.fn_GetGetsudo(B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日, VM_社員設定.新締日, VM_社員設定.新月度ﾌﾗｸﾞ)"
		xSql = xSql & "                    ELSE dbo.fn_GetGetsudo(B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日, VM_社員設定.締日  , VM_社員設定.月度ﾌﾗｸﾞ)"
		xSql = xSql & "                END AS 年月"
		xSql = xSql & "          FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               VM_社員設定"
		xSql = xSql & "            ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = VM_社員設定.企業CD"
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = VM_社員設定.社員CD"
		xSql = xSql & "         WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD   =  " & KigyoCd
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD   =  " & ShainCd
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日   = '" & YMD & "'"
		xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時 = '" & MotoDakokuTime & "'"
		xSql = xSql & "       ) WK_TBL"
		xSql = xSql & "    ON B_勤怠締F.企業CD = WK_TBL.企業CD"
		xSql = xSql & "   AND CASE WHEN B_勤怠締F.店舗CD = 0 THEN WK_TBL.店舗CD ELSE B_勤怠締F.店舗CD END = WK_TBL.店舗CD"
		xSql = xSql & "   AND CASE WHEN WK_TBL.社員区分 = 0 THEN B_勤怠締F.締年月度 ELSE B_勤怠締F.締年月度PA END >= WK_TBL.年月"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "IsNotShimeZumi(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				Exit Function
		End Select
		'勤怠締済みではない
		IsNotShimeZumi = True
	End Function
	
	
	Function IsNotKakuninZumi(xKintaiKakuninKubun)
	'************************************************************************
	'*  関数名		: Function IsNotKakuninZumi() 
	'*  機能概要	: 勤怠確認済みでは無いかどうかチェック
	'*  引数		: xKintaiKakuninKubun : 勤怠確認区分
	'*  戻り値		: True:勤怠確認済みではない、False:勤怠確認済み
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'*              : Rev 13.12.20 打刻時まるめによる年月日判断修正 by tamura
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xSqlSub
		Dim xTempCnt
		Dim xTempTbl()
	On Error Resume Next
		IsNotKakuninZumi = False
		xSqlSub = ""
		xSqlSub = xSqlSub & "SELECT DISTINCT"
		xSqlSub = xSqlSub & "       B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD"
		xSqlSub = xSqlSub & "     , CASE WHEN VM_社員設定.新店舗開始日 <= B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日"
		xSqlSub = xSqlSub & "            THEN VM_社員設定.新店舗CD"
		xSqlSub = xSqlSub & "            ELSE VM_社員設定.店舗CD"
		xSqlSub = xSqlSub & "        END AS 店舗CD"
		xSqlSub = xSqlSub & "     , CASE WHEN VM_社員設定.新店舗開始日 <= B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日"
		xSqlSub = xSqlSub & "            THEN dbo.fn_GetGetsudo(B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日, VM_社員設定.新締日, VM_社員設定.新月度ﾌﾗｸﾞ)"
		xSqlSub = xSqlSub & "            ELSE dbo.fn_GetGetsudo(B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日, VM_社員設定.締日  , VM_社員設定.月度ﾌﾗｸﾞ)"
		xSqlSub = xSqlSub & "        END AS 月度"
		xSqlSub = xSqlSub & "     , VM_社員設定.社員区分"
		xSqlSub = xSqlSub & "  FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF"
		xSqlSub = xSqlSub & "  LEFT JOIN"
		xSqlSub = xSqlSub & "       VM_社員設定"
		xSqlSub = xSqlSub & "    ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = VM_社員設定.企業CD"
		xSqlSub = xSqlSub & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = VM_社員設定.社員CD"
		xSqlSub = xSqlSub & " WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD   =  " & KigyoCd
		xSqlSub = xSqlSub & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD   =  " & ShainCd
		xSqlSub = xSqlSub & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日   = '" & YMD & "'"
		xSqlSub = xSqlSub & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時 = '" & MotoDakokuTime & "'"
		'確認区分別に処理を実行
		Select Case CStr(xKintaiKakuninKubun)
			Case "1", "3" '従業員、店舗
				xSql = ""
				xSql = xSql & "SELECT TOP 1 WK_TBL.企業CD"
				xSql = xSql & "  FROM (" & xSqlSub & ") WK_TBL"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       B_勤怠確認F"
				xSql = xSql & "    ON WK_TBL.企業CD = B_勤怠確認F.企業CD"
				xSql = xSql & "   AND WK_TBL.店舗CD = B_勤怠確認F.店舗CD"
				xSql = xSql & "   AND WK_TBL.月度 <= B_勤怠確認F.月度"
				xSql = xSql & " WHERE IsNull(B_勤怠確認F.確認日時, '') <> ''"
				xSql = xSql & "    OR IsNull(B_勤怠確認F.確認日時PA, '') <> ''"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "IsNotKakuninZumi(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
						Exit Function
					Case SQL_SUCCESS
						'勤怠確認済みエラー
						Exit Function
				End Select
			Case "2" '社員/PA
				xSql = ""
				xSql = xSql & "SELECT TOP 1 WK_TBL.企業CD"
				xSql = xSql & "  FROM (" & xSqlSub & ") WK_TBL"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       B_勤怠確認F"
				xSql = xSql & "    ON WK_TBL.企業CD = B_勤怠確認F.企業CD"
				xSql = xSql & "   AND WK_TBL.店舗CD = B_勤怠確認F.店舗CD"
				xSql = xSql & "   AND WK_TBL.月度 <= CASE WHEN WK_TBL.社員区分 = 0"
				xSql = xSql & "                          THEN B_勤怠確認F.月度"
				xSql = xSql & "                          ELSE B_勤怠確認F.月度PA"
				xSql = xSql & "                      END "
				xSql = xSql & " WHERE CASE WHEN WK_TBL.社員区分 = 0"
				xSql = xSql & "            THEN IsNull(B_勤怠確認F.確認日時, '')"
				xSql = xSql & "            ELSE IsNull(B_勤怠確認F.確認日時PA, '')"
				xSql = xSql & "        END <> ''"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
					Case SQL_NG
						Call csOutputLogTxt(err.number, "IsNotKakuninZumi(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
						Exit Function
					Case SQL_SUCCESS
						'勤怠確認済みエラー
						Exit Function
				End Select
		End Select
		'勤怠確認済みではない
		IsNotKakuninZumi = True
	End Function
	
	
	
	Function IsNewestDakoku()
	'************************************************************************
	'*  関数名      : Function IsNewestDakoku() 
	'*  機能概要    : 最新打刻かどうか
	'*  戻り値      : True:最新打刻、False:最新ではない
	'*  備考        : 要DB接続
	'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
	'*              : Rev 12.4.26 カウント打刻は最新打刻チェックの対象としない by 鈴木
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
		
	On Error Resume Next
		
		IsNewestDakoku = False
		
		'------------------------------------------------------------
		' ① B_ﾀｲﾑﾚｺｰﾀﾞｰFの打刻データの中で最新かどうか
		'------------------------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT IsNull(MAX(打刻日時), '0000/00/00 00:00:00') AS 打刻日時"
		xSql = xSql & "  FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF"
		xSql = xSql & " WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD =  " & KigyoCd
		xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD =  " & ShainCd
		xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 = '" & YMD & "'"
		xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.処理ステータス = 9"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "IsNewestDakoku(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				'打刻時間 < 最新の処理済打刻時間 の場合 ⇒ 最新ではない
				If (MotoDakokuTime < xTempTbl(0, 0)) Then
					Exit Function
				End If
		End Select
		
		'丸め時間が指定無しの場合 ⇒ この時点でチェックＯＫ
		If MarumeTime = "" Then
			IsNewestDakoku = True
			Exit Function
		End If
		
		'打刻区分がカウントの場合 ⇒ この時点でチェックＯＫ
		Select Case CInt(DakokuKubun)
			Case G_CON_TB_DAKOKU_KUBUN_COUNT1, G_CON_TB_DAKOKU_KUBUN_COUNT2, G_CON_TB_DAKOKU_KUBUN_COUNT3
				IsNewestDakoku = True
				Exit Function
		End Select
		
		
		'------------------------------------------------------------
		' ② B_勤怠F、B_応援Fの時間項目の中で最新かどうか
		'------------------------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT B_勤怠F.企業CD"
		xSql = xSql & "     , B_勤怠F.社員CD"
		xSql = xSql & "     , B_勤怠F.年月日"
		xSql = xSql & "     , IsNull(B_勤怠F.出勤時間, '') AS 出勤時間"
		xSql = xSql & "     , IsNull(B_勤怠F.退勤時間, '') AS 退勤時間"
		For xIdx = 1 To 3
			xSql = xSql & "     , IsNull(B_勤怠F.休憩" & xIdx & "開始時間, '') AS 休憩" & xIdx & "開始時間"
			xSql = xSql & "     , IsNull(B_勤怠F.休憩" & xIdx & "終了時間, '') AS 休憩" & xIdx & "終了時間"
		Next
		xSql = xSql & "     , IsNull((SELECT TOP 1 B_応援F.応援開始時間"
		xSql = xSql & "                 FROM B_応援F"
		xSql = xSql & "                WHERE B_応援F.企業CD =  " & KigyoCd
		xSql = xSql & "                  AND B_応援F.社員CD =  " & ShainCd
		xSql = xSql & "                  AND B_応援F.年月日 = '" & YMD & "'"
		xSql = xSql & "                  AND B_応援F.応援開始時間 <> ''"
		xSql = xSql & "                ORDER BY"
		xSql = xSql & "                     CASE WHEN B_応援F.応援開始時間 < '" & DateChangeTime & "' THEN 'a' ELSE '' END + B_応援F.応援開始時間 DESC"
		xSql = xSql & "              ), '') AS 応援開始時間"
		xSql = xSql & "     , IsNull((SELECT TOP 1 B_応援F.応援終了時間"
		xSql = xSql & "                 FROM B_応援F"
		xSql = xSql & "                WHERE B_応援F.企業CD =  " & KigyoCd
		xSql = xSql & "                  AND B_応援F.社員CD =  " & ShainCd
		xSql = xSql & "                  AND B_応援F.年月日 = '" & YMD & "'"
		xSql = xSql & "                  AND B_応援F.応援終了時間 <> ''"
		xSql = xSql & "                ORDER BY"
		xSql = xSql & "                     CASE WHEN B_応援F.応援終了時間 < '" & DateChangeTime & "' THEN 'a' ELSE '' END + B_応援F.応援終了時間 DESC"
		xSql = xSql & "              ), '') AS 応援終了時間"
		xSql = xSql & "  FROM B_勤怠F"
		xSql = xSql & " WHERE B_勤怠F.企業CD =  " & KigyoCd
		xSql = xSql & "   AND B_勤怠F.社員CD =  " & ShainCd
		xSql = xSql & "   AND B_勤怠F.年月日 = '" & YMD & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				Call csOutputLogTxt(err.number, "IsNewestDakoku(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				'チェック処理実行
				If xTempTbl(3, 0) <> "" Then
					''出勤時間との大小比較
					'If xTempTbl(2, 0) < Left(MotoDakokuTime, 10) Then
					'出勤時間との大小比較 (まるめ<出勤時間も日跨ぎ打刻と判断)
					If (xTempTbl(2, 0) < Left(MotoDakokuTime, 10) or (MarumeTime < xTempTbl(3, 0))) Then
						'日跨ぎ打刻の場合
						If DateChangeTime <= xTempTbl(3, 0) Then
							'出勤時間が日付切替時間以降の場合
							If xTempTbl(3, 0) < MarumeTime Then
								'出勤時間 < 打刻まるめ時間 の場合 ⇒ 最新打刻ではない
								Exit Function
							End If
						End If
					Else
						'日跨ぎ打刻ではない場合
						If MarumeTime < xTempTbl(3, 0) Then
							'打刻まるめ時間 < 出勤時間 の場合 ⇒ 最新打刻ではない
							'Call csOutputLogTxt(err.number, "IsNewestDakoku(vbs_clsDakokuData.asp):場所２", "Error", SESSION("PROCID"))
							Exit Function
						End If
					End If
					'出勤時間を日付切替時間として他の日付との大小比較
					For xIdx = 4 To 12
						If xTempTbl(xIdx, 0) <> "" Then
							If cfKintaiCommon_CompareTime(xTempTbl(3, 0), xTempTbl(xIdx, 0), MarumeTime) = -1 Then
								'Call csOutputLogTxt(err.number, "IsNewestDakoku(vbs_clsDakokuData.asp):場所３", "Error", SESSION("PROCID"))
								Exit Function
							End If
						End If
					Next
				End If
		End Select
		
		'打刻データは最新
		IsNewestDakoku = True
		
	End Function
	
	
	Function InsertKintaiData(xUserId, xCreateDate)
	'************************************************************************
	'*  関数名		: Function InsertKintaiData() 
	'*  機能概要	: 勤怠データの登録処理を実行
	'*  引数		: xUserId     : ユーザID
	'*				: xCreateDate : 作成日時
	'*  戻り値		: True:成功、False:失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
		
	On Error Resume Next
		
		InsertKintaiData = False
		
		'SQL生成
		xSql = ""
		xSql = xSql & "INSERT INTO B_勤怠F"
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 部署CD"
		xSql = xSql & "     , 勤務区分"
		xSql = xSql & "     , 入力店舗CD"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		Select Case CInt(DakokuKubun)
			Case G_CON_TB_DAKOKU_KUBUN_SHUKKIN
				xSql = xSql & "     , 打刻出勤時間"
				xSql = xSql & "     , 出勤時間"
			Case G_CON_TB_DAKOKU_KUBUN_TAIKIN
				xSql = xSql & "     , 打刻退勤時間"
				xSql = xSql & "     , 退勤時間"
			Case G_CON_TB_DAKOKU_KUBUN_COUNT1
				xSql = xSql & "     , ｶｳﾝﾄ1"
			Case G_CON_TB_DAKOKU_KUBUN_COUNT2
				xSql = xSql & "     , ｶｳﾝﾄ2"
			Case G_CON_TB_DAKOKU_KUBUN_COUNT3
				xSql = xSql & "     , ｶｳﾝﾄ3"
		End Select
		xSql = xSql & ") "
		xSql = xSql & "VALUES"
		xSql = xSql & "     (  " & KigyoCd
		xSql = xSql & "     ,  " & ShainCd
		xSql = xSql & "     , '" & YMD & "'"
		xSql = xSql & "     ,  " & ShozokuTenpoCd
		xSql = xSql & "     ,  " & ShozokuBushoCd
		xSql = xSql & "     , 0"
		xSql = xSql & "     ,  " & ShozokuTenpoCd
		xSql = xSql & "     , '" & xUserId & "'"
		xSql = xSql & "     , '" & xCreateDate & "'"
		Select Case CInt(DakokuKubun)
			Case G_CON_TB_DAKOKU_KUBUN_SHUKKIN, G_CON_TB_DAKOKU_KUBUN_TAIKIN
				xSql = xSql & "     , '" & DakokuTime & "'"
				xSql = xSql & "     , '" & MarumeTime & "'"
			Case G_CON_TB_DAKOKU_KUBUN_COUNT1, G_CON_TB_DAKOKU_KUBUN_COUNT2, G_CON_TB_DAKOKU_KUBUN_COUNT3
				xSql = xSql & "     , " & Count
		End Select
		xSql = xSql & ")"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			DeadLockFlag = (err.number = -2147467259)
			Call csOutputLogTxt(err.number, "InsertKintaiData(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
		
		'正常終了
		InsertKintaiData = True
		
	End Function
	
	
	Function UpdateKintaiData(xUserId, xCreateDate, xIsKyuka)
	'************************************************************************
	'*  関数名		: Function UpdateKintaiData() 
	'*  機能概要	: 勤怠データの更新処理を実行
	'*  引数		: xUserId     : ユーザID
	'*				: xCreateDate : 作成日時
	'*				: xIsKyuka    : 更新対象勤怠データの勤務区分の種別が"休暇"かどうか
	'*  戻り値		: True:成功、False:失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'*				: Rev 13.3.22  所属店舗異動に対応 by 吉村
	'************************************************************************
		Dim xSql
		
	On Error Resume Next
		
		UpdateKintaiData = False
		
		'SQL生成
		xSql = ""
		xSql = xSql & "UPDATE B_勤怠F"
		xSql = xSql & "   SET ﾕｰｻﾞID       = '" & xUserId & "'"
		xSql = xSql & "     , 更新日付     = '" & xCreateDate & "'"
		xSql = xSql & "     , 店舗CD       = '" & ShozokuTenpoCd & "'"
		If xIsKyuka = True Then
			'勤務区分の種別が"休暇"の場合 ⇒ 通常(0)に変更
			xSql = xSql & "     , 勤務区分     = 0"
		End If
		Select Case CInt(DakokuKubun)
			Case G_CON_TB_DAKOKU_KUBUN_SHUKKIN
				xSql = xSql & "     , 打刻出勤時間 = '" & DakokuTime & "'"
				xSql = xSql & "     , 出勤時間     = '" & MarumeTime & "'"
			Case G_CON_TB_DAKOKU_KUBUN_TAIKIN
				xSql = xSql & "     , 打刻退勤時間 = '" & DakokuTime & "'"
				xSql = xSql & "     , 退勤時間     = '" & MarumeTime & "'"
			Case G_CON_TB_DAKOKU_KUBUN_COUNT1
				xSql = xSql & "     , ｶｳﾝﾄ1        = ｶｳﾝﾄ1 + " & Count
			Case G_CON_TB_DAKOKU_KUBUN_COUNT2
				xSql = xSql & "     , ｶｳﾝﾄ2        = ｶｳﾝﾄ2 + " & Count
			Case G_CON_TB_DAKOKU_KUBUN_COUNT3
				xSql = xSql & "     , ｶｳﾝﾄ3        = ｶｳﾝﾄ3 + " & Count
		End Select
		xSql = xSql & " WHERE 企業CD =  " & KigyoCd
		xSql = xSql & "   AND 社員CD =  " & ShainCd
		xSql = xSql & "   AND 年月日 = '" & YMD & "'"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			DeadLockFlag = (err.number = -2147467259)
			Call csOutputLogTxt(err.number, "UpdateKintaiData(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
		
		'正常終了
		UpdateKintaiData = True
		
	End Function
	
	
	Function RegistOuenStart(xOuenTenpoCd, xStartDakokuTime, xStartTime, xUserId, xCreateDate, xLockFlag)
	'************************************************************************
	'*  関数名      : Function RegistOuenStart() 
	'*  機能概要    : B_応援Fに応援開始を登録する
	'*  引数        : xOuenTenpoCd     : 応援先店舗CD
	'*              : xStartDakokuTime : 打刻応援開始時間(YYYY/MM/DD HH:MM)
	'*              : xStartTime       : 応援開始時間(HH:MM)
	'*              : xUserId          : ユーザID
	'*              : xCreateDate      : 作成日時
	'*              : xLockFlag        : True:ﾛｯｸする、False:ﾛｯｸしない
	'*  戻り値      : True:成功、False:失敗
	'*  備考        : 要DB接続
	'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
	'*              : Rev 12.7.5 デッドロック対応 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
		
	On Error Resume Next
		
		RegistOuenStart = False
		
		'----------------------------------------------------
		' 同一店舗、開始時間のデータが既に存在するかチェック
		'----------------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT TOP 1"
		xSql = xSql & "       B_応援F.店舗CD"
		If xLockFlag = True Then
			xSql = xSql & "  FROM B_応援F WITH (ROWLOCK, UPDLOCK)"
		Else
			xSql = xSql & "  FROM B_応援F"
		End If
		xSql = xSql & " WHERE B_応援F.企業CD =  " & KigyoCd
		xSql = xSql & "   AND B_応援F.店舗CD =  " & xOuenTenpoCd
		xSql = xSql & "   AND B_応援F.社員CD =  " & ShainCd
		xSql = xSql & "   AND B_応援F.年月日 = '" & YMD & "'"
		xSql = xSql & "   AND B_応援F.応援開始時間 = '" & xStartTime & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				DeadLockFlag = (err.number = -2147467259)
				Call csOutputLogTxt(err.number, "RegistOuenStart(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_SUCCESS
				Call csOutputLogTxt(err.number, "RegistOuenStart(vbs_clsDakokuData.asp):同一応援データが既に存在する", "Error", SESSION("PROCID"))
				Exit Function
		End Select
		
		'----------------------------------------------------
		' 登録処理実行
		'----------------------------------------------------
		xSql = ""
		xSql = xSql & "INSERT INTO B_応援F"
		xSql = xSql & "     ( 企業CD"
		xSql = xSql & "     , 社員CD"
		xSql = xSql & "     , 年月日"
		xSql = xSql & "     , 店舗CD"
		xSql = xSql & "     , 部署CD"
		xSql = xSql & "     , 打刻応援開始時間"
		xSql = xSql & "     , 打刻応援終了時間"
		xSql = xSql & "     , 応援開始時間"
		xSql = xSql & "     , 応援終了時間"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") "
		xSql = xSql & "VALUES"
		xSql = xSql & "     ( " & KigyoCd
		xSql = xSql & "     , " & ShainCd
		xSql = xSql & "     , '" & YMD & "'"
		xSql = xSql & "     , " & xOuenTenpoCd
		xSql = xSql & "     , " & ShozokuBushoCd
		xSql = xSql & "     , '" & xStartDakokuTime & "'"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , '" & xStartTime & "'"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , '" & xUserId & "'"
		xSql = xSql & "     , '" & xCreateDate & "'"
		xSql = xSql & ")"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			DeadLockFlag = (err.number = -2147467259)
			Call csOutputLogTxt(err.number, "RegistOuenStart(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
		
		'正常終了
		RegistOuenStart = True
		
	End Function
	
	
	Function RegistOuenEnd(xOuenTenpoCd, xEndDakokuTime, xEndTime, xUserId, xCreateDate, xLockFlag)
	'************************************************************************
	'*  関数名      : Function RegistOuenEnd() 
	'*  機能概要    : B_応援Fに応援終了を登録する
	'*  引数        : xOuenTenpoCd   : 応援先店舗CD
	'*              : xEndDakokuTime : 打刻応援終了時間(YYYY/MM/DD HH:MM)
	'*              : xEndTime       : 応援終了時間(HH:MM)
	'*              : xUserId        : ユーザID
	'*              : xCreateDate    : 作成日時
	'*              : xLockFlag      : True:ﾛｯｸする、False:ﾛｯｸしない
	'*  戻り値      : True:成功、False:失敗
	'*  備考        : 要DB接続
	'*  更新履歴    : Rev 11.12.12 新規作成 by 鈴木
	'*              : Rev 12.7.4   開始時間・終了時間の比較基準を出勤時間に変更
	'*              :              (日付切替時間だと正しく比較出来ないバグ修正) by 神田
	'*              : Rev 12.7.5 デッドロック対応 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
		Dim xTargetStartTime
		
	On Error Resume Next
		
		RegistOuenEnd = False
		
		'----------------------------------------------------
		' 応援開始時間が最新の応援データを取得
		'----------------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT TOP 1"
		xSql = xSql & "       B_応援F.店舗CD"
		xSql = xSql & "     , B_応援F.応援終了時間"
		xSql = xSql & "     , IsNull(B_応援F.打刻応援終了時間, '')"
		xSql = xSql & "     , 応援開始時間"
		xSql = xSql & "     , CASE WHEN ISNULL(B_勤怠F.出勤時間,'') <> '' "
		xSql = xSql & "            THEN B_勤怠F.出勤時間 "
		xSql = xSql & "            ELSE '" & DateChangeTime & "' END AS 開始時間 "
		If xLockFlag = True Then
			xSql = xSql & "  FROM B_応援F WITH (ROWLOCK, UPDLOCK)"
		Else
			xSql = xSql & "  FROM B_応援F"
		End If
		xSql = xSql & "  LEFT JOIN B_勤怠F"
		xSql = xSql & "    ON B_応援F.企業CD = B_勤怠F.企業CD "
		xSql = xSql & "   AND B_応援F.社員CD = B_勤怠F.社員CD "
		xSql = xSql & "   AND B_応援F.年月日 = B_勤怠F.年月日 "
		xSql = xSql & " WHERE B_応援F.企業CD =  " & KigyoCd
		xSql = xSql & "   AND B_応援F.社員CD =  " & ShainCd
		xSql = xSql & "   AND B_応援F.年月日 = '" & YMD & "'"
		xSql = xSql & "   AND B_応援F.応援開始時間 <> ''"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       CASE WHEN 応援開始時間 "
		xSql = xSql & "                 < CASE WHEN ISNULL(B_勤怠F.出勤時間,'') <> '' "
		xSql = xSql & "                        THEN B_勤怠F.出勤時間 "
		xSql = xSql & "                        ELSE '" & DateChangeTime & "' END "
		xSql = xSql & "            THEN 'a' + 応援開始時間"
		xSql = xSql & "            ELSE 応援開始時間"
		xSql = xSql & "        END DESC"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				DeadLockFlag = (err.number = -2147467259)
				Call csOutputLogTxt(err.number, "RegistOuenEnd(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			'最新応援Fなし ⇒ 終了セット対象の応援Fなし
			Case SQL_DATA_NONE
				xTargetStartTime = ""
			'最新応援Fあり ⇒ 終了セット対象の応援Fかどうか判断
			Case SQL_SUCCESS
				If (CStr(xTempTbl(0, 0)) = CStr(xOuenTenpoCd)) _
						And (CStr(xTempTbl(1, 0)) = "") _
						And (CStr(xTempTbl(2, 0)) = "") _
						And (cfKintaiCommon_CompareTime(CSTr(xTempTbl(4, 0)), CSTr(xTempTbl(3, 0)), xEndTime) >= 0) Then
					'店舗CDが一致 AND 終了時間が未入力 AND 終了時間が未打刻 AND 開始時間が終了時間より前
					'  ⇒ 終了セット対象の応援Fと判断
					xTargetStartTime = xTempTbl(3, 0)
				End If
		End Select
	
	
		'----------------------------------------------------
		' 応援データの登録/更新処理を実行
		'----------------------------------------------------
		If xTargetStartTime <> "" Then
			'応援Fの終了時間を更新
			xSql = ""
			If xLockFlag = True Then
				xSql = xSql & "UPDATE B_応援F WITH (ROWLOCK, UPDLOCK)"
			Else
				xSql = xSql & "UPDATE B_応援F"
			End If
			xSql = xSql & "   SET 応援終了時間     = '" & xEndTime & "'"
			xSql = xSql & "     , 打刻応援終了時間 = '" & xEndDakokuTime & "'"
			xSql = xSql & "     , ﾕｰｻﾞID           = '" & xUserId & "'"
			xSql = xSql & "     , 更新日付         = '" & xCreateDate & "'"
			xSql = xSql & " WHERE B_応援F.企業CD       =  " & KigyoCd
			xSql = xSql & "   AND B_応援F.社員CD       =  " & ShainCd
			xSql = xSql & "   AND B_応援F.年月日       = '" & YMD & "'"
			xSql = xSql & "   AND B_応援F.応援開始時間 = '" & xTargetStartTime & "'"
			xSql = xSql & "   AND B_応援F.応援終了時間 = ''"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				DeadLockFlag = (err.number = -2147467259)
				Call csOutputLogTxt(err.number, "RegistOuenEnd(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
		Else
			'終了時間のみ登録された応援Fを作成
			xSql = ""
			xSql = xSql & "INSERT INTO B_応援F"
			xSql = xSql & "     ( 企業CD"
			xSql = xSql & "     , 社員CD"
			xSql = xSql & "     , 年月日"
			xSql = xSql & "     , 店舗CD"
			xSql = xSql & "     , 部署CD"
			xSql = xSql & "     , 打刻応援開始時間"
			xSql = xSql & "     , 打刻応援終了時間"
			xSql = xSql & "     , 応援開始時間"
			xSql = xSql & "     , 応援終了時間"
			xSql = xSql & "     , ﾕｰｻﾞID"
			xSql = xSql & "     , 更新日付"
			xSql = xSql & ") "
			xSql = xSql & "VALUES"
			xSql = xSql & "     (  " & KigyoCd
			xSql = xSql & "     ,  " & ShainCd
			xSql = xSql & "     , '" & YMD & "'"
			xSql = xSql & "     ,  " & xOuenTenpoCd
			xSql = xSql & "     ,  " & ShozokuBushoCd
			xSql = xSql & "     , ''"
			xSql = xSql & "     , '" & xEndDakokuTime & "'"
			xSql = xSql & "     , ''"
			xSql = xSql & "     , '" & xEndTime & "'"
			xSql = xSql & "     , '" & xUserId & "'"
			xSql = xSql & "     , '" & xCreateDate & "'"
			xSql = xSql & ")"
			'SQL実行
			objConn.execute xSql
			If err <> 0 Then
				DeadLockFlag = (err.number = -2147467259)
				Call csOutputLogTxt(err.number, "RegistOuenEnd(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			End If
		End If
		
		'正常終了
		RegistOuenEnd = True
		
	End Function
	
	
	Function UpdateDBStatus(xStatus, xUserId, xCreateDate)
	'************************************************************************
	'*  関数名		: Function UpdateDBStatus() 
	'*  機能概要	: B_ﾀｲﾑﾚｺｰﾀﾞｰFの自打刻データの処理ステータスを更新
	'*  引数		: xStatus     : 処理ステータス(1:エラー、9:処理済)
	'*				: xUserId     : ユーザID
	'*				: xCreateDate : 作成日時
	'*  戻り値		: True:成功、False:失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xCnt
		
	On Error Resume Next
		
		UpdateDBStatus = False
		
		'処理ステータスの更新
		xSql = ""
		xSql = xSql & "UPDATE B_ﾀｲﾑﾚｺｰﾀﾞｰF"
		xSql = xSql & "   SET 処理ステータス = " & xStatus
		xSql = xSql & " WHERE 企業CD   =  " & KigyoCd
		xSql = xSql & "   AND 社員CD   =  " & ShainCd
		xSql = xSql & "   AND 年月日   = '" & YMD & "'"
		xSql = xSql & "   AND 打刻日時 = '" & MotoDakokuTime & "'"
		'SQL実行
		objConn.execute xSql
		If err <> 0 Then
			DeadLockFlag = (err.number = -2147467259)
			Call csOutputLogTxt(err.number, "UpdateDBStatus(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
		
		'B_勤怠修正Fの修正フラグを更新(処理ステータスがエラーの場合 かつ 更新対象が存在する場合)
		If (CStr(xStatus) = "1") And (CLng(xCnt) > 0) Then
			If Not UpdateBKintaiShuseiShuseiFlag(xUserId, xCreateDate) Then
				Exit Function
			End If
		End If
		
		'正常終了
		UpdateDBStatus = True
		
	End Function
	
	
	Function UpdateDBStatusAll(xStatus, xUserId, xCreateDate)
	'************************************************************************
	'*  関数名		: Function UpdateDBStatusAll() 
	'*  機能概要	: B_ﾀｲﾑﾚｺｰﾀﾞｰFの自打刻データの処理ステータスを更新
	'*  引数		: xStatus     : 処理ステータス(1:エラー、9:処理済)
	'*				: xUserId     : ユーザID
	'*				: xCreateDate : 作成日時
	'*  戻り値		: True:成功、False:失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xCnt
		
	On Error Resume Next
		
		UpdateDBStatusAll = False
		
		'処理ステータスの更新
		xSql = ""
		xSql = xSql & "UPDATE B_ﾀｲﾑﾚｺｰﾀﾞｰF"
		xSql = xSql & "   SET 処理ステータス = " & xStatus
		xSql = xSql & " WHERE 企業CD   =  " & KigyoCd
		xSql = xSql & "   AND 社員CD   =  " & ShainCd
		xSql = xSql & "   AND 年月日   = '" & YMD & "'"
		xSql = xSql & "   AND 処理ステータス = 0"
		'SQL実行
		objConn.execute xSql, xCnt
		If err <> 0 Then
			DeadLockFlag = (err.number = -2147467259)
			Call csOutputLogTxt(err.number, "UpdateDBStatusAll(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		End If
		
		'B_勤怠修正Fの修正フラグを更新(処理ステータスがエラー かつ 更新対象が存在する場合)
		If (CStr(xStatus) = "1") And (CLng(xCnt) > 0) Then
			If Not UpdateBKintaiShuseiShuseiFlag(xUserId, xCreateDate) Then
				Exit Function
			End If
		End If
		
		'正常終了
		UpdateDBStatusAll = True
		
	End Function
	
	
	Function UpdateBKintaiShuseiShuseiFlag(xUserId, xCreateDate)
	'************************************************************************
	'*  関数名		: Function UpdateBKintaiShuseiShuseiFlag() 
	'*  機能概要	: B_勤怠修正Fの修正ﾌﾗｸﾞを立てる
	'*  引数		: xUserId     : ユーザID
	'*				: xCreateDate : 作成日時
	'*  戻り値		: True:成功、False:失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
		
	On Error Resume Next
		
		UpdateBKintaiShuseiShuseiFlag = False
		
		'B_勤怠Fのデータが存在しない場合登録する
		xSql = ""
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "  FROM B_勤怠F"
		xSql = xSql & " WHERE 企業CD =  " & KigyoCd
		xSql = xSql & "   AND 社員CD =  " & ShainCd
		xSql = xSql & "   AND 年月日 = '" & YMD & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				DeadLockFlag = (err.number = -2147467259)
				Call csOutputLogTxt(err.number, "UpdateBKintaiShuseiShuseiFlag(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			Case SQL_DATA_NONE
				xSql = ""
				xSql = xSql & "INSERT INTO B_勤怠F"
				xSql = xSql & "     ( 企業CD"
				xSql = xSql & "     , 社員CD"
				xSql = xSql & "     , 年月日"
				xSql = xSql & "     , 店舗CD"
				xSql = xSql & "     , 部署CD"
				xSql = xSql & "     , 勤務区分"
				xSql = xSql & "     , 入力店舗CD"
				xSql = xSql & "     , ﾕｰｻﾞID"
				xSql = xSql & "     , 更新日付"
				xSql = xSql & ") VALUES "
				xSql = xSql & "     (  " & KigyoCd
				xSql = xSql & "     ,  " & ShainCd
				xSql = xSql & "     , '" & YMD & "'"
				xSql = xSql & "     ,  " & ShozokuTenpoCd
				xSql = xSql & "     ,  " & ShozokuBushoCd
				xSql = xSql & "     , 0"
				xSql = xSql & "     ,  " & ShozokuTenpoCd
				xSql = xSql & "     , '" & xUserId & "'"
				xSql = xSql & "     , '" & xCreateDate & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					DeadLockFlag = (err.number = -2147467259)
					Call csOutputLogTxt(err.number, "UpdateBKintaiShuseiShuseiFlag(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Exit Function
				End If
		End Select
		
		'B_勤怠修正Fのデータ存在チェック
		xSql = ""
		xSql = xSql & "SELECT 企業CD"
		xSql = xSql & "  FROM B_勤怠修正F"
		xSql = xSql & " WHERE 企業CD =  " & KigyoCd
		xSql = xSql & "   AND 社員CD =  " & ShainCd
		xSql = xSql & "   AND 年月日 = '" & YMD & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
			Case SQL_NG
				DeadLockFlag = (err.number = -2147467259)
				Call csOutputLogTxt(err.number, "UpdateBKintaiShuseiShuseiFlag(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
				Exit Function
			'B_勤怠修正Fデータなし ⇒ 登録処理
			Case SQL_DATA_NONE
				xSql = ""
				xSql = xSql & "INSERT INTO B_勤怠修正F"
				xSql = xSql & "     ( 企業CD"
				xSql = xSql & "     , 社員CD"
				xSql = xSql & "     , 年月日"
				xSql = xSql & "     , 修正ﾌﾗｸﾞ"
				xSql = xSql & "     , 打刻なしﾌﾗｸﾞ"
				xSql = xSql & "     , 確認ﾌﾗｸﾞ"
				xSql = xSql & "     , ﾕｰｻﾞID"
				xSql = xSql & "     , 更新日付"
				xSql = xSql & ") VALUES "
				xSql = xSql & "     (  " & KigyoCd
				xSql = xSql & "     ,  " & ShainCd
				xSql = xSql & "     , '" & YMD & "'"
				xSql = xSql & "     , 1"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , '" & xUserId & "'"
				xSql = xSql & "     , '" & xCreateDate & "'"
				xSql = xSql & ")"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					DeadLockFlag = (err.number = -2147467259)
					Call csOutputLogTxt(err.number, "UpdateBKintaiShuseiShuseiFlag(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Exit Function
				End If
			'B_勤怠修正Fデータあり ⇒ 更新処理
			Case SQL_SUCCESS
				xSql = ""
				xSql = xSql & "UPDATE B_勤怠修正F"
				xSql = xSql & "   SET 修正ﾌﾗｸﾞ = 1"
				xSql = xSql & "     , ﾕｰｻﾞID   = '" & xUserId & "'"
				xSql = xSql & "     , 更新日付 = '" & xCreateDate & "'"
				xSql = xSql & " WHERE 企業CD =  " & KigyoCd
				xSql = xSql & "   AND 社員CD =  " & ShainCd
				xSql = xSql & "   AND 年月日 = '" & YMD & "'"
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					DeadLockFlag = (err.number = -2147467259)
					Call csOutputLogTxt(err.number, "UpdateBKintaiShuseiShuseiFlag(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Exit Function
				End If
		End Select
		
		'正常終了
		UpdateBKintaiShuseiShuseiFlag = True
		
	End Function

	Function IsTaikinDakokuZumi()
	'************************************************************************
	'*  関数名		: Function IsTaikinDakokuZumi() 
	'*  機能概要	: 退勤打刻(入力)済みかチェック
	'*  引数		: なし
	'*  戻り値		: True:退勤打刻(入力)済み、False:退勤打刻(入力)済みでない
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 13.10.4 新規作成 by 高木
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
		
	On Error Resume Next
		
		'-- 退勤打刻(入力)済みでない
		IsTaikinDakokuZumi = False
		
		'B_勤怠Fの退勤時間を取得
		xSql = ""
		xSql = xSql & "SELECT 退勤時間"
		xSql = xSql & "  FROM B_勤怠F"
		xSql = xSql & " WHERE 企業CD =  " & KigyoCd
		xSql = xSql & "   AND 社員CD =  " & ShainCd
		xSql = xSql & "   AND 年月日 = '" & YMD & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "IsTaikinDakokuZumi(vbs_clsDakokuData.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_SUCCESS
		
		    If xTempTbl(0,0) <> "" Or Not IsNull(xTempTbl(0,0)) Then
		        '退勤打刻(入力)済み
		        IsTaikinDakokuZumi = True
		    End If
		    
		End Select
				
	End Function	
	
End Class


%>
