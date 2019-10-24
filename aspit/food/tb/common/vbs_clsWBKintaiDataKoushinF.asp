<!-- vbs_clsWBKintaiDataKoushinF.asp Rev 15.11.12 -->
<%

Class clsWBKintaiDataKoushinF
'************************************************************************
'*  クラス名	: clsWBKintaiDataKoushinF
'*  機能概要	: WB_勤怠ﾃﾞｰﾀ更新Fの操作クラス
'*  備考		: 
'*  更新履歴	: Rev 2011/12/12 新規作成 by 鈴木
'*              : Rev 15.11.12   №15_053 勤怠強制更新対応 by 佐藤
'*              : Rev 17.10.10 【保守対応】勤怠日跨ぎの場合に出勤時間と休憩時間の比較が誤っている不具合修正 by 末永
'************************************************************************	
	
	'------------------------------------------------------------
	' メンバ変数
	'------------------------------------------------------------
	Public SessionId	'セッションID
	Public CreateDate	'作成日時
	Public KigyoCd		'企業CD
	Public ShainCd		'社員CD
	Public YMD			'年月日


	'------------------------------------------------------------
	' メソッド
	'------------------------------------------------------------
	Sub SetTargetInfo(xSessionId, xCreateDate, xKigyoCd, xShainCd, xYMD)
	'************************************************************************
	'*  関数名		: Function SetTargetInfo() 
	'*  機能概要	: 処理対象抽出用の情報をセット
	'*  引数		: xSessionId  : セッションID
	'*				: xCreateDate : 作成日時
	'*				: xKigyoCd    : 企業CD
	'*				: xShainCd    : 社員CD
	'*				: xYMD        : 年月日
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		SessionId  = Trim(CStr(xSessionId))
		CreateDate = Trim(CStr(xCreateDate))
		KigyoCd    = Trim(CStr(xKigyoCd))
		ShainCd    = Trim(CStr(xShainCd))
		YMD        = Trim(CStr(xYMD))
	End Sub
	
	
	Function IsNotShimeZumi()
	'************************************************************************
	'*  関数名		: Function IsNotShimeZumi() 
	'*  機能概要	: 勤怠締済みでは無いかどうかチェック
	'*  引数		: 無し
	'*  戻り値		: True:勤怠締済みではない、False:勤怠締済み
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode

		IsNotShimeZumi = False

		'B_勤怠締集計Fにデータが存在するかどうかチェック
		xSql = ""
		xSql = xSql & "SELECT TOP 1 B_勤怠締集計F.*"
		xSql = xSql & "  FROM B_勤怠締集計F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "             , WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "             , CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0"
		xSql = xSql & "                    THEN dbo.fn_GetGetsudo(WB_勤怠ﾃﾞｰﾀ更新F.年月日, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ)"
		xSql = xSql & "                    ELSE dbo.fn_GetGetsudo(WB_勤怠ﾃﾞｰﾀ更新F.年月日, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA)"
		xSql = xSql & "                END AS 年月"
		xSql = xSql & "          FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業修正"
		xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
		xSql = xSql & "           AND M_企業修正.FC店舗設定 = 1"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               M_勤怠基本"
		xSql = xSql & "            ON IsNull(M_企業修正.企業CD, WB_勤怠ﾃﾞｰﾀ更新F.企業CD) = M_勤怠基本.企業CD"
		xSql = xSql & "         WHERE " & GetCommonWhereSql()
		xSql = xSql & "       ) WK_TBL"
		xSql = xSql & "    ON B_勤怠締集計F.企業CD = WK_TBL.企業CD"
		xSql = xSql & "   AND B_勤怠締集計F.社員CD = WK_TBL.社員CD"
		xSql = xSql & "   AND B_勤怠締集計F.年月 >= WK_TBL.年月"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotShimeZumi(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
            Exit Function
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Exit Function
        End Select


		'B_勤怠締Fにデータが存在するかどうかチェック
		xSql = ""
		xSql = xSql & "SELECT TOP 1 B_勤怠締F.*"
		xSql = xSql & "  FROM B_勤怠締F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "             , WB_勤怠ﾃﾞｰﾀ更新F.社員区分"
		xSql = xSql & "             , WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "             , WB_勤怠ﾃﾞｰﾀ更新F.店舗CD"
		xSql = xSql & "             , CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0"
		xSql = xSql & "                    THEN dbo.fn_GetGetsudo(WB_勤怠ﾃﾞｰﾀ更新F.年月日, M_勤怠基本.締日, M_勤怠基本.月度ﾌﾗｸﾞ)"
		xSql = xSql & "                    ELSE dbo.fn_GetGetsudo(WB_勤怠ﾃﾞｰﾀ更新F.年月日, M_勤怠基本.締日PA, M_勤怠基本.月度ﾌﾗｸﾞPA)"
		xSql = xSql & "                END AS 年月"
		xSql = xSql & "          FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業修正"
		xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.FCｵｰﾅｰ企業CD = M_企業修正.企業CD"
		xSql = xSql & "           AND M_企業修正.FC店舗設定 = 1"
		xSql = xSql & "         INNER JOIN"
		xSql = xSql & "               M_勤怠基本"
		xSql = xSql & "            ON IsNull(M_企業修正.企業CD, WB_勤怠ﾃﾞｰﾀ更新F.企業CD) = M_勤怠基本.企業CD"
		xSql = xSql & "         WHERE " & GetCommonWhereSql()
		xSql = xSql & "       ) WK_TBL"
		xSql = xSql & "    ON B_勤怠締F.企業CD = WK_TBL.企業CD"
		xSql = xSql & "   AND CASE WHEN B_勤怠締F.店舗CD = 0 THEN WK_TBL.店舗CD ELSE B_勤怠締F.店舗CD END = WK_TBL.店舗CD"
		xSql = xSql & "   AND CASE WHEN WK_TBL.社員区分 = 0 THEN B_勤怠締F.締年月度 ELSE B_勤怠締F.締年月度PA END >= WK_TBL.年月"
		
        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotShimeZumi(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
            Exit Function
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Exit Function
        End Select


		'勤怠締済みではない
		IsNotShimeZumi = True
	End Function
	
	
	Function IsNotKakuninZumi()
	'************************************************************************
	'*  関数名		: Function IsNotKakuninZumi() 
	'*  機能概要	: 勤怠確認済みでは無いかどうかチェック
	'*  引数		: 無し
	'*  戻り値		: True:勤怠確認済みではない、False:勤怠確認済み
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xSqlSub
		Dim xTempCnt
		Dim xTempTbl()
		Dim xTenpoTbl()
        Dim xResultCode

		IsNotKakuninZumi = False
		'確認区分取得
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.店舗CD"
		xSql = xSql & "     , M_企業修正.勤怠確認区分"
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_店舗"
		xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = M_店舗.企業CD"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = M_店舗.店舗CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業修正 FC判定用企業修正"
		xSql = xSql & "    ON M_店舗.FCｵｰﾅｰ企業CD = FC判定用企業修正.企業CD"
		xSql = xSql & "   AND FC判定用企業修正.FC店舗設定 = 1"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_企業修正"
		xSql = xSql & "    ON IsNull(FC判定用企業修正.企業CD, M_店舗.企業CD) = M_企業修正.企業CD"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.店舗CD"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTenpoTbl, "IsNotKakuninZumi(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
                Exit Function
        Case Else
            'SQL_NG
            Exit Function
        End Select


		'企業毎ループ処理開始
		For xIdx = 0 To UBound(xTenpoTbl, 2)
			'SQLサブクエリ生成
			xSqlSub = ""
			xSqlSub = xSqlSub & "SELECT DISTINCT"
			xSqlSub = xSqlSub & "       WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
			xSqlSub = xSqlSub & "     , WB_勤怠ﾃﾞｰﾀ更新F.店舗CD"
			xSqlSub = xSqlSub & "     , CASE WHEN VM_社員設定.新店舗開始日 <= WB_勤怠ﾃﾞｰﾀ更新F.年月日"
			xSqlSub = xSqlSub & "            THEN dbo.fn_GetGetsudo(WB_勤怠ﾃﾞｰﾀ更新F.年月日, VM_社員設定.新締日, VM_社員設定.新月度ﾌﾗｸﾞ)"
			xSqlSub = xSqlSub & "            ELSE dbo.fn_GetGetsudo(WB_勤怠ﾃﾞｰﾀ更新F.年月日, VM_社員設定.締日  , VM_社員設定.月度ﾌﾗｸﾞ)"
			xSqlSub = xSqlSub & "        END AS 月度"
			xSqlSub = xSqlSub & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
			xSqlSub = xSqlSub & "  LEFT JOIN"
			xSqlSub = xSqlSub & "       VM_社員設定"
			xSqlSub = xSqlSub & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = VM_社員設定.企業CD"
			xSqlSub = xSqlSub & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = VM_社員設定.社員CD"
			xSqlSub = xSqlSub & " WHERE " & GetCommonWhereSql()
			xSqlSub = xSqlSub & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & xTenpoTbl(0, xIdx)
			xSqlSub = xSqlSub & "   AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = " & xTenpoTbl(1, xIdx)
			xSqlSub = xSqlSub & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0"
			'確認区分別に処理を実行
			Select Case CStr(xTenpoTbl(2, xIdx))
				Case "1", "3" '従業員、店舗
					xSql = ""
					xSql = xSql & "SELECT TOP 1 WK_TBL.企業CD"
					xSql = xSql & "  FROM (" & xSqlSub
					xSql = xSql & "       ) WK_TBL"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       B_勤怠確認F"
					xSql = xSql & "    ON WK_TBL.企業CD = B_勤怠確認F.企業CD"
					xSql = xSql & "   AND WK_TBL.店舗CD = B_勤怠確認F.店舗CD"
					xSql = xSql & "   AND WK_TBL.月度 <= B_勤怠確認F.月度"
					xSql = xSql & " WHERE IsNull(B_勤怠確認F.確認日時, '') <> ''"
					xSql = xSql & "    OR IsNull(B_勤怠確認F.確認日時PA, '') <> ''"

                    'SQL実行
                    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotKakuninZumi(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                        '勤怠確認済みエラー
                        Exit Function
                    Case SQL_DATA_NONE
                    Case Else
                        'SQL_NG
                        Exit Function
                    End Select

				Case "2" '社員/PA
					xSql = ""
					xSql = xSql & "SELECT TOP 1 WK_TBL.企業CD"
					xSql = xSql & "  FROM (" & xSqlSub
					xSql = xSql & "         AND WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0"
					xSql = xSql & "       ) WK_TBL"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       B_勤怠確認F"
					xSql = xSql & "    ON WK_TBL.企業CD = B_勤怠確認F.企業CD"
					xSql = xSql & "   AND WK_TBL.店舗CD = B_勤怠確認F.店舗CD"
					xSql = xSql & "   AND WK_TBL.月度 <= B_勤怠確認F.月度"
					xSql = xSql & " WHERE IsNull(B_勤怠確認F.確認日時, '') <> ''"
					xSql = xSql & " UNION "
					xSql = xSql & "SELECT TOP 1 WK_TBL.企業CD"
					xSql = xSql & "  FROM (" & xSqlSub
					xSql = xSql & "         AND WB_勤怠ﾃﾞｰﾀ更新F.社員区分 <> 0"
					xSql = xSql & "       ) WK_TBL"
					xSql = xSql & "  LEFT JOIN"
					xSql = xSql & "       B_勤怠確認F"
					xSql = xSql & "    ON WK_TBL.企業CD = B_勤怠確認F.企業CD"
					xSql = xSql & "   AND WK_TBL.店舗CD = B_勤怠確認F.店舗CD"
					xSql = xSql & "   AND WK_TBL.月度 <= B_勤怠確認F.月度PA"
					xSql = xSql & " WHERE IsNull(B_勤怠確認F.確認日時PA, '') <> ''"

                    'SQL実行
                    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotKakuninZumi(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
                    Select Case xResultCode
                    Case SQL_SUCCESS
                        '勤怠確認済みエラー
                        Exit Function
                    Case SQL_DATA_NONE
                    Case Else
                        'SQL_NG
                        Exit Function
                    End Select

			End Select
		Next
		'勤怠確認済みではない
		IsNotKakuninZumi = True
	End Function
	
	
	Function IsExistsKintaiData()
	'************************************************************************
	'*  関数名		: Function IsExistsKintaiData() 
	'*  機能概要	: 勤怠データが存在するかどうかチェック
	'*  引数		: 無し
	'*  戻り値		: True:勤怠データが存在する、False:勤怠データが存在しない
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode

		IsExistsKintaiData = False
		xSql = ""
		xSql = xSql & "SELECT TOP 1 *"
		xSql = xSql & "  FROM (SELECT DISTINCT"
		xSql = xSql & "               企業CD, 社員CD, 年月日"
		xSql = xSql & "          FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & "         WHERE " & GetCommonWhereSql()
		xSql = xSql & "           AND 応援ﾌﾗｸﾞ = 1"
		xSql = xSql & "       ) WK_応援"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT DISTINCT"
		xSql = xSql & "               企業CD, 社員CD, 年月日"
		xSql = xSql & "          FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & "         WHERE " & GetCommonWhereSql()
		xSql = xSql & "           AND 応援ﾌﾗｸﾞ = 0"
		xSql = xSql & "       ) WK_勤怠"
		xSql = xSql & "    ON WK_応援.企業CD = WK_勤怠.企業CD"
		xSql = xSql & "   AND WK_応援.社員CD = WK_勤怠.社員CD"
		xSql = xSql & "   AND WK_応援.年月日 = WK_勤怠.年月日"
		xSql = xSql & " WHERE WK_勤怠.企業CD Is Null"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsExistsKintaiData(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
            '応援データはあるが勤怠データが存在しない場合がある    
            Exit Function
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Exit Function
        End Select


		'勤怠データは存在する
		IsExistsKintaiData = True
	End Function
	
	
	Function IsNotOverlapOuen()
	'************************************************************************
	'*  関数名		: Function IsNotOverlapOuen() 
	'*  機能概要	: 応援データが重複していないかどうかチェック
	'*  引数		: 無し
	'*  戻り値		: True:応援データは重複していない、False:応援データが重複している
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'*  更新履歴	: Rev 12.7.4   開始時間・終了時間の比較基準を出勤時間に変更
	'*				:              (日付切替時間だと正しく比較出来ないバグ修正) by 神田
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode

		IsNotOverlapOuen = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.年月日"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.退勤時間"
		xSql = xSql & "     , CASE WHEN VM_社員設定.新店舗開始日 < WB_勤怠ﾃﾞｰﾀ更新F.年月日 THEN VM_社員設定.新日付切替時刻 ELSE VM_社員設定.日付切替時刻 END AS 日付切替時刻"
'		xSql = xSql & "     , CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.出勤時間 < (CASE WHEN VM_社員設定.新店舗開始日 < WB_勤怠ﾃﾞｰﾀ更新F.年月日 THEN VM_社員設定.新日付切替時刻 ELSE VM_社員設定.日付切替時刻 END)"
'		xSql = xSql & "            THEN 'a' + WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
'		xSql = xSql & "            ELSE WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
'		xSql = xSql & "        END AS 並替用時間"
		xSql = xSql & "     , CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.出勤時間 "
		xSql = xSql & "                  < CASE WHEN ISNULL(WB_勤怠.出勤時間,'') <> '' "
		xSql = xSql & "                         THEN WB_勤怠.出勤時間 "
		xSql = xSql & "                         ELSE CASE WHEN VM_社員設定.新店舗開始日 < WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
		xSql = xSql & "                                   THEN VM_社員設定.新日付切替時刻 "
		xSql = xSql & "                                   ELSE VM_社員設定.日付切替時刻 "
		xSql = xSql & "                               END "
		xSql = xSql & "                     END "
		xSql = xSql & "            THEN 'a' + WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
		xSql = xSql & "            ELSE WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
		xSql = xSql & "        END AS 並替用時間 "
		xSql = xSql & "     , CASE WHEN ISNULL(WB_勤怠.出勤時間,'') <> '' "
		xSql = xSql & "            THEN WB_勤怠.出勤時間 "
		xSql = xSql & "            ELSE CASE WHEN VM_社員設定.新店舗開始日 < WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
		xSql = xSql & "                      THEN VM_社員設定.新日付切替時刻 "
		xSql = xSql & "                      ELSE VM_社員設定.日付切替時刻 "
		xSql = xSql & "                  END "
		xSql = xSql & "        END AS 日付判断時刻 "
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       VM_社員設定"
		xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = VM_社員設定.企業CD"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = VM_社員設定.社員CD"
		xSql = xSql & "  LEFT JOIN WB_勤怠ﾃﾞｰﾀ更新F WB_勤怠 "
		xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = WB_勤怠.SESSIONID"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = WB_勤怠.作成日時"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = WB_勤怠.企業CD"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = WB_勤怠.社員CD"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = WB_勤怠.年月日 "
		xSql = xSql & "   AND WB_勤怠.応援ﾌﾗｸﾞ = 0 "
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 1"
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.年月日"
''		xSql = xSql & "     , CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.出勤時間 < (CASE WHEN VM_社員設定.新店舗開始日 < WB_勤怠ﾃﾞｰﾀ更新F.年月日 THEN VM_社員設定.新日付切替時刻 ELSE VM_社員設定.日付切替時刻 END)"
		xSql = xSql & "     , CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.出勤時間 "
		xSql = xSql & "                  < CASE WHEN ISNULL(WB_勤怠.出勤時間,'') <> '' "
		xSql = xSql & "                         THEN WB_勤怠.出勤時間 "
		xSql = xSql & "                         ELSE CASE WHEN VM_社員設定.新店舗開始日 < WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
		xSql = xSql & "                                   THEN VM_社員設定.新日付切替時刻 "
		xSql = xSql & "                                   ELSE VM_社員設定.日付切替時刻 "
		xSql = xSql & "                               END "
		xSql = xSql & "                     END "
		xSql = xSql & "            THEN 'a' + WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
		xSql = xSql & "            ELSE WB_勤怠ﾃﾞｰﾀ更新F.出勤時間"
		xSql = xSql & "        END "
		
        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotOverlapOuen(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			For xIdx = 0 To UBound(xTempTbl, 2)
				If xIdx > 0 Then
					'直前データと企業CD・社員CD・年月日が同じ場合、直前の退勤時間と今回の出勤時間がかぶっていないかチェック
					If (CStr(xTempTbl(0, xIdx-1)) = CStr(xTempTbl(0, xIdx))) And (CStr(xTempTbl(1, xIdx-1)) = CStr(xTempTbl(1, xIdx))) And (CStr(xTempTbl(2, xIdx-1)) = CStr(xTempTbl(2, xIdx))) Then
''							If cfKintaiCommon_CompareTime(xTempTbl(5, xIdx), xTempTbl(4, xIdx-1), xTempTbl(3, xIdx)) = -1 Then
						If cfKintaiCommon_CompareTime(xTempTbl(7, xIdx), xTempTbl(4, xIdx-1), xTempTbl(3, xIdx)) = -1 Then
							'応援重複エラー
							Exit Function
						End If
					End If
				End If
			Next
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Exit Function
        End Select


		'応援データは重複していない
		IsNotOverlapOuen = True
	End Function
	
	
	Function GetKigyoList(ByRef rKigyoList)
	'************************************************************************
	'*  関数名		: Function GetKigyoList() 
	'*  機能概要	: 処理対象企業のリストを取得
	'*  引数		: rKigyoList : (OUT)企業CD配列
	'*  戻り値		: True:処理成功、False:処理失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode

		GetKigyoList = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & " ORDER BY"
		xSql = xSql & "       企業CD"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "GetKigyoList(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			Redim rKigyoList(xTempCnt-1)
			For xIdx = 0 To xTempCnt-1
				rKigyoList(xIdx) = cfKintaiCommon_CStr(xTempTbl(0, xIdx))
			Next
        Case SQL_DATA_NONE
            Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apblnRetryPossible_tb = True
            Else
                apblnRetryPossible_tb = False
            End If
            Exit Function
        End Select

		'正常終了
		GetKigyoList = True
	End Function
	
	
	Function GetShainList(xKigyoCd, ByRef rShainList)
	'************************************************************************
	'*  関数名		: Function GetShainList() 
	'*  機能概要	: 処理対象社員のリストを取得
	'*  引数		: xKigyoCd   : 企業CD
	'*				: rShainList : (OUT)社員CD配列
	'*  戻り値		: True:処理成功、False:処理失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode

		GetShainList = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & xKigyoCd
		xSql = xSql & " ORDER BY"
		xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.社員CD"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotOverlapOuen(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			Redim rShainList(xTempCnt-1)
			For xIdx = 0 To xTempCnt-1
				rShainList(xIdx) = cfKintaiCommon_CStr(xTempTbl(0, xIdx))
			Next
        Case SQL_DATA_NONE
            Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apblnRetryPossible_tb = True
            Else
                apblnRetryPossible_tb = False
            End If
            Exit Function
        End Select


		'正常終了
		GetShainList = True
	End Function
	
	
	Function GetYMDList(xKigyoCd, xShainCd, ByRef rYMDList)
	'************************************************************************
	'*  関数名		: Function GetYMDList() 
	'*  機能概要	: 処理対象年月日のリストを取得
	'*  引数		: xKigyoCd : 企業CD
	'*				: xShainCd : 社員CD
	'*				: rYMDList : (OUT)年月日配列
	'*  戻り値		: True:処理成功、False:処理失敗
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
        Dim xResultCode

		GetYMDList = False
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WB_勤怠ﾃﾞｰﾀ更新F.年月日"
		'xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.祝祭日ﾌﾗｸﾞ"
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & xKigyoCd
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & xShainCd
		xSql = xSql & " ORDER BY"
		xSql = xSql & "        WB_勤怠ﾃﾞｰﾀ更新F.年月日"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "GetYMDList(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			Redim rYMDList(xTempCnt-1)
			For xIdx = 0 To xTempCnt-1
				rYMDList(xIdx) = cfKintaiCommon_CStr(xTempTbl(0, xIdx))
			Next
        Case SQL_DATA_NONE
            Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
                apblnRetryPossible_tb = True
            Else
                apblnRetryPossible_tb = False
            End If
            Exit Function
        End Select

		'正常終了
		GetYMDList = True
	End Function
	
	
	Function IsNotReigaiData(xKigyoCd, xShainCd, xYMD, xDataChangeTime)
	'************************************************************************
	'*  関数名		: Function IsNotReigaiData() 
	'*  機能概要	: 処理対象データが例外データかどうかチェック
	'*  引数		: xKigyoCd        : 企業CD
	'*				: xShainCd        : 社員CD
	'*				: xYMD            : 年月日
	'*				: xDataChangeTime : 日付切替時間(hh:mm)
	'*  戻り値		: True:例外データでは無い、False:例外データ
	'*  備考		: 要DB接続
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
	'*  更新履歴	: Rev 12.7.4   開始時間・終了時間の比較基準を出勤時間に変更
	'*				:              (日付切替時間だと正しく比較出来ないバグ修正) by 神田
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
    '*              : Rev 17.10.10 【保守対応】勤怠日跨ぎの場合に出勤時間と休憩時間の比較が誤っている不具合修正 by 末永
	'************************************************************************
		Dim xIdx
		Dim xSql
		Dim xTempCnt
		Dim xTempTbl()
		Dim xShukkinTime
		Dim xTaikinTime
        Dim xResultCode

		IsNotReigaiData = False
		
		'勤怠データを取得
		xSql = ""
		xSql = xSql & "SELECT IsNull(WB_勤怠ﾃﾞｰﾀ更新F.出勤時間, '')"
		xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.退勤時間, '')"
		For xIdx = 1 To 3
			xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.休憩" & xIdx & "開始時間, '')"
			xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.休憩" & xIdx & "終了時間, '')"
		Next
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD   =  " & xKigyoCd
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD   =  " & xShainCd
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日   = '" & xYMD & "'"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotReigaiData(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			'変数に値セット
			xShukkinTime = xTempTbl(0, 0)
			xTaikinTime  = xTempTbl(1, 0)
			'出勤時間、退勤時間が未入力の場合 ⇒ 例外データ
			If (xShukkinTime = "") Or (xTaikinTime = "") Then
				Exit Function
			End If
			'開始時間、終了時間のどちらかしか入力のない休憩が存在する場合 ⇒ 例外データ
			If (Len(xTempTbl(2, 0)+xTempTbl(3, 0)) = 5) Or (Len(xTempTbl(4, 0)+xTempTbl(5, 0)) = 5) Or (Len(xTempTbl(6, 0)+xTempTbl(7, 0)) = 5) Then
				Exit Function
			End If
			'休憩の入力順が正しくない場合 ⇒ 例外データ
			If (xTempTbl(4, 0)<>"" And xTempTbl(2, 0)="") Or (xTempTbl(6, 0)<>"" And (xTempTbl(4, 0)="" Or xTempTbl(2, 0)="")) Then
				Exit Function
			End If
			'休憩が被っている場合 ⇒ 例外データ
			If xTempTbl(4, 0) <> "" Then
''					If cfKintaiCommon_CompareTime(xDataChangeTime, xTempTbl(3, 0), xTempTbl(4, 0)) = -1 Then
				If cfKintaiCommon_CompareTime(xShukkinTime, xTempTbl(3, 0), xTempTbl(4, 0)) = -1 Then
					Exit Function
				End If
				If xTempTbl(6, 0) <> "" Then
''						If cfKintaiCommon_CompareTime(xDataChangeTime, xTempTbl(5, 0), xTempTbl(6, 0)) = -1 Then
					If cfKintaiCommon_CompareTime(xShukkinTime, xTempTbl(5, 0), xTempTbl(6, 0)) = -1 Then
						Exit Function
					End If
				End If
			End If
			'休憩時間の妥当性チェック(勤務時間の範囲内か)
			If xShukkinTime <= xTaikinTime Then
				'勤務時間が日跨ぎではない場合
				For xIdx = 2 To 6 Step 2
					If xTempTbl(xIdx, 0) <> "" Then
						If xTempTbl(xIdx+1, 0) < xTempTbl(xIdx, 0) Then
							'休憩時間が日跨ぎの場合 ⇒ 例外データ
							Exit Function
						Else
							'休憩時間が日跨ぎではない場合
							If (xTempTbl(xIdx, 0) < xShukkinTime) Or (xTaikinTime < xTempTbl(xIdx+1, 0)) Then
								'休憩開始時間 < 出勤時間 または 退勤時間 < 休憩終了時間 の場合 ⇒ 例外データ
								Exit Function
							End If
						End If
					End If
				Next
			Else
				'勤務時間が日跨ぎの場合
				For xIdx = 2 To 6 Step 2
					If xTempTbl(xIdx, 0) <> "" Then
						If xTempTbl(xIdx+1, 0) < xTempTbl(xIdx, 0) Then
							'休憩時間が日跨ぎの場合
							If (xTempTbl(xIdx, 0) < xShukkinTime) Or (xTaikinTime < xTempTbl(xIdx+1, 0)) Then
								'休憩開始時間 < 出勤時間 または 退勤時間 < 休憩終了時間 の場合 ⇒ 例外データ
								Exit Function
							End If
						Else
							'休憩時間が日跨ぎではない場合
                            If (xTempTbl(xIdx, 0) < xShukkinTime And xShukkinTime < xTempTbl(xIdx+1, 0)) Or (xTempTbl(xIdx, 0) < xTaikinTime And xTaikinTime < xTempTbl(xIdx+1, 0)) Then
                                '休憩開始時間 < 出勤時間 < 休憩終了時間 または 休憩開始時間 < 退勤時間 < 休憩終了時間 の場合 ⇒ 例外データ
                                Exit Function
                            End If
							If (xTempTbl(xIdx, 0) < xShukkinTime) And (xTaikinTime < xTempTbl(xIdx+1, 0)) Then
								'休憩開始時間 < 出勤時間 かつ 退勤時間 < 休憩終了時間 の場合 ⇒ 例外データ
								Exit Function
							End If
						End If
					End If
				Next
			End If


        Case SQL_DATA_NONE
            Exit Function
        Case Else
            'SQL_NG
            Exit Function
        End Select


		'応援データを取得
		xSql = ""
		xSql = xSql & "SELECT IsNull(WB_勤怠ﾃﾞｰﾀ更新F.出勤時間, '')"
		xSql = xSql & "     , IsNull(WB_勤怠ﾃﾞｰﾀ更新F.退勤時間, '')"
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F"
		xSql = xSql & " WHERE " & GetCommonWhereSql()
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD   =  " & xKigyoCd
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD   =  " & xShainCd
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日   = '" & xYMD & "'"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 1"

        'SQL実行
        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xTempCnt, xTempTbl, "IsNotReigaiData(vbs_clsWBKintaiDataKoushinF.asp)", SESSION("PROCID"), False)
        Select Case xResultCode
        Case SQL_SUCCESS
			For xIdx = 0 To UBound(xTempTbl, 2)
				'開始時間、終了時間が未入力の場合 ⇒ 例外データ
				If (xTempTbl(0, xIdx) = "") Or (xTempTbl(1, xIdx) = "") Then
					Exit Function
				End If
				'応援時間の妥当性チェック(勤務時間の範囲内か)
				If xShukkinTime <= xTaikinTime Then
					'勤務時間が日跨ぎではない場合
					If xTempTbl(1, xIdx) < xTempTbl(0, xIdx) Then
						'応援時間が日跨ぎの場合 ⇒ 例外データ
						Exit Function
					Else
						'応援時間が日跨ぎではない場合
						If (xTempTbl(0, xIdx) < xShukkinTime) Or (xTaikinTime < xTempTbl(1, xIdx)) Then
							'応援開始時間 < 出勤時間 または 退勤時間 < 応援終了時間 の場合 ⇒ 例外データ
							Exit Function
						End If
					End If
				Else
					'勤務時間が日跨ぎの場合
					If xTempTbl(1, xIdx) < xTempTbl(0, xIdx) Then
						'応援時間が日跨ぎの場合
						If (xTempTbl(0, xIdx) < xShukkinTime) Or (xTaikinTime < xTempTbl(1, xIdx)) Then
							'応援開始時間 < 出勤時間 または 退勤時間 < 応援終了時間 の場合 ⇒ 例外データ
							Exit Function
						End If
					Else
						'応援時間が日跨ぎではない場合
                        If (xTempTbl(0, xIdx) < xShukkinTime And xShukkinTime < xTempTbl(1, xIdx)) Or (xTempTbl(0, xIdx) < xTaikinTime And xTaikinTime < xTempTbl(1, xIdx)) Then
                            '応援開始時間 < 出勤時間 < 応援終了時間 または 応援開始時間 < 退勤時間 < 応援終了時間 の場合 ⇒ 例外データ
                            Exit Function
                        End If
						If (xTempTbl(0, xIdx) < xShukkinTime) And (xTaikinTime < xTempTbl(1, xIdx)) Then
							'応援開始時間 < 出勤時間 かつ 退勤時間 < 応援終了時間 の場合 ⇒ 例外データ
							Exit Function
						End If
					End If
				End If
			Next
        Case SQL_DATA_NONE
        Case Else
            'SQL_NG
            Exit Function
        End Select


		'例外データでは無い
		IsNotReigaiData = True
	End Function
	
	
	Function GetCommonWhereSql()
	'************************************************************************
	'*  関数名		: Function GetCommonWhereSql() 
	'*  機能概要	: 共通のWHERE句を生成
	'*  引数		: 無し
	'*  戻り値		: WHERE句
	'*  備考		: 
	'*  更新履歴	: Rev 11.12.12 新規作成 by 鈴木
    '*              : Rev 15.11.12 №15_053 勤怠強制更新対応 by 佐藤
	'************************************************************************
		Dim xSql

		xSql = ""
		xSql = xSql & " WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & SessionId & "'"
		xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & CreateDate & "'"
		If KigyoCd <> "" Then
			xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = " & KigyoCd
		End If
		If ShainCd <> "" Then
			xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = " & ShainCd
		End If
		If YMD <> "" Then
			xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = '" & YMD & "'"
		End If
		xSql = xSql & " AND WB_勤怠ﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
		GetCommonWhereSql = xSql
	End Function
	
End Class


%>
