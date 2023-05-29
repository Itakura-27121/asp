<!-- common.asp -->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 共通関数を作成
'*  備考　　　　　: ※携帯版でも使用する関数を記載
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'*                : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*            　　: Rev 23.5.26  V2A9-765 「非同期通信に失敗しました」という表示が出てシフト入力ができない（help-9547） by 松尾
'************************************************************************
%>

<%
'■■■■■■■■■■■■■
'■■■　　検索部　　■■■
'■■■■■■■■■■■■■
%>

<%
Function afCheckURL()
'************************************************************************
'*  関数名　　　: Function afCheckURL()
'*  機能概要　　: URL引数のデータチェック
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************

	afCheckURL = False


	'引数の存在チェック
	If aplngKigyoCd = "" Or apstrNaibuShainCD = "" Or apstrDateFrom = "" Or apstrDateTo = "" Then
		Exit Function
	End If

	'企業CDの数値チェック
	If IsNumeric(aplngKigyoCd) = False Then Exit Function
	'企業CDの桁数チェック
	If Len(aplngKigyoCd) > 8 Then Exit Function

	'社員CDの数値チェック
	If IsNumeric(apstrNaibuShainCD) = False Then Exit Function
	'社員CDの桁数チェック
	If Len(apstrNaibuShainCD) > 9 Then Exit Function

	'From日付の妥当性チェック
	If IsDate(apstrDateFrom) = False Then Exit Function

	'To日付の妥当性チェック
	If IsDate(apstrDateTo) = False Then Exit Function

	'氏名取得(退社年月日のチェック有)
	If Not afGetShainName() Then Exit Function

	afCheckURL = True

End Function
%>

<%
Function afMain_Kensaku()
'************************************************************************
'*  関数名　　　: Function afMain_Kensaku()
'*  機能概要　　: 検索部ﾃﾞｰﾀ取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************

	afMain_Kensaku = False

	'氏名取得
	If Not afGetShainName() Then Exit Function

	afMain_Kensaku = True

End Function
%>

<%
Function afGetShainName()
'************************************************************************
'*  関数名　　　: Function afGetShainName()
'*  機能概要　　: 氏名の取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetShainName = False


	xSql = ""
	xSql = xSql & " SELECT 氏名, 表示用社員CD "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND 退社年月日 >= '" & Left(cfSetDatetime(),10) & "' "
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetShainName(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_URL_WRONG
			Exit Function
		Case SQL_SUCCESS
            apstrShainName = xData(0,0)
            aplngShainCd   = xData(1,0)
	End Select


	afGetShainName = True

End function
%>


<%
'■■■■■■■■■■■■■
'■■■　　明細部　　■■■
'■■■■■■■■■■■■■
%>

<%
Function afGetShiftMaster()
'************************************************************************
'*  関数名　　　: Function afGetShiftMaster()
'*  機能概要　　: シフトマスタ情報を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()

	afGetShiftMaster = False


	xSql = ""
	xSql = xSql & " SELECT 開始時間, 終了時間, 申請期間区分, 週初曜日, ｺﾒﾝﾄ入力方法 "
	xSql = xSql & "      , ISNULL(ｼﾌﾄ申請締, 0), ISNULL(ｼﾌﾄ申請締区分, 0) "
	xSql = xSql & "   FROM VM_店舗別勤怠設定 "
	xSql = xSql & "  INNER JOIN M_社員 "
	xSql = xSql & "     ON VM_店舗別勤怠設定.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND VM_店舗別勤怠設定.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & apstrDateTo & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "  WHERE VM_店舗別勤怠設定.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND M_社員.表示用社員CD = " & aplngShainCd
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetShiftMaster(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select

	apstrMStartTime         = CStr(xData(0,0))
	apstrMEndTime           = CStr(xData(1,0))
	apstrMShinseiKikanKbn   = CStr(xData(2,0))'申請期間区分[0:設定無し / 1:1週間 / 2:2週間 / 3:1ヶ月] ※1週間・2週間の設定の場合、週初曜日を使用
	apstrMWeekdayStart      = CStr(xData(3,0))'週初曜日[0:日 / 1:月 / 2:火 / 3:水 / 4:木 / 5:金 / 6:土]
	apstrMCommentType       = CStr(xData(4,0))
	apstrMShinseiKigenDay   = CStr(xData(5,0))
	apstrMShinseiKigenKubun = CStr(xData(6,0))

	If apstrMShinseiKikanKbn = "0" Or apstrMShinseiKikanKbn = "3" Then
		'申請期間区分 = 設定無し / 1ヶ月 の場合
		'週初曜日はFrom日付の曜日
		apstrMWeekdayStart = WeekDay(apstrDateFrom) - 1
	End If

	afGetShiftMaster = True

End Function
%>

<%
Sub asSetWeekSpan()
'************************************************************************
'*  関数名　　　: Function asSetWeekSpan()
'*  機能概要　　: 一週間ごとの年月日データの作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xDate
Dim xDateFrom
Dim xDateTo

	Erase apstrWeekData
	aplngWeekCnt = 0
	xDate = apstrDateFrom
	xDateFrom = xDate
	Do Until CStr(xDate) > apstrDateTo
		If CStr(WeekDay(xDate)) = CStr(apstrMWeekdayStart + 1) Then
			If xDateFrom <> "" And xDateTo <> "" Then
				'配列にセット
				ReDim Preserve apstrWeekData(P_CON_WEEK_MAX, aplngWeekCnt)
				apstrWeekData(P_CON_WEEK_DATEFROM, aplngWeekCnt) = xDateFrom
				apstrWeekData(P_CON_WEEK_DATETO, aplngWeekCnt)   = xDateTo
				aplngWeekCnt = aplngWeekCnt + 1
			End If
			xDateFrom = xDate
		End If
		If CStr(xDate) = apstrDateTo Then
			'配列にセット
			ReDim Preserve apstrWeekData(P_CON_WEEK_MAX, aplngWeekCnt)
			apstrWeekData(P_CON_WEEK_DATEFROM, aplngWeekCnt) = xDateFrom
			apstrWeekData(P_CON_WEEK_DATETO, aplngWeekCnt)   = apstrDateTo
			aplngWeekCnt = aplngWeekCnt + 1
		End If

		xDateTo = xDate
		xDate = Format(DateAdd("d",1,xDate),"yyyy/mm/dd")
	Loop


End Sub
%>

<%
Function afMakeWorkTable()
'************************************************************************
'*  関数名　　　: Function afMakeWorkTable()
'*  機能概要　　: 申請確認データのワーク作成
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xHikakuDate

On Error Resume Next

	afMakeWorkTable = False


	'----------------------------------------------
	'　ワークを削除する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " DELETE FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "'"
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afMakeWorkTable(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'----------------------------------------------
	'　ワークに登録する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " INSERT INTO WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	xSql = xSql & "      ( 作成日時 "
	xSql = xSql & "      , AspitID "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 年月日 "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , 部署CD "
	xSql = xSql & "      , 勤務区分 "
	xSql = xSql & "      , 出勤時間 "
	xSql = xSql & "      , 退勤時間 "
	xSql = xSql & "      , 理由 "
	xSql = xSql & "      , 応援元店舗CD "
	xSql = xSql & "      , 応援元部署CD "
	xSql = xSql & "      , ｼﾌﾄ予定出勤時間 "
	xSql = xSql & "      , ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "      , ｼﾌﾄ予定休憩開始時間 "
	xSql = xSql & "      , ｼﾌﾄ予定休憩終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果勤務区分 "
	xSql = xSql & "      , ｼﾌﾄ結果出勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3終了時間 "
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
	xSql = xSql & "      , 修正可否 "
	xSql = xSql & "      , ｺﾒﾝﾄ "
    xSql = xSql & "      , 表示用社員CD "
	xSql = xSql & "      ) "
	xSql = xSql & " SELECT '" & apstrCreateDate & "' AS 作成日時 "
	xSql = xSql & "      , '" & apstrSessionId & "' AS AspitID "
	xSql = xSql & "      , " & aplngKigyoCd & " AS 企業CD "
	xSql = xSql & "      , " & apstrNaibuShainCD & " AS 社員CD "
	xSql = xSql & "      , Z_年月日.年月日 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.店舗CD,0) AS 店舗CD "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.部署CD,0) AS 部署CD "
	xSql = xSql & "      , E_ｼﾌﾄ申請F.勤務区分 AS 勤務区分 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.出勤時間,'') AS 出勤時間 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.退勤時間,'') AS 退勤時間 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.理由,'') AS 理由 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.応援元店舗CD, "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 <= Z_年月日.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "              ) AS 応援元店舗CD "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.応援元部署CD, "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 <= Z_年月日.年月日 THEN M_社員.新部署CD ELSE M_社員.部署CD END "
	xSql = xSql & "              ) AS 応援元部署CD "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                     CASE WHEN M_社員.出勤区分7 = 0 THEN M_社員.出勤時間開始7 ELSE '' END "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, Z_年月日.年月日) = 1 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分0 = 0 THEN M_社員.出勤時間開始0 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 2 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分1 = 0 THEN M_社員.出勤時間開始1 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 3 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分2 = 0 THEN M_社員.出勤時間開始2 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 4 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分3 = 0 THEN M_社員.出勤時間開始3 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 5 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分4 = 0 THEN M_社員.出勤時間開始4 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 6 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分5 = 0 THEN M_社員.出勤時間開始5 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 7 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分6 = 0 THEN M_社員.出勤時間開始6 ELSE '' END "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS ｼﾌﾄ予定出勤時間 "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                     CASE WHEN M_社員.出勤区分7 = 0 THEN M_社員.出勤時間終了7 ELSE '' END "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, Z_年月日.年月日) = 1 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分0 = 0 THEN M_社員.出勤時間終了0 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 2 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分1 = 0 THEN M_社員.出勤時間終了1 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 3 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分2 = 0 THEN M_社員.出勤時間終了2 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 4 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分3 = 0 THEN M_社員.出勤時間終了3 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 5 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分4 = 0 THEN M_社員.出勤時間終了4 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 6 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分5 = 0 THEN M_社員.出勤時間終了5 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 7 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分6 = 0 THEN M_社員.出勤時間終了6 ELSE '' END "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                     CASE WHEN M_社員.出勤区分7 = 0 THEN M_社員.休憩開始時間7 ELSE '' END "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, Z_年月日.年月日) = 1 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分0 = 0 THEN M_社員.休憩開始時間0 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 2 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分1 = 0 THEN M_社員.休憩開始時間1 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 3 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分2 = 0 THEN M_社員.休憩開始時間2 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 4 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分3 = 0 THEN M_社員.休憩開始時間3 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 5 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分4 = 0 THEN M_社員.休憩開始時間4 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 6 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分5 = 0 THEN M_社員.休憩開始時間5 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 7 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分6 = 0 THEN M_社員.休憩開始時間6 ELSE '' END "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS ｼﾌﾄ予定休憩開始時間 "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                     CASE WHEN M_社員.出勤区分7 = 0 THEN M_社員.休憩終了時間7 ELSE '' END "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, Z_年月日.年月日) = 1 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分0 = 0 THEN M_社員.休憩終了時間0 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 2 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分1 = 0 THEN M_社員.休憩終了時間1 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 3 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分2 = 0 THEN M_社員.休憩終了時間2 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 4 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分3 = 0 THEN M_社員.休憩終了時間3 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 5 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分4 = 0 THEN M_社員.休憩終了時間4 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 6 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分5 = 0 THEN M_社員.休憩終了時間5 ELSE '' END "
	xSql = xSql & "                       WHEN DATEPART(weekday, Z_年月日.年月日) = 7 THEN "
	xSql = xSql & "                              CASE WHEN M_社員.出勤区分6 = 0 THEN M_社員.休憩終了時間6 ELSE '' END "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS ｼﾌﾄ予定休憩終了時間 "
	xSql = xSql & "      , E_勤怠F.勤務区分 AS ｼﾌﾄ結果勤務区分 "
	xSql = xSql & "      , ISNULL(E_勤怠F.出勤時間, '') AS ｼﾌﾄ結果出勤時間 "
	xSql = xSql & "      , ISNULL(E_勤怠F.退勤時間, '') AS ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "      , ISNULL(E_勤怠F.休憩1開始時間, '') AS ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "      , ISNULL(E_勤怠F.休憩1終了時間, '') AS ｼﾌﾄ結果休憩1終了時間 "
	xSql = xSql & "      , ISNULL(E_勤怠F.休憩2開始時間, '') AS ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "      , ISNULL(E_勤怠F.休憩2終了時間, '') AS ｼﾌﾄ結果休憩2終了時間 "
	xSql = xSql & "      , ISNULL(E_勤怠F.休憩3開始時間, '') AS ｼﾌﾄ結果休憩3開始時間 "
	xSql = xSql & "      , ISNULL(E_勤怠F.休憩3終了時間, '') AS ｼﾌﾄ結果休憩3終了時間 "
	xSql = xSql & "      , ISNULL(E_ｼﾌﾄ申請F.出勤OKﾌﾗｸﾞ, 0) AS 出勤OKﾌﾗｸﾞ "
	If apstrMShinseiKigenDay = "0" Then
		'申請期限無し
		xSql = xSql & "  , 0 AS 修正可否 "
	Else
		'申請期限有り
		xHikakuDate = Left(cfSetDatetime(), 10)
		'申請期限(区分)[0:日単位 / 1:週単位]
		If apstrMShinseiKigenKubun = "0" Then
			xHikakuDate = DateAdd("d", apstrMShinseiKigenDay, xHikakuDate)
		Else
			xHikakuDate = DateAdd("ww", apstrMShinseiKigenDay, xHikakuDate)
		End If
		xHikakuDate = Format(xHikakuDate,"yyyy/mm/dd")
		xSql = xSql & "  , CASE WHEN Z_年月日.年月日 < '" & xHikakuDate & "' THEN 1 ELSE 0 END AS 修正可否 "
	End If
	If apstrMCommentType = "1" Then
		'範囲コメントの場合
		xSql = xSql & "  , ISNULL(E_ｼﾌﾄ申請ｺﾒﾝﾄF.ｺﾒﾝﾄ,'') AS ｺﾒﾝﾄ "
	Else
		'単日コメント
		xSql = xSql & "  , '' AS ｺﾒﾝﾄ "
	End If
    xSql = xSql & "   , " & aplngShainCd & " AS 表示用社員CD "
	'**** FROM ****
	xSql = xSql & "   FROM Z_年月日 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_祝祭日 "
	xSql = xSql & "     ON Z_年月日.年月日 = M_祝祭日.年月日 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN E_ｼﾌﾄ申請F "
	xSql = xSql & "     ON Z_年月日.年月日 = E_ｼﾌﾄ申請F.年月日 "
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND E_ｼﾌﾄ申請F.社員CD = " & apstrNaibuShainCD
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON M_社員.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND M_社員.社員CD = " & apstrNaibuShainCD
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN E_勤怠F "
	xSql = xSql & "     ON Z_年月日.年月日 = E_勤怠F.年月日 "
	xSql = xSql & "    AND E_勤怠F.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND E_勤怠F.社員CD = " & apstrNaibuShainCD
	'**** JOIN ****
	If apstrMCommentType = "1" Then
		xSql = xSql & "   LEFT JOIN E_ｼﾌﾄ申請ｺﾒﾝﾄF "
		xSql = xSql & "     ON E_ｼﾌﾄ申請ｺﾒﾝﾄF.企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.社員CD = " & apstrNaibuShainCD
		xSql = xSql & "    AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲開始日 = '" & apstrDateFrom & "' "
		xSql = xSql & "    AND E_ｼﾌﾄ申請ｺﾒﾝﾄF.指定範囲終了日 = '" & apstrDateTo & "' "
	End If
	'**** WHERE ****
	xSql = xSql & "  WHERE Z_年月日.年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "' "
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertShinseiMeisaiData(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	If xCount = 0 Then
		'検索データ無し
		apintErrCd = P_CON_ERR_DATA_NONE
		Exit Function
	End If


	afMakeWorkTable = True

End Function
%>

<%
Function afUpdateWork_All()
'************************************************************************
'*  関数名　　　: Function afUpdateWork_All()
'*  機能概要　　: 申請データが存在しないレコードのワーク更新処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Const CON_DATE      = 0
Const CON_M_START   = 1
Const CON_M_END     = 2
Const CON_M_REST_S  = 3
Const CON_M_REST_E  = 4
Const CON_S_KINMU   = 5
Const CON_S_SHUKKIN = 6
Const CON_S_TAIKIN  = 7
Const CON_S_REST1_S = 8
Const CON_S_REST1_E = 9
Const CON_S_REST2_S = 10
Const CON_S_REST2_E = 11
Const CON_S_REST3_S = 12
Const CON_S_REST3_E = 13
Dim xIdx
Dim xUpdateFlag

	afUpdateWork_All = False


	xSql = ""
	xSql = xSql & " SELECT 年月日 "
	xSql = xSql & "      , ｼﾌﾄ予定出勤時間 "
	xSql = xSql & "      , ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "      , ｼﾌﾄ予定休憩開始時間 "
	xSql = xSql & "      , ｼﾌﾄ予定休憩終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果勤務区分 "
	xSql = xSql & "      , ｼﾌﾄ結果出勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3終了時間 "
	xSql = xSql & "   FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
	xSql = xSql & "    AND 勤務区分 IS NULL "
	xSql = xSql & "  ORDER BY 年月日 "
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afUpdateWork_All(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			'処理は行わない
		Case SQL_SUCCESS
	End Select

	'各データを更新
	For xIdx = 0 To xCnt - 1
		Erase apstrUpdateData
		xUpdateFlag = True

		If Not IsNull(xData(CON_S_KINMU, xIdx)) Then
			'シフトデータで更新データ作成
			If CStr(xData(CON_S_REST1_S, xIdx)) = "" Then
				'出勤・退勤のみ
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,0)
				apstrUpdateData(P_CON_UPDATE_KINMU ,0)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,0) = xData(CON_S_SHUKKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,0)  = xData(CON_S_TAIKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,0)    = "0"
			ElseIf CStr(xData(CON_S_REST2_S, xIdx)) = "" Then
				'休憩1のみ存在
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,0)
				apstrUpdateData(P_CON_UPDATE_KINMU ,0)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,0) = xData(CON_S_SHUKKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,0)  = xData(CON_S_REST1_S, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,0)    = "0"
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,1)
				apstrUpdateData(P_CON_UPDATE_KINMU ,1)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,1) = xData(CON_S_REST1_E, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,1)  = xData(CON_S_TAIKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,1)    = "0"
			ElseIf CStr(xData(CON_S_REST3_S, xIdx)) = "" Then
				'休憩2のみ存在
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,0)
				apstrUpdateData(P_CON_UPDATE_KINMU ,0)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,0) = xData(CON_S_SHUKKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,0)  = xData(CON_S_REST1_S, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,0)    = "0"
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,1)
				apstrUpdateData(P_CON_UPDATE_KINMU ,1)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,1) = xData(CON_S_REST1_E, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,1)  = xData(CON_S_REST2_S, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,1)    = "0"
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,2)
				apstrUpdateData(P_CON_UPDATE_KINMU ,2)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,2) = xData(CON_S_REST2_E, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,2)  = xData(CON_S_TAIKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,2)    = "0"
			Else
				'休憩3まで存在
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,0)
				apstrUpdateData(P_CON_UPDATE_KINMU ,0)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,0) = xData(CON_S_SHUKKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,0)  = xData(CON_S_REST1_S, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,0)    = "0"
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,1)
				apstrUpdateData(P_CON_UPDATE_KINMU ,1)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,1) = xData(CON_S_REST1_E, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,1)  = xData(CON_S_REST2_S, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,1)    = "0"
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,2)
				apstrUpdateData(P_CON_UPDATE_KINMU ,2)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,2) = xData(CON_S_REST2_E, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,2)  = xData(CON_S_REST3_S, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,2)    = "0"
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,3)
				apstrUpdateData(P_CON_UPDATE_KINMU ,3)   = xData(CON_S_KINMU, xIdx)
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,3) = xData(CON_S_REST3_E, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,3)  = xData(CON_S_TAIKIN, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,3)    = "0"
			End If
		ElseIf CStr(xData(CON_M_START, xIdx)) <> "" Then
			'マスタデータで更新データ作成
			If CStr(xData(CON_M_REST_S, xIdx)) = "" Then
				'休憩無し
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,0)
				apstrUpdateData(P_CON_UPDATE_KINMU ,0)   = "0"
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,0) = xData(CON_M_START, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,0)  = xData(CON_M_END, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,0)    = "0"
			Else
				'休憩有り
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,0)
				apstrUpdateData(P_CON_UPDATE_KINMU ,0)   = "0"
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,0) = xData(CON_M_START, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,0)  = xData(CON_M_REST_S, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,0)    = "0"
				ReDim Preserve apstrUpdateData(P_CON_UPDATE_MAX ,1)
				apstrUpdateData(P_CON_UPDATE_KINMU ,1)   = "0"
				apstrUpdateData(P_CON_UPDATE_SHUKKIN ,1) = xData(CON_M_REST_E, xIdx)
				apstrUpdateData(P_CON_UPDATE_TAIKIN ,1)  = xData(CON_M_END, xIdx)
				apstrUpdateData(P_CON_UPDATE_FLAG ,1)    = "0"
			End If
		Else
			'マスタもシフトも無い場合、公休データとして登録する？？
			xUpdateFlag = False
		End If

		If xUpdateFlag Then
			'登録処理
			If Not afUpdateWork_Shinsei(xData(CON_DATE, xIdx), False) Then Exit Function
		End If
	Next


	afUpdateWork_All = True

End Function
%>

<%
Function afGetWorkTable()
'************************************************************************
'*  関数名　　　: Function afGetWorkTable()
'*  機能概要　　: 申請確認データのワーク取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 明細表示・申請入力表示時に使用する
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount

	afGetWorkTable = False


	xSql = ""
	xSql = xSql & " SELECT WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 1 "
	xSql = xSql & "             ELSE DATEPART(weekday,WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.年月日) END AS 曜日CD "
	xSql = xSql & "      , CASE WHEN WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.勤務区分 IS NULL THEN 0 ELSE 1 END AS 申請ﾃﾞｰﾀﾌﾗｸﾞ "	'[0:ﾃﾞｰﾀ無 / 1:ﾃﾞｰﾀ有]
	xSql = xSql & "      , ISNULL(WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.勤務区分, 0) AS 勤務区分 "
	xSql = xSql & "      , WK_SHINSEI.種別 AS 申請ﾃﾞｰﾀ種別 "	'[0:出勤 / 1:休暇]
	xSql = xSql & "      , CASE WHEN 出勤OKﾌﾗｸﾞ = 1 THEN '' ELSE WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.出勤時間 END AS 出勤時間 "
	xSql = xSql & "      , CASE WHEN 出勤OKﾌﾗｸﾞ = 1 THEN '' ELSE WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.退勤時間 END AS 退勤時間 "
	xSql = xSql & "      , '' AS 申請設定情報 "
	xSql = xSql & "      , WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.理由 "
	xSql = xSql & "      , ISNULL(ｼﾌﾄ予定出勤時間, '') AS ｼﾌﾄ予定出勤時間 "
	xSql = xSql & "      , ISNULL(ｼﾌﾄ予定退勤時間, '') AS ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "      , ISNULL(ｼﾌﾄ予定休憩開始時間, '') AS ｼﾌﾄ予定休憩開始時間 "
	xSql = xSql & "      , ISNULL(ｼﾌﾄ予定休憩終了時間, '') AS ｼﾌﾄ予定休憩終了時間 "
	xSql = xSql & "      , CASE WHEN ISNULL(ｼﾌﾄ予定出勤時間,'') = '' "
	xSql = xSql & "             THEN '' "
	xSql = xSql & "             ELSE CASE WHEN ISNULL(ｼﾌﾄ予定休憩開始時間,'') = '' "
	xSql = xSql & "                       THEN ｼﾌﾄ予定出勤時間 + '～' + ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "                       ELSE ｼﾌﾄ予定出勤時間 + '～' + ｼﾌﾄ予定休憩開始時間 "
	xSql = xSql & "                            + '<br>' + ｼﾌﾄ予定休憩終了時間 + '～' + ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS ﾏｽﾀ設定情報 "
	xSql = xSql & "      , CASE WHEN ｼﾌﾄ結果勤務区分 IS NULL THEN 0 ELSE 1 END AS ｼﾌﾄﾃﾞｰﾀﾌﾗｸﾞ "	'[0:ﾃﾞｰﾀ無 / 1:ﾃﾞｰﾀ有]
	xSql = xSql & "      , ISNULL(ｼﾌﾄ結果勤務区分,0) AS ｼﾌﾄ結果勤務区分 "
	xSql = xSql & "      , WK_SHIFT.種別 AS ｼﾌﾄﾃﾞｰﾀ種別 "	'[0:出勤 / 1:休暇]
	xSql = xSql & "      , ｼﾌﾄ結果出勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3終了時間 "
	xSql = xSql & "      , CASE WHEN ｼﾌﾄ結果勤務区分 IS NULL OR WK_SHIFT.種別 = 1 "
	xSql = xSql & "             THEN '' "
	xSql = xSql & "             ELSE CASE WHEN ISNULL(ｼﾌﾄ結果休憩1開始時間, '') = '' "
	xSql = xSql & "                       THEN ｼﾌﾄ結果出勤時間 + '～' + ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "                       ELSE CASE WHEN ISNULL(ｼﾌﾄ結果休憩2開始時間, '') = '' "
	xSql = xSql & "                                 THEN ｼﾌﾄ結果出勤時間 + '～' + ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "                                      + '<br>' + ｼﾌﾄ結果休憩1終了時間 + '～' + ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "                                 ELSE CASE WHEN ISNULL(ｼﾌﾄ結果休憩3開始時間, '') = '' "
	xSql = xSql & "                                           THEN ｼﾌﾄ結果出勤時間 + '～' + ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "                                                + '<br>' + ｼﾌﾄ結果休憩1終了時間 + '～' + ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "                                                + '<br>' + ｼﾌﾄ結果休憩2終了時間 + '～' + ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "                                           ELSE ｼﾌﾄ結果出勤時間 + '～' + ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "                                                + '<br>' + ｼﾌﾄ結果休憩1終了時間 + '～' + ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "                                                + '<br>' + ｼﾌﾄ結果休憩2終了時間 + '～' + ｼﾌﾄ結果休憩3開始時間 "
	xSql = xSql & "                                                + '<br>' + ｼﾌﾄ結果休憩3終了時間 + '～' + ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "                                      END "
	xSql = xSql & "                            END "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS ｼﾌﾄ設定情報 "
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
	xSql = xSql & "      , 修正可否 "
	'**** FROM ****
	xSql = xSql & "   FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN M_祝祭日 "
	xSql = xSql & "     ON WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.年月日 = M_祝祭日.年月日 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 WK_SHINSEI "
	xSql = xSql & "     ON WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.企業CD = WK_SHINSEI.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.応援元店舗CD = WK_SHINSEI.店舗CD "
	xSql = xSql & "    AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.勤務区分 = WK_SHINSEI.区分 "
	'**** JOIN ****
	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 WK_SHIFT "
	xSql = xSql & "     ON WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.企業CD = WK_SHIFT.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.応援元店舗CD = WK_SHIFT.店舗CD "
	xSql = xSql & "    AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.ｼﾌﾄ結果勤務区分 = WK_SHIFT.区分 "
	'**** WHERE ****
	xSql = xSql & "  WHERE WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.AspitID = '" & apstrSessionId & "' "
	If CStr(apstrWeekDateFrom) <> "" Then
		xSql = xSql & " AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.年月日 BETWEEN '" & apstrWeekDateFrom & "' AND '" & apstrWeekDateTo & "' "
	End If
	If CStr(apstrClickDate) <> "" Then
		xSql = xSql & " AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.年月日 = '" & apstrClickDate & "' "
	End If
	'**** ORDER BY ****
	xSql = xSql & "  ORDER BY WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "         , WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.表示用社員CD "
	xSql = xSql & "         , WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "         , WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.出勤時間 "
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, aplngMeisaiCnt, apstrMeisaiData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetWorkTable(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select


	afGetWorkTable = True

End Function
%>

<%
Sub asSetMeisaiDataArray()
'************************************************************************
'*  関数名　　　: Function asSetMeisaiDataArray()
'*  機能概要　　: 画面表示するデータの配列セットし直し
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xArray
Dim xIdx
Dim xDataText
Dim xBackDate
Dim xIndex

	'配列をコピー
	xArray = apstrMeisaiData
	'配列の初期化
	Erase apstrMeisaiData
	aplngMeisaiCnt = 0

	'値のセット
	xBackDate = CStr(xArray(P_CON_DATA_DATE, 0))
	xDataText = ""
	For xIdx = 0 To Ubound(xArray, 2)
		If xBackDate <> CStr(xArray(P_CON_DATA_DATE, xIdx)) Then
			'配列作成
			ReDim Preserve apstrMeisaiData(P_CON_DATA_MAX, aplngMeisaiCnt)
			For xIndex = 0 To P_CON_DATA_MAX
				If xIndex = P_CON_DATA_SHINSEI_DATA Then
					apstrMeisaiData(xIndex, aplngMeisaiCnt) = xDataText
				Else
					apstrMeisaiData(xIndex, aplngMeisaiCnt) = xArray(xIndex, xIdx-1)
				End If
			Next
			aplngMeisaiCnt = aplngMeisaiCnt + 1
			'リセット
			xDataText = ""
		End If

		If CStr(xArray(P_CON_DATA_SHINSEI_FLG, xIdx)) = "1" Then
			'申請ﾃﾞｰﾀ有
			If CStr(xArray(P_CON_DATA_SHINSEI_SHUBETU, xIdx)) = "0" _
			   And _
			   CStr(xArray(P_CON_DATA_SHINSEI_SHUKKIN, xIdx)) <> "" Then

				If xDataText <> "" Then
					xDataText = xDataText & "<br>"
				End If
				xDataText = xDataText & CStr(xArray(P_CON_DATA_SHINSEI_SHUKKIN, xIdx)) & "～" & CStr(xArray(P_CON_DATA_SHINSEI_TAIKIN, xIdx))
			End If
		End If
		xBackDate = CStr(xArray(P_CON_DATA_DATE, xIdx))

		'最終行の場合、配列セット
		If xIdx = Ubound(xArray, 2) Then
			'配列作成
			ReDim Preserve apstrMeisaiData(P_CON_DATA_MAX, aplngMeisaiCnt)
			For xIndex = 0 To P_CON_DATA_MAX
				If xIndex = P_CON_DATA_SHINSEI_DATA Then
					apstrMeisaiData(xIndex, aplngMeisaiCnt) = xDataText
				Else
					apstrMeisaiData(xIndex, aplngMeisaiCnt) = xArray(xIndex, xIdx)
				End If
			Next
			aplngMeisaiCnt = aplngMeisaiCnt + 1
		End If
	Next

End Sub
%>

<%
Function afUpdateWork_Shinsei(vDate, vRiyuFlag)
'************************************************************************
'*  関数名　　　: Function afUpdateWork_Shinsei()
'*  機能概要　　: 明細上のデータ または 申請入力データをワークに更新
'*  引数　　　　: vDate     : 更新するレコードの年月日
'*  　　　　　　: vRiyuFlag : 項目「理由」を更新するか否か[True:更新する/Flase:更新しない]
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xIdx

On Error Resume Next

	afUpdateWork_Shinsei = False


	'----------------------------------------------
	'　ワークを取得する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT 作成日時 "
	xSql = xSql & "      , AspitID "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 年月日 "
	xSql = xSql & "      , CASE WHEN 店舗CD = 0 THEN 応援元店舗CD ELSE 店舗CD END AS 店舗CD "
	xSql = xSql & "      , CASE WHEN 部署CD = 0 THEN 応援元部署CD ELSE 部署CD END AS 部署CD "
	xSql = xSql & "      , 応援元店舗CD "
	xSql = xSql & "      , 応援元部署CD "
	xSql = xSql & "      , ｼﾌﾄ予定出勤時間 "
	xSql = xSql & "      , ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "      , ｼﾌﾄ予定休憩開始時間 "
	xSql = xSql & "      , ｼﾌﾄ予定休憩終了時間 "
	xSql = xSql & "      , CASE WHEN ｼﾌﾄ結果勤務区分 IS NULL THEN 'NULL' ELSE CONVERT(varchar,ｼﾌﾄ結果勤務区分) END AS ｼﾌﾄ結果勤務区分 "
	xSql = xSql & "      , ｼﾌﾄ結果出勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩1終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩2終了時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3開始時間 "
	xSql = xSql & "      , ｼﾌﾄ結果休憩3終了時間 "
	xSql = xSql & "      , 修正可否 "
	xSql = xSql & "      , ｺﾒﾝﾄ "
    xSql = xSql & "      , 表示用社員CD "
	If Not vRiyuFlag Then
		xSql = xSql & "  , 理由 "
	End If
	'**** FROM ****
	xSql = xSql & "   FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	'**** WHERE ****
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
	xSql = xSql & "    AND 年月日 = '" & vDate & "' "
	'**** GROUP BY ****
	xSql = xSql & "  GROUP BY 作成日時 "
	xSql = xSql & "         , AspitID "
	xSql = xSql & "         , 企業CD "
	xSql = xSql & "         , 社員CD "
	xSql = xSql & "         , 年月日 "
	xSql = xSql & "         , CASE WHEN 店舗CD = 0 THEN 応援元店舗CD ELSE 店舗CD END "
	xSql = xSql & "         , CASE WHEN 部署CD = 0 THEN 応援元部署CD ELSE 部署CD END "
	xSql = xSql & "         , 応援元店舗CD "
	xSql = xSql & "         , 応援元部署CD "
	xSql = xSql & "         , ｼﾌﾄ予定出勤時間 "
	xSql = xSql & "         , ｼﾌﾄ予定退勤時間 "
	xSql = xSql & "         , ｼﾌﾄ予定休憩開始時間 "
	xSql = xSql & "         , ｼﾌﾄ予定休憩終了時間 "
	xSql = xSql & "         , ｼﾌﾄ結果勤務区分 "
	xSql = xSql & "         , ｼﾌﾄ結果出勤時間 "
	xSql = xSql & "         , ｼﾌﾄ結果退勤時間 "
	xSql = xSql & "         , ｼﾌﾄ結果休憩1開始時間 "
	xSql = xSql & "         , ｼﾌﾄ結果休憩1終了時間 "
	xSql = xSql & "         , ｼﾌﾄ結果休憩2開始時間 "
	xSql = xSql & "         , ｼﾌﾄ結果休憩2終了時間 "
	xSql = xSql & "         , ｼﾌﾄ結果休憩3開始時間 "
	xSql = xSql & "         , ｼﾌﾄ結果休憩3終了時間 "
	xSql = xSql & "         , 修正可否 "
	xSql = xSql & "         , ｺﾒﾝﾄ "
    xSql = xSql & "         , 表示用社員CD "
	If Not vRiyuFlag Then
		xSql = xSql & "     , 理由 "
	End If
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetWorkTable(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select


	'----------------------------------------------
	'　ワークを削除する
	'  ※申請データが複数有りえるため、Delete & Insert
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " DELETE FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
	xSql = xSql & "    AND 年月日 = '" & vDate & "' "
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateWork_Shinsei(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'----------------------------------------------
	'　ワークに登録する
	'----------------------------------------------
	For xIdx = 0 To Ubound(apstrUpdateData, 2)
		xSql = ""
		xSql = xSql & " INSERT INTO WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
		xSql = xSql & "      ( 作成日時 "
		xSql = xSql & "      , AspitID "
		xSql = xSql & "      , 企業CD "
		xSql = xSql & "      , 社員CD "
		xSql = xSql & "      , 年月日 "
		xSql = xSql & "      , 店舗CD "
		xSql = xSql & "      , 部署CD "
		xSql = xSql & "      , 応援元店舗CD "
		xSql = xSql & "      , 応援元部署CD "
		xSql = xSql & "      , ｼﾌﾄ予定出勤時間 "
		xSql = xSql & "      , ｼﾌﾄ予定退勤時間 "
		xSql = xSql & "      , ｼﾌﾄ予定休憩開始時間 "
		xSql = xSql & "      , ｼﾌﾄ予定休憩終了時間 "
		xSql = xSql & "      , ｼﾌﾄ結果勤務区分 "
		xSql = xSql & "      , ｼﾌﾄ結果出勤時間 "
		xSql = xSql & "      , ｼﾌﾄ結果退勤時間 "
		xSql = xSql & "      , ｼﾌﾄ結果休憩1開始時間 "
		xSql = xSql & "      , ｼﾌﾄ結果休憩1終了時間 "
		xSql = xSql & "      , ｼﾌﾄ結果休憩2開始時間 "
		xSql = xSql & "      , ｼﾌﾄ結果休憩2終了時間 "
		xSql = xSql & "      , ｼﾌﾄ結果休憩3開始時間 "
		xSql = xSql & "      , ｼﾌﾄ結果休憩3終了時間 "
		xSql = xSql & "      , 修正可否 "
		xSql = xSql & "      , ｺﾒﾝﾄ "
		xSql = xSql & "      , 理由 "
		xSql = xSql & "      , 勤務区分 "
		xSql = xSql & "      , 出勤時間 "
		xSql = xSql & "      , 退勤時間 "
		xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
        xSql = xSql & "      , 表示用社員CD "
		xSql = xSql & "      ) VALUES ( "
		xSql = xSql & "  '" & xData(0,0) & "' "
		xSql = xSql & ", '" & xData(1,0) & "' "
		xSql = xSql & ", "  & xData(2,0)
		xSql = xSql & ", "  & xData(3,0)
		xSql = xSql & ", '" & xData(4,0) & "' "
		xSql = xSql & ", "  & xData(5,0)
		xSql = xSql & ", "  & xData(6,0)
		xSql = xSql & ", "  & xData(7,0)
		xSql = xSql & ", "  & xData(8,0)
		xSql = xSql & ", '" & xData(9,0) & "' "
		xSql = xSql & ", '" & xData(10,0) & "' "
		xSql = xSql & ", '" & xData(11,0) & "' "
		xSql = xSql & ", '" & xData(12,0) & "' "
		xSql = xSql & ", "  & xData(13,0)
		xSql = xSql & ", '" & xData(14,0) & "' "
		xSql = xSql & ", '" & xData(15,0) & "' "
		xSql = xSql & ", '" & xData(16,0) & "' "
		xSql = xSql & ", '" & xData(17,0) & "' "
		xSql = xSql & ", '" & xData(18,0) & "' "
		xSql = xSql & ", '" & xData(19,0) & "' "
		xSql = xSql & ", '" & xData(20,0) & "' "
		xSql = xSql & ", '" & xData(21,0) & "' "
		xSql = xSql & ", "  & xData(22,0)
		xSql = xSql & ", '" & xData(23,0) & "' "
		If Not vRiyuFlag Then
			xSql = xSql & ", '" & xData(25,0) & "' "
		Else
			xSql = xSql & ", '" & apstrUpdateData(P_CON_UPDATE_COMMENT ,xIdx) & "' "
		End If
		xSql = xSql & ",  " & apstrUpdateData(P_CON_UPDATE_KINMU ,xIdx)
		xSql = xSql & ", '" & apstrUpdateData(P_CON_UPDATE_SHUKKIN ,xIdx) & "' "
		xSql = xSql & ", '" & apstrUpdateData(P_CON_UPDATE_TAIKIN ,xIdx) & "' "
		xSql = xSql & ",  " & apstrUpdateData(P_CON_UPDATE_FLAG ,xIdx)
        xSql = xSql & ", "  & xData(24,0)
		xSql = xSql & " ) "
		'**** 実行 ****
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afInsertShinseiMeisaiData(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		End If
	Next


	afUpdateWork_Shinsei = True

End Function
%>

<%
Function afSelectExistsErrorData()
'************************************************************************
'*  関数名　　　: Function afSelectExistsErrorData()
'*  機能概要　　: 実績更新処理前に、不正データの存在チェックを実施
'*  引数　　　　: 無し
'*  戻り値　　　: True:不正データなし / False:不正データあり（異常終了含む）
'*  備考　　　　: help-9547の暫定対応
'*  更新履歴　　: Rev 23.5.26  V2A9-765 「非同期通信に失敗しました」という表示が出てシフト入力ができない（help-9547） by 松尾
'************************************************************************
Dim xSql
Dim xCount
Dim xData()

On Error Resume Next

	afSelectExistsErrorData = False

	'----------------------------------------------
	'　不正データの抽出（出勤時間 or 退勤時間に "font" を含む
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT TOP 1 企業CD "
	xSql = xSql & "   FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F WITH(NOLOCK) "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
	xSql = xSql & "    AND 勤務区分 IS NOT NULL "
    xSql = xSql & "    AND (   出勤時間 LIKE '%font%' "
    xSql = xSql & "         OR 退勤時間 LIKE '%font%') "
	
	'**** 実行 ****
	Select Case cfMkArraySearchData(xSql, xCount, xData, False)
		Case SQL_NG
            'あくまで暫定対応のためのロジックなので、万が一エラーが発生した場合は正常扱いのまま進める
			Call csOutputLogTxt(Err.Number, "afSelectExistsErrorData(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		Case SQL_DATA_NONE
		    '不正ﾃﾞｰﾀ無し => OK
		Case SQL_SUCCESS
            '不正ﾃﾞｰﾀ有り => 問題のワークを調査用テーブルに退避して異常終了とする
            apintErrCd = P_CON_ERR_DB_ERROR
			
            xSql = ""
		    xSql = xSql & " INSERT INTO [WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F_help-9547調査用] "
            xSql = xSql & " SELECT * FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	        xSql = xSql & "  WHERE WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.作成日時 = '" & apstrCreateDate & "' "
	        xSql = xSql & "    AND WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F.AspitID = '" & apstrSessionId & "' "

		    '**** 実行 ****
		    objConn.EXECUTE xSql,xCount
            
			Exit Function
	End Select

	afSelectExistsErrorData = True

End Function
%>

<%
Function afUpdateTableFromWork()
'************************************************************************
'*  関数名　　　: Function afUpdateTableFromWork()
'*  機能概要　　: ワークデータを各テーブルに更新
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount

On Error Resume Next

	afUpdateTableFromWork = False


	'ﾄﾗﾝｻﾞｸｼｮﾝ開始
	objConn.BeginTrans

	'----------------------------------------------
	'　データを削除する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " DELETE FROM E_ｼﾌﾄ申請F "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND 年月日 BETWEEN '" & apstrDateFrom & "' AND '" & apstrDateTo & "' "
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateTableFromWork(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If


	'----------------------------------------------
	'　データを登録する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " INSERT INTO E_ｼﾌﾄ申請F "
	xSql = xSql & "      ( 企業CD "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 年月日 "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , 部署CD "
	xSql = xSql & "      , 勤務区分 "
	xSql = xSql & "      , 出勤時間 "
	xSql = xSql & "      , 退勤時間 "
	xSql = xSql & "      , 理由 "
	xSql = xSql & "      , 応援元店舗CD "
	xSql = xSql & "      , 応援元部署CD "
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
	xSql = xSql & "      , ﾕｰｻﾞID "
	xSql = xSql & "      , 更新日付 "
	xSql = xSql & "      ) "
	xSql = xSql & " SELECT 企業CD "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 年月日 "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , 部署CD "
	xSql = xSql & "      , 勤務区分 "
	xSql = xSql & "      , 出勤時間 "
	xSql = xSql & "      , 退勤時間 "
	xSql = xSql & "      , 理由 "
	xSql = xSql & "      , 応援元店舗CD "
	xSql = xSql & "      , 応援元部署CD "
	xSql = xSql & "      , 出勤OKﾌﾗｸﾞ "
	xSql = xSql & "      , 'tef200' AS ﾕｰｻﾞID "
	xSql = xSql & "      , '" & cfSetDatetime() & "' AS 更新日付 "
	'**** FROM ****
	xSql = xSql & "   FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	'**** WHERE ****
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
	xSql = xSql & "    AND 勤務区分 IS NOT NULL "
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afUpdateTableFromWork(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		Exit Function
	End If


	'範囲コメントの登録
	If apstrMCommentType = "1" Then
		'----------------------------------------------
		'　データを削除する
		'----------------------------------------------
		xSql = ""
		xSql = xSql & " DELETE FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
		xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
		xSql = xSql & "    AND 指定範囲開始日 = '" & apstrDateFrom & "' "
		xSql = xSql & "    AND 指定範囲終了日 = '" & apstrDateTo & "' "
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afUpdateTableFromWork(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Exit Function
		End If

		'----------------------------------------------
		'　データを登録する
		'----------------------------------------------
		xSql = ""
		xSql = xSql & " INSERT INTO E_ｼﾌﾄ申請ｺﾒﾝﾄF "
		xSql = xSql & "      ( 企業CD "
		xSql = xSql & "      , 社員CD "
		xSql = xSql & "      , 指定範囲開始日 "
		xSql = xSql & "      , 指定範囲終了日 "
		xSql = xSql & "      , ｺﾒﾝﾄ "
		xSql = xSql & "      , ﾕｰｻﾞID "
		xSql = xSql & "      , 更新日付 "
		xSql = xSql & "      ) "
		xSql = xSql & " SELECT 企業CD "
		xSql = xSql & "      , 社員CD "
		xSql = xSql & "      , '" & apstrDateFrom & "' AS 指定範囲開始日 "
		xSql = xSql & "      , '" & apstrDateTo & "' AS 指定範囲終了日 "
		xSql = xSql & "      , ｺﾒﾝﾄ "
		xSql = xSql & "      , 'tef200' AS ﾕｰｻﾞID "
		xSql = xSql & "      , '" & cfSetDatetime() & "' AS 更新日付 "
		'**** FROM ****
		xSql = xSql & "   FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
		'**** WHERE ****
		xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
		xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
		xSql = xSql & "    AND ISNULL(ｺﾒﾝﾄ, '') <> '' "
		'**** GROUP BY ****
		xSql = xSql & "  GROUP BY 企業CD "
		xSql = xSql & "         , 社員CD "
		xSql = xSql & "         , ｺﾒﾝﾄ "
		objConn.EXECUTE xSql,xCount
		If err <> 0 Then
			'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afUpdateTableFromWork(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			Exit Function
		End If
	End If

	'ｺﾐｯﾄ
	objConn.CommitTrans


	afUpdateTableFromWork = True

End Function
%>





<%
'■■■■■■■■■■■■■
'■■■　　設定部　　■■■
'■■■■■■■■■■■■■
%>


<%
Function afGetKinmuKubunList()
'************************************************************************
'*  関数名　　　: Function afGetKinmuKubunList()
'*  機能概要　　: 勤務区分データの取得処理
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	afGetKinmuKubunList = False


	xSql = ""
	xSql = xSql & " SELECT VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "      , VM_勤怠基本勤務区分設定.名称 "
	xSql = xSql & "      , VM_勤怠基本勤務区分設定.種別 "
	xSql = xSql & "   FROM VM_勤怠基本勤務区分設定 "
	xSql = xSql & "  INNER JOIN M_社員 "
	xSql = xSql & "     ON VM_勤怠基本勤務区分設定.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & apstrClickDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "  WHERE VM_勤怠基本勤務区分設定.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND M_社員.表示用社員CD = " & aplngShainCd
	xSql = xSql & "  ORDER BY VM_勤怠基本勤務区分設定.区分 "
	Select Case cfMkArraySearchData(xSql, aplngKinmuKubunCnt, apstrKinmuKubunData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetKinmuKubunList(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
	End Select


	afGetKinmuKubunList = True

End function
%>

<%
Function afGetKinmuKubunShubetu(ByVal vKubun, ByRef rShubetu)
'************************************************************************
'*  関数名　　　: Function afGetKinmuKubunShubetu()
'*  機能概要　　: 勤務区分から種別を取得
'*  引数　　　　: vKubun   : 区分
'*  　　　　　　: rShubetu : 種別(戻り値)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetKinmuKubunShubetu = False


	xSql = ""
	xSql = xSql & " SELECT VM_勤怠基本勤務区分設定.種別 "
	xSql = xSql & "   FROM VM_勤怠基本勤務区分設定 "
	xSql = xSql & "  INNER JOIN M_社員 "
	xSql = xSql & "     ON VM_勤怠基本勤務区分設定.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.店舗CD = CASE WHEN M_社員.新店舗開始日 <= '" & apstrClickDate & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END "
	xSql = xSql & "  WHERE VM_勤怠基本勤務区分設定.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND M_社員.社員CD = " & aplngShainCd
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.区分 = " & vKubun
	Select Case cfGetSearchData(xSql, rShubetu, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetKinmuKubunShubetu(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
	End Select


	afGetKinmuKubunShubetu = True

End function
%>

<%
Sub asMakeShinseiDefaultData(ByRef rDefaultKinmu, ByRef rDefaultTime())
'************************************************************************
'*  関数名　　　: Sub asMakeShinseiDefaultData()
'*  機能概要　　: 申請入力画面の初期表示データの設定
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xDafaultTimeCnt
Const CON_SHUKKIN = 0
Const CON_TAIKIN  = 1


	'●初期表示させる勤務区分・時間
	Erase rDefaultTime
	xDafaultTimeCnt = 0
	If CStr(apstrMeisaiData(P_CON_DATA_SHINSEI_FLG, 0)) = "1" Then
		'申請ﾃﾞｰﾀ有
		rDefaultKinmu = apstrMeisaiData(P_CON_DATA_SHINSEI_KINMU, 0)
		For xIdx = 0 To Ubound(apstrMeisaiData, 2)
			ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
			rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHINSEI_SHUKKIN, xIdx)
			rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHINSEI_TAIKIN, xIdx)
			xDafaultTimeCnt = xDafaultTimeCnt + 1
		Next
	ElseIf CStr(apstrMeisaiData(P_CON_DATA_SHIFT_FLG, 0)) = "1" Then
		'ｼﾌﾄﾃﾞｰﾀ有
		rDefaultKinmu = apstrMeisaiData(P_CON_DATA_SHIFT_KINMU, 0)
		If CStr(apstrMeisaiData(P_CON_DATA_SHIFT_SHUBETU, xIdx)) = "0" Then
			If CStr(apstrMeisaiData(P_CON_DATA_SHIFT_REST3_S, xIdx)) <> "" Then
				'休憩3まで存在
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_SHUKKIN, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_REST1_S, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_REST1_E, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_REST2_S, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_REST2_E, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_REST3_S, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_REST3_E, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_TAIKIN, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
			ElseIf CStr(apstrMeisaiData(P_CON_DATA_SHIFT_REST2_S, xIdx)) <> "" Then
				'休憩2まで存在
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_SHUKKIN, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_REST1_S, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_REST1_E, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_REST2_S, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_REST2_E, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_TAIKIN, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
			ElseIf CStr(apstrMeisaiData(P_CON_DATA_SHIFT_REST1_S, xIdx)) <> "" Then
				'休憩1が存在
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_SHUKKIN, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_REST1_S, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_REST1_E, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_TAIKIN, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
			Else
				'休憩無し
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_SHIFT_SHUKKIN, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_SHIFT_TAIKIN, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
			End If
		Else
			ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
			rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = "99:99"
			rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = "99:99"
			xDafaultTimeCnt = xDafaultTimeCnt + 1
		End If
	Else
		'ﾏｽﾀﾃﾞｰﾀをﾃﾞﾌｫﾙﾄ
		If CStr(apstrMeisaiData(P_CON_DATA_MASTER_SHUKKIN, 0)) <> "" Then
			rDefaultKinmu = 0
			If CStr(apstrMeisaiData(P_CON_DATA_MASTER_REST_S, 0)) <> "" Then
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_MASTER_SHUKKIN, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_MASTER_REST_S, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_MASTER_REST_E, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_MASTER_TAIKIN, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
			Else
				ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
				rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = apstrMeisaiData(P_CON_DATA_MASTER_SHUKKIN, 0)
				rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = apstrMeisaiData(P_CON_DATA_MASTER_TAIKIN, 0)
				xDafaultTimeCnt = xDafaultTimeCnt + 1
			End If
		Else
			rDefaultKinmu = 2
			ReDim Preserve rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)
			rDefaultTime(CON_SHUKKIN, xDafaultTimeCnt) = "99:99"
			rDefaultTime(CON_TAIKIN, xDafaultTimeCnt)  = "99:99"
			xDafaultTimeCnt = xDafaultTimeCnt + 1
		End If
	End If


End Sub
%>

<%
Function afGetShinseiCommentFromWork()
'************************************************************************
'*  関数名　　　: Function afGetShinseiCommentFromWork()
'*  機能概要　　: 申請コメントデータの取得処理(WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新Fより)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	afGetShinseiCommentFromWork = False


	'入力不可のデータを取得
	xSql = ""
	xSql = xSql & " SELECT ｺﾒﾝﾄ "
	xSql = xSql & "   FROM WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
	Select Case cfGetSearchData(xSql, apstrInputComment, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetShinseiCommentFromWork(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			apstrInputComment = ""
		Case SQL_SUCCESS
	End Select


	afGetShinseiCommentFromWork = True

End function
%>

<%
Function afGetShinseiCommentFromTable()
'************************************************************************
'*  関数名　　　: Function afGetShinseiCommentFromTable()
'*  機能概要　　: 申請コメントデータの取得処理(E_ｼﾌﾄ申請ｺﾒﾝﾄFより)
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql

	afGetShinseiCommentFromTable = False


	'入力不可のデータを取得
	xSql = ""
	xSql = xSql & " SELECT 指定範囲開始日 "
	xSql = xSql & "      , 指定範囲終了日 "
	xSql = xSql & "      , ｺﾒﾝﾄ "
	xSql = xSql & "   FROM E_ｼﾌﾄ申請ｺﾒﾝﾄF "
	xSql = xSql & "  WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND 社員CD = " & apstrNaibuShainCD
	xSql = xSql & "    AND ( ( 指定範囲開始日 <= '" & apstrDateFrom & "' "
	xSql = xSql & "            AND "
	xSql = xSql & "            指定範囲終了日 >= '" & apstrDateFrom & "' "
	xSql = xSql & "          ) OR "
	xSql = xSql & "          ( 指定範囲開始日 <= '" & apstrDateTo & "' "
	xSql = xSql & "            And "
	xSql = xSql & "            指定範囲終了日 >= '" & apstrDateTo & "' "
	xSql = xSql & "          ) OR "
	xSql = xSql & "          ( '" & apstrDateFrom & "' <= 指定範囲開始日 "
	xSql = xSql & "            And "
	xSql = xSql & "            '" & apstrDateTo & "' >= 指定範囲開始日 "
	xSql = xSql & "          ) "
	xSql = xSql & "        ) "
	xSql = xSql & "    AND NOT ( 指定範囲開始日 = '" & apstrDateFrom & "' AND 指定範囲終了日 = '" & apstrDateTo & "' ) "
	Select Case cfMkArraySearchData(xSql, aplngCommentCnt, apstrCommentData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetShinseiCommentFromTable(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
		Case SQL_SUCCESS
	End Select


	afGetShinseiCommentFromTable = True

End function
%>

<%
Function afUpdateWork_Comment()
'************************************************************************
'*  関数名　　　: Function afUpdateWork_Comment()
'*  機能概要　　: コメントデータをワークに更新
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
Dim xSql
Dim xCount

On Error Resume Next

	afUpdateWork_Comment = False


	'改行コードを変換
	apstrInputComment = Replace(apstrInputComment, vbCrLf, "'+ char(13) + char(10) +'")
	apstrInputComment = Replace(apstrInputComment, vbCr, "'+ char(13) + char(10) +'")
	apstrInputComment = Replace(apstrInputComment, vbLf, "'+ char(13) + char(10) +'")

	'----------------------------------------------
	'　ワークに更新する
	'----------------------------------------------
	xSql = ""
	xSql = xSql & " UPDATE WE_ｼﾌﾄ申請ﾃﾞｰﾀ更新F "
	xSql = xSql & "    SET ｺﾒﾝﾄ = '" & apstrInputComment & "' "
	xSql = xSql & "  WHERE 作成日時 = '" & apstrCreateDate & "' "
	xSql = xSql & "    AND AspitID = '" & apstrSessionId & "' "
	'**** 実行 ****
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "afInsertShinseiMeisaiData(common.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If


	afUpdateWork_Comment = True

End Function

%>