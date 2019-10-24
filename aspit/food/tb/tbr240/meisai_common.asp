<!-- meisai_common.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_common.asp
'*  機能概要　　　: 明細共通関数を表示
'*  備考　　　　　: 携帯版(../../mobile/tbr24*)からも呼び出す
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'*  　　          : Rev 14.8.27 日付切替区分対応・エラーデータ取得で前日分データを追加 by 内田
'*  　　          : Rev 17.3.22 No.17_004 勤務中従業員照会(s-683) by 力久
'************************************************************************
%>

<%
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'◆◆  meisai.aspの関数  ◆◆
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　: Function afGetTenpoCd()
'*  機能概要　　: 店舗INDEXから店舗CDを取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoIdx
Dim xIdx
Dim xKigyoCd

	afGetTenpoCd = False

	xTenpoIdx = Replace(apstrKensakuTenpoIdx,"0,","")
	xKigyoCd  = apstrKensakuKigyoCD
	If CStr(Session("PROCID")) = P_CON_SVR Then
		'SVRの時は企業CD=0で店舗CDを取得
		xKigyoCd = 0
	End If
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", xKigyoCd, xTenpoIdx)
	xSql = xSql & "       ) WK_選択店舗"
	'店舗CDﾃﾞｰﾀ取得
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetTenpoCd(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
			apstrKensakuKigyoCD = xData(0,0)
			apstrKensakuTenpoCD = xData(1,0)
	End Select

	afGetTenpoCd = True

End Function
%>

<%
Function afGetKigyoTenpoName()
'************************************************************************
'*  関数名　　　: Function afGetKigyoTenpoName()
'*  機能概要　　: 企業CD・店舗CDから企業名称・店舗名称を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xTenpoIdx
Dim xIdx
Dim xKigyoCd

	afGetKigyoTenpoName = False

	
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業略称 "
	xSql = xSql & "     , M_店舗.店舗名称 "
	xSql = xSql & "  FROM M_企業 "
	xSql = xSql & "  LEFT JOIN ( SELECT 表示企業CD AS 企業CD, 表示店舗CD AS 店舗CD, 表示名称 AS 店舗名称 "
	xSql = xSql & "                FROM " & cfGetTargetMasterTableName(apintFcMode)
	xSql = xSql & "               WHERE ﾛｸﾞｵﾝ企業CD = " & aplngLogonKigyoCd
	If CStr(apintFcMode) = "3" Then
		xSql = xSql & "             AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & apstrLogonUserId & "'"
	End If
	xSql = xSql & "            ) M_店舗 "
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD "
	xSql = xSql & " WHERE M_企業.企業CD = " & apstrKensakuKigyoCD
	xSql = xSql & "   AND M_店舗.店舗CD = " & apstrKensakuTenpoCD
	Select Case cfMkArraySearchData(xSql, xCnt, xData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetKigyoTenpoName(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
			apstrKensakuKigyoNm = xData(0,0)
			apstrKensakuTenpoNm = xData(1,0)
	End Select


	afGetKigyoTenpoName = True

End Function
%>

<%
Function afGetToday()
'************************************************************************
'*  関数名　　　: Function afGetToday()
'*  機能概要　　: 本日日付を取得
'*  引数　　　　: 無し
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'*  　　        : Rev 14.8.27 日付切替区分対応・エラーデータ取得で前日分データを追加 by 内田
'************************************************************************
Dim xFcMode
Dim xFcKigyo
Dim xChangeTime
Dim xChangeKbn
Dim xData()
Dim xCnt


	afGetToday = False


	'FCｵｰﾅｰ企業を取得
	If Not cfSetFcKigyoCode(apstrKensakuKigyoCD, apstrKensakuTenpoCD, xFcMode, xFcKigyo) Then
		apintErrCd = P_CON_ERR_DB_ERROR
		Exit Function
	End If

	'日付切替時間・日付切替区分を取得
	Select Case cfGetKintaiMaster_ChangeoverTime(xFcKigyo, xCnt, xData)
		Case SQL_NG
		'DBｴﾗｰ
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			apintErrCd = P_CON_ERR_M_KINTAI_NONE
			Exit Function
	End Select
	xChangeTime = xData(0,0)  '日付切替時刻
	xChangeKbn  = cstr(xData(1,0))  '日付切替区分
	
	'本日日付を取得
	Select Case  cfGetKintaiToday2(xChangeTime, xChangeKbn, apstrTodayDate)
	    Case SQL_NG         'DBｴﾗｰ
	        apintErrCd = P_CON_ERR_DB_ERROR
	        Exit Function
	End Select

	afGetToday = True

End Function
%>

<%
Function afSelectShukkinList()
'************************************************************************
'*  関数名　　: Function afSelectShukkinList()
'*  機能概要　: 出勤者のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
Dim xWhere
Dim xSql
Dim xCnt
Dim xMasterData()
Dim xShukkinData()
Dim xIdx
Dim xIndex


	afSelectShukkinList = False

	xWhere = ""
	Select Case CStr(apstrJugyouinKubun)
		Case "0"
			xWhere = " M_社員.社員区分 = 0 "
		Case "1"
			xWhere = " M_社員.社員区分 <> 0 "
	End Select

	'●現在の出勤者データを取得●●
	Select Case cfGetShukkinListByOrder(apstrKensakuKigyoCD, apstrKensakuTenpoCD, apstrTodayDate, xWhere, xShukkinData, apstrMeisaiCnt)
		Case SQL_NG
		'ｴﾗｰ
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select



	'●社員マスタ情報(出退勤情報)の取得●●
	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	xSql = xSql & "      , 社員CD "
	xSql = xSql & "      , 出退勤管理区分 "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  WHERE 企業CD = " & apstrKensakuKigyoCD
	Select Case cfMkArraySearchData(xSql, xCnt, xMasterData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afSelectShukkinList(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = P_CON_ERR_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
	End Select


	apstrMeisaiJugyouinCSV = ""
	For xIdx = 0 To Ubound(xShukkinData, 2)
		Redim Preserve apstrMeisaiData(P_CON_SHUKKIN_LIST_NEW_MAXCOL, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx)  = xShukkinData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_NAME, xIdx)  = xShukkinData(G_CON_SHUKKIN_LIST_SHAIN_NAME, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_INPUT_TENPO, xIdx) = xShukkinData(G_CON_SHUKKIN_LIST_INPUT_TENPO, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_OUEN_KUBUN, xIdx)  = xShukkinData(G_CON_SHUKKIN_LIST_OUEN_KUBUN, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_NYUTEN, xIdx)      = xShukkinData(G_CON_SHUKKIN_LIST_NYUTEN, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_TAITEN, xIdx)      = xShukkinData(G_CON_SHUKKIN_LIST_TAITEN, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_STATUS, xIdx)      = xShukkinData(G_CON_SHUKKIN_LIST_STATUS, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_ERROR, xIdx)       = xShukkinData(G_CON_SHUKKIN_LIST_ERROR, xIdx)
		apstrMeisaiData(G_CON_SHUKKIN_LIST_KUBUN, xIdx)       = xShukkinData(G_CON_SHUKKIN_LIST_KUBUN, xIdx)
		For xIndex = 0 To Ubound(xMasterData, 2)
			If CStr(apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx)) = CStr(xMasterData(1, xIndex)) Then
				apstrMeisaiData(P_CON_SHUKKIN_LIST_SHUTTAIKIN_KUBUN, xIdx) = CStr(xMasterData(2, xIndex))
				Exit For
			End If
		Next
		'従業員CDのCSV化
		If CStr(apstrMeisaiData(G_CON_SHUKKIN_LIST_ERROR,xIdx)) = "1" Then
			If apstrMeisaiJugyouinCSV = "" Then
				apstrMeisaiJugyouinCSV = apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx)
			Else
				apstrMeisaiJugyouinCSV = apstrMeisaiJugyouinCSV & "," & apstrMeisaiData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx)
			End If
		End If
	Next



	'●エラーデータ詳細取得●●
	If CStr(apstrMeisaiJugyouinCSV) <> "" Then
		If Not afGetShukkinDataByJugyouinCd() Then Exit Function
	End If



	afSelectShukkinList = True
	
End Function
%>

<%
Function afGetShukkinDataByJugyouinCd()
'************************************************************************
'*  関数名　　: Function afGetShukkinDataByJugyouinCd()
'*  機能概要　: 出勤者のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: エラーのあった出勤者のみ詳細を取得する
'*  更新履歴　: Rev 12.7.25 新規作成 by 神田
'*  　　      : Rev 14.8.27 日付切替区分対応・エラーデータ取得で前日分データを追加 by 内田
'*  　　      : Rev 17.3.22 No.17_004 勤務中従業員照会(s-683) by 力久
'************************************************************************
'打刻区分の定数はtb/commonに設定されています
' G_CON_TB_DAKOKU_KUBUN_SHUKKIN     = 1		'出勤
' G_CON_TB_DAKOKU_KUBUN_TAIKIN      = 2		'退勤
' G_CON_TB_DAKOKU_KUBUN_NYUTEN      = 3		'入店
' G_CON_TB_DAKOKU_KUBUN_SHUTEN      = 4		'出店
' G_CON_TB_DAKOKU_KUBUN_REST_START  = 5		'休憩開始
' G_CON_TB_DAKOKU_KUBUN_REST_END    = 6		'休憩終了
' G_CON_TB_DAKOKU_KUBUN_REST_MINUTE = 7		'休憩(分数指定)
' G_CON_TB_DAKOKU_KUBUN_COUNT1      = 8		'カウント1
' G_CON_TB_DAKOKU_KUBUN_COUNT2      = 9		'カウント2
' G_CON_TB_DAKOKU_KUBUN_COUNT3      = 10	'カウント3
Dim xSql
Dim xCnt
Dim xData
Dim xNyuten
Dim xTaiten
Dim xYesterday  '前日日付(apstrTodayDate-1日)

	afGetShukkinDataByJugyouinCd = False

    '前日日付取得
    xYesterday = DateAdd("d", -1, apstrTodayDate)
    xYesterday = Format(xYesterday, "yyyy/mm/dd")


	'●B_ﾀｲﾑﾚｺｰﾀﾞｰ情報の取得●●
	xSql = ""
	xSql = xSql & " SELECT B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD "
	xSql = xSql & "      , M_店舗.店舗名称 "
	xSql = xSql & "      , CONVERT(VARCHAR,LEFT(B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時,11) + B_ﾀｲﾑﾚｺｰﾀﾞｰF.まるめ時刻) AS まるめ日時 "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 "
	xSql = xSql & "      , CASE WHEN B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = 1 THEN '出勤' "
	xSql = xSql & "             WHEN B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = 2 THEN '退勤' "
	xSql = xSql & "             WHEN B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = 3 THEN "
	xSql = xSql & "                  CASE WHEN ISNULL(VM_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ名称,'') = '' THEN '入店' "
	xSql = xSql & "                       ELSE VM_ﾀｲﾑﾚｺｰﾀﾞｰ.入店ﾎﾞﾀﾝ名称 END "
	xSql = xSql & "             WHEN B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = 4 THEN "
	xSql = xSql & "                  CASE WHEN ISNULL(VM_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ名称,'') = '' THEN '退店' "
	xSql = xSql & "                       ELSE VM_ﾀｲﾑﾚｺｰﾀﾞｰ.退店ﾎﾞﾀﾝ名称 END "
	xSql = xSql & "             WHEN B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = 5 THEN '休憩開始' "
	xSql = xSql & "             WHEN B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = 6 THEN '休憩終了' "
	xSql = xSql & "             WHEN B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = 7 THEN CONVERT(Varchar,B_ﾀｲﾑﾚｺｰﾀﾞｰF.ｶｳﾝﾄ数) + '分休憩' "
	xSql = xSql & "         END AS 打刻区分名称 "
	xSql = xSql & "      , CASE WHEN WK_ｶｳﾝﾄ.今日ｶｳﾝﾄ > 0 THEN WK_ｶｳﾝﾄ.今日ｶｳﾝﾄ ELSE WK_ｶｳﾝﾄ.昨日ｶｳﾝﾄ END AS ｶｳﾝﾄ " '昨日からの出勤者は「昨日ｶｳﾝﾄ」今日出勤した人は「今日ｶｳﾝﾄ」優先
	xSql = xSql & "   FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF "
	xSql = xSql & "   LEFT JOIN M_店舗 "
	xSql = xSql & "     ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = M_店舗.企業CD "
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD = M_店舗.店舗CD "
	xSql = xSql & "   LEFT JOIN VM_ﾀｲﾑﾚｺｰﾀﾞｰ "
	xSql = xSql & "     ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = VM_ﾀｲﾑﾚｺｰﾀﾞｰ.企業CD "
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD = VM_ﾀｲﾑﾚｺｰﾀﾞｰ.店舗CD "

    xSql = xSql & "  LEFT JOIN (SELECT 企業CD "
    xSql = xSql & "                  , 社員CD "
    xSql = xSql & "                  , SUM(CASE WHEN 年月日 = '" & apstrTodayDate & "' THEN 1 ELSE 0 END) AS 今日ｶｳﾝﾄ "
    xSql = xSql & "                  , SUM(CASE WHEN 年月日 = '" & xYesterday & "' THEN 1 ELSE 0 END) AS 昨日ｶｳﾝﾄ "
    xSql = xSql & "               FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF "
    xSql = xSql & "              WHERE 企業CD = " & apstrKensakuKigyoCD
    xSql = xSql & "                AND 社員CD IN ( " & apstrMeisaiJugyouinCSV & ")"          'エラーありと判定された出勤者のみ対象
    xSql = xSql & "                AND 年月日 IN ('" & apstrTodayDate & "', '" & xYesterday & "') "
    xSql = xSql & "                AND 打刻区分 <= " & G_CON_TB_DAKOKU_KUBUN_REST_MINUTE     '←カウント以外を取得
    xSql = xSql & "              GROUP BY 企業CD, 社員CD "
    xSql = xSql & "            ) WK_ｶｳﾝﾄ "
    xSql = xSql & "    ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = WK_ｶｳﾝﾄ.企業CD "
    xSql = xSql & "   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = WK_ｶｳﾝﾄ.社員CD "

	xSql = xSql & "  WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = " & apstrKensakuKigyoCD
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD IN ( " & apstrMeisaiJugyouinCSV & ")"
	xSql = xSql & "    AND (   (B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 >= '" & apstrTodayDate & "')"
	xSql = xSql & "         OR (B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 = '" & xYesterday & "'"
	xSql = xSql & "            AND WK_ｶｳﾝﾄ.今日ｶｳﾝﾄ = 0 ))"                              '今日エラーがない場合のみ昨日のエラー詳細を取得
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 <= " & G_CON_TB_DAKOKU_KUBUN_REST_MINUTE	'←カウント以外を取得
	xSql = xSql & "  ORDER BY B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD "
	xSql = xSql & "         , CONVERT(VARCHAR,LEFT(B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時,11) + B_ﾀｲﾑﾚｺｰﾀﾞｰF.まるめ時刻) "
	xSql = xSql & "         , B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 "
	Select Case cfMkArraySearchData(xSql, aplngMeisaiInfoCnt, apstrMeisaiInfoData, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetShukkinDataByJugyouinCd(meisai_info.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetShukkinDataByJugyouinCd(meisai_info.asp):エラーデータ詳細取得失敗【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_SUCCESS
	End Select


	afGetShukkinDataByJugyouinCd = True
	
End Function
%>