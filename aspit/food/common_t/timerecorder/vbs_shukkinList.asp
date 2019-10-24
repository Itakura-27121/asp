<!-- vbs_shukkinList.asp -->
<%
'************************************************************************
'*	ファイル名  : vbs_shukkinList.asp
'*  機能概要    : 出勤者一覧取得関数
'*  備考        :
'*  更新履歴    : Rev 12.2.6   新規作成 by 神田
'*              : Rev 12.7.25  出勤者一覧取得方法を変更 by 神田
'*              : Rev 13.10.28 出勤者一覧取得方法を変更(order by 変更) by 土井
'*              : Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 (まるめ時刻>=日付切替時刻>打刻時刻で発生) by tamura
'*              : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 14.10.9  前日退勤打刻無しデータの取得条件変更 by 土井
'*              : Rev 14.10.20 前日に複数店舗応援有 かつ 退勤無し 時にｴﾗｰとなる不具合対応(複数店舗応援考慮漏れ) by 土井
'*              : Rev 14.10.28 出勤一覧で不要データを取得していたバグ対応＆ｴﾗｰ表示回避 by 土井
'*              : Rev 14.11.17 出勤一覧で応援入店時にエラーデータとなる不具合を修正 by 田坂
'*              : Rev 15.4.17  出勤打刻データを勤務区分=休暇で入力更新した場合の表示不具合を修正（未退勤者の表示考慮漏れ） by 高木
'*              : Rev 15.10.21 出勤者一覧エラー表示バグ修正(日跨ぎで休憩2回以上行うとエラー表示となる) by tamura
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9)・INSERT文で複数のデータをまとめて追加するように修正 by 吉村
'************************************************************************
%>

<%
'配列定数
Const G_CON_SHUKKIN_LIST_SHAIN_CODE  = 0	'社員CD
Const G_CON_SHUKKIN_LIST_SHAIN_NAME  = 1	'氏名
Const G_CON_SHUKKIN_LIST_INPUT_TENPO = 2	'入力店舗CD
Const G_CON_SHUKKIN_LIST_OUEN_KUBUN  = 3	'応援区分(0:自店舗 1:他店舗で応援者)
Const G_CON_SHUKKIN_LIST_NYUTEN = 4	'入店時間
Const G_CON_SHUKKIN_LIST_TAITEN = 5	'退店時間
Const G_CON_SHUKKIN_LIST_STATUS = 6	'ステータス
Const G_CON_SHUKKIN_LIST_ERROR  = 7	'エラー(0:エラー無し 1:エラー有り)
Const G_CON_SHUKKIN_LIST_KUBUN  = 8	'区分(0:通常 1:休憩中 2:退勤orエラー(背景グレー))

Const G_CON_SHUKKIN_LIST_NENGAPPI   = 9	    '年月日
Const G_CON_SHUKKIN_LIST_SHAIN_KBN  = 10	'社員区分
Const G_CON_SHUKKIN_LIST_BUSHO_CODE = 11	'部署CD
Const G_CON_SHUKKIN_LIST_SHAIN_KANA = 12	'カナ氏名
Const G_CON_SHUKKIN_LIST_DAKOKU_TIME = 13	'打刻時間

Const G_CON_SHUKKIN_LIST_MAXCOL = 15	'最大列数
%>

<%
Function cfGetShukkinListByOrder(ByVal vKigyoCd, ByVal vTempoCd, ByVal vDate, ByVal vWhere, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名    : Function cfGetShukkinListByOrder()
'*  機能概要  : 出勤者一覧取得処理(並び順加味されている)
'*  引数      : vKigyoCode : 企業CD
'*            : vTempoCd   : 店舗CD
'*            : vDate      : 年月日
'*            : vWhere     : 条件文
'*            : rListTbl() : 出勤者情報テーブル
'*            : rListCnt   : 出勤者情報数
'*  戻り値    : SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考      : 
'*  更新履歴  : Rev 12.7.25 新規作成 by 神田
'*            : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*            : Rev 14.10.28 出勤一覧で不要データを取得していたバグ対応＆ｴﾗｰ表示回避 by 土井
'*            : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9)・INSERT文で複数のデータをまとめて追加するように修正 by 吉村
'************************************************************************
Dim xResult
Dim xBackKubun
Dim xBackIdx_S
Dim xBackIdx_E
Dim xIdx
Dim xIdxArrCnt
Dim xIdxArray()
Dim xSql
Dim xSystemDate

On Error Resume Next

	'●現在の出勤者データを取得●●
	xResult = cfGetShukkinList(vKigyoCd, vTempoCd, vDate, vWhere, rListCnt, rListTbl)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			cfGetShukkinListByOrder = xResult
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetShukkinListByOrder = xResult

		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			'●並び替え処理●
'			'①勤務状況順に昇順(出勤中、休憩中、退勤・退店・不明)
'			Call csQuickSort(rListTbl, G_CON_SHUKKIN_LIST_KUBUN, 0, UBound(rListTbl,2), "ASC")
			
'			'出勤中、休憩中、退勤・退店・不明の位置を取得
'			xBackKubun = CStr(rListTbl(G_CON_SHUKKIN_LIST_KUBUN, 0))
'			xBackIdx_S = 0
'			xBackIdx_E = 0
'			xIdxArrCnt = -1
'			For xIdx = 0 To Ubound(rListTbl,2)
'				If CStr(rListTbl(G_CON_SHUKKIN_LIST_KUBUN, xIdx)) <> xBackKubun Then
'					xIdxArrCnt = xIdxArrCnt + 1
'					ReDim Preserve xIdxArray(1, xIdxArrCnt)
'					xIdxArray(0, xIdxArrCnt) = xBackIdx_S
'					xIdxArray(1, xIdxArrCnt) = xBackIdx_E
'					xBackIdx_S = xIdx
'				End If

'				xBackIdx_E = xIdx
'				xBackKubun = CStr(rListTbl(G_CON_SHUKKIN_LIST_KUBUN, xIdx))

'				If xIdxArrCnt <> -1 And xIdx = Ubound(rListTbl,2) Then
'					xIdxArrCnt = xIdxArrCnt + 1
'					ReDim Preserve xIdxArray(1, xIdxArrCnt)
'					xIdxArray(0, xIdxArrCnt) = xBackIdx_S
'					xIdxArray(1, xIdxArrCnt) = xBackIdx_E
'				End If
'			Next
'			If xIdxArrCnt = -1 Then
'				xIdxArrCnt = 0
'				ReDim Preserve xIdxArray(1, 0)
'				xIdxArray(0, 0) = 0
'				xIdxArray(1, 0) = Ubound(rListTbl,2)
'			End If

'			'②時間順に昇順【出勤中、休憩中、退勤・退店・不明ごとに】
'			For xIdx = 0 To xIdxArrCnt
'				Call csQuickSort(rListTbl, G_CON_SHUKKIN_LIST_NYUTEN, xIdxArray(0, xIdx), xIdxArray(1, xIdx), "ASC")
'			Next

	        'サーバー日付を取得
	        If Not csGetServerDate(xSystemDate) Then
		        cfGetShukkinListByOrder = SQL_NG
		        Exit Function
	        End If

	        '①WB_出勤者一覧の登録処理
            Dim xParameterList
            Dim xRcdCount
            Dim xParamIdx
            xIdx = 0
            Set xParameterList = New ParameterList
            Do While xIdx <= Ubound(rListTbl,2)
                xParameterList.Clear()
                'SQL文
                xSql = ""
                xSql = xSql & " INSERT INTO WB_出勤者一覧 ( "
                xSql = xSql & "   社員CD "
                xSql = xSql & " , 氏名 "
                xSql = xSql & " , 入力店舗CD "
                xSql = xSql & " , 応援区分 "
                xSql = xSql & " , 入店時間 "
                xSql = xSql & " , 退店時間 "
                xSql = xSql & " , ステータス "
                xSql = xSql & " , エラー "
                xSql = xSql & " , 打刻区分 "
                xSql = xSql & " , 年月日 "
                xSql = xSql & " , 社員区分 "
                xSql = xSql & " , 部署CD "
                xSql = xSql & " , ｶﾅ氏名 "
                xSql = xSql & " , 打刻時間 "
                xSql = xSql & " , SESSIONID "
                xSql = xSql & " , 作成日時 "
                xSql = xSql & " )"
                xParamIdx = 1
                Do While True
                    If xParamIdx = 1 Then
                        xSql = xSql & " VALUES "
                    Else
                        xSql = xSql & " , "
                    End If
                    xSql = xSql & "(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)" 'パラメータ16個 * ループ回数・・・2100個以内
                    Call xParameterList.AddNumeric(rListTbl(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx), 8, 0)     '社員CD, numeric(8, 0)
                    Call xParameterList.AddVarchar(rListTbl(G_CON_SHUKKIN_LIST_SHAIN_NAME, xIdx), 20)       '氏名, varchar(20)
                    Call xParameterList.AddNumeric(rListTbl(G_CON_SHUKKIN_LIST_INPUT_TENPO, xIdx), 4, 0)    '入力店舗CD, numeric(4, 0)
                    Call xParameterList.AddNumeric(rListTbl(G_CON_SHUKKIN_LIST_OUEN_KUBUN, xIdx), 1, 0)     '応援区分, numeric(1, 0)
                    Call xParameterList.AddVarchar(rListTbl(G_CON_SHUKKIN_LIST_NYUTEN, xIdx), 5)            '入店時間, varchar(5)
                    Call xParameterList.AddVarchar(rListTbl(G_CON_SHUKKIN_LIST_TAITEN, xIdx), 5)            '退店時間, varchar(5)
                    Call xParameterList.AddVarchar(rListTbl(G_CON_SHUKKIN_LIST_STATUS, xIdx), 10)           'ステータス, varchar(10)
                    Call xParameterList.AddNumeric(rListTbl(G_CON_SHUKKIN_LIST_ERROR, xIdx), 1, 0)          'エラー, numeric(1, 0)
                    Call xParameterList.AddNumeric(rListTbl(G_CON_SHUKKIN_LIST_KUBUN, xIdx), 1, 0)          '打刻区分, numeric(1, 0)
                    Call xParameterList.AddVarchar(rListTbl(G_CON_SHUKKIN_LIST_NENGAPPI, xIdx), 10)         '年月日, varchar(10)
                    Call xParameterList.AddNumeric(rListTbl(G_CON_SHUKKIN_LIST_SHAIN_KBN, xIdx), 1, 0)      '社員区分, numeric(1, 0)
                    Call xParameterList.AddNumeric(rListTbl(G_CON_SHUKKIN_LIST_BUSHO_CODE, xIdx), 4, 0)     '部署CD, numeric(4, 0)
                    Call xParameterList.AddVarchar(rListTbl(G_CON_SHUKKIN_LIST_SHAIN_KANA, xIdx), 20)       'ｶﾅ氏名, varchar(20)
                    Call xParameterList.AddVarchar(rListTbl(G_CON_SHUKKIN_LIST_DAKOKU_TIME, xIdx), 19)      '打刻時間, varchar(19)
                    Call xParameterList.AddVarchar(Session.SessionID, 20)                                   'SESSIONID, varchar(20)
                    Call xParameterList.AddVarchar(xSystemDate, 19)                                         '作成日時, varchar(19)
                    xIdx = xIdx + 1
                    If xIdx > Ubound(rListTbl,2) Then
                        Exit Do
                    End If
                    xParamIdx = xParamIdx + 1
                    If xParamIdx > 50 Then 'SQLServerの制限で、『xParamIdx * 16 < 2100』でなければならない（50*16＝800）
                        Exit Do
                    End If
                Loop
                xParameterList.RecompileOption = G_CON_RECOMPILE_NONE   'RECOMPILE無し
                'SQL実行
                Select Case cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "cfGetShukkinListByOrder(vbs_shukkinList.asp)", "timerecorder", False)
                Case SQL_SUCCESS
                    'OK
                Case Else
                    'SQL_NG
                    cfGetShukkinListByOrder = SQL_NG
                    Call csOutputLogTxt(err.number, "cfGetShukkinListByOrder(vbs_shukkinList.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
                    'Exit Function
                End Select
                If xIdx > Ubound(rListTbl,2) Then
                    Exit Do
                End If
            Loop
            Set xParameterList = Nothing

	        xSql = ""
	        xSql = xSql & " SELECT * "
	        xSql = xSql & "   FROM WB_出勤者一覧 "
	        xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	        xSql = xSql & "    AND 作成日時 = '" & xSystemDate & "'"
	        xSql = xSql & "    AND 入力店舗CD = " & vTempoCd
	        xSql = xSql & " ORDER BY 打刻区分, 年月日, 入店時間, 応援区分, "
	        xSql = xSql & "          CASE WHEN 応援区分 = 0 THEN 社員区分 ELSE 0 END, "
	        xSql = xSql & "          CASE WHEN 応援区分 = 0 THEN 部署CD ELSE 0 END, "
	        xSql = xSql & "          CASE WHEN 応援区分 = 0 THEN 社員CD ELSE 0 END, "
	        xSql = xSql & "          CASE WHEN 応援区分 = 0 THEN '0' ELSE ｶﾅ氏名 END "

	        xResult = cfMkArraySearchData(xSql, rListCnt, rListTbl, False)
	        Select Case xResult
		        Case SQL_NG
		        'DBｴﾗｰ
			        Call csOutputLogTxt(err.number, "cfGetShukkinListByOrder(vbs_shukkinList.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			        cfGetShukkinListByOrder = xResult
			        Exit Function
		        Case SQL_DATA_NONE
		        'ﾃﾞｰﾀ無し
			        cfGetShukkinListByOrder = xResult
			        Exit Function
	        End Select

	End Select

	cfGetShukkinListByOrder = xResult

End Function
%>

<%
Function cfGetShukkinList(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vDate, ByVal vWhere, ByRef rListCnt, ByRef rListData())
'************************************************************************
'*  関数名    : Function cfGetShukkinList()
'*  機能概要  : 出勤者一覧取得処理
'*  引数      : vKigyoCode : 企業CD
'*            : vTenpoCode : 店舗CD
'*            : vDate      : 年月日
'*            : vWhere     : 条件文
'*            : rListCnt   : 取得ﾃﾞｰﾀ総数
'*            : rListData  : 取得ﾃﾞｰﾀ
'*  戻り値    : SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考      : 
'*  更新履歴  : Rev 12.2.6 新規作成 by 神田
'*            : Rev 13.10.28 ORDER BY 変更 by 土井
'*            : Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 (まるめ時刻>=日付切替時刻>打刻時刻で発生) by tamura
'*            : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*            : Rev 14.10.9  前日退勤打刻無しデータの取得条件変更 by 土井
'*            : Rev 14.10.20 前日に複数店舗応援有 かつ 退勤無し 時にｴﾗｰとなる不具合対応(複数店舗応援考慮漏れ) by 土井
'*            : Rev 14.10.28 出勤一覧で不要データを取得していたバグ対応＆ｴﾗｰ表示回避 by 土井
'*            : Rev 14.11.17 出勤一覧で応援入店時にエラーデータとなる不具合を修正 by 田坂
'*            : Rev 15.4.17  出勤打刻データを勤務区分=休暇で入力更新した場合の表示不具合を修正（未退勤者の表示考慮漏れ） by 高木
'*            : Rev 15.10.21 出勤者一覧エラー表示バグ修正(日跨ぎで休憩2回以上行うとエラー表示となる) by tamura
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
Const CON_SHAIN_CD    = 0
Const CON_DAKOKU_TIME = 1
Const CON_DAKOKU_KBN  = 2
Const CON_TENPO_CD    = 3
Const CON_MARUME_TIME = 4
Const CON_COUNT_NUM   = 5
Const CON_EXE_STATUS  = 6
Const CON_SHAIN_NAME  = 7
Const CON_OUEN_FLG    = 8
Const CON_NENGAPPI    = 9
Const CON_SHAIN_KBN   = 10
Const CON_BUSHO_CD    = 11
Const CON_SHAIN_KANA  = 12
Const CON_FULL_DAKOKU  = 13
Const CON_TAITEN_STATUS = "他店勤務中"

Dim xSql
Dim xCnt
Dim xData()
Dim xTimeData()
Dim xResult
Dim xIdx
Dim xIdx2
Dim xNyuryokuTenpoDataExistsFlag    '入力店舗データ存在フラグ(True:存在する、False：存在しない)

'値セット用
Dim xShainCode	'社員CD
Dim xShainName	'氏名
Dim xInputTenpo	'入力店舗CD
Dim xOuenKubun	'応援区分
Dim xNyuten		'入店時間
Dim xTaiten		'退店時間
Dim xStatus		'ステータス
Dim xError		'エラー
Dim xKubun		'区分
Dim xNengappi   '年月日
Dim xShainkbn   '社員区分  
Dim xBushoCode  '部署CD
Dim xShainKana  'ｶﾅ氏名
Dim xDakokuTime '打刻時間
Dim xRow		'件数
'計算用
Dim xRestFlg		'休憩ﾌﾗｸﾞ(1:休憩終了が存在)
Dim xRestEndTime	'計算された休憩終了時間(hh:mm:ss)
Dim xSystemTime		'システム時間(hh:mm:ss)
Dim xBackTenpoCd	'前回店舗CD
Dim xBackShainCd	'前回社員CD
Dim xBackKubun		'前回打刻区分
'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 sta
Dim xBackNengappi	'前回年月日
'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 end
Dim xRestCountS		'休憩開始回数
Dim xRestCountE		'休憩終了回数
Dim xRestCountMax	'休憩回数(開始と終了との最大値)
Dim xYesterday      '前日日付(vDate-1日)
'エラーデータ配列
Dim xErrData()
Dim xErrRow

    '前日日付取得
    xYesterday = DateAdd("d", -1, vDate)
    xYesterday = Format(xYesterday, "yyyy/mm/dd")

	xSql = ""
	xSql = xSql & " SELECT B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD "
	xSql = xSql & "      , CONVERT(VARCHAR,LEFT(B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時,11) + B_ﾀｲﾑﾚｺｰﾀﾞｰF.まるめ時刻) AS まるめ時刻 "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.まるめ時刻 "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.ｶｳﾝﾄ数 "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.処理ｽﾃｰﾀｽ "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , CASE WHEN "
	xSql = xSql & "             CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode
	xSql = xSql & "                  THEN 0 "
	xSql = xSql & "                  ELSE 1 END AS 応援区分 "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 "
	xSql = xSql & "      , M_社員.社員区分 "
	xSql = xSql & "      , CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.部署CD ELSE M_社員.新部署CD END AS 部署CD "
	xSql = xSql & "      , M_社員.ｶﾅ氏名 "
	xSql = xSql & "      , B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時 "
	xSql = xSql & "   FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF "
	'** M_社員 JOIN **
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql & "        SELECT DISTINCT M_社員.* "
	xSql = xSql & "          FROM M_社員 "
	xSql = xSql & "          LEFT JOIN M_従業員別応援先店舗 "
	xSql = xSql & "            ON M_社員.企業CD = M_従業員別応援先店舗.企業CD "
	xSql = xSql & "           AND M_社員.社員CD = M_従業員別応援先店舗.社員CD "
	xSql = xSql & "         WHERE M_社員.企業CD = " & vKigyoCode
	xSql = xSql & "           AND M_社員.入社年月日 <= '" & DateAdd("d", 7, vDate) & "'"
	xSql = xSql & "           AND (  M_社員.退社年月日 >= '" & DateAdd("d", -7, vDate) & "'"
	xSql = xSql & "               OR M_社員.退社年月日 = '' ) "
	xSql = xSql & "           AND (  CASE WHEN M_社員.新店舗開始日 > '" & vDate & "'"
	xSql = xSql & "                       THEN M_社員.店舗CD "
	xSql = xSql & "                       ELSE M_社員.新店舗CD "
	xSql = xSql & "                  END = " & vTenpoCode
	xSql = xSql & "               OR (    M_社員.応援区分 = 1 "
	xSql = xSql & "                   AND CASE WHEN M_従業員別応援先店舗.応援先店舗CD IS NOT NULL "
	xSql = xSql & "                            THEN M_従業員別応援先店舗.応援先店舗CD "
	xSql = xSql & "                            ELSE " & vTenpoCode
	xSql = xSql & "                       END "
	xSql = xSql & "                       IN (" & vTenpoCode & ")"
	xSql = xSql & "                  )"
	xSql = xSql & "               ) "
	xSql = xSql & "        ) M_社員 "
	xSql = xSql & "     ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = M_社員.社員CD "
	'** B_ﾀｲﾑﾚｺｰﾀﾞｰ(入力店舗) JOIN **
	xSql = xSql & "  INNER JOIN ( "
	xSql = xSql & "        SELECT DISTINCT B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD,B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD "
	xSql = xSql & "          FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF "
	xSql = xSql & "          LEFT JOIN B_勤怠F AS TMP_KF "
	xSql = xSql & "            ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = TMP_KF.企業CD "
	xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = TMP_KF.社員CD "
	xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 = TMP_KF.年月日 "
	xSql = xSql & "          LEFT JOIN VM_勤怠基本勤務区分設定 AS TMP_KK "
	xSql = xSql & "            ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = TMP_KK.企業CD "
	xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD = TMP_KK.店舗CD "
	xSql = xSql & "           AND TMP_KF.勤務区分 = TMP_KK.区分 "
	xSql = xSql & "         WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 >= '" & xYesterday & "'"
	xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = " & vKigyoCode
	xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF. 打刻区分 <= 7 "
	xSql = xSql & "           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD = " & vTenpoCode
	xSql = xSql & "           AND TMP_KK.種別 <> 1 "
	xSql = xSql & "             ) WK_入力店舗 "
	xSql = xSql & "     ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = WK_入力店舗.企業CD "
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = WK_入力店舗.社員CD "
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "         SELECT DISTINCT 出勤打刻.企業CD, 出勤打刻.社員CD, 出勤打刻.打刻区分, 出勤打刻.入力店舗CD "
	xSql = xSql & "           FROM (SELECT 企業CD, 社員CD, 打刻区分, 入力店舗CD "
	xSql = xSql & "                  FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF "
	xSql = xSql & "                 WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 = '" & xYesterday & "' "
	xSql = xSql & "                   AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 NOT IN(2, 8, 9, 10) "
	xSql = xSql & "                   AND NOT EXISTS("
	xSql = xSql & "                         SELECT 'X' FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF AS TMP_TR "
	xSql = xSql & "                         WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = TMP_TR.企業CD "
	xSql = xSql & "                           AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = TMP_TR.社員CD "
	xSql = xSql & "                           AND TMP_TR.年月日 = '" & vDate & "') "
	xSql = xSql & "             ) AS 出勤打刻 "
	xSql = xSql & "         LEFT JOIN ( "
	xSql = xSql & "             SELECT B_勤怠F.企業CD, B_勤怠F.社員CD "
	xSql = xSql & "               FROM B_勤怠F "
	xSql = xSql & "              WHERE B_勤怠F.年月日 >= '" & xYesterday & "' "
	xSql = xSql & "                AND ISNULL(B_勤怠F.退勤時間,'')<>'' "
	xSql = xSql & "             ) AS 退勤打刻 "
	xSql = xSql & "              ON 出勤打刻.企業CD = 退勤打刻.企業CD "
	xSql = xSql & "             AND 出勤打刻.社員CD = 退勤打刻.社員CD "
	xSql = xSql & "         WHERE 退勤打刻.企業CD IS NULL "
	xSql = xSql & "     ) AS WK_出勤中 "
	xSql = xSql & "      ON B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = WK_出勤中.企業CD "
	xSql = xSql & "     AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD = WK_出勤中.社員CD "
	xSql = xSql & "     AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 = WK_出勤中.打刻区分 "
	xSql = xSql & "     AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD = WK_出勤中.入力店舗CD "
	'** WHERE(ﾀｲﾑﾚｺｰﾀﾞｰの条件) **
	'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 sta
	'xSql = xSql & "  WHERE B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 = '" & vDate & "'"
	xSql = xSql & "  WHERE (   (B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 >= '" & vDate & "')"
	xSql = xSql & "         OR (B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日 = '" & xYesterday & "'"
	xSql = xSql & "             AND WK_出勤中.企業CD IS NOT NULL))"
	'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 end
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD = " & vKigyoCode
	xSql = xSql & "    AND B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 <= 7 "			'←ｶｳﾝﾄ以外のもの
	If CStr(vWhere) <> "" Then
	xSql = xSql & "    AND " & vWhere
	End If
	'** ORDER BY **
	xSql = xSql & "  ORDER BY CASE WHEN "
	xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN 0 "
	xSql = xSql & "                ELSE 1 END "
	xSql = xSql & "         , CASE WHEN "
	xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN M_社員.社員区分 "
	xSql = xSql & "                ELSE 1 END "
	xSql = xSql & "         , CASE WHEN "
	xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN  "
	xSql = xSql & "                     CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.部署CD ELSE M_社員.新部署CD END "
	xSql = xSql & "                ELSE 1 END "
	xSql = xSql & "         , CASE WHEN "
	xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN M_社員.社員CD "
	xSql = xSql & "                ELSE 1 END "
	xSql = xSql & "         , CASE WHEN "
	xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN '0' "
	xSql = xSql & "                ELSE M_社員.ｶﾅ氏名 END "
	xSql = xSql & "         , M_社員.社員CD "
	'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 sta
	xSql = xSql & "         , B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時 "
	
'	xSql = xSql & "         , CONVERT(VARCHAR,LEFT(B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時,11) + B_ﾀｲﾑﾚｺｰﾀﾞｰF.まるめ時刻) "
'	'Rev 13.10.28 edit 休憩終了と退勤丸めが同時刻だった場合にエラー判断されるバグ対応
'	'xSql = xSql & "         , B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分 "
'	xSql = xSql & "         , B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時 "
	'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 end

	xResult = cfMkArraySearchData(xSql, xCnt, xData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetShukkinList(vbs_shukkinList.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			cfGetShukkinList = xResult
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetShukkinList = xResult
			Exit Function
		Case SQL_SUCCESS
            '入力店舗のデータが無い場合はデータ無しとする
            '※SQLで入力店舗を絞ると自店舗出勤→応援入店の場合の出勤データが取れない為、ここで判断する
            xNyuryokuTenpoDataExistsFlag = False
	        For xIdx = 0 To Ubound(xData, 2)
                If CLng(xData(CON_TENPO_CD, xIdx)) = CLng(vTenpoCode) Then
                    xNyuryokuTenpoDataExistsFlag = True
                    Exit For
                End If
            Next
            If Not xNyuryokuTenpoDataExistsFlag Then
                Call csOutputLogTxt(err.number, "cfGetShukkinList(vbs_shukkinList.asp):入力店舗データ無しかつ他店舗データ有り【入力店舗CD：" & vTenpoCode & "】", "Error","timerecorder")
			    cfGetShukkinList = SQL_DATA_NONE
			    Exit Function
            End If
	End Select

	'サーバー日付を取得
	If Not csGetServerDate(xSystemTime) Then
		cfGetShukkinList = SQL_NG
		Exit Function
	End If


	'初期値
	xRow = -1
	xBackShainCd = CLng(xData(CON_SHAIN_CD, xIdx))
	xBackTenpoCd = CLng(xData(CON_TENPO_CD, xIdx))
	'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 sta
	xBackNengappi= ""
	'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 end
	'各値の初期化
	xShainCode  = 0
	xShainName  = ""
	xInputTenpo = 0
	xOuenKubun  = 0
	xNyuten     = ""
	xTaiten     = ""
	xStatus     = ""
	xError      = 0
	xKubun      = 0
	xNengappi   = ""
	xShainkbn   = 0
	xBushoCode  = 0
	xShainKana  = ""
	xDakokuTime = ""
	xRestCountS = 0
	xRestCountE = 0
	xErrRow = -1


	'データ配列の作成
	For xIdx = 0 To Ubound(xData, 2)

		'ブレイク条件
		If CLng(xData(CON_SHAIN_CD, xIdx)) <> xBackShainCd _
		   Or _
		   CLng(xData(CON_TENPO_CD, xIdx)) <> xBackTenpoCd Then
			'社員CDが異なるor店舗CDが異なるの場合、各種値を配列にセット

			If CLng(xShainCode) <> 0 Then
				'社員CDが入っているか(初期化されてないか)チェック

				If CLng(xInputTenpo) = CLng(vTenpoCode) Then
					'引数の店舗CDデータのみ配列にセット
					xRow = xRow + 1

					'値の再セット
					If CLng(xData(CON_TENPO_CD, xIdx)) <> xBackTenpoCd _
					   And _
					   CLng(xData(CON_SHAIN_CD, xIdx)) = xBackShainCd Then
						xStatus = CON_TAITEN_STATUS
						xKubun  = 2
					End If

					ReDim Preserve rListData(G_CON_SHUKKIN_LIST_MAXCOL, xRow)
					rListData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xRow)  = xShainCode	'社員CD
					rListData(G_CON_SHUKKIN_LIST_SHAIN_NAME, xRow)  = xShainName	'氏名
					rListData(G_CON_SHUKKIN_LIST_INPUT_TENPO, xRow) = xInputTenpo	'入力店舗CD
					rListData(G_CON_SHUKKIN_LIST_OUEN_KUBUN, xRow)  = xOuenKubun	'応援区分
					rListData(G_CON_SHUKKIN_LIST_NYUTEN, xRow)      = Mid(xNyuten, 12, 5)	'入店時間
					rListData(G_CON_SHUKKIN_LIST_TAITEN, xRow)      = Mid(xTaiten, 12, 5)	'退店時間
					rListData(G_CON_SHUKKIN_LIST_STATUS, xRow)      = xStatus	'ステータス
					rListData(G_CON_SHUKKIN_LIST_ERROR, xRow)       = xError	'エラー(0:エラー無し 1:エラー有り)
					rListData(G_CON_SHUKKIN_LIST_KUBUN, xRow)       = xKubun	'区分(0:通常 1:休憩中 2:退勤orエラー(背景グレー))

					rListData(G_CON_SHUKKIN_LIST_NENGAPPI, xRow)    = xNengappi	'年月日
					rListData(G_CON_SHUKKIN_LIST_SHAIN_KBN, xRow)   = xShainkbn	'社員区分
					rListData(G_CON_SHUKKIN_LIST_BUSHO_CODE, xRow)  = xBushoCode	'部署CD
					rListData(G_CON_SHUKKIN_LIST_SHAIN_KANA, xRow)  = xShainKana	'カナ氏名
					rListData(G_CON_SHUKKIN_LIST_DAKOKU_TIME, xRow) = xDakokuTime	'打刻時間
				End If

				'各値の初期化
				xShainCode  = 0
				xShainName  = ""
				xInputTenpo = 0
				xOuenKubun  = 0
				xNyuten     = ""
				xTaiten     = ""
				xStatus     = ""
				xKubun      = 0
	            xNengappi   = ""
	            xShainkbn   = 0
	            xBushoCode  = 0
	            xShainKana  = ""
            	xDakokuTime = ""
				xRestFlg    = 0
				xRestEndTime = ""
			End If

			If CLng(xData(CON_SHAIN_CD, xIdx)) <> xBackShainCd Then
				xError = 0
				xBackTenpoCd = ""
				xBackKubun   = ""
				'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 sta
				xBackNengappi= ""
				'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 end
				xRestCountS = 0
				xRestCountE = 0
			End If
		End If


		'社員CD・氏名・入力店舗CDのセット
		xShainCode  = xData(CON_SHAIN_CD, xIdx)
		xShainName  = xData(CON_SHAIN_NAME, xIdx)
		xInputTenpo = xData(CON_TENPO_CD, xIdx)
		xOuenKubun  = xData(CON_OUEN_FLG, xIdx)
	    xNengappi   = xData(CON_NENGAPPI, xIdx)
	    xShainkbn   = xData(CON_SHAIN_KBN, xIdx)
	    xBushoCode  = xData(CON_BUSHO_CD, xIdx)
	    xShainKana  = xData(CON_SHAIN_KANA, xIdx)
    	xDakokuTime = xData(CON_FULL_DAKOKU, xIdx)


		'勤務区分から各種値をセット
		Select Case CInt(xData(CON_DAKOKU_KBN, xIdx))
			Case G_CON_TB_DAKOKU_KUBUN_SHUKKIN, G_CON_TB_DAKOKU_KUBUN_NYUTEN
			'出勤・入店
				xNyuten = xData(CON_DAKOKU_TIME, xIdx)
				If CInt(xData(CON_DAKOKU_KBN, xIdx)) = G_CON_TB_DAKOKU_KUBUN_NYUTEN Then
					xRestCountE = xRestCountE + 1
				End If

			Case G_CON_TB_DAKOKU_KUBUN_SHUTEN
			'退店
				xTaiten = xData(CON_DAKOKU_TIME, xIdx)
				xStatus = CON_TAITEN_STATUS
				xKubun  = 2
				'退店・退勤時間が存在→退店・退勤時間と比較する
				If xRestEndTime > xTaiten Then
					'休憩中
					xStatus = "休憩中"
					xKubun  = 1
				End If
				xRestCountS = xRestCountS + 1

			Case G_CON_TB_DAKOKU_KUBUN_TAIKIN
			'退勤
				xTaiten = xData(CON_DAKOKU_TIME, xIdx)
				xStatus = "退勤"
				xKubun  = 2
				'退店・退勤時間が存在→退店・退勤時間と比較する
				If xRestEndTime > xTaiten Then
					'休憩中
					xStatus = "休憩中"
					xKubun  = 1
				End If

			Case G_CON_TB_DAKOKU_KUBUN_REST_START
			'休憩開始
				xStatus = "休憩中"
				xKubun  = 1
				xRestCountS = xRestCountS + 1

			Case G_CON_TB_DAKOKU_KUBUN_REST_END
			'休憩終了
				xStatus = ""
				xKubun  = 0
				xRestCountE = xRestCountE + 1

			Case G_CON_TB_DAKOKU_KUBUN_REST_MINUTE
			'休憩(分数指定)
				'休憩終了時間の算出
				xRestEndTime = DateAdd("n", CLng(xData(CON_COUNT_NUM, xIdx)), xData(CON_DAKOKU_TIME, xIdx))
				xRestEndTime = Format(xRestEndTime, "yyyy/mm/dd") & " " & Format(xRestEndTime, "hh:nn:ss")
				'システム時間と比較する
				If xRestEndTime > xSystemTime Then
					'休憩中
					xStatus = "休憩中"
					xKubun  = 1
				End If
				xRestCountS = xRestCountS + 1
				xRestCountE = xRestCountE + 1

		End Select


		'エラーかどうか
		'  休憩回数のセット
		xRestCountMax = xRestCountS
		If xRestCountS < xRestCountE Then
			xRestCountMax = xRestCountE
		End If
		
		'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 sta
		if xBackNengappi <> xData(CON_NENGAPPI, xIdx) then
		'年月日が変わった場合、前打刻区分判断は不要なため初期判断とする
			xBackKubun = ""
		end if
		'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 end
		
		If Not cfShukkinListErrorCheckByOrder(xBackTenpoCd, xData(CON_TENPO_CD, xIdx), xBackKubun, xData(CON_DAKOKU_KBN, xIdx), xRestCountMax) Then
			'エラーの場合
			xErrRow = xErrRow + 1
			ReDim Preserve xErrData(0, xErrRow)
			xErrData(0, xErrRow) = xData(CON_SHAIN_CD, xIdx)
		End If


		'ブレイク条件
		If CInt(xData(CON_DAKOKU_KBN, xIdx)) = G_CON_TB_DAKOKU_KUBUN_SHUTEN _
		   Or _
		   CInt(xData(CON_DAKOKU_KBN, xIdx)) = G_CON_TB_DAKOKU_KUBUN_TAIKIN _
		   Or _
		   xIdx = Ubound(xData, 2) Then
			'退店or退勤or最終行の場合、各種値を配列にセット

			If CLng(xInputTenpo) = CLng(vTenpoCode) Then
				'引数の店舗CDデータのみ配列にセット
				xRow = xRow + 1

				ReDim Preserve rListData(G_CON_SHUKKIN_LIST_MAXCOL, xRow)
				rListData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xRow)  = xShainCode	'社員CD
				rListData(G_CON_SHUKKIN_LIST_SHAIN_NAME, xRow)  = xShainName	'氏名
				rListData(G_CON_SHUKKIN_LIST_INPUT_TENPO, xRow) = xInputTenpo	'入力店舗CD
				rListData(G_CON_SHUKKIN_LIST_OUEN_KUBUN, xRow)  = xOuenKubun	'応援区分
				rListData(G_CON_SHUKKIN_LIST_NYUTEN, xRow)      = Mid(xNyuten, 12, 5)	'入店時間
				rListData(G_CON_SHUKKIN_LIST_TAITEN, xRow)      = Mid(xTaiten, 12, 5)	'退店時間
				rListData(G_CON_SHUKKIN_LIST_STATUS, xRow)      = xStatus		'ステータス
				rListData(G_CON_SHUKKIN_LIST_ERROR, xRow)       = xError		'エラー(0:エラー無し 1:エラー有り)
				rListData(G_CON_SHUKKIN_LIST_KUBUN, xRow)       = xKubun		'区分(0:通常 1:休憩中 2:退勤orエラー(背景グレー))

				rListData(G_CON_SHUKKIN_LIST_NENGAPPI, xRow)    = xNengappi	'年月日
				rListData(G_CON_SHUKKIN_LIST_SHAIN_KBN, xRow)   = xShainkbn	'社員区分
				rListData(G_CON_SHUKKIN_LIST_BUSHO_CODE, xRow)  = xBushoCode	'部署CD
				rListData(G_CON_SHUKKIN_LIST_SHAIN_KANA, xRow)  = xShainKana	'カナ氏名
				rListData(G_CON_SHUKKIN_LIST_DAKOKU_TIME, xRow) = xDakokuTime	'打刻時間
			End If

			'各値の初期化
			xShainCode  = 0
			xShainName  = ""
			xInputTenpo = 0
			xOuenKubun  = 0
			xNyuten     = ""
			xTaiten     = ""
			xStatus     = ""
			xKubun      = 0
	        xNengappi   = ""
	        xShainkbn   = 0
	        xBushoCode  = 0
	        xShainKana  = ""
            xDakokuTime = ""
			xRestFlg    = 0
			xRestEndTime = ""
		End If

		'社員CD・店舗CDをセット
		xBackShainCd = CLng(xData(CON_SHAIN_CD, xIdx))
		xBackTenpoCd = CLng(xData(CON_TENPO_CD, xIdx))
		xBackKubun   = xData(CON_DAKOKU_KBN, xIdx)
		'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 sta
		xBackNengappi= xData(CON_NENGAPPI, xIdx)
		'Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 end
	Next


	'エラーフラグの設定
	If xErrRow > -1 Then
		For xIdx = 0 To Ubound(rListData, 2)
			For xIdx2 = 0 To Ubound(xErrData, 2)
				If CStr(rListData(G_CON_SHUKKIN_LIST_SHAIN_CODE, xIdx)) = CStr(xErrData(0, xIdx2)) Then
					'配列の社員CD = エラー配列の社員CD
					rListData(G_CON_SHUKKIN_LIST_ERROR, xIdx) = 1
					rListData(G_CON_SHUKKIN_LIST_KUBUN, xIdx) = 2
					Exit For
				End If
			Next
		Next
	End If


	'件数
	rListCnt = xRow + 1

	cfGetShukkinList = xResult

End Function
%>

<%
Function cfShukkinListErrorCheckByOrder(vBeforeInputTenpo, vAfterInputTenpo, vBeforeKubun, vAfterKubun, vRestCount)
'************************************************************************
'*  関数名　　: Function cfShukkinListErrorCheckByOrder()
'*  機能概要　: ﾀｲﾑﾚｺｰﾀﾞｰ情報が正しい順番かどうかチェック
'*  　　　　　: (現在の情報と一つ前の情報を比較してエラーかどうかチェックする)
'*  引数　　　: vBeforeInputTenpo : 一つ前の入力店舗CD
'*  　　　　　: vAfterInputTenpo  : 現在の入力店舗CD
'*  　　　　　: vBeforeKubun      : 一つ前の打刻区分
'*  　　　　　: vAfterKubun       : 現在の打刻区分
'*  　　　　　: vRestCount        : 休憩カウント数
'*  戻り値　　: True:正常 / False:エラー
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.25 新規作成 by 神田
'*          　: Rev 13.12.20 出勤打刻時まるめによる年月日バグ対応 (まるめ時刻>=日付切替時刻>打刻時刻で発生) by tamura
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

Dim xErrorFlag

	'◆◆前回出勤区分◆◆
	Select Case CStr(vBeforeKubun)
		Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN)
		'◆出勤◆
			If CStr(vBeforeInputTenpo) <> CStr(vAfterInputTenpo) Then
				'A店:出勤⇒B店:○○は全てエラー
				xErrorFlag = False
			Else
				'A店:出勤⇒A店:○○
				Select Case CStr(vAfterKubun)
					Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN), CStr(G_CON_TB_DAKOKU_KUBUN_NYUTEN), CStr(G_CON_TB_DAKOKU_KUBUN_REST_END)
					'A店:出勤⇒A店:出勤、A店:出勤⇒A店:入店、A店:出勤⇒A店:休憩終了
					'×エラー
						xErrorFlag = False

					Case CStr(G_CON_TB_DAKOKU_KUBUN_TAIKIN), CStr(G_CON_TB_DAKOKU_KUBUN_SHUTEN), CStr(G_CON_TB_DAKOKU_KUBUN_REST_START), CStr(G_CON_TB_DAKOKU_KUBUN_REST_MINUTE)
					'A店:出勤⇒A店:退勤、A店:出勤⇒A店:出店、A店:出勤⇒A店:休憩開始、A店:出勤⇒A店:XX分休憩
					'○正常
						xErrorFlag = True

				End Select
			End If

		Case CStr(G_CON_TB_DAKOKU_KUBUN_TAIKIN)
		'◆退勤◆
			'退勤の後に何を入力してもエラー ※実際は入力できないはず
			xErrorFlag = False			

		Case CStr(G_CON_TB_DAKOKU_KUBUN_NYUTEN)
		'◆入店◆
			If CStr(vBeforeInputTenpo) <> CStr(vAfterInputTenpo) Then
				'A店:入店⇒B店:○○は全てエラー
				xErrorFlag = False
			Else
				'A店:入店⇒A店:○○
				Select Case CStr(vAfterKubun)
					Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN), CStr(G_CON_TB_DAKOKU_KUBUN_NYUTEN), CStr(G_CON_TB_DAKOKU_KUBUN_REST_END)
					'A店:入店⇒A店:出勤、A店:入店⇒A店:入店、A店:入店⇒A店:休憩終了
					'×エラー
						xErrorFlag = False

					Case CStr(G_CON_TB_DAKOKU_KUBUN_TAIKIN), CStr(G_CON_TB_DAKOKU_KUBUN_SHUTEN), CStr(G_CON_TB_DAKOKU_KUBUN_REST_START), CStr(G_CON_TB_DAKOKU_KUBUN_REST_MINUTE)
					'A店:入店⇒A店:退勤、A店:入店⇒A店:出店、A店:入店⇒A店:休憩開始、A店:入店⇒A店:XX分休憩
					'○正常
						xErrorFlag = True

				End Select
			End If

		Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUTEN)
		'◆出店◆
			If CStr(vBeforeInputTenpo) = CStr(vAfterInputTenpo) Then
				'A店:出店⇒A店:○○は全てエラー
				xErrorFlag = False
			Else
				'A店:出店⇒B店:○○
				Select Case CStr(vAfterKubun)
					Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN), CStr(G_CON_TB_DAKOKU_KUBUN_TAIKIN), CStr(G_CON_TB_DAKOKU_KUBUN_SHUTEN), _
					     CStr(G_CON_TB_DAKOKU_KUBUN_REST_START), CStr(G_CON_TB_DAKOKU_KUBUN_REST_END), CStr(G_CON_TB_DAKOKU_KUBUN_REST_MINUTE)
					'A店:出店⇒B店:出勤、A店:出店⇒B店:退勤、A店:出店⇒B店:出店、
					'A店:出店⇒B店:休憩開始、A店:出店⇒B店:休憩終了、A店:出店⇒B店:XX分休憩
					'×エラー
						xErrorFlag = False

					Case CStr(G_CON_TB_DAKOKU_KUBUN_NYUTEN)
					'A店:出店⇒B店:入店
					'○正常
						xErrorFlag = True

				End Select
			End If

		Case CStr(G_CON_TB_DAKOKU_KUBUN_REST_START)
		'◆休憩開始◆
			If CStr(vBeforeInputTenpo) <> CStr(vAfterInputTenpo) Then
				'A店:休憩開始⇒B店:○○は全てエラー
				xErrorFlag = False
			Else
				'A店:休憩開始⇒A店:○○
				Select Case CStr(vAfterKubun)
					Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN), CStr(G_CON_TB_DAKOKU_KUBUN_TAIKIN), _
					     CStr(G_CON_TB_DAKOKU_KUBUN_NYUTEN), CStr(G_CON_TB_DAKOKU_KUBUN_SHUTEN), _
					     CStr(G_CON_TB_DAKOKU_KUBUN_REST_START), CStr(G_CON_TB_DAKOKU_KUBUN_REST_MINUTE)
					'A店:休憩開始⇒A店:出勤、A店:休憩開始⇒A店:退勤、
					'A店:休憩開始⇒A店:入店、A店:休憩開始⇒A店:出店、
					'A店:休憩開始⇒A店:休憩開始、A店:休憩開始⇒A店:XX分休憩
					'×エラー
						xErrorFlag = False

					Case CStr(G_CON_TB_DAKOKU_KUBUN_REST_END)
					'A店:休憩開始⇒A店:休憩終了
					'○正常
						xErrorFlag = True

				End Select
			End If

		Case CStr(G_CON_TB_DAKOKU_KUBUN_REST_END)
		'◆休憩終了◆
			If CStr(vBeforeInputTenpo) <> CStr(vAfterInputTenpo) Then
				'A店:休憩終了⇒B店:○○は全てエラー
				xErrorFlag = False
			Else
				'A店:休憩終了⇒A店:○○
				Select Case CStr(vAfterKubun)
					Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN), CStr(G_CON_TB_DAKOKU_KUBUN_NYUTEN), CStr(G_CON_TB_DAKOKU_KUBUN_REST_END)
					'A店:休憩終了⇒A店:出勤、A店:休憩終了⇒A店:入店、A店:休憩終了⇒A店:休憩終了
					'×エラー
						xErrorFlag = False

					Case CStr(G_CON_TB_DAKOKU_KUBUN_TAIKIN), CStr(G_CON_TB_DAKOKU_KUBUN_SHUTEN), _
					     CStr(G_CON_TB_DAKOKU_KUBUN_REST_START), CStr(G_CON_TB_DAKOKU_KUBUN_REST_MINUTE)
					'A店:休憩終了⇒A店:退勤、A店:休憩終了⇒A店:出店、
					'A店:休憩終了⇒A店:休憩開始、A店:休憩終了⇒A店:XX分休憩
					'○正常
						xErrorFlag = True

				End Select
			End If

		Case CStr(G_CON_TB_DAKOKU_KUBUN_REST_MINUTE)
		'◆休憩(分数指定)◆
			If CStr(vBeforeInputTenpo) <> CStr(vAfterInputTenpo) Then
				'A店:休憩終了⇒B店:○○は全てエラー
				xErrorFlag = False
			Else
				'A店:休憩終了⇒A店:○○
				Select Case CStr(vAfterKubun)
					Case CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN), CStr(G_CON_TB_DAKOKU_KUBUN_NYUTEN), CStr(G_CON_TB_DAKOKU_KUBUN_REST_END)
					'A店:休憩終了⇒A店:出勤、A店:休憩終了⇒A店:入店、A店:休憩終了⇒A店:休憩終了
					'×エラー
						xErrorFlag = False

					Case CStr(G_CON_TB_DAKOKU_KUBUN_TAIKIN), CStr(G_CON_TB_DAKOKU_KUBUN_SHUTEN), _
					     CStr(G_CON_TB_DAKOKU_KUBUN_REST_START), CStr(G_CON_TB_DAKOKU_KUBUN_REST_MINUTE)
					'A店:休憩終了⇒A店:退勤、A店:休憩終了⇒A店:出店、
					'A店:休憩終了⇒A店:休憩開始、A店:休憩終了⇒A店:XX分休憩
					'○正常
						xErrorFlag = True

				End Select
			End If

		Case ""
		'◆一番初めの打刻の場合◆
			If CStr(vAfterKubun) = CStr(G_CON_TB_DAKOKU_KUBUN_SHUKKIN) Then
				'出勤のみ、正常
				xErrorFlag = True
			Else
				'出勤以外は、エラー
				xErrorFlag = False
			End If

	End Select


	'◆◆休憩回数チェック◆◆
	If CInt(vRestCount) > 3 Then
		'既に3件休憩があるのでエラー
		xErrorFlag = False
	End If


	'戻り値をセット
	cfShukkinListErrorCheckByOrder = xErrorFlag

End Function
%>

<%
Sub csQuickSort(vArray, vCol, vFirst, vLast, vSort)
'************************************************************************
'*  関数名　　: Sub csQuickSort()
'*  機能概要　: 配列のソート
'*  引数　　　: vArray : 配列名
'*  　　　　　: vCol   : ソートする値の列番号
'*  　　　　　: vFirst : ソートする値の開始行番号
'*  　　　　　: vLast  : ソートする値の終了行番号
'*  　　　　　: vSort  : 昇順降順["ASC":昇順 / "DESC":降順]
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xPoint
Dim xF_Idx
Dim xL_Idx
Dim xIdx
Dim xWkVal

	xPoint = vArray(vCol,vFirst)
	xF_Idx = vFirst
	xL_Idx = vLast

	Do
		If vSort = "ASC" then
			While vArray(vCol,xF_Idx) < xPoint
				xF_Idx = xF_Idx + 1
			Wend
			While vArray(vCol,xL_Idx) > xPoint
				xL_Idx = xL_Idx - 1
			Wend
        Else
			While vArray(vCol,xF_Idx) > xPoint
				xF_Idx = xF_Idx + 1
			Wend
			While vArray(vCol,xL_Idx) < xPoint
				xL_Idx = xL_Idx - 1
			Wend
		End if
		
		If xF_Idx >= xL_Idx Then Exit Do

		For xIdx = 0 to UBound(vArray,1)
			xWkVal = vArray(xIdx, xF_Idx)
			vArray(xIdx, xF_Idx) = vArray(xIdx, xL_Idx)
			vArray(xIdx, xL_Idx) = xWkVal
		Next
		xF_Idx = xF_Idx + 1
		xL_Idx = xL_Idx - 1
	Loop
	If vFirst < xF_Idx - 1 Then csQuickSort vArray, vCol, vFirst, xF_Idx - 1, vSort
	If xL_Idx + 1 < vLast  Then csQuickSort vArray, vCol, xL_Idx + 1, vLast, vSort

End Sub
%>