<!-- vbs_getdata.asp -->
<%
'************************************************************************
'*  ファイル名  : vbs_getdata.asp
'*  機能概要    : データ取得関連関数
'*  備考        :
'*  更新履歴    : Rev 12.2.6   新規作成 by 神田
'*              : Rev 12.8.2   M_ﾀｲﾑﾚｺｰﾀﾞｰ取得項目を追加 by 神田
'*              : Rev 13.12.20 打刻時まるめによる年月日バグ対応 by tamura
'*              : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 14.10.21 日付跨ぎの退勤打刻判定処理の修正 by 土井
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              ・基本情報データ取得のVM_社員設定を[VM_社員勤怠基本]に置換
'************************************************************************
%>

<%
'検索従業員配列定数
Const G_CON_J_SEARCH_CODE         = 0	'社員CD
Const G_CON_J_SEARCH_NAME         = 1	'氏名
Const G_CON_J_SEARCH_S_MARUME     = 2	'出勤まるめ分
Const G_CON_J_SEARCH_R_MARUME_FUN = 3	'休憩まるめ分
Const G_CON_J_SEARCH_SHUKKIN      = 4	'出勤時間
Const G_CON_J_SEARCH_TAIKIN       = 5	'退勤時間
Const G_CON_J_SEARCH_NYUTTEN      = 6	'入店時間
Const G_CON_J_SEARCH_TAITEN       = 7	'退店時間
Const G_CON_J_SEARCH_REST_1_S     = 8	'休憩1開始時間
Const G_CON_J_SEARCH_REST_1_E     = 9	'休憩1終了時間
Const G_CON_J_SEARCH_REST_2_S     = 10	'休憩2開始時間
Const G_CON_J_SEARCH_REST_2_E     = 11	'休憩2終了時間
Const G_CON_J_SEARCH_REST_3_S     = 12	'休憩3開始時間
Const G_CON_J_SEARCH_REST_3_E     = 13	'休憩3終了時間
Const G_CON_J_SEARCH_COUNT_1      = 14	'ｶｳﾝﾄ1
Const G_CON_J_SEARCH_COUNT_2      = 15	'ｶｳﾝﾄ2
Const G_CON_J_SEARCH_COUNT_3      = 16	'ｶｳﾝﾄ3
Const G_CON_J_SEARCH_SHUKKIN_BTN  = 17	'出勤時間ボタン制御
Const G_CON_J_SEARCH_TAIKIN_BTN   = 18	'退勤時間ボタン制御
Const G_CON_J_SEARCH_NYUTTEN_BTN  = 19	'入店時間ボタン制御
Const G_CON_J_SEARCH_TAITEN_BTN   = 20	'退店時間ボタン制御
Const G_CON_J_SEARCH_REST_S_BTN   = 21	'休憩開始ボタン制御
Const G_CON_J_SEARCH_REST_E_BTN   = 22	'休憩終了ボタン制御
Const G_CON_J_SEARCH_COUNT_BTN    = 23	'カウントボタン制御
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta
'Const G_CON_J_SEARCH_MAX          = 23	'最大行
Const G_CON_J_SEARCH_T_MARUME     = 24	'退勤まるめ分
Const G_CON_J_SEARCH_MAX          = 24	'最大行
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end

%>

<%
Function csGetServerDate(ByRef rServerDate())
'************************************************************************
'*  関数名　　: Function asGetSystemDate()
'*  機能概要　: サーバー日付の取得処理
'*  引数　　　: rServerDate : サーバー日付(yyyy/mm/dd hh:nn:ss)
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql

	csGetServerDate = False

	xSql = ""
	xSql = xSql & " SELECT CONVERT(varchar, GETDATE(), 111) + ' ' + CONVERT(varchar, GETDATE(), 8) "	'yyyy/mm/dd hh:nn:ss
	Select Case cfGetSearchData(xSql, rServerDate, False)
		Case SQL_NG
			'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "csGetServerDate(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
			Exit Function
	End Select

	csGetServerDate = True

End Function
%>

<%
Function cfSetFcKigyoCode(ByVal vKigyoCode, ByVal vTenpoCode, ByRef rFcKubun, ByRef rFcKigyoCode)
'************************************************************************
'*  関数名　　: Function cfSetFcKigyoCode()
'*  機能概要　: FC企業CDを使用するか判断[←勤怠系ﾏｽﾀで使用する企業CD]
'*  引数　　　: vKigyoCode   : 企業CD
'*  　　　　　: vTenpoCode   : 店舗CD
'*  　　　　　: rFcKubun     : FC区分
'*  　　　　　: rFcKigyoCode : FC企業CD
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xData
Dim xFcKigyo

	cfSetFcKigyoCode = False

	'初期化
	'引数の企業をｾｯﾄ
	rFcKigyoCode = vKigyoCode
	'FC区分を初期値にセット
	rFcKubun = 0

	xSql = ""
	xSql = xSql & "SELECT FCｵｰﾅｰ企業CD"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "   AND 店舗CD = " & vTenpoCode
	xSql = xSql & "   AND 真FC区分 = 1 "
	Select Case cfGetSearchData(xSql, xFcKigyo, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(err.number, "cfSetFcKigyoCode(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し⇒ﾛｸﾞｲﾝ企業
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り⇒FC店舗設定を確認

			'FC区分をセット
			rFcKubun = 1

			xSql = ""
			xSql = xSql & "SELECT FC店舗設定"
			xSql = xSql & "  FROM M_企業修正"
			xSql = xSql & " WHERE 企業CD = " & xFcKigyo
			xSql = xSql & "   AND FC店舗設定 = 1 "
			'店舗CDﾃﾞｰﾀ取得
			Select Case cfGetSearchData(xSql, xData, False)
				Case SQL_NG
				'ｴﾗｰ
					Call csOutputLogTxt(err.number, "cfSetFcKigyoCode(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
					Exit Function
				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し⇒ﾛｸﾞｲﾝ企業
				Case SQL_SUCCESS
				'ﾃﾞｰﾀ有り⇒FCｵｰﾅｰ企業
					rFcKigyoCode = xFcKigyo
			End Select
	End Select

	cfSetFcKigyoCode = True

End Function
%>

<%
Function cfGetKintaiToday(ByVal vKigyoCode, ByRef rToday)
'************************************************************************
'*  関数名　　: Function cfGetKintaiToday()
'*  機能概要　: 本日日付取得処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: rToday     : 本日日付
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xData()
Dim xSystemDate

	xSql = ""
	xSql = xSql & " SELECT 日付切替時刻 "
	xSql = xSql & "   FROM M_勤怠基本 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xResult = cfGetSearchData(xSql, xTemp, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetKintaiToday(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			cfGetKintaiToday = xResult
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetKintaiToday = xResult
			Exit Function
	End Select

	'サーバー日付を取得
	If Not csGetServerDate(xSystemDate) Then
		cfGetKintaiToday = SQL_NG
		Exit Function
	End If

	'本日日付を取得
	Call csGetTodayDate(xSystemDate, xTemp, rToday)

	cfGetKintaiToday = xResult

End Function
%>

<%
Function cfGetKintaiConvert(ByVal vKigyoCode, ByRef rKintaiConvertList)
'************************************************************************
'*  関数名　　: Function cfGetKintaiConvert()
'*  機能概要　: 勤怠基本マスタ(自企業設定)取得
'*  引数　　　: vKigyoCode             : 企業CD
'*  　　　　　: rKintaiConvertList     : データ移行中ﾌﾗｸﾞ, 勤怠使用区分
'*  戻り値　　: True:取得成功 False:取得失敗
'*  備考　　　: 自企業の勤怠基本マスタ取得なので、「cfGetKintaiToday」と分けています
'*  更新履歴　: Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************

    Dim xSql
	xSql = ""
	xSql = "SELECT データ移行中ﾌﾗｸﾞ, 勤怠使用区分 "
	xSql = xSql & "FROM M_勤怠基本 WITH(NOLOCK) "
	xSql = xSql & "WHERE 企業CD = " & vKigyoCode
    
    Dim xData
    Dim xCnt
    Dim xResult
	xResult = cfMkArraySearchData(xSql, xCnt, rKintaiConvertList, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetKintaiConvert(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			cfGetKintaiConvert = False
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetKintaiConvert = False
			Exit Function
	End Select

	cfGetKintaiConvert = True

End Function
%>

<%
Function cfGetKintaiToday2(ByVal vChangeTime, ByVal vChangeKbn, ByRef rToday)
'************************************************************************
'*  関数名　　: Function cfGetKintaiToday2()
'*  機能概要　: 本日日付取得処理２
'*  引数　　　: vChangeTime : 日付切替時刻
'*  　　　　　: vChangeKbn  : 日付切替区分
'*  　　　　　: rToday      : 本日日付
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 14.5.9 新規作成 by 樋野
'************************************************************************
Dim xSystemDate
        
	'サーバー日付を取得
	If Not csGetServerDate(xSystemDate) Then
		cfGetKintaiToday2 = SQL_NG
		Exit Function
	End If
    	
	'本日日付を取得
    If vChangeTime = "00:00" Then
        rToday = Format(xSystemDate,"YYYY/MM/DD")
    Else        
        If vChangeKbn = "0" Then
            If Format(xSystemDate,"HH:NN") < vChangeTime Then
                rToday = Format(DateAdd("d", -1, xSystemDate),"YYYY/MM/DD")
            Else                
                rToday = Format(xSystemDate,"YYYY/MM/DD")
            End If            
        Else
            If Format(xSystemDate,"HH:NN") < vChangeTime Then
                rToday = Format(xSystemDate,"YYYY/MM/DD")
            Else
                rToday = Format(DateAdd("d", 1, xSystemDate),"YYYY/MM/DD")
            End If            
        End If    
    End If
    
	cfGetKintaiToday2 = SQL_SUCCESS

End Function
%>

<%
Function cfGetKintaiMaster_ChangeoverTime(ByVal vKigyoCode, ByRef rListCnt, ByRef rListData())
'************************************************************************
'*  関数名　　: Function cfGetKintaiMaster_ChangeoverTime()
'*  機能概要　: 日付切替時刻・日付切替区分取得処理
'*  引数　　　: vKigyoCode      : 企業CD
'*  　　　　　: rListCnt        : 件数
'*  　　　　　: rListData       : 日付切替時間・日付切替区分
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*          　: Rev 14.5.9 日付切替区分対応 by 樋野
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT 日付切替時刻 "
	xSql = xSql & "      , 日付切替区分 "
	xSql = xSql & "   FROM M_勤怠基本 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xResult = cfMkArraySearchData(xSql, rListCnt, rListData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetKintaiMaster_ChangeoverTime(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			cfGetKintaiMaster_ChangeoverTime = xResult
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetKintaiMaster_ChangeoverTime = xResult
			Exit Function
	End Select 

	cfGetKintaiMaster_ChangeoverTime = xResult

End Function
%>

<%
Function cfGetTimeRecorderMaster(ByVal vKigyoCode, ByVal vTenpoCode, ByRef rListCnt, ByRef rListData())
'************************************************************************
'*  関数名　　: Function cfGetTimeRecorderMaster()
'*  機能概要　: タイムレコーダーマスタ取得処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCode : 店舗CD
'*  　　　　　: rListCnt   : 取得ﾃﾞｰﾀ総数
'*  　　　　　: rListData  : 取得ﾃﾞｰﾀ
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 店舗設定データ→企業設定データ→Defaultデータの順に取得している
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT ISNULL(従業員表示区分,0) AS 従業員表示区分 "
	xSql = xSql & "      , ISNULL(個人認証方式ﾌﾗｸﾞ,0) AS 個人認証方式ﾌﾗｸﾞ "
	xSql = xSql & "      , ISNULL(入店ﾎﾞﾀﾝ名称,'') AS 入店ﾎﾞﾀﾝ名称 "
	xSql = xSql & "      , ISNULL(退店ﾎﾞﾀﾝ名称,'') AS 退店ﾎﾞﾀﾝ名称 "
	xSql = xSql & "      , ISNULL(入店ﾎﾞﾀﾝ表示区分,1) AS 入店ﾎﾞﾀﾝ表示区分 "
	xSql = xSql & "      , ISNULL(退店ﾎﾞﾀﾝ表示区分,1) AS 退店ﾎﾞﾀﾝ表示区分 "
	xSql = xSql & "      , ISNULL(ｶｳﾝﾄ1表示区分,1) AS ｶｳﾝﾄ1表示区分 "
	xSql = xSql & "      , ISNULL(ｶｳﾝﾄ2表示区分,1) AS ｶｳﾝﾄ2表示区分 "
	xSql = xSql & "      , ISNULL(ｶｳﾝﾄ3表示区分,1) AS ｶｳﾝﾄ3表示区分 "
	xSql = xSql & "      , ISNULL(WEB画面ｻｲｽﾞ区分,0) AS WEB画面ｻｲｽﾞ区分 "
	xSql = xSql & "   FROM M_店舗 "
	xSql = xSql & "   LEFT JOIN VM_ﾀｲﾑﾚｺｰﾀﾞｰ "
	xSql = xSql & "     ON M_店舗.企業CD = VM_ﾀｲﾑﾚｺｰﾀﾞｰ.企業CD "
	xSql = xSql & "    AND M_店舗.店舗CD = VM_ﾀｲﾑﾚｺｰﾀﾞｰ.店舗CD "
	xSql = xSql & "  WHERE M_店舗.企業CD = " & vKigyoCode
	xSql = xSql & "    AND M_店舗.店舗CD = " & vTenpoCode
	xResult = cfMkArraySearchData(xSql, rListCnt, rListData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetTimeRecorderMaster(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select

	cfGetTimeRecorderMaster = xResult

End Function
%>

<%
Function cfGetJugyouinMaster_Ichiran(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vDate, ByRef rListCnt, ByRef rListData())
'************************************************************************
'*  関数名　　: Function cfGetJugyouinMaster_Ichiran()
'*  機能概要　: 社員マスタ一覧取得処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: vTenpoCode : 店舗CD
'*  　　　　　: vDate      : 年月日
'*  　　　　　: rListCnt   : 取得ﾃﾞｰﾀ総数
'*  　　　　　: rListData  : 取得ﾃﾞｰﾀ
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN "
	xSql = xSql & "             CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN 0 "
	xSql = xSql & "             ELSE 1 END AS 自店舗区分 "
	xSql = xSql & "      , M_社員.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , M_社員.社員区分 "
	xSql = xSql & "      , CASE WHEN M_社員.社員区分 = 0 THEN '社員' "
	xSql = xSql & "             WHEN M_社員.社員区分 = 1 THEN 'Ｐ' "
	xSql = xSql & "             WHEN M_社員.社員区分 = 2 THEN 'Ａ' "
	xSql = xSql & "        END AS 社員区分text "
	xSql = xSql & "   FROM ( "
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
	xSql = xSql & " ORDER BY 自店舗区分 "
	xSql = xSql & " ,        CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN M_社員.社員区分 "
	xSql = xSql & "               ELSE 0 END "
	xSql = xSql & " ,        CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN M_社員.部署CD "
	xSql = xSql & "               ELSE 0 END "	
	xSql = xSql & " ,        CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN M_社員.社員CD "
	xSql = xSql & "               ELSE 0 END "
	xSql = xSql & " ,        CASE WHEN "
	xSql = xSql & "               CASE WHEN M_社員.新店舗開始日 > '" & vDate & "' THEN M_社員.店舗CD ELSE M_社員.新店舗CD END = " & vTenpoCode & " THEN '0' "
	xSql = xSql & "               ELSE M_社員.ｶﾅ氏名 END "	               
	xResult = cfMkArraySearchData(xSql, rListCnt, rListData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetJugyouinMaster_Ichiran(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select

	cfGetJugyouinMaster_Ichiran = xResult

End Function
%>

<%
Function cfGetKintaiMaster_ForButtonName(ByVal vKigyoCode, ByRef rListCnt, ByRef rListData())
'************************************************************************
'*  関数名　　: Function cfGetKintaiMaster_ForButtonName()
'*  機能概要　: ボタン名称用勤怠マスタ情報取得処理
'*  引数　　　: vKigyoCode : 企業CD
'*  　　　　　: rListCnt   : 取得ﾃﾞｰﾀ総数
'*  　　　　　: rListData  : 取得ﾃﾞｰﾀ
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT CASE WHEN 休憩打刻区分 = 0 THEN 0 ELSE 休憩設定時間1 END AS 休憩設定時間1 "
	xSql = xSql & "      , CASE WHEN 休憩打刻区分 = 0 THEN 0 ELSE 休憩設定時間2 END AS 休憩設定時間2 "
	xSql = xSql & "      , CASE WHEN ISNULL(ｶｳﾝﾄ1名称,'') = '' THEN 'カウント１' ELSE ｶｳﾝﾄ1名称 END AS ｶｳﾝﾄ1名称 "
	xSql = xSql & "      , CASE WHEN ISNULL(ｶｳﾝﾄ2名称,'') = '' THEN 'カウント２' ELSE ｶｳﾝﾄ2名称 END AS ｶｳﾝﾄ2名称 "
	xSql = xSql & "      , CASE WHEN ISNULL(ｶｳﾝﾄ3名称,'') = '' THEN 'カウント３' ELSE ｶｳﾝﾄ3名称 END AS ｶｳﾝﾄ3名称 "
	xSql = xSql & "   FROM M_勤怠基本 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xResult = cfMkArraySearchData(xSql, rListCnt, rListData, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetKintaiMaster_ForButtonName(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select


	cfGetKintaiMaster_ForButtonName = xResult

End Function
%>

<%
Function cfCheckTenpoJugyouin(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vJugyouinCode, ByVal vDate)
'************************************************************************
'*  関数名　　: Function cfCheckTenpoJugyouin()
'*  機能概要　: その店舗に従業員がいるかどうか
'*  引数　　　: vKigyoCode    : 企業CD
'*  　　　　　: vTenpoCode    : 店舗CD
'*  　　　　　: vJugyouinCode : 従業員CD
'*  　　　　　: vDate         : 日付
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT TOP(1)* "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "   LEFT JOIN M_従業員別応援先店舗 "
	xSql = xSql & "     ON M_社員.企業CD = M_従業員別応援先店舗.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = M_従業員別応援先店舗.社員CD "
	xSql = xSql & "  WHERE M_社員.企業CD = " & vKigyoCode
	xSql = xSql & "    AND M_社員.社員CD = " & vJugyouinCode
	xSql = xSql & "    AND M_社員.入社年月日 <= '" & DateAdd("d", 7, vDate) & "'"
	xSql = xSql & "    AND (  M_社員.退社年月日 >= '" & DateAdd("d", -7, vDate) & "'"
	xSql = xSql & "        OR M_社員.退社年月日 = '' ) "
	xSql = xSql & "    AND (  CASE WHEN M_社員.新店舗開始日 > '" & vDate & "'"
	xSql = xSql & "                THEN M_社員.店舗CD "
	xSql = xSql & "                ELSE M_社員.新店舗CD "
	xSql = xSql & "           END = " & vTenpoCode
	xSql = xSql & "        OR (    M_社員.応援区分 = 1 "
	xSql = xSql & "            AND CASE WHEN M_従業員別応援先店舗.応援先店舗CD IS NOT NULL "
	xSql = xSql & "                     THEN M_従業員別応援先店舗.応援先店舗CD "
	xSql = xSql & "                     ELSE " & vTenpoCode
	xSql = xSql & "                END "
	xSql = xSql & "                IN (" & vTenpoCode & ")"
	xSql = xSql & "           )"
	xSql = xSql & "        ) "
	xResult = cfGetSearchData(xSql, xTemp, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfCheckTenpoJugyouin(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select


	cfCheckTenpoJugyouin = xResult

End Function
%>

<%
Function cfCheckJugyouinPassWord(ByVal vKigyoCode, ByVal vJugyouinCode, ByVal vPassWord)
'************************************************************************
'*  関数名　　: Function cfCheckJugyouinPassWord()
'*  機能概要　: パスワードチェック処理
'*  引数　　　: vKigyoCode    : 企業CD
'*  　　　　　: vJugyouinCode : 従業員CD
'*  　　　　　: vPassWord     : パスワード
'*  戻り値　　: SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無(パスワードが合っていない) / SQL_NG:DBｴﾗｰ
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult

	xSql = ""
	xSql = xSql & " SELECT TOP(1)* "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 社員CD = " & vJugyouinCode
	xSql = xSql & "    AND ISNULL(ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ,'') = '" & vPassWord & "'"
	xResult = cfGetSearchData(xSql, xTemp, False)
	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfCheckJugyouinPassWord(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select


	cfCheckJugyouinPassWord = xResult

End Function
%>

<%
Function cfUpdateJugyouinPassWord(ByVal vKigyoCode, ByVal vJugyouinCode, ByVal vPassWord, ByVal vUserId)
'************************************************************************
'*  関数名　　: Function cfUpdateJugyouinPassWord()
'*  機能概要　: パスワード更新処理
'*  引数　　　: vKigyoCode    : 企業CD
'*  　　　　　: vJugyouinCode : 従業員CD
'*  　　　　　: vPassWord     : パスワード
'*  　　　　　: vUserId       : ユーザーID
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xServerTime

On Error Resume Next

	cfUpdateJugyouinPassWord = False

	'サーバー時間を取得
	If Not csGetServerDate(xServerTime) Then
		Exit Function
	End If

	objConn.BeginTrans	'ﾄﾗﾝｻﾞｸｼｮﾝ開始

	'①M_社員の更新処理
	xSql = ""
	xSql = xSql & " UPDATE M_社員 "
	xSql = xSql & "    SET ﾀｲﾑﾚｺｰﾀﾞｰﾊﾟｽﾜｰﾄﾞ = '" & vPassWord & "'"
	xSql = xSql & "      , ﾕｰｻﾞID = '" & vUserId & "'"
	xSql = xSql & "      , 更新日付 = '" & xServerTime & "'"
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 社員CD = " & vJugyouinCode
	objConn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Call csOutputLogTxt(err.number, "cfUpdateJugyouinPassWord(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
		Exit Function
	End If

	'②Z_従業員情報更新管理の更新処理
	If Not cfUpdateZJugyouinKoushinKanri(vKigyoCode, vJugyouinCode, xServerTime, vUserId) Then
		objConn.RollbackTrans	'ﾛｰﾙﾊﾞｯｸ
		Exit Function
	End If

	objConn.CommitTrans	'ｺﾐｯﾄ

	cfUpdateJugyouinPassWord = True

End Function
%>

<%
Function cfUpdateZJugyouinKoushinKanri(ByVal vKigyoCode, ByVal vJugyouinCode, ByVal vDate, ByVal vUserId)
'************************************************************************
'*  関数名　　: Function cfUpdateZJugyouinKoushinKanri()
'*  機能概要　: Z_従業員情報更新管理の更新処理
'*  引数　　　: vKigyoCode    : 企業CD
'*  　　　　　: vJugyouinCode : 従業員CD
'*  　　　　　: vDate         : 日付[yyyy/mm/dd hh:nn:ss]
'*  　　　　　: vUserId       : ユーザーID
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: M_社員・M_静紋の登録処理のトランザクション中にこの関数をいれること
'*  　　　　　: ※この関数の戻り値がFalseの場合、ロールバックをする
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xTenpoSql
Dim xTenpoCnt
Dim xTenpoData()
Dim xIdx

On Error Resume Next

	cfUpdateZJugyouinKoushinKanri = False

	'対象店舗取得のSQL作成
	xTenpoSql = ""
	xTenpoSql = xTenpoSql & " SELECT CASE WHEN M_社員.新店舗開始日 > '" & Format(vDate,"yyyy/mm/dd") & "'"
	xTenpoSql = xTenpoSql & "             THEN M_社員.店舗CD "
	xTenpoSql = xTenpoSql & "             ELSE M_社員.新店舗CD END AS 店舗CD"
	xTenpoSql = xTenpoSql & "   FROM M_社員 WITH(NOLOCK) "
	xTenpoSql = xTenpoSql & "  WHERE M_社員.企業CD = " & vKigyoCode
	xTenpoSql = xTenpoSql & "    AND M_社員.社員CD = " & vJugyouinCode
	xTenpoSql = xTenpoSql & " UNION "
	xTenpoSql = xTenpoSql & " SELECT M_従業員別応援先店舗.応援先店舗CD "
	xTenpoSql = xTenpoSql & "   FROM M_社員 WITH(NOLOCK) "
	xTenpoSql = xTenpoSql & "   LEFT JOIN M_従業員別応援先店舗 "
	xTenpoSql = xTenpoSql & "     ON M_社員.企業CD = M_従業員別応援先店舗.企業CD "
	xTenpoSql = xTenpoSql & "    AND M_社員.社員CD = M_従業員別応援先店舗.社員CD "
	xTenpoSql = xTenpoSql & "  WHERE M_社員.企業CD = " & vKigyoCode
	xTenpoSql = xTenpoSql & "    AND M_社員.社員CD = " & vJugyouinCode
	xTenpoSql = xTenpoSql & "    AND M_社員.応援区分 = 1 "
	xTenpoSql = xTenpoSql & "    AND M_従業員別応援先店舗.企業CD IS NOT NULL "
	xTenpoSql = xTenpoSql & " UNION "
	xTenpoSql = xTenpoSql & " SELECT M_店舗.店舗CD "
	xTenpoSql = xTenpoSql & "   FROM M_店舗 "
	xTenpoSql = xTenpoSql & "   LEFT JOIN M_従業員別応援先店舗 "
	xTenpoSql = xTenpoSql & "     ON M_店舗.企業CD = M_従業員別応援先店舗.企業CD "
	xTenpoSql = xTenpoSql & "    AND M_従業員別応援先店舗.社員CD = " & vJugyouinCode
	xTenpoSql = xTenpoSql & "   LEFT JOIN M_社員 WITH(NOLOCK) "
	xTenpoSql = xTenpoSql & "     ON M_店舗.企業CD = M_社員.企業CD "
	xTenpoSql = xTenpoSql & "    AND M_社員.社員CD = " & vJugyouinCode
	xTenpoSql = xTenpoSql & "  WHERE M_店舗.企業CD = " & vKigyoCode
	xTenpoSql = xTenpoSql & "    AND M_社員.応援区分 = 1 "
	xTenpoSql = xTenpoSql & "    AND M_従業員別応援先店舗.企業CD IS NULL "
	Select Case cfMkArraySearchData(xTenpoSql, xTenpoCnt, xTenpoData, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfUpdateZJugyouinKoushinKanri(vbs_shift.asp):" & err.Description & "【SQL】" & xSql, "Error","timerecorder")
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
	End Select

	'Deleteする
	xSql = ""
	xSql = xSql & " DELETE FROM Z_従業員情報更新管理 "
	xSql = xSql & "  WHERE Z_従業員情報更新管理.企業CD = " & vKigyoCode
	xSql = xSql & "    AND Z_従業員情報更新管理.店舗CD IN (" & xTenpoSql & ")"
	objConn.execute xSql
	If err <> 0 Then
		Call csOutputLogTxt(err.number, "cfUpdateZJugyouinKoushinKanri(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
		Exit Function
	End If

	'Insertする
	For xIdx = 0 To xTenpoCnt - 1
		xSql = ""
		xSql = xSql & " INSERT INTO Z_従業員情報更新管理 ( "
		xSql = xSql & "   企業CD "
		xSql = xSql & " , 店舗CD "
		xSql = xSql & " , ﾕｰｻﾞID "
		xSql = xSql & " , 更新日付 "
		xSql = xSql & " )VALUES( "
		xSql = xSql &        vKigyoCode
		xSql = xSql & ","  & xTenpoData(0, xIdx)
		xSql = xSql & ",'" & vUserId & "'"
		xSql = xSql & ",'" & vDate & "'"
		xSql = xSql & " ) "
		objConn.execute xSql
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "cfUpdateZJugyouinKoushinKanri(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
			Exit Function
		End If
	Next

	cfUpdateZJugyouinKoushinKanri = True

End Function
%>

<%
Function cfGetTaikinDakoku(ByVal vKigyoCode, ByVal vJugyouinCode, ByVal vDate, ByRef vCheckFlg)
'************************************************************************
'*  関数名　　: Function cfGetTaikinDakoku()
'*  機能概要　: 退勤時刻の取得処理
'*  引数　　　: vKigyoCode    : 企業CD
'*  　　　　　: vJugyouinCode : 従業員CD
'*  　　　　　: vDate         : 年月日
'*  　　　　　: vCheckFlg     : チェックフラグ [True:前日退勤データ無し(メッセージ必要) / False:前日退勤データ有 or 前日勤怠データ無し]
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'*  　　      : Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*　　        : Rev 14.10.21 日付跨ぎの退勤打刻判定処理の修正 by 土井
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult

	cfGetTaikinDakoku = False

	'基本情報(社員・勤怠)ﾃﾞｰﾀ取得[当日分]　※出勤データを取得
	xSql = ""
	xSql = xSql & " SELECT 社員CD "
	xSql = xSql & "   FROM B_勤怠F "
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "    AND 社員CD = " & vJugyouinCode
	xSql = xSql & "    AND 年月日 = '" & DateAdd("d", 1, vDate) & "'"
	xSql = xSql & "    AND 勤務区分 IN ("
	xSql = xSql & "        SELECT 区分 FROM M_勤怠基本勤務区分設定"
	xSql = xSql & "         WHERE 企業CD IN (0, " & vKigyoCode & ") AND 種別 = 0)"
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetTaikinDakoku(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
			Exit Function

		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り→判断処理不要
			vCheckFlg = False
			cfGetTaikinDakoku = True
			Exit Function

		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			'基本情報(社員・勤怠)ﾃﾞｰﾀ取得[前日分]　※出勤データを取得
			xSql = ""
			xSql = xSql & " SELECT 社員CD "
			xSql = xSql & "   FROM B_勤怠F "
			xSql = xSql & "  WHERE 企業CD = " & vKigyoCode
			xSql = xSql & "    AND 社員CD = " & vJugyouinCode
			xSql = xSql & "    AND 年月日 = '" & vDate & "'"
        	xSql = xSql & "    AND 勤務区分 IN ("
	        xSql = xSql & "        SELECT 区分 FROM M_勤怠基本勤務区分設定"
	        xSql = xSql & "         WHERE 企業CD IN (0, " & vKigyoCode & ") AND 種別 = 0)"
			Select Case cfGetSearchData(xSql, xTemp, False)
				Case SQL_NG
				'DBｴﾗｰ
					Call csOutputLogTxt(err.number, "cfGetTaikinDakoku(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
					Exit Function

				Case SQL_DATA_NONE
				'ﾃﾞｰﾀ無し→判断処理不要
					vCheckFlg = False
					cfGetTaikinDakoku = True
					Exit Function

				Case SQL_SUCCESS
				'ﾃﾞｰﾀ有り→判断処理
					'勤務区分が休暇以外で退勤が無いデータを取得
					xSql = ""
					xSql = xSql & " SELECT 社員CD "
					xSql = xSql & "   FROM B_勤怠F "
					xSql = xSql & " LEFT JOIN M_勤怠基本勤務区分設定 "
					xSql = xSql & "     ON (B_勤怠F.企業CD = M_勤怠基本勤務区分設定.企業CD "
					xSql = xSql & "         OR M_勤怠基本勤務区分設定.企業CD = 0) "
					xSql = xSql & "    AND B_勤怠F.勤務区分 = M_勤怠基本勤務区分設定.区分 "
					xSql = xSql & "  WHERE B_勤怠F.企業CD = " & vKigyoCode
					xSql = xSql & "    AND B_勤怠F.社員CD = " & vJugyouinCode
					xSql = xSql & "    AND B_勤怠F.年月日 = '" & vDate & "'"
					xSql = xSql & "    AND ISNULL(B_勤怠F.打刻退勤時間,'') = '' "
					xSql = xSql & "    AND ISNULL(B_勤怠F.退勤時間,'') = '' "
					xSql = xSql & "    AND M_勤怠基本勤務区分設定.種別 = 0"
					Select Case cfGetSearchData(xSql, xTemp, False)
						Case SQL_NG
						'DBｴﾗｰ
							Call csOutputLogTxt(err.number, "cfGetTaikinDakoku(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
							Exit Function

						Case SQL_DATA_NONE
						'ﾃﾞｰﾀ無し
							vCheckFlg = False

						Case SQL_SUCCESS
						'ﾃﾞｰﾀ有り
							vCheckFlg = True
					End Select
			End Select
	End Select

	cfGetTaikinDakoku = True

End Function
%>

<%
Function cfGetJugyouinMaster_Search(ByVal vKigyoCode, ByVal vTenpoCode, ByVal vJugyouinCode, ByVal vDate, ByRef rListCnt, ByRef rListData(), ByRef rNyutenCheckTime)
'************************************************************************
'*  関数名      : Function cfGetJugyouinMaster_Search()
'*  機能概要    : 検索従業員情報の取得処理
'*  引数        : vKigyoCode       : 企業CD
'*              : vTenpoCode       : 店舗CD
'*              : vJugyouinCode    : 従業員CD
'*              : vDate            : 年月日
'*              : rListCnt         : 取得ﾃﾞｰﾀ総数
'*              : rListData        : 取得ﾃﾞｰﾀ
'*              : rNyutenCheckTime : 入店チェック用時刻
'*  戻り値      : SQL_SUCCESS:ﾃﾞｰﾀ有 / SQL_DATA_NONE:ﾃﾞｰﾀ無 / SQL_NG:DBｴﾗｰ
'*  備考        : 
'*  更新履歴    : Rev 12.2.6   新規作成 by 神田
'*              : Rev 14.7.14  打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 by 内田
'*              : Rev 17.9.12  No.16_070 【その他】サーバ負荷とエラー対策(s-9) by 吉村
'*              :              ・基本情報データ取得のVM_社員設定を[VM_社員勤怠基本]に置換
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xData2()
Dim xResult
Dim xIdx
Dim xNyutenFlg
Dim xRestStartFlg	'休憩1～3開始[0:無 1:有]
Dim xRestEndFlg		'休憩1～3終了[0:無 1:有]
Dim xRestExistFlg	'休憩1～3開始、休憩1～3終了のどれかが存在[0:無 1:有]
Const CON_SHAIN_CD    = 0	'社員CD
Const CON_SHAIN_NM    = 1	'氏名
Const CON_S_MARUME    = 2	'出勤時間まるめ分
Const CON_R_MARUME    = 3	'休憩時間まるめ分
Const CON_SHUKKIN     = 4	'出勤時間
Const CON_TAIKIN      = 5	'退勤時間
Const CON_NYUTEN      = 6	'入店時間
Const CON_TAITEN      = 7	'退店時間
Const CON_REST_1S     = 8	'休憩1開始
Const CON_REST_1E     = 9	'休憩1終了
Const CON_REST_2S     = 10	'休憩2開始
Const CON_REST_2E     = 11	'休憩2終了
Const CON_REST_3S     = 12	'休憩3開始
Const CON_REST_3E     = 13	'休憩3終了
Const CON_COUNT_1     = 14	'ｶｳﾝﾄ1
Const CON_COUNT_2     = 15	'ｶｳﾝﾄ2
Const CON_COUNT_3     = 16	'ｶｳﾝﾄ3
Const CON_FLG_SHUKKIN = 17	'出勤ﾌﾗｸﾞ[0:無 1:有]
Const CON_FLG_TAIKIN  = 18	'退勤ﾌﾗｸﾞ[0:無 1:有]
Const CON_FLG_REST_1S = 19	'休憩1開始ﾌﾗｸﾞ[0:無 1:有]
Const CON_FLG_REST_1E = 20	'休憩1終了ﾌﾗｸﾞ[0:無 1:有]
Const CON_FLG_REST_2S = 21	'休憩2開始ﾌﾗｸﾞ[0:無 1:有]
Const CON_FLG_REST_2E = 22	'休憩2終了ﾌﾗｸﾞ[0:無 1:有]
Const CON_FLG_REST_3S = 23	'休憩3開始ﾌﾗｸﾞ[0:無 1:有]
Const CON_FLG_REST_3E = 24	'休憩3終了ﾌﾗｸﾞ[0:無 1:有]
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta
Const CON_T_MARUME    = 25	'退勤時間まるめ分
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end

	'基本情報(社員・勤怠)ﾃﾞｰﾀ取得
	xSql = ""
	xSql = xSql & " SELECT VM_社員設定.社員CD "
	xSql = xSql & "      , VM_社員設定.氏名 "
	xSql = xSql & "      , VM_社員設定.出勤時間まるめ分 "
	xSql = xSql & "      , VM_社員設定.休憩時間まるめ分 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻出勤時間, ''),5) AS 出勤時間 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻退勤時間, ''),5) AS 退勤時間 "
	xSql = xSql & "      , '' AS 入店時間 "
	xSql = xSql & "      , '' AS 退店時間 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻休憩1開始時間, ''),5) AS 休憩1開始 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻休憩1終了時間, ''),5) AS 休憩1終了 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻休憩2開始時間, ''),5) AS 休憩2開始 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻休憩2終了時間, ''),5) AS 休憩2終了 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻休憩3開始時間, ''),5) AS 休憩3開始 "
	xSql = xSql & "      , RIGHT(ISNULL(B_勤怠F.打刻休憩3終了時間, ''),5) AS 休憩3終了 "
	xSql = xSql & "      , ISNULL(B_勤怠F.ｶｳﾝﾄ1, 0) AS ｶｳﾝﾄ1 "
	xSql = xSql & "      , ISNULL(B_勤怠F.ｶｳﾝﾄ2, 0) AS ｶｳﾝﾄ2 "
	xSql = xSql & "      , ISNULL(B_勤怠F.ｶｳﾝﾄ3, 0) AS ｶｳﾝﾄ3 "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻出勤時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.出勤時間, '') <> '' THEN 1 ELSE 0 END AS 出勤ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻退勤時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.退勤時間, '') <> '' THEN 1 ELSE 0 END AS 退勤ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻休憩1開始時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.休憩1開始時間, '') <> '' THEN 1 ELSE 0 END AS 休憩1開始時間ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻休憩1終了時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.休憩1終了時間, '') <> '' THEN 1 ELSE 0 END AS 休憩1終了時間ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻休憩2開始時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.休憩2開始時間, '') <> '' THEN 1 ELSE 0 END AS 休憩2開始時間ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻休憩2終了時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.休憩2終了時間, '') <> '' THEN 1 ELSE 0 END AS 休憩2終了時間ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻休憩3開始時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.休憩3開始時間, '') <> '' THEN 1 ELSE 0 END AS 休憩3開始時間ﾌﾗｸﾞ "
	xSql = xSql & "      , CASE WHEN ISNULL(B_勤怠F.打刻休憩3終了時間, '') <> '' "
	xSql = xSql & "               OR ISNULL(B_勤怠F.休憩3終了時間, '') <> '' THEN 1 ELSE 0 END AS 休憩3終了時間ﾌﾗｸﾞ "
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta
	xSql = xSql & "      , VM_社員設定.退勤時間まるめ分 "
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end
	xSql = xSql & "   FROM ( "
	xSql = xSql & "        SELECT DISTINCT VM_社員設定.* "
	xSql = xSql & "          FROM [VM_社員勤怠基本] AS VM_社員設定 "
	xSql = xSql & "          LEFT JOIN M_従業員別応援先店舗 "
	xSql = xSql & "            ON VM_社員設定.企業CD = M_従業員別応援先店舗.企業CD "
	xSql = xSql & "           AND VM_社員設定.社員CD = M_従業員別応援先店舗.社員CD "
	xSql = xSql & "         WHERE VM_社員設定.企業CD = " & vKigyoCode
	xSql = xSql & "           AND VM_社員設定.社員CD = " & vJugyouinCode
	xSql = xSql & "           AND VM_社員設定.入社年月日 <= '" & DateAdd("d", 7, vDate) & "'"
	xSql = xSql & "           AND (  VM_社員設定.退社年月日 >= '" & DateAdd("d", -7, vDate) & "'"
	xSql = xSql & "               OR VM_社員設定.退社年月日 = '' ) "
	xSql = xSql & "           AND (  CASE WHEN VM_社員設定.新店舗開始日 > '" & vDate & "'"
	xSql = xSql & "                       THEN VM_社員設定.店舗CD "
	xSql = xSql & "                       ELSE VM_社員設定.新店舗CD "
	xSql = xSql & "                  END = " & vTenpoCode
	xSql = xSql & "               OR (    VM_社員設定.応援区分 = 1 "
	xSql = xSql & "                   AND CASE WHEN M_従業員別応援先店舗.応援先店舗CD IS NOT NULL "
	xSql = xSql & "                            THEN M_従業員別応援先店舗.応援先店舗CD "
	xSql = xSql & "                            ELSE " & vTenpoCode
	xSql = xSql & "                       END "
	xSql = xSql & "                       IN (" & vTenpoCode & ")"
	xSql = xSql & "                  )"
	xSql = xSql & "               ) "
	xSql = xSql & "        ) VM_社員設定 "
	xSql = xSql & "   LEFT JOIN (SELECT * "
	xSql = xSql & "                FROM B_勤怠F "
	xSql = xSql & "               WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "                 AND 年月日 = '" & vDate & "'"
	xSql = xSql & "                 AND 社員CD = " & vJugyouinCode & ") B_勤怠F "
	xSql = xSql & "     ON VM_社員設定.企業CD = B_勤怠F.企業CD "
	xSql = xSql & "    AND VM_社員設定.社員CD = B_勤怠F.社員CD "

	xResult = cfMkArraySearchData(xSql, rListCnt, xData, False)

	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetJugyouinMaster_Search(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
			cfGetJugyouinMaster_Search = xResult
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetJugyouinMaster_Search = xResult
			Exit Function
	End Select

	rListData(G_CON_J_SEARCH_CODE ,0)         = xData(CON_SHAIN_CD ,0)	'社員CD
	rListData(G_CON_J_SEARCH_NAME ,0)         = xData(CON_SHAIN_NM ,0)	'氏名
	rListData(G_CON_J_SEARCH_S_MARUME ,0)     = xData(CON_S_MARUME ,0)	'出勤まるめ分
	rListData(G_CON_J_SEARCH_R_MARUME_FUN ,0) = xData(CON_R_MARUME ,0)	'休憩まるめ分
	rListData(G_CON_J_SEARCH_SHUKKIN ,0)      = xData(CON_SHUKKIN ,0)	'出勤時間
	rListData(G_CON_J_SEARCH_TAIKIN ,0)       = xData(CON_TAIKIN ,0)	'退勤時間
	rListData(G_CON_J_SEARCH_NYUTTEN ,0)      = xData(CON_NYUTEN ,0)	'入店時間
	rListData(G_CON_J_SEARCH_TAITEN ,0)       = xData(CON_TAITEN ,0)	'退店時間
	rListData(G_CON_J_SEARCH_REST_1_S ,0)     = xData(CON_REST_1S ,0)	'休憩1開始時間
	rListData(G_CON_J_SEARCH_REST_1_E ,0)     = xData(CON_REST_1E ,0)	'休憩1終了時間
	rListData(G_CON_J_SEARCH_REST_2_S ,0)     = xData(CON_REST_2S ,0)	'休憩2開始時間
	rListData(G_CON_J_SEARCH_REST_2_E ,0)     = xData(CON_REST_2E ,0)	'休憩2終了時間
	rListData(G_CON_J_SEARCH_REST_3_S ,0)     = xData(CON_REST_3S ,0)	'休憩3開始時間
	rListData(G_CON_J_SEARCH_REST_3_E ,0)     = xData(CON_REST_3E ,0)	'休憩3終了時間
	rListData(G_CON_J_SEARCH_COUNT_1 ,0)      = xData(CON_COUNT_1 ,0)	'ｶｳﾝﾄ1
	rListData(G_CON_J_SEARCH_COUNT_2 ,0)      = xData(CON_COUNT_2 ,0)	'ｶｳﾝﾄ2
	rListData(G_CON_J_SEARCH_COUNT_3 ,0)      = xData(CON_COUNT_3 ,0)	'ｶｳﾝﾄ3
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 sta
	rListData(G_CON_J_SEARCH_T_MARUME ,0)     = xData(CON_T_MARUME ,0)	'退勤まるめ分
'Rev 14.7.14 打刻端数処理の個別化、出勤(予定)者一覧表示内容変更対応 end

	'入店・退店情報取得
	xSql = ""
	xSql = xSql & " SELECT M_社員.社員CD "
	xSql = xSql & "      , ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.年月日,'') AS 年月日 "
	xSql = xSql & "      , ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時,'') AS 打刻日時 "
	xSql = xSql & "      , ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻区分,0) AS 打刻区分 "
	xSql = xSql & "      , ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.まるめ時刻,'') AS まるめ時刻 "
	xSql = xSql & "      , ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.ｶｳﾝﾄ数,0) AS ｶｳﾝﾄ数 "
	xSql = xSql & "      , SUBSTRING(ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時,''),12,5) AS 打刻時刻 "
	xSql = xSql & "      , ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.入力店舗CD,0) AS 入力店舗CD "
	xSql = xSql & "      , ISNULL(B_ﾀｲﾑﾚｺｰﾀﾞｰF.処理ｽﾃｰﾀｽ,0) AS 処理ｽﾃｰﾀｽ "
	xSql = xSql & "   FROM M_社員 "
	xSql = xSql & "   LEFT JOIN (SELECT * "
	xSql = xSql & "                FROM B_ﾀｲﾑﾚｺｰﾀﾞｰF "
	xSql = xSql & "               WHERE 企業CD = " & vKigyoCode
	xSql = xSql & "                 AND 年月日 = '" & vDate & "' ) B_ﾀｲﾑﾚｺｰﾀﾞｰF "
	xSql = xSql & "     ON M_社員.企業CD = B_ﾀｲﾑﾚｺｰﾀﾞｰF.企業CD "
	xSql = xSql & "    AND M_社員.社員CD = B_ﾀｲﾑﾚｺｰﾀﾞｰF.社員CD "
	xSql = xSql & "  WHERE M_社員.企業CD = " & vKigyoCode
	xSql = xSql & "    AND M_社員.社員CD = " & vJugyouinCode
	xSql = xSql & "  ORDER BY B_ﾀｲﾑﾚｺｰﾀﾞｰF.打刻日時 DESC "
	xResult = cfMkArraySearchData(xSql, xCnt, xData2, False)

	Select Case xResult
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "cfGetJugyouinMaster_Search(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
			cfGetJugyouinMaster_Search = xResult
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			cfGetJugyouinMaster_Search = xResult
			Exit Function
	End Select


	'配列セット
	xNyutenFlg = False
	For xIdx = 0 To Ubound(xData2, 2)
		'直近のデータが他店舗の場合、入店・退店はリセットされる
		If CStr(xData2(7, 0)) <> CStr(vTenpoCode) Then
			Exit For
		End If
		
		'入店・退店のセット
		If CInt(xData2(3, xIdx)) = G_CON_TB_DAKOKU_KUBUN_SHUTEN _
		   And CStr(rListData(G_CON_J_SEARCH_TAITEN,0)) = "" _
		   And xNyutenFlg = False _
		   And CStr(xData2(8, xIdx)) <> "1" Then
			rListData(G_CON_J_SEARCH_TAITEN, 0) = xData2(6, xIdx)
		End If
		If CInt(xData2(3, xIdx)) = G_CON_TB_DAKOKU_KUBUN_NYUTEN _
		   And CStr(rListData(G_CON_J_SEARCH_NYUTTEN,0)) = "" _
		   And CStr(xData2(8, xIdx)) <> "1" Then
			rListData(G_CON_J_SEARCH_NYUTTEN, 0) = xData2(6, xIdx)
			rNyutenCheckTime = Left(xData2(2, xIdx), 10) & " " & xData2(4, xIdx)
			xNyutenFlg = True
		End If
	Next
	If CStr(rListData(G_CON_J_SEARCH_TAITEN, 0)) <> "" And CStr(rListData(G_CON_J_SEARCH_NYUTTEN, 0)) <> "" Then
		'入店時間・退店時間両方とも入力されている場合
		rListData(G_CON_J_SEARCH_NYUTTEN, 0) = ""
		rListData(G_CON_J_SEARCH_TAITEN, 0) = ""
		rNyutenCheckTime = ""
	End If

	'カウントのセット
	If CInt(rListData(G_CON_J_SEARCH_COUNT_1, 0)) = 0 Then
		rListData(G_CON_J_SEARCH_COUNT_1, 0) = ""
	End If
	If CInt(rListData(G_CON_J_SEARCH_COUNT_2, 0)) = 0 Then
		rListData(G_CON_J_SEARCH_COUNT_2, 0) = ""
	End If
	If CInt(rListData(G_CON_J_SEARCH_COUNT_3, 0)) = 0 Then
		rListData(G_CON_J_SEARCH_COUNT_3, 0) = ""
	End If


	'休憩開始・休憩終了のフラグセット
	'①休憩1～3開始[0:無 1:有]
	If CStr(xData(CON_FLG_REST_1S ,0)) = "1" _
	   And _
	   CStr(xData(CON_FLG_REST_2S ,0)) = "1" _
	   And _
	   CStr(xData(CON_FLG_REST_3S ,0)) = "1" Then
		xRestStartFlg = 1
	Else
		xRestStartFlg = 0
	End If
	'②休憩1～3終了[0:無 1:有]
	If CStr(xData(CON_FLG_REST_3E ,0)) = "1" Then
		xRestEndFlg = 1
	Else
		xRestEndFlg = 0
	End If
	'③休憩1～3開始、休憩1～3終了のどれかが存在[0:無 1:有]
	If CStr(xData(CON_FLG_REST_1S ,0)) = "1" _
	   Or _
	   CStr(xData(CON_FLG_REST_2S ,0)) = "1" _
	   Or _
	   CStr(xData(CON_FLG_REST_3S ,0)) = "1" _
	   Or _
	   CStr(xData(CON_FLG_REST_1E ,0)) = "1" _
	   Or _
	   CStr(xData(CON_FLG_REST_2E ,0)) = "1" _
	   Or _
	   CStr(xData(CON_FLG_REST_3E ,0)) = "1" Then
		xRestExistFlg = 1
	Else
		xRestExistFlg = 0
	End If

	'ボタンdisabled制御のセット
	'○出勤
	If CStr(xData(CON_FLG_SHUKKIN ,0)) = "1" _
	   Or _
	   CStr(xData(CON_FLG_TAIKIN ,0)) = "1" _
	   Or _
	   CStr(xRestExistFlg) = "1" Then
		rListData(G_CON_J_SEARCH_SHUKKIN_BTN, 0) = "disabled"
	End If
	'○退勤
	If CStr(xData(CON_FLG_TAIKIN ,0)) = "1" Then
		rListData(G_CON_J_SEARCH_TAIKIN_BTN, 0) = "disabled"
	End If
	'○入店
	If CStr(xData(CON_FLG_TAIKIN ,0)) = "1" _
	   Or _
	   CStr(xRestStartFlg) = "1" Or CStr(xRestEndFlg) = "1" Then
		rListData(G_CON_J_SEARCH_NYUTTEN_BTN, 0) = "disabled"
	End If
	'○退店
	If CStr(xData(CON_FLG_TAIKIN ,0)) = "1" Then
		rListData(G_CON_J_SEARCH_TAITEN_BTN, 0) = "disabled"
	End If
	'○休憩開始
	If CStr(xRestStartFlg) = "1" _
	   Or _
	   CStr(xData(CON_FLG_TAIKIN ,0)) = "1" Then
		rListData(G_CON_J_SEARCH_REST_S_BTN, 0) = "disabled"
	End If
	'○休憩終了
	If CStr(xRestEndFlg) = "1" _
	   Or _
	   CStr(xData(CON_FLG_TAIKIN ,0)) = "1" Then
		rListData(G_CON_J_SEARCH_REST_E_BTN, 0) = "disabled"
	End If


	cfGetJugyouinMaster_Search = xResult

End Function
%>

<%
Function cfGetMarumeDay(ByVal vKigyoCode, ByVal vTenpoCode, _
                            ByVal vDakokuTime, ByVal vMarumeTime, ByVal vDakokuKubun, ByRef rDate)
'************************************************************************
'*  関数名　　: Function cfGetMarumeDay()
'*  機能概要　: 出勤時刻まるめによるの本日取得処理
'*  引数　　　: vKigyoCode    : 企業CD
'*  　　　　　: vTenpoCode    : 店舗CD
'*  　　　　　: vDakokuTime   : 打刻日時
'*  　　　　　: vMarumeTime   : まるめ時刻
'*  　　　　　: vDakokuKubun  : 打刻区分
'*  　　　　　: rDate         : 年月日		
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 13.12.27 新規作成 by tamura
'************************************************************************
Dim xSql
Dim xCnt
Dim xTemp()
Dim xResult
Dim xDayKirikaeTime		'日付切替時刻
Dim xSyukkinMarumeTani	'出勤まるめ時間(分)
Dim xMarumeTime			'まるめ時間
Dim rFcKigyoCd			'M_勤怠基本の企業CD
Dim xTaisyoTime			'対象日時(打刻時間 or サーバー時間)
Dim xTempDakokuTime		'打刻時間(hh:mm)
Dim xTempHour
Dim xTempMinute
Dim xHikakuMarumeTime
Dim xHikakuDayKirikaeTime
Dim xFcKubun

	cfGetMarumeDay = False

		'勤怠マスタ取得用企業CDを取得
		If Not cfSetFcKigyoCode(vKigyoCode, vTenpoCode, xFcKubun, rFcKigyoCd) Then
			'DBｴﾗｰ
			Exit Function
		End If
		
		'日付切替時刻、出勤時間取得
		xSql = ""
		xSql = xSql & " SELECT 日付切替時刻,出勤時間,休憩時間まるめ区分,休憩時間 "
		xSql = xSql & "   FROM M_勤怠基本 "
		xSql = xSql & "  WHERE 企業CD = " & rFcKigyoCd
		Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
			Case SQL_NG
			'DBｴﾗｰ
				Call csOutputLogTxt(err.number, "cfGetMarumeDay(vbs_getdata.asp):" & err.Description & "【SQL】" & xSql, "Error", "timerecorder")
				Exit Function
			Case SQL_DATA_NONE
			'ﾃﾞｰﾀ無し
				Exit Function
		End Select
		
		xDayKirikaeTime    = xTemp(0,0)
		
		if vDakokuTime = "" then
			'サーバー日付を取得
			If Not csGetServerDate(xTaisyoTime) Then
				cfGetMarumeDay = SQL_NG
				Exit Function
			End If
		else
			xTaisyoTime = vDakokuTime
		end if
		
		'比較時刻調整
		xTempDakokuTime = mid(xTaisyoTime,12,5)	'打刻時刻(hh:mm)
		
		if vMarumeTime = "" then
		
		'まるめ時刻がない場合は、取得
			xSyukkinMarumeTani = xTemp(1,0)
			
			if vDakokuKubun <> "" then
				select case cint(vDakokuKubun)
					case G_CON_TB_DAKOKU_KUBUN_SHUKKIN,G_CON_TB_DAKOKU_KUBUN_NYUTEN,G_CON_TB_DAKOKU_KUBUN_REST_END
						'切上処理
						xMarumeTime = afRoundTime(xTempDakokuTime,xTemp(1,0),0)
					case G_CON_TB_DAKOKU_KUBUN_TAIKIN,G_CON_TB_DAKOKU_KUBUN_SHUTEN,G_CON_TB_DAKOKU_KUBUN_REST_START,G_CON_TB_DAKOKU_KUBUN_REST_MINUTE
						'切捨処理
						xMarumeTime = afRoundTime(xTempDakokuTime,xTemp(1,0),1)
				end select
			else
				'切上処理
				xMarumeTime = afRoundTime(xTempDakokuTime,xTemp(1,0),0)
			end if
		else
			xMarumeTime = vMarumeTime
		end if
		
		
		if Cstr(xTempDakokuTime) > Trim(Cstr(xMarumeTime)) then
			xTempHour = left(xMarumeTime,2)
			xTempHour = cint(xTempHour) + 24
			xTempHour = right("00" & xTempHour,2)
			xTempMinute = right(xMarumeTime,2)
			xHikakuMarumeTime = xTempHour & ":" & xTempMinute
		else
			xHikakuMarumeTime = xMarumeTime
		end if
			
		if Cstr(xTempDakokuTime) > Trim(Cstr(xDayKirikaeTime)) then
			xTempHour = left(xDayKirikaeTime,2)
			xTempHour = cint(xTempHour) + 24
			xTempHour = right("00" & xTempHour,2)
			xTempMinute = right(xDayKirikaeTime,2)
			xHikakuDayKirikaeTime =  xTempHour & ":" & xTempMinute
		else
			xHikakuDayKirikaeTime = xDayKirikaeTime
		end if
		
		'打刻時刻＜日付切替時刻＜＝まるめ時刻の場合のみ
		if (xTempDakokuTime < xHikakuDayKirikaeTime) and (xHikakuDayKirikaeTime <= xHikakuMarumeTime) then
			'年月日設定 +1日設定
			rDate = DateAdd("d", 1, rDate)
		end if

	cfGetMarumeDay = True

End Function

Function afRoundTime(ByVal vTime, ByVal vRoundTime, ByVal vRoundFlag)
'************************************************************************
'*  関数名　　: Function afRoundTime()
'*  機能概要　: 出勤時刻まるめによるの本日取得処理
'*  引数　　　: vTime         : まるめ日時
'*  　　　　　: vRoundTime    : まるめ単位
'*  　　　　　: vDakokuKubun  : まるめフラグ[0:切り上げ,1:切り捨て]
'*  戻り値　　: まるめ時刻
'*  備考　　　: 
'*  更新履歴　: Rev 13.12.27 新規作成 by tamura
'************************************************************************
Dim xTempHour
Dim xTempMinute
Dim xTempSu

        If vTime = "" Then
            afRoundTime = ""
        End If

		xTempHour = left(vTime,2)
		xTempMinute = right(vTime,2)
		xTempSu = ccur(xTempMinute) / ccur(vRoundTime)
		
		if vRoundFlag = 1 then
			'切捨処理
			xTempMinute = cint(vRoundTime) * fix(xTempSu)
		else
			if fix(xTempSu) = xTempSu then
				xTempMinute = cint(vRoundTime) * xTempSu
			else
			'切上処理
				xTempMinute = cint(vRoundTime) * (fix(xTempSu) + 1)
			end if				
		end if
		if (xTempMinute = 60) then
			xTempHour = xTempHour + 1
			xTempMinute = 0
			if xTempHour = 24 then
				xTempHour = 0
			end if
		end if
		
	afRoundTime = right("00" & xTempHour,2) & ":" & right("00" & xTempMinute,2)

End Function
%>