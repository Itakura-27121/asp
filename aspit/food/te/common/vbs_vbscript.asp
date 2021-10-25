<!-- vbs_vbscript.asp -->
<%
'************************************************************************
'*	ファイル名　: vbs_vbscript.asp
'*  機能概要　　: シフト系共通関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.8.8  新規作成 by 神田
'*  更新履歴　　: Rev 12.9.14 E_勤怠F.残業時間を追加 by 神田
'*			　　: Rev 12.10.11 E_月給人件費Fの作成条件を変更 by 高木
'*				: Rev 13.3.13 人件費対応（E_人員配置Fへの項目名追加対応） by 吉村
'*              : Rev 21.7.28  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'************************************************************************
%>
<!-- Rev 21.7.28 -->
<%
Function cfUpdateKintaiJinkenhi(ByVal vSessionId, ByVal vCreateDate, ByVal vUserId, ByVal vKigyoCode, ByVal vDateFrom, ByVal vDateTo)
'************************************************************************
'*  関数名　　: Function cfUpdateKintaiJinkenhi()
'*  機能概要　: 人件費計算処理(シフト入力・週間シフト入力の共通関数)
'*  引数　　　: vSessionId  : ワーク作成SESSIONID
'*  　　　　　: vCreateDate : ワーク作成日時
'*  　　　　　: vUserId     : ユーザID
'*  　　　　　: vKigyoCode  : 企業CD
'*  　　　　　: vDateFrom   : 日付From
'*  　　　　　: vDateTo     : 日付To
'*  戻り値　　: SQL_NG : DBエラー
'*  　　　　　: G_CON_TB_RETURN_VAL_DB_ERROR      : DBエラー
'*  　　　　　: G_CON_TB_RETURN_VAL_OTHER_ERROR   : その他エラー
'*  　　　　　: G_CON_TB_RETURN_VAL_SHIFT_OVERLAP : シフト重複
'*  　　　　　: G_CON_TB_RETURN_VAL_NODATA        : 対象データ無し
'*  　　　　　: G_CON_TB_RETURN_VAL_SUCCESS       : 処理正常終了
'*  備考　　　: 使用する際は、"../../tb/common/include.asp"をINCLUDEすること
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xJinkenhiArray()
Dim xRow
Dim xResult

	cfUpdateKintaiJinkenhi = SQL_NG

	'●●人件費の計算【tb/common共通関数を用いる】●●※対象範囲全てを登録しておく
	'①単価時間設定をﾜｰｸに登録
	If Not cfKintaiCommon_RegistTankaSettingWork(vSessionId, vCreateDate, vKigyoCode, "", vDateFrom, vDateTo, False) Then
		'ｴﾗｰ
		Exit Function
	End If

	'②ﾜｰｸﾃﾞｰﾀを取得(ﾙｰﾌﾟ用)
	xSql = ""
	xSql = xSql & " SELECT 企業CD,社員CD,年月日 "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "' "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "' "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 <> '' "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.対象ﾌﾗｸﾞ = 1 "
	xSql = xSql & "  GROUP BY 企業CD,社員CD,年月日 "
	Select Case cfMkArraySearchData(xSql, xCnt, xJinkenhiArray, False)
		Case SQL_NG
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "cfUpdateKintaiJinkenhi(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			'処理正常として、処理を終了する
			cfUpdateKintaiJinkenhi = G_CON_TB_RETURN_VAL_SUCCESS
			Exit Function
	End Select

	'③人件費を計算
	For xRow = 0 To Ubound(xJinkenhiArray,2)
		xResult = cfKintaiDataUpdate(G_CON_TB_PROC_FLAG_SHIFT, vSessionId, vCreateDate, vUserId, _
		                             xJinkenhiArray(0,xRow), xJinkenhiArray(1,xRow), xJinkenhiArray(2,xRow), _
		                             "","","","","", False)
		Select Case xResult
			Case G_CON_TB_RETURN_VAL_DB_ERROR, G_CON_TB_RETURN_VAL_OTHER_ERROR
			'DBｴﾗｰ・その他ｴﾗｰ
				cfUpdateKintaiJinkenhi = xResult
				Exit Function
			
			Case G_CON_TB_RETURN_VAL_SHIFT_OVERLAP
			'ｼﾌﾄ重複
				cfUpdateKintaiJinkenhi = xResult
				Exit Function
			
			Case G_CON_TB_RETURN_VAL_NODATA
			'対象ﾃﾞｰﾀ無し
			Case G_CON_TB_RETURN_VAL_SUCCESS
			'処理成功
		End Select
	Next


	cfUpdateKintaiJinkenhi = xResult

End Function
%>

<%
Function cfKoushinJininhaichiFromWork(ByVal vSessionId, ByVal vCreateDate)
'************************************************************************
'*  関数名　　: Function cfKoushinJininhaichiFromWork()
'*  機能概要　: ﾜｰｸ(WE_ｼﾌﾄﾃﾞｰﾀ更新F)からE_人員配置Fの更新処理
'*  引数　　　: vSessionId  : ワーク作成SESSIONID
'*  　　　　　: vCreateDate : ワーク作成日時
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*			　: Rev 13.3.13 人件費対応（E_人員配置Fへの項目名追加対応） by 吉村
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Dim xIdx
Const CON_KIGYO = 0
Const CON_SHAIN = 1
Const CON_DATE  = 2

On Error Resume Next

	cfKoushinJininhaichiFromWork = False

	'削除するデータを取得
	xSql = ""
	'  登録されているデータ
	xSql = xSql & " SELECT "
	xSql = xSql & " 企業CD "
	xSql = xSql & ",社員CD "
	xSql = xSql & ",年月日 "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND 作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "  GROUP BY 企業CD "
	xSql = xSql & "          ,社員CD "
	xSql = xSql & "          ,年月日 "
	Select Case cfMkArraySearchData(xSql,xCount,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfKoushinJininhaichiFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			cfKoushinJininhaichiFromWork = True
			Exit Function
		Case SQL_SUCCESS
    End Select


	'データ削除(E_人員配置F)
	For xIdx = 0 To Ubound(xData,2)
		xSql = ""
		xSql = xSql & " DELETE FROM E_人員配置F "
		xSql = xSql & "  WHERE 企業CD = " & xData(CON_KIGYO,xIdx)
		xSql = xSql & "    AND 社員CD = " & xData(CON_SHAIN,xIdx)
		xSql = xSql & "    AND 年月日 = '" & xData(CON_DATE,xIdx) & "'"
		'SQL実行
		objConn.EXECUTE xSql
		If err<>0 Then
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "cfKoushinJininhaichiFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		End If
	Next

	'データ登録(E_人員配置F)
	xSql = ""
	xSql = xSql & " INSERT INTO [E_人員配置F] ([企業CD],[社員CD],[年月日],[店舗CD],[部署CD],[勤務区分],[出勤時間],[退勤時間],[労働時間],[人件費],[ﾕｰｻﾞID],[更新日付]) "
	xSql = xSql & " SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分 "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.退勤時間 "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.労働時間 "
	xSql = xSql & "       ,WE_ｼﾌﾄﾃﾞｰﾀ更新F.人件費 "
	xSql = xSql & "       ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID "
	xSql = xSql & "       ,'" & cfSetDatetime() & "' AS 更新日付 "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "    AND ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分,2) <> 2 "	
	'SQL実行
	objConn.EXECUTE xSql
	If err<>0 Then
	'ｴﾗｰ処理
		Call csOutputLogTxt(err.number, "cfKoushinJininhaichiFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End If


	cfKoushinJininhaichiFromWork = True

End Function
%>

<%
Function cfKoushinEKintaiFileFromWork(ByVal vSessionId, ByVal vCreateDate)
'************************************************************************
'*  関数名　　: Function cfKoushinEKintaiFileFromWork()
'*  機能概要　: ﾜｰｸからの更新処理(E_勤怠F・E_応援F)
'*  引数　　　: vSessionId  : ワーク作成SESSIONID
'*  　　　　　: vCreateDate : ワーク作成日時
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  更新履歴　: Rev 12.9.14  E_勤怠F.残業時間を追加 by 神田
'************************************************************************
Dim xIdx
Dim xRow
Dim xSql
Dim xCount
Dim xData()
Const CON_KIGYO   = 0	'企業CD
Const CON_M_TENPO = 1	'所属店舗CD
Const CON_M_BUSHO = 2	'所属部署CD
Const CON_TENPO   = 3	'店舗CD
Const CON_BUSHO   = 4	'部署CD
Const CON_SHAIN   = 5	'社員CD
Const CON_DATE    = 6	'年月日
Const CON_KINMU   = 7	'勤務区分
Const CON_SHUKKIN = 8	'出勤時間
Const CON_TAIKIN  = 9	'退勤時間
Const CON_COUNT   = 10	'ｼﾌﾄ件数
Const CON_KIHON_H = 11	'基本勤務時間
Dim xKintaiData()	'勤怠登録ﾃﾞｰﾀ配列
Const CON_K_KIGYO = 0	'企業CD
Const CON_K_SHAIN = 1	'社員CD
Const CON_K_DATE  = 2	'年月日
Const CON_K_TENPO = 3	'店舗CD
Const CON_K_BUSHO = 4	'部署CD
Const CON_K_KINMU = 5	'勤務区分
Const CON_K_SHUKKIN = 6	'出勤時間
Const CON_K_TAIKIN  = 7	'退勤時間
Const CON_K_REST1_S = 8	'休憩1開始時間
Const CON_K_REST1_E = 9	'休憩1終了時間
Const CON_K_REST2_S = 10'休憩2開始時間
Const CON_K_REST2_E = 11'休憩2終了時間
Const CON_K_REST3_S = 12'休憩3開始時間
Const CON_K_REST3_E = 13'休憩3終了時間
Const CON_K_OUEN_FLG= 14'応援ﾌﾗｸﾞ[0:勤怠 / 1:応援]
Const CON_K_KIHON_H = 15'基本勤務時間
Const CON_K_MAX_IDX = 15
Dim xOuenData()		'応援登録ﾃﾞｰﾀ配列
Const CON_O_KIGYO = 0	'企業CD
Const CON_O_SHAIN = 1	'社員CD
Const CON_O_DATE  = 2	'年月日
Const CON_O_TENPO = 3	'店舗CD
Const CON_O_BUSHO = 4	'部署CD
Const CON_O_START = 5	'応援開始時間
Const CON_O_END   = 6	'応援終了時間
Const CON_O_MAX_IDX = 6
Dim xBackShainCd	'前回社員CD
Dim xBackDate		'前回年月日
Dim xKintaiCount	'
Dim xShainStartRow	'
Dim xShainIdx
Dim xShukkin		'出勤時間
Dim xTaikin			'退勤時間
Dim Rest1_Start		'休憩1開始時間
Dim Rest1_End		'休憩1終了時間
Dim Rest2_Start		'休憩2開始時間
Dim Rest2_End		'休憩2終了時間
Dim Rest3_Start		'休憩3開始時間
Dim Rest3_End		'休憩3終了時間
Dim xRestMaxFlg		'休憩時間ﾌﾗｸﾞ[True:休憩4つ以上 / False:休憩3つ以下]
Dim xRoudouTime		'実労働時間
Dim xAllRestTime	'全休憩時間
Dim xZangyouTime	'残業時間

On Error Resume Next

	cfKoushinEKintaiFileFromWork = False

	'●●更新するデータを取得●●
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & " WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属店舗CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.所属部署CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.部署CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & ",WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分,2) AS 勤務区分 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,'') AS 出勤時間 "
	xSql = xSql & ",ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.退勤時間,'') AS 退勤時間 "
	xSql = xSql & ",ISNULL(WE_出勤.ｼﾌﾄ件数,0) AS ｼﾌﾄ件数"
	xSql = xSql & "      , CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN "
	xSql = xSql & "                       基本勤務時間7 "
	xSql = xSql & "             ELSE CASE WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 1 THEN 基本勤務時間0 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 2 THEN 基本勤務時間1 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 3 THEN 基本勤務時間2 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 4 THEN 基本勤務時間3 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 5 THEN 基本勤務時間4 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 6 THEN 基本勤務時間5 "
	xSql = xSql & "                       WHEN DATEPART(weekday, WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日) = 7 THEN 基本勤務時間6 "
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS 基本勤務時間 "
	xSql = xSql & "   FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	'JOIN(ｼﾌﾄ件数取得)
	xSql = xSql & "   LEFT JOIN ( SELECT SESSIONID "
	xSql = xSql & "                    , 作成日時 "
	xSql = xSql & "                    , 企業CD "
	xSql = xSql & "                    , 社員CD "
	xSql = xSql & "                    , 年月日 "
	xSql = xSql & "                    , COUNT(社員CD) AS ｼﾌﾄ件数 "
	xSql = xSql & "                 FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "                WHERE SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "                  AND 作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "                  AND ISNULL(出勤時間,'') <> '' "
	xSql = xSql & "                GROUP BY SESSIONID "
	xSql = xSql & "                       , 作成日時 "
	xSql = xSql & "                       , 企業CD "
	xSql = xSql & "                       , 社員CD "
	xSql = xSql & "                       , 年月日 "
	xSql = xSql & "             ) WE_出勤 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = WE_出勤.SESSIONID "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = WE_出勤.作成日時 "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = WE_出勤.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = WE_出勤.社員CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = WE_出勤.年月日 "
	'JOIN(社員ﾏｽﾀ)
	xSql = xSql & "   LEFT JOIN M_社員 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD "
	'JOIN(祝祭日ﾏｽﾀ)
	xSql = xSql & "   LEFT JOIN M_祝祭日 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 = M_祝祭日.年月日 "
	'JOIN(VM_店舗別勤怠設定)
	xSql = xSql & "   LEFT JOIN VM_店舗別勤怠設定 "
	xSql = xSql & "     ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.店舗CD = VM_店舗別勤怠設定.店舗CD "
	'WHERE
	xSql = xSql & "  WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時 = '" & vCreateDate & "'"
	'ORDER BY
	xSql = xSql & "  ORDER BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "         , WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & "         , WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "         , CASE WHEN ISNULL(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,'') = '' THEN '' "
	xSql = xSql & "                ELSE CASE WHEN WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 < VM_店舗別勤怠設定.開始時間 "
	xSql = xSql & "                          THEN CONVERT(varchar,CONVERT(int,LEFT(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,2)) + 24) + RIGHT(WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間,3) "
	xSql = xSql & "                          ELSE WE_ｼﾌﾄﾃﾞｰﾀ更新F.出勤時間 "
	xSql = xSql & "                     END "
	xSql = xSql & "           END "
	Select Case cfMkArraySearchData(xSql,xCount,xData,False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "cfKoushinEKintaiFileFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			cfKoushinEKintaiFileFromWork = True
			Exit Function
		Case SQL_SUCCESS
    End Select

	'●●登録用データ配列のセット●●
	xBackShainCd = 0
	xBackDate    = ""
	xKintaiCount = 0
	For xIdx = 0 To Ubound(xData,2)
		If CLng(xData(CON_SHAIN,xIdx)) <> xBackShainCd _
		   Or _
		   CStr(xData(CON_DATE,xIdx)) <> xBackDate Then
			'社員・年月日でﾌﾞﾚｲｸ→値の初期化
			xKintaiCount   = 0
			xShainStartRow = cfArrayCount(xKintaiData,2)
			xShukkin       = ""
			xTaikin        = ""
			Rest1_Start    = ""
			Rest1_End      = ""
			Rest2_Start    = ""
			Rest2_End      = ""
			Rest3_Start    = ""
			Rest3_End      = ""
			xRestMaxFlg    = False
		End If

		If CStr(xData(CON_SHUKKIN,xIdx)) <> "" Then
		'** 出勤している **
			'①カウントセット
			xKintaiCount = xKintaiCount + 1

			'②出勤時間のセット
			If CInt(xKintaiCount) = 1 Then
				xShukkin = xData(CON_SHUKKIN,xIdx)
			End If

			'③休憩時間のセット
			If xKintaiCount > 1 Then
				'シフト件数が2件以上
				If CStr(xData(CON_TAIKIN,xIdx-1)) = CStr(xData(CON_SHUKKIN,xIdx)) Then
					'前回退勤時間 = 今回出勤時間
					'休憩無し
				Else
					'前回退勤時間 <> 今回出勤時間
					'休憩有り
					If CStr(Rest1_Start) = "" Then
						'休憩1のセット
						Rest1_Start = xData(CON_TAIKIN,xIdx-1)
						Rest1_End   = xData(CON_SHUKKIN,xIdx)
					Else
						If CStr(Rest2_Start) = "" Then
							'休憩2のセット
							Rest2_Start = xData(CON_TAIKIN,xIdx-1)
							Rest2_End   = xData(CON_SHUKKIN,xIdx)
						Else
							If CStr(Rest3_Start) = "" Then
								'休憩3のセット
								Rest3_Start = xData(CON_TAIKIN,xIdx-1)
								Rest3_End   = xData(CON_SHUKKIN,xIdx)
							Else
								'休憩が4以上
								xRestMaxFlg = True
							End If
						End If
					End If
				End If
			End If

			'④退勤時間のセット
			If CInt(xData(CON_COUNT,xIdx)) = xKintaiCount Then
				xTaikin = xData(CON_TAIKIN,xIdx)
			End If

			'⑤応援データのセット
			If CLng(xData(CON_M_TENPO,xIdx)) <> CLng(xData(CON_TENPO,xIdx)) _
			   Or _
			   CLng(xData(CON_M_BUSHO,xIdx)) <> CLng(xData(CON_BUSHO,xIdx)) Then
				xRow = cfArrayCount(xKintaiData,2)
				ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
				xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)	'企業CD
				xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)	'社員CD
				xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)		'年月日
				xKintaiData(CON_K_TENPO,xRow)    = xData(CON_TENPO,xIdx)	'店舗CD
				xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_BUSHO,xIdx)	'部署CD
				xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)	'勤務区分
				xKintaiData(CON_K_SHUKKIN,xRow)  = xData(CON_SHUKKIN,xIdx)	'応援開始時間
				xKintaiData(CON_K_TAIKIN,xRow)   = xData(CON_TAIKIN,xIdx)	'応援終了時間
				xKintaiData(CON_K_REST1_S,xRow)  = ""	'休憩1開始時間
				xKintaiData(CON_K_REST1_E,xRow)  = ""	'休憩1終了時間
				xKintaiData(CON_K_REST2_S,xRow)  = ""	'休憩2開始時間
				xKintaiData(CON_K_REST2_E,xRow)  = ""	'休憩2終了時間
				xKintaiData(CON_K_REST3_S,xRow)  = ""	'休憩3開始時間
				xKintaiData(CON_K_REST3_E,xRow)  = ""	'休憩3終了時間
				xKintaiData(CON_K_OUEN_FLG,xRow) = "1"	'応援ﾌﾗｸﾞ
				xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)	'基本勤務時間
			End If

			'⑥勤怠データのセット
			If CStr(xShukkin) <> "" And CStr(xTaikin) <> "" Then
				xRow = cfArrayCount(xKintaiData,2)
				ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
				xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)	'企業CD
				xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)	'社員CD
				xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)		'年月日
				xKintaiData(CON_K_TENPO,xRow)    = xData(CON_M_TENPO,xIdx)	'所属店舗CD
				xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_M_BUSHO,xIdx)	'所属部署CD
				xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)	'勤務区分
				xKintaiData(CON_K_SHUKKIN,xRow)  = xShukkin		'出勤時間
				xKintaiData(CON_K_TAIKIN,xRow)   = xTaikin		'退勤時間
				xKintaiData(CON_K_REST1_S,xRow)  = Rest1_Start	'休憩1開始時間
				xKintaiData(CON_K_REST1_E,xRow)  = Rest1_End	'休憩1終了時間
				xKintaiData(CON_K_REST2_S,xRow)  = Rest2_Start	'休憩2開始時間
				xKintaiData(CON_K_REST2_E,xRow)  = Rest2_End	'休憩2終了時間
				xKintaiData(CON_K_REST3_S,xRow)  = Rest3_Start	'休憩3開始時間
				xKintaiData(CON_K_REST3_E,xRow)  = Rest3_End	'休憩3終了時間
				xKintaiData(CON_K_OUEN_FLG,xRow) = "0"			'応援ﾌﾗｸﾞ
				xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)	'基本勤務時間

				'休憩が4回以上ある場合、該当社員の勤怠・応援データの勤務区分を2[公休]にする
				'←レコードを登録しないため
				If xRestMaxFlg = True Then
					For xShainIdx = xShainStartRow To cfArrayCount(xKintaiData,2) - 1
						xKintaiData(CON_K_KINMU,xShainIdx) = 2
					Next
				End If
			End If
		Else
		'** 出勤していない **
			If CInt(xData(CON_COUNT,xIdx)) = 0 Then
				'シフト件数が0件のみデータ作成(※件数が1件以上の場合は、出勤データにまとめられている)
				xRow = cfArrayCount(xKintaiData,2)
				ReDim Preserve xKintaiData(CON_K_MAX_IDX,xRow)
				xKintaiData(CON_K_KIGYO,xRow)    = xData(CON_KIGYO,xIdx)	'企業CD
				xKintaiData(CON_K_SHAIN,xRow)    = xData(CON_SHAIN,xIdx)	'社員CD
				xKintaiData(CON_K_DATE,xRow)     = xData(CON_DATE,xIdx)		'年月日
				xKintaiData(CON_K_TENPO,xRow)    = xData(CON_M_TENPO,xIdx)	'所属店舗CD
				xKintaiData(CON_K_BUSHO,xRow)    = xData(CON_M_BUSHO,xIdx)	'所属部署CD
				xKintaiData(CON_K_KINMU,xRow)    = xData(CON_KINMU,xIdx)	'勤務区分
				xKintaiData(CON_K_SHUKKIN,xRow)  = ""	'出勤時間
				xKintaiData(CON_K_TAIKIN,xRow)   = ""	'退勤時間
				xKintaiData(CON_K_REST1_S,xRow)  = ""	'休憩1開始時間
				xKintaiData(CON_K_REST1_E,xRow)  = ""	'休憩1終了時間
				xKintaiData(CON_K_REST2_S,xRow)  = ""	'休憩2開始時間
				xKintaiData(CON_K_REST2_E,xRow)  = ""	'休憩2終了時間
				xKintaiData(CON_K_REST3_S,xRow)  = ""	'休憩3開始時間
				xKintaiData(CON_K_REST3_E,xRow)  = ""	'休憩3終了時間
				xKintaiData(CON_K_OUEN_FLG,xRow) = "0"	'応援ﾌﾗｸﾞ
				xKintaiData(CON_K_KIHON_H,xRow)  = xData(CON_KIHON_H,xIdx)	'基本勤務時間
			End If
		End If

		xBackShainCd = CLng(xData(CON_SHAIN,xIdx))
		xBackDate    = CStr(xData(CON_DATE,xIdx))
	Next


	'●●データ削除・登録(E_勤怠F)●●
	xBackShainCd = 0
	xBackDate    = ""
	For xIdx = 0 To cfArrayCount(xKintaiData,2) - 1

		If CLng(xKintaiData(CON_K_SHAIN,xIdx)) <> xBackShainCd _
		   Or _
		   CStr(xKintaiData(CON_K_DATE,xIdx)) <> xBackDate Then
			'社員・年月日でﾌﾞﾚｲｸ→値の初期化

			'削除処理(E_勤怠F)
			xSql = ""
			xSql = xSql & " DELETE FROM E_勤怠F "
			xSql = xSql & "  WHERE 企業CD = " & xKintaiData(CON_K_KIGYO,xIdx)
			xSql = xSql & "    AND 社員CD = " & xKintaiData(CON_K_SHAIN,xIdx)
			xSql = xSql & "    AND 年月日 = '" & xKintaiData(CON_K_DATE,xIdx) & "'"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "cfKoushinEKintaiFileFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If

			'削除処理(E_応援F)
			xSql = ""
			xSql = xSql & " DELETE FROM E_応援F "
			xSql = xSql & "  WHERE 企業CD = " & xKintaiData(CON_K_KIGYO,xIdx)
			xSql = xSql & "    AND 社員CD = " & xKintaiData(CON_K_SHAIN,xIdx)
			xSql = xSql & "    AND 年月日 = '" & xKintaiData(CON_K_DATE,xIdx) & "'"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "cfKoushinEKintaiFileFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If
		End If

		'登録処理(E_勤怠F)
		If CInt(xKintaiData(CON_K_KINMU,xIdx)) <> 2 And CInt(xKintaiData(CON_K_OUEN_FLG,xIdx)) = 0 Then
			'勤務区分 = 2 (公休)は登録しない

			'★★全休憩時間と実労働時間を算出★★
			'  全休憩時間
			xAllRestTime = 0
			xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST1_S,xIdx), xKintaiData(CON_K_REST1_E,xIdx))
			xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST2_S,xIdx), xKintaiData(CON_K_REST2_E,xIdx))
			xAllRestTime = xAllRestTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_REST3_S,xIdx), xKintaiData(CON_K_REST3_E,xIdx))
			'  実労働時間
			xRoudouTime = 0
			xRoudouTime = xRoudouTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_SHUKKIN,xIdx), xKintaiData(CON_K_TAIKIN,xIdx))
			If xAllRestTime = 0 And xRoudouTime = 24 Then
				'24時間勤務で休憩が無い場合、実労働時間は0とする
				xRoudouTime = 0
			Else
				'勤務時間から全休憩時間を引く
				xRoudouTime = xRoudouTime - xAllRestTime
			End If
			'  残業時間
			xZangyouTime = xRoudouTime - xKintaiData(CON_K_KIHON_H,xIdx)
			If xZangyouTime < 0 Then
				xZangyouTime = 0
			End If

			'★★登録処理★★
			xSql = ""
			xSql = xSql & " INSERT INTO E_勤怠F ("
			xSql = xSql & "  企業CD "
			xSql = xSql & ", 社員CD "
			xSql = xSql & ", 年月日 "
			xSql = xSql & ", 店舗CD "
			xSql = xSql & ", 部署CD "
			xSql = xSql & ", 勤務区分 "
			xSql = xSql & ", 出勤時間 "
			xSql = xSql & ", 退勤時間 "
			xSql = xSql & ", 休憩1開始時間 "
			xSql = xSql & ", 休憩1終了時間 "
			xSql = xSql & ", 休憩2開始時間 "
			xSql = xSql & ", 休憩2終了時間 "
			xSql = xSql & ", 休憩3開始時間 "
			xSql = xSql & ", 休憩3終了時間 "
			xSql = xSql & ", 実労働時間 "
			xSql = xSql & ", 全休憩時間 "
			xSql = xSql & ", 残業時間 "
			xSql = xSql & ", ﾕｰｻﾞID "
			xSql = xSql & ", 更新日付 "
			xSql = xSql & ") VALUES ("
			xSql = xSql &        xKintaiData(CON_K_KIGYO,xIdx)		'企業CD
			xSql = xSql & ","  & xKintaiData(CON_K_SHAIN,xIdx)		'社員CD
			xSql = xSql & ",'" & xKintaiData(CON_K_DATE,xIdx) & "'"	'年月日
			xSql = xSql & ","  & xKintaiData(CON_K_TENPO,xIdx)		'店舗CD
			xSql = xSql & ","  & xKintaiData(CON_K_BUSHO,xIdx)		'部署CD
			xSql = xSql & ","  & xKintaiData(CON_K_KINMU,xIdx)		'勤務区分
			xSql = xSql & ",'" & xKintaiData(CON_K_SHUKKIN,xIdx) & "'"	'出勤時間
			xSql = xSql & ",'" & xKintaiData(CON_K_TAIKIN,xIdx) & "'"	'退勤時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST1_S,xIdx) & "'"	'休憩1開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST1_E,xIdx) & "'"	'休憩1終了時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST2_S,xIdx) & "'"	'休憩2開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST2_E,xIdx) & "'"	'休憩2終了時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST3_S,xIdx) & "'"	'休憩3開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_REST3_E,xIdx) & "'"	'休憩3終了時間
			xSql = xSql & ","  & xRoudouTime				'実労働時間
			xSql = xSql & ","  & xAllRestTime				'全休憩時間
			xSql = xSql & ","  & xZangyouTime				'残業時間
			xSql = xSql & ",'" & Session("LogonID") & "'"	'ﾕｰｻﾞID
			xSql = xSql & ",'" & cfSetDatetime() & "'"		'更新日付
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "cfKoushinEKintaiFileFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If
		End If

		'登録処理(E_応援F)
		If CInt(xKintaiData(CON_K_KINMU,xIdx)) <> 2 And CInt(xKintaiData(CON_K_OUEN_FLG,xIdx)) = 1 Then
			'勤務区分 = 2 (公休)は登録しない

			'★★実労働時間を算出★★
			xRoudouTime = 0
			xRoudouTime = xRoudouTime + cfGetHourDeltaFromTime(xKintaiData(CON_K_SHUKKIN,xIdx), xKintaiData(CON_K_TAIKIN,xIdx))
			If xRoudouTime = 24 Then
				'24時間勤務の場合、実労働時間は0とする
				xRoudouTime = 0
			End If

			'★★登録処理★★
			xSql = ""
			xSql = xSql & " INSERT INTO E_応援F ("
			xSql = xSql & "  企業CD "
			xSql = xSql & ", 社員CD "
			xSql = xSql & ", 年月日 "
			xSql = xSql & ", 店舗CD "
			xSql = xSql & ", 部署CD "
			xSql = xSql & ", 応援開始時間 "
			xSql = xSql & ", 応援終了時間 "
			xSql = xSql & ", 実労働時間 "
			xSql = xSql & ", ﾕｰｻﾞID "
			xSql = xSql & ", 更新日付 "
			xSql = xSql & ") VALUES ("
			xSql = xSql &        xKintaiData(CON_K_KIGYO,xIdx)		'企業CD
			xSql = xSql & ","  & xKintaiData(CON_K_SHAIN,xIdx)		'社員CD
			xSql = xSql & ",'" & xKintaiData(CON_K_DATE,xIdx) & "'"	'年月日
			xSql = xSql & ","  & xKintaiData(CON_K_TENPO,xIdx)		'店舗CD
			xSql = xSql & ","  & xKintaiData(CON_K_BUSHO,xIdx)		'部署CD
			xSql = xSql & ",'" & xKintaiData(CON_K_SHUKKIN,xIdx) & "'"	'応援開始時間
			xSql = xSql & ",'" & xKintaiData(CON_K_TAIKIN,xIdx) & "'"	'応援終了時間
			xSql = xSql & ","  & xRoudouTime				'実労働時間
			xSql = xSql & ",'" & Session("LogonID") & "'"	'ﾕｰｻﾞID
			xSql = xSql & ",'" & cfSetDatetime() & "'"		'更新日付
			xSql = xSql & ")"
			'SQL実行
			objConn.EXECUTE xSql
			If err<>0 Then
			'ｴﾗｰ処理
				Call csOutputLogTxt(err.number, "cfKoushinEKintaiFileFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Exit Function
			End If

		End If

		xBackShainCd = CLng(xKintaiData(CON_K_SHAIN,xIdx))
		xBackDate    = CStr(xKintaiData(CON_K_DATE,xIdx))
	Next


	cfKoushinEKintaiFileFromWork = True

End Function
%>

<%
Function cfGetHourDeltaFromTime(ByVal vTimeFrom, ByVal vTimeTo)
'************************************************************************
'*  関数名　　: Function cfGetHourDeltaFromTime() 
'*  機能概要　: 時間の差分を取得する
'*  引数　　　: vTimeFrom : 時間From[nn:ss]
'*  　　　　　: vTimeTo   : 時間To[nn:ss]
'*  戻り値　　: 時間の差分[単位:時]
'*  備考　　　: 
'*  更新履歴　: Rev 12.8.8 新規作成 by 神田
'************************************************************************
Dim xMinute
Dim xReturn

	If CStr(vTimeFrom) = "" Or CStr(vTimeTo) = "" Then
		'どちらかが""の場合、時間の差は無し→0を返す
		xMinute = 0
	Else
		If vTimeFrom = vTimeTo Then
			xMinute = (24 * 60)

		ElseIf vTimeFrom < vTimeTo Then
			xMinute = DateDiff("n", vTimeFrom, vTimeTo)

		Else
			'日跨ぎの場合
			xMinute = ((24 * 60) + DateDiff("n", vTimeFrom, "00:00")) + DateDiff("n", "00:00", vTimeTo)
		End If
	End If

	xReturn = xMinute / 60

	cfGetHourDeltaFromTime = xReturn

End Function
%>

<%
Function cfInsertGekkyuWorkTable(ByVal vSessionId, ByVal vCreateDate, ByVal vDateFrom, ByVal vDateTo)
'************************************************************************
'*  関数名　　: Function cfInsertGekkyuWorkTable() 
'*  機能概要　: 月給人件費ﾜｰｸ登録処理
'*  引数　　　: vSessionId  : ワーク作成SESSIONID
'*  　　　　　: vCreateDate : ワーク作成日時
'*  　　　　　: vDateFrom   : 日付From
'*  　　　　　: vDateTo     : 日付To
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCount

On Error Resume Next

	cfInsertGekkyuWorkTable = False

	'ワークの削除
	xSql = ""
	xSql = xSql & " DELETE FROM WE_月給人件費F "
	xSql = xSql & "  WHERE SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND 作成日時  = '" & vCreateDate & "'"
	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "cfInsertGekkyuWorkTable(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End If

	'対象データを登録
	xSql = ""
	xSql = xSql & " INSERT INTO WE_月給人件費F "
	xSql = xSql & " ( SESSIONID "
	xSql = xSql & " , 作成日時 "
	xSql = xSql & " , 企業CD "
	xSql = xSql & " , 社員CD "
	xSql = xSql & " , 年月 "
	xSql = xSql & " , 月度開始日 "
	xSql = xSql & " , 月度終了日 "
	xSql = xSql & " , 日数 "
	xSql = xSql & " , 月給人件費 "
	xSql = xSql & " , 日割人件費 "
	xSql = xSql & " , 月末人件費 "
	xSql = xSql & " , 実績月末日 "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT '" & vSessionId & "' AS SESSIONID "
	xSql = xSql & "      , '" & vCreateDate & "' AS 作成日時 "
	xSql = xSql & "      , WE_TABLE.企業CD "
	xSql = xSql & "      , WE_TABLE.社員CD "
	xSql = xSql & "      , 年月 "
	xSql = xSql & "      , LEFT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10) AS 月度開始日 "
	xSql = xSql & "      , RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10) AS 月度終了日 "
	xSql = xSql & "      , DATEDIFF(day, LEFT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10), RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10)) + 1 AS 日数 "
	xSql = xSql & "      , 月給人件費 "
	xSql = xSql & "      , CASE WHEN ( 月給計上 = 1 OR 実績月末日 = '' ) THEN 0 "
	xSql = xSql & "             ELSE "
	xSql = xSql & "             ROUND(月給人件費 / ( "
	xSql = xSql & "                                 DATEDIFF(day, LEFT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10), RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10)) "
	xSql = xSql & "                                 + 1 "
	xSql = xSql & "                                 ) "
	xSql = xSql & "                   , 0) "
	xSql = xSql & "        END AS 日割人件費 "
	xSql = xSql & "      , CASE WHEN ( 月給計上 = 0 AND 実績月末日 = '' ) THEN 0 "
	xSql = xSql & "             WHEN 月給計上 = 1 THEN 月給人件費 "
	xSql = xSql & "             ELSE "
	xSql = xSql & "             月給人件費 - ROUND(月給人件費 / ( "
	xSql = xSql & "                                              DATEDIFF(day, LEFT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10), RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10)) "
	xSql = xSql & "                                              + 1 "
	xSql = xSql & "                                             ) "
	xSql = xSql & "                                , 0) "
	xSql = xSql & "                          * ( "
	xSql = xSql & "                             DATEDIFF(day, LEFT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10), RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10)) "
	xSql = xSql & "                            ) "
	xSql = xSql & "        END AS 月末人件費 "
	xSql = xSql & "      , CASE WHEN 月給計上 = 1 THEN "
	xSql = xSql & "                  CASE WHEN 実績月末日 = '' THEN '9999/99/99' ELSE 実績月末日 END "
	xSql = xSql & "             ELSE "
	xSql = xSql & "             RIGHT(dbo.fn_GetGetsudoHanni2(年月,締日,月度ﾌﾗｸﾞ),10) "
	xSql = xSql & "        END AS 実績月末日 "
	xSql = xSql & "   FROM ( "
	xSql = xSql & "         SELECT WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "              , WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & "              , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                     THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_新店舗.締日, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                               ELSE dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_新店舗.締日PA, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                          END "
	xSql = xSql & "                     ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_店舗.締日, WK_勤怠設定_店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                               ELSE dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_店舗.締日PA, WK_勤怠設定_店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                          END "
	xSql = xSql & "                END AS 年月 "
	xSql = xSql & "              , CASE WHEN MAX(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分年月日) > MAX(ISNULL(E_人員配置F.年月日,'')) "
	xSql = xSql & "                     THEN MAX(WE_ｼﾌﾄﾃﾞｰﾀ更新F.勤務区分年月日) "
	xSql = xSql & "                     ELSE MAX(ISNULL(E_人員配置F.年月日,'')) END AS 実績月末日 "
	xSql = xSql & "              , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                     THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN WK_勤怠設定_新店舗.締日 "
	xSql = xSql & "                               ELSE WK_勤怠設定_新店舗.締日PA "
	xSql = xSql & "                          END "
	xSql = xSql & "                     ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN WK_勤怠設定_店舗.締日 "
	xSql = xSql & "                               ELSE WK_勤怠設定_店舗.締日PA "
	xSql = xSql & "                          END "
	xSql = xSql & "                END AS 締日 "
	xSql = xSql & "              , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                     THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN WK_勤怠設定_新店舗.月度ﾌﾗｸﾞ "
	xSql = xSql & "                               ELSE WK_勤怠設定_新店舗.月度ﾌﾗｸﾞPA "
	xSql = xSql & "                          END "
	xSql = xSql & "                     ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN WK_勤怠設定_店舗.月度ﾌﾗｸﾞ "
	xSql = xSql & "                               ELSE WK_勤怠設定_店舗.月度ﾌﾗｸﾞPA "
	xSql = xSql & "                          END "
	xSql = xSql & "                END AS 月度ﾌﾗｸﾞ "
	xSql = xSql & "              , CASE WHEN M_社員.新単価開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                     THEN M_社員.新月給 "
	xSql = xSql & "                     ELSE M_社員.月給 END AS 月給人件費 "
	xSql = xSql & "              , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                     THEN WK_勤怠設定_新店舗.月給計上 "
	xSql = xSql & "                     ELSE WK_勤怠設定_店舗.月給計上 "
	xSql = xSql & "                END AS 月給計上 "
	xSql = xSql & "           FROM ( "
	xSql = xSql & "            SELECT SESSIONID "
	xSql = xSql & "                 , 作成日時 "
	xSql = xSql & "                 , 企業CD "
	xSql = xSql & "                 , 社員CD "
	xSql = xSql & "                 , 年月日 "
	xSql = xSql & "                 , CASE WHEN ISNULL(勤務区分,2) = 2 "
	xSql = xSql & "                        THEN '' "
	xSql = xSql & "                        ELSE 年月日 END AS 勤務区分年月日 "
	xSql = xSql & "              FROM WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "             WHERE SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "               AND 作成日時 = '" & vCreateDate & "'"
	xSql = xSql & "                ) WE_ｼﾌﾄﾃﾞｰﾀ更新F "
	xSql = xSql & "           LEFT JOIN M_社員 "
	xSql = xSql & "             ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = M_社員.企業CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = M_社員.社員CD "
	xSql = xSql & "           LEFT JOIN VM_店舗別勤怠設定 WK_勤怠設定_店舗 "
	xSql = xSql & "             ON M_社員.企業CD = WK_勤怠設定_店舗.企業CD "
	xSql = xSql & "            AND M_社員.店舗CD = WK_勤怠設定_店舗.店舗CD "
	xSql = xSql & "           LEFT JOIN VM_店舗別勤怠設定 WK_勤怠設定_新店舗 "
	xSql = xSql & "             ON M_社員.企業CD = WK_勤怠設定_新店舗.企業CD "
	xSql = xSql & "            AND M_社員.新店舗CD = WK_勤怠設定_新店舗.店舗CD "
	xSql = xSql & "           LEFT JOIN E_人員配置F "
	xSql = xSql & "             ON WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD = E_人員配置F.企業CD "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD = E_人員配置F.社員CD "
	xSql = xSql & "            AND CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 "
	xSql = xSql & "                     THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN dbo.fn_GetGetsudo(E_人員配置F.年月日, WK_勤怠設定_新店舗.締日, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                               ELSE dbo.fn_GetGetsudo(E_人員配置F.年月日, WK_勤怠設定_新店舗.締日PA, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                          END "
	xSql = xSql & "                     ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN dbo.fn_GetGetsudo(E_人員配置F.年月日, WK_勤怠設定_店舗.締日, WK_勤怠設定_店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                               ELSE dbo.fn_GetGetsudo(E_人員配置F.年月日, WK_勤怠設定_店舗.締日PA, WK_勤怠設定_店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                          END "
	xSql = xSql & "                END "
	xSql = xSql & "                = "
	xSql = xSql & "                CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                     THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_新店舗.締日, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                               ELSE dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_新店舗.締日PA, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                          END "
	xSql = xSql & "                     ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                               THEN dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_店舗.締日, WK_勤怠設定_店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                               ELSE dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_店舗.締日PA, WK_勤怠設定_店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                          END "
	xSql = xSql & "                END "
	xSql = xSql & "            AND NOT (    E_人員配置F.年月日 >= '" & vDateFrom & "'"
	xSql = xSql & "                     AND E_人員配置F.年月日 <= '" & vDateTo & "') "
	xSql = xSql & "            AND E_人員配置F.勤務区分 <> 2 "
	xSql = xSql & "          WHERE WE_ｼﾌﾄﾃﾞｰﾀ更新F.SESSIONID = '" & vSessionId & "' "
	xSql = xSql & "            AND WE_ｼﾌﾄﾃﾞｰﾀ更新F.作成日時  = '" & vCreateDate & "' "
	xSql = xSql & "            AND M_社員.給与区分 = 0 "
	xSql = xSql & "          GROUP BY WE_ｼﾌﾄﾃﾞｰﾀ更新F.企業CD "
	xSql = xSql & "                 , WE_ｼﾌﾄﾃﾞｰﾀ更新F.社員CD "
	xSql = xSql & "                 , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                        THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                                  THEN dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_新店舗.締日, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                                  ELSE dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_新店舗.締日PA, WK_勤怠設定_新店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                             END "
	xSql = xSql & "                        ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                                  THEN dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_店舗.締日, WK_勤怠設定_店舗.月度ﾌﾗｸﾞ) "
	xSql = xSql & "                                  ELSE dbo.fn_GetGetsudo(WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日, WK_勤怠設定_店舗.締日PA, WK_勤怠設定_店舗.月度ﾌﾗｸﾞPA) "
	xSql = xSql & "                             END "
	xSql = xSql & "                   END "
	xSql = xSql & "                 , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                        THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                                  THEN WK_勤怠設定_新店舗.締日 "
	xSql = xSql & "                                  ELSE WK_勤怠設定_新店舗.締日PA "
	xSql = xSql & "                             END "
	xSql = xSql & "                        ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                                  THEN WK_勤怠設定_店舗.締日 "
	xSql = xSql & "                                  ELSE WK_勤怠設定_店舗.締日PA "
	xSql = xSql & "                             END "
	xSql = xSql & "                   END "
	xSql = xSql & "                 , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                        THEN CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                                  THEN WK_勤怠設定_新店舗.月度ﾌﾗｸﾞ "
	xSql = xSql & "                                  ELSE WK_勤怠設定_新店舗.月度ﾌﾗｸﾞPA "
	xSql = xSql & "                             END "
	xSql = xSql & "                        ELSE CASE WHEN M_社員.社員区分 = 0 "
	xSql = xSql & "                                  THEN WK_勤怠設定_店舗.月度ﾌﾗｸﾞ "
	xSql = xSql & "                                  ELSE WK_勤怠設定_店舗.月度ﾌﾗｸﾞPA "
	xSql = xSql & "                             END "
	xSql = xSql & "                   END "
	xSql = xSql & "                 , CASE WHEN M_社員.新単価開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                        THEN M_社員.新月給 "
	xSql = xSql & "                        ELSE M_社員.月給 END "
	xSql = xSql & "                 , CASE WHEN M_社員.新店舗開始日 <= WE_ｼﾌﾄﾃﾞｰﾀ更新F.年月日 "
	xSql = xSql & "                        THEN WK_勤怠設定_新店舗.月給計上 "
	xSql = xSql & "                        ELSE WK_勤怠設定_店舗.月給計上 "
	xSql = xSql & "                   END "
	xSql = xSql & "        ) WE_TABLE "

	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "cfInsertGekkyuWorkTable(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End If


	cfInsertGekkyuWorkTable = True

End Function
%>

<%
Function cfKoushinGekkyuFileFromWork(ByVal vSessionId, ByVal vCreateDate)
'************************************************************************
'*  関数名　　: Function cfKoushinGekkyuFileFromWork()
'*  機能概要　: ﾜｰｸからの更新処理(E_月給人件費F)
'*  引数　　　: vSessionId  : ワーク作成SESSIONID
'*  　　　　　: vCreateDate : ワーク作成日時
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*		　　  : Rev 12.10.11 E_月給人件費Fの作成条件を変更 by 高木
'************************************************************************
Dim xSql

On Error Resume Next

	cfKoushinGekkyuFileFromWork = False


	'●●削除処理●●
	xSql = ""
	xSql = xSql & " DELETE FROM E_月給人件費F "
	xSql = xSql & "   FROM E_月給人件費F "
	xSql = xSql & "  INNER JOIN WE_月給人件費F "
	xSql = xSql & "     ON E_月給人件費F.企業CD = WE_月給人件費F.企業CD "
	xSql = xSql & "    AND E_月給人件費F.社員CD = WE_月給人件費F.社員CD "
	xSql = xSql & "    AND E_月給人件費F.年月 = WE_月給人件費F.年月 "
	xSql = xSql & "  WHERE WE_月給人件費F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_月給人件費F.作成日時 = '" & vCreateDate & "'"
	'SQL実行
	objConn.EXECUTE xSql
	If err<>0 Then
	'ｴﾗｰ処理
		Call csOutputLogTxt(err.number, "cfKoushinGekkyuFileFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End If

	'●●登録処理●● ※E_人員配置Fに存在(勤務区分<>2のﾃﾞｰﾀ)する場合のみ登録する
	xSql = ""
	xSql = xSql & " INSERT INTO E_月給人件費F "
	xSql = xSql & " ( 企業CD "
	xSql = xSql & " , 社員CD "
	xSql = xSql & " , 年月 "
	xSql = xSql & " , 月度開始日 "
	xSql = xSql & " , 月度終了日 "
	xSql = xSql & " , 日数 "
	xSql = xSql & " , 月給人件費 "
	xSql = xSql & " , 日割人件費 "
	xSql = xSql & " , 月末人件費 "
	xSql = xSql & " , 実績月末日 "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql & "        WE_月給人件費F.企業CD "
	xSql = xSql & "      , WE_月給人件費F.社員CD "
	xSql = xSql & "      , WE_月給人件費F.年月 "
	xSql = xSql & "      , WE_月給人件費F.月度開始日 "
	xSql = xSql & "      , WE_月給人件費F.月度終了日 "
	xSql = xSql & "      , WE_月給人件費F.日数 "
	xSql = xSql & "      , WE_月給人件費F.月給人件費 "
	xSql = xSql & "      , WE_月給人件費F.日割人件費 "
	xSql = xSql & "      , WE_月給人件費F.月末人件費 "
	xSql = xSql & "      , WE_月給人件費F.実績月末日 "
	xSql = xSql & "   FROM WE_月給人件費F "
	xSql = xSql & "   LEFT JOIN VM_社員設定"
	xSql = xSql & "     ON WE_月給人件費F.企業CD = VM_社員設定.企業CD"
	xSql = xSql & "    AND WE_月給人件費F.社員CD = VM_社員設定.社員CD"
	xSql = xSql & "   LEFT JOIN E_人員配置F "
	xSql = xSql & "     ON WE_月給人件費F.企業CD = E_人員配置F.企業CD "
	xSql = xSql & "    AND WE_月給人件費F.社員CD = E_人員配置F.社員CD "
	xSql = xSql & "    AND WE_月給人件費F.年月 = CASE WHEN VM_社員設定.新店舗開始日 <= E_人員配置F.年月日 "
	xSql = xSql & "                                   THEN dbo.fn_GetGetsudo(E_人員配置F.年月日, VM_社員設定.新締日, VM_社員設定.新月度ﾌﾗｸﾞ) "
	xSql = xSql & "                                   ELSE dbo.fn_GetGetsudo(E_人員配置F.年月日, VM_社員設定.締日, VM_社員設定.月度ﾌﾗｸﾞ) END "
	xSql = xSql & "  WHERE WE_月給人件費F.SESSIONID = '" & vSessionId & "'"
	xSql = xSql & "    AND WE_月給人件費F.作成日時 = '" & vCreateDate & "'"
'-- 公休の場合でもデータ作成するよう変更
''	xSql = xSql & "    AND ISNULL(E_人員配置F.勤務区分,2) <> 2 "
	'SQL実行
	objConn.EXECUTE xSql
	If err<>0 Then
	'ｴﾗｰ処理
		Call csOutputLogTxt(err.number, "cfKoushinGekkyuFileFromWork(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End If


	cfKoushinGekkyuFileFromWork = True

End Function

Function cfGetNaibuShainCD(ByVal vKigyoCd, ByVal vHyojiShainCd, ByRef rNaibuShainCd)
'************************************************************************
'*  関数名　　　: Function cfGetNaibuSyainCD()
'*  機能概要　　: 表示用社員CDを内部用社員CDに変換し、引数で返す
'*  引数　　　　: vKigyoCd:企業CD
'*      　　　　: vHyojiShainCd:表示用社員CD
'*      　　　　: rNaibuShainCd:内部用社員CD(社員CD)
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*  更新履歴　　: Rev 21.7.28  新規作成　 by 川上
'************************************************************************

    Dim xSql
    Dim xResult

    cfGetNaibuShainCD = false
    rNaibuShainCd = 0

    xSql = ""
    xSql = xSql & "  SELECT    社員CD AS 内部用社員CD "
    xSql = xSql & "    FROM    M_社員 WITH(NOLOCK) "
    xSql = xSql & "   WHERE    企業CD =   " & vKigyoCd 
    xSql = xSql & "     AND    表示用社員CD = " & vHyojiShainCd

    Select Case cfGetSearchData(xSql, xResult, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "cfGetNaibuShainCD(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			cfGetNaibuShainCD = true 
			Exit Function
		Case SQL_SUCCESS
	End Select

    rNaibuShainCd = CLng(xResult)
    cfGetNaibuShainCD = true

End Function


Function cfGetDispShainCD(ByVal vKigyoCd, ByVal vNaibuShainCd, ByRef rDispShainCd)
'************************************************************************
'*  関数名　　　: Function cfGetDispShainCD()
'*  機能概要　　: 内部用社員CDを表示用社員CDに変換し、引数で返す
'*  引数　　　　: vKigyoCd:企業CD
'*      　　　　: vNaibuShainCd:内部用社員CD(社員CD)
'*      　　　　: rDispShainCd:表示用社員CD
'*  戻り値　　　: True:成功 / False:失敗
'*  備考　　　　: 
'*              : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by tamura
'************************************************************************

    Dim xSql

    cfGetDispShainCD = false

    xSql = ""
    xSql = xSql & "  SELECT    表示用社員CD "
    xSql = xSql & "    FROM    M_社員 WITH(NOLOCK) "
    xSql = xSql & "   WHERE    企業CD =   " & vKigyoCd 
    xSql = xSql & "     AND    社員CD = " & vNaibuShainCd

    Select Case cfGetSearchData(xSql, rDispShainCd, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "cfGetDispShainCD(vbs_vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			cfGetDispShainCD = true 
			Exit Function
		Case SQL_SUCCESS
	End Select

    cfGetDispShainCD = true

End Function
%>