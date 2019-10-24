<!-- report_Control.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%><!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		                        <% 'VBScript標準関数ファイル（任意追加機能） %>

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'* ファイル名  : report_Control.asp
'* 機能概要    : 勤怠集計表(部署)：DBアクセス等の関数群
'* 備考        : 
'*  更新履歴   : Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*             : Rev 12.10.27 時間は小数第3位で四捨五入するように修正 by 神田
'*             : Rev 14.11.17 期間Toの曜日表示バグ修正 by 鈴木
'*	           : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	           : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************

Function afGetKigyoData(ByVal vstrKigyoCd, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetKigyoData
'*	機能概要		: 企業マスタデータの取得処理
'*	引数			: ByVal vstrKigyoCd  :企業CD(IN)
'*					: ByRef rListTbl     :リストデータ(OUT)
'*					: ByRef rListCnt     :リストデータ数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*  更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
	
	afGetKigyoData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [決算日]"
	xStr = xStr & ",[月度ﾌﾗｸﾞ]"
	xStr = xStr & " FROM [M_企業]"
	xStr = xStr & " WHERE [企業CD] = " & vstrKigyoCd
	Call asOutputDebugModeSqlLogTxt("afGetKigyoData(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetKigyoData(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = Replace(MSG_INF005, "{0}", "企業")
		apstrDetail = "afGetKigyoData(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asOutputDebugModeLogMessage(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetKigyoData = True
	
End Function

Function afInsertKintaiShusei(ByVal vstrKigyoCd, ByVal vstrShainCd, ByVal vstrNengappi, ByVal vintShuseiFlg, ByVal vintDakokuNashiFlg)
'************************************************************************
'*	関数名			: Function afInsertKintaiShusei
'*	機能概要		: 勤怠修正データ登録
'*	引数			: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrShainCd       :社員CD(IN)
'*					: ByVal vstrNengappi      :年月日(IN)
'*					: ByVal vintShuseiFlg     :修正ﾌﾗｸﾞ
'*					: ByVal vintDakokuNashiFlg:打刻なしﾌﾗｸﾞ
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'************************************************************************
Dim xRecCnt
	
	afInsertKintaiShusei = True
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [B_勤怠修正F]"
	xStr = xStr & "(企業CD"
	xStr = xStr & ",社員CD"
	xStr = xStr & ",年月日"
	xStr = xStr & ",修正ﾌﾗｸﾞ"
	xStr = xStr & ",打刻なしﾌﾗｸﾞ"
	xStr = xStr & ",ﾕｰｻﾞID"
	xStr = xStr & ",更新日付"
	xStr = xStr & ")"
	xStr = xStr & " VALUES "
	xStr = xStr & "(" & vstrKigyoCd					'<企業CD, numeric(8,0),>
	xStr = xStr & "," & vstrShainCd					'<社員CD, numeric(8,0),>
	xStr = xStr & ",'" & vstrNengappi & "'"			'<年月日, varchar(10),>
	xStr = xStr & "," & vintShuseiFlg				'<修正ﾌﾗｸﾞ, numeric(1,0),>
	xStr = xStr & "," & vintDakokuNashiFlg			'<打刻なしﾌﾗｸﾞ, numeric(1,0),>
	xStr = xStr & ",'" & apstrLogonUserId & "'"		'<ﾕｰｻﾞID, varchar(8),>
	xStr = xStr & ",'" & cfSetDatetime & "')"		'<更新日付, varchar(19),>
	Call asOutputDebugModeSqlLogTxt("afInsertKintaiShusei(report_Control.asp)", xStr)
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertKintaiShusei(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertKintaiShusei = True
	
End Function


'************************************************************************
'*----- ワーク作成の関数
'************************************************************************

Function afInsertWorkLogic(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vintKikanJyoken, ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrHeitenKitenDay, _
						   ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vintShainKbn)
'************************************************************************
'*	関数名			: Function afInsertWorkLogic
'*	機能概要		: ワーク作成ロジック
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vstrServerName    :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vintKikanJyoken   :日付指定(0:月度指定、1:日付範囲指定)(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vintShainKbn      :社員区分(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoNM_R
Dim xstrItemTenpoNM	
Dim xstrKikan
	
	afInsertWorkLogic = False
	
	'帳票表示設定を取得
	If Not cfGetRptDispConf(apstrLogonKigyoCd, apstrLogonTenpoCd, apstrLogonComType, "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM, False) Then
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkLogic(report_default.asp):帳票表示設定取得エラー(" & err.Description & ")"
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	'対象期間を整形
	xstrKikan = MID(vstrKikanFrom, 1, 4) & "年" & MID(vstrKikanFrom, 6, 2) & "月" & MID(vstrKikanFrom, 9, 2) & "月(" & WEEKDAYNAME(WEEKDAY(vstrKikanFrom),true) & ")～"
	xstrKikan = xstrKikan & MID(vstrKikanTo, 1, 4) & "年" & MID(vstrKikanTo, 6, 2) & "月" & MID(vstrKikanTo, 9, 2) & "月(" & WEEKDAYNAME(WEEKDAY(vstrKikanTo),true) & ")"
	
	'B_日別実働時間F,A_日別売上Fから対象データを抽出し、ワーク(SVB_勤怠集計表_部署)にInsert
	If Not(afInsertKintaiShukeiList(vstrSessionId, vstrCreateDate, vstrServerName, vstrKikanFrom, vstrKikanTo, xstrKikan, vstrHeitenKitenDay, vstrKigyoCd, vstrTenpoIndex, vintShainKbn, _
			xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R, xstrItemTenpoNM)) Then
		Exit Function
	End If
	
	'対象日付の空行作成
	If Not(afInsertWorkBlank(vstrSessionId, vstrCreateDate, vstrServerName, vstrKikanFrom, vstrKikanTo, xstrKikan, vintShainKbn)) Then
		Exit Function
	End If
	
	afInsertWorkLogic = True
	
End Function

Function afInsertKintaiShukeiList(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrKikan, ByVal vstrHeitenKitenDay, _
								  ByVal vstrKigyoCd, ByVal vstrTenpoIndex, ByVal vintShainKbn, _
								  ByVal vstrJoinSql, ByVal vstrItemKigyoCD_L, ByVal vstrItemKigyoNM_L, ByVal vstrItemKigyoNM_R, ByVal vstrItemTenpoNM)
'************************************************************************
'*	関数名			: Function afInsertKintaiShukeiList
'*	機能概要		: B_日別実働時間F,A_日別売上Fから対象データを抽出し、ワーク(SVB_勤怠集計表_部署)にInsert
'*	引数			: ByVal vstrSessionId     :セッションID(IN)
'*					: ByVal vstrCreateDate    :作成日時(IN)
'*					: ByVal vstrServerName    :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vstrKikanFrom     :対象期間From(IN)
'*					: ByVal vstrKikanTo       :対象期間To(IN)
'*					: ByVal vstrKikan         :対象期間(IN)
'*					: ByVal vstrHeitenKitenDay:閉店起点日(yyyy/MM/dd)(IN)
'*					: ByVal vstrKigyoCd       :企業CD(IN)
'*					: ByVal vstrTenpoIndex    :店舗INDEX(IN)
'*					: ByVal vintShainKbn      :社員区分(IN)
'*					: ByVal vstrJoinSql
'*					: ByVal vstrItemKigyoCD_L
'*					: ByVal vstrItemKigyoNM_L
'*					: ByVal vstrItemKigyoNM_R
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	                : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xRecCnt
	
	afInsertKintaiShukeiList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'SQL文
	xStr = "INSERT INTO [SVB_勤怠集計表_部署] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[企業名称R]"
	xStr = xStr & ",[期間]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[表示年月日]"
	xStr = xStr & ",[曜日]"
	xStr = xStr & ",[人数]"
	xStr = xStr & ",[実労働時間]"
	xStr = xStr & ",[人件費]"
	xStr = xStr & ",[売上]"
	xStr = xStr & ",[構成比]"
	xStr = xStr & ",[人時売上高]"
	xStr = xStr & ",[客数]"
	xStr = xStr & ",[人時接客数]"
	xStr = xStr & ",[ﾎｰﾙ時間]"
	xStr = xStr & ",[ﾎｰﾙ人件費]"
	xStr = xStr & ",[ｷｯﾁﾝ時間]"
	xStr = xStr & ",[ｷｯﾁﾝ人件費]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[部署上位名称0]"
	xStr = xStr & ",[部署上位名称1]"
    xStr = xStr & ",[勤怠使用区分]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & vstrServerName & "' AS [ｻｰﾊﾞｰ名]"
	xStr = xStr & ",日別実働F.[企業CD] AS [企業CD]"
	xStr = xStr & "," & vstrItemKigyoCD_L & " AS [企業CDL]"
	xStr = xStr & "," & vstrItemKigyoNM_L & " AS [企業名称L]"
	xStr = xStr & ",[M_店舗].[店舗CD] AS [店舗CD]"
	xStr = xStr & "," & vstrItemTenpoNM & "	 AS [店舗名称]"
	If apintFcMode = 2 Then
		xStr = xStr & ",CASE WHEN [日別実働F].[企業CD] = " & apstrLogonKigyoCd & " THEN '' ELSE " & vstrItemKigyoNM_R & " END AS [企業名称R]"
	Else
		xStr = xStr & "," & vstrItemKigyoNM_R & " AS [企業名称R]"
	End If
	xStr = xStr & ",'" & vstrKikan & "' AS [期間]"
	xStr = xStr & ",日別実働F.[年月日] AS [年月日]"
	xStr = xStr & ",RIGHT(日別実働F.[年月日], 2) AS [表示年月日]"
	xStr = xStr & ",LEFT(DATENAME(WEEKDAY,日別実働F.[年月日]), 1) AS [曜日]"
	xStr = xStr & ",日別実働F.[人数] AS [人数]"
'	'実労働時間:小数第3位を切捨
'	xStr = xStr & ",FLOOR(日別実働F.[実労働時間] * 100) / 100 AS [実労働時間]"
	'↓実労働時間:小数第3位を四捨五入 に変更
	xStr = xStr & ",ROUND(日別実働F.[実労働時間] ,2) AS [実労働時間]"
	'人件費:小数第1位を四捨五入
	xStr = xStr & ",ROUND(日別実働F.[人件費] ,0) AS [人件費]"
	xStr = xStr & ",(CASE [M_売上基本].[分析金額]"
	xStr = xStr & " WHEN 2 THEN [A_日別売上F].[純売上] + [A_日別売上F].[消費税]"
	xStr = xStr & " WHEN 3 THEN [A_日別売上F].[純売上]"
	xStr = xStr & " WHEN 0 THEN [A_日別売上F].[総売上] + [A_日別売上F].[消費税] + [A_日別売上F].[値割引税]"
	xStr = xStr & " ELSE [A_日別売上F].[総売上]"
	xStr = xStr & " END) AS [売上]"
	'構成比:(人件費/売上*100)
	xStr = xStr & ",(CASE [M_売上基本].[分析金額]"
	xStr = xStr & " WHEN 2 THEN (CASE WHEN [純売上] + [消費税] = 0 THEN NULL ELSE ROUND(日別実働F.[人件費] / [純売上] + [消費税] * 100 * 10, 0) / 10 END)"
	xStr = xStr & " WHEN 3 THEN (CASE WHEN [純売上] = 0 THEN NULL ELSE ROUND(日別実働F.[人件費] / [純売上] * 100 * 10, 0) / 10 END)"
	xStr = xStr & " WHEN 0 THEN (CASE WHEN [総売上] + [消費税] + [値割引税] = 0 THEN NULL ELSE ROUND(日別実働F.[人件費] / [総売上] + [消費税] + [値割引税] * 100 * 10, 0) / 10 END)"
	xStr = xStr & " ELSE (CASE WHEN [総売上] = 0 THEN NULL ELSE ROUND(日別実働F.[人件費] / [総売上] * 100 * 10, 0) / 10 END)"
	xStr = xStr & " END) AS [構成比]"
	'人時売上高:(売上/実労働時間)
	xStr = xStr & ",CASE WHEN 日別実働F.[実労働時間] = 0"
	xStr = xStr & " THEN NULL"
	xStr = xStr & " ELSE ROUND(("
	xStr = xStr & "(CASE [M_売上基本].[分析金額]"
	xStr = xStr & " WHEN 2 THEN [A_日別売上F].[純売上] + [A_日別売上F].[消費税]"
	xStr = xStr & " WHEN 3 THEN [A_日別売上F].[純売上]"
	xStr = xStr & " WHEN 0 THEN [A_日別売上F].[総売上] + [A_日別売上F].[消費税] + [A_日別売上F].[値割引税]"
	xStr = xStr & " ELSE [A_日別売上F].[総売上]"
	xStr = xStr & " END"
	xStr = xStr & ") / 日別実働F.[実労働時間] * 1000), 0) / 1000"
	xStr = xStr & " END AS [人時売上高]"
	xStr = xStr & ",[A_日別売上F].[客数] AS [客数]"
	'人時接客数:(客数/実労働時間)
	xStr = xStr & ",CASE WHEN 日別実働F.[実労働時間] = 0"
	xStr = xStr & " THEN NULL"
	xStr = xStr & " ELSE ROUND(([A_日別売上F].[客数] / 日別実働F.[実労働時間] * 1000), 0) / 1000"
	xStr = xStr & " END AS [人時接客数]"
'	xStr = xStr & ",FLOOR(日別実働F.ﾎｰﾙ時間 * 100) / 100 AS [ﾎｰﾙ時間]"
	xStr = xStr & ",ROUND(日別実働F.ﾎｰﾙ時間 , 2) AS [ﾎｰﾙ時間]"
	xStr = xStr & ",ROUND(日別実働F.ﾎｰﾙ人件費,0) AS [ﾎｰﾙ人件費]"
'	xStr = xStr & ",FLOOR(日別実働F.ｷｯﾁﾝ時間 * 100) / 100 AS [ｷｯﾁﾝ時間]"
	xStr = xStr & ",ROUND(日別実働F.ｷｯﾁﾝ時間 , 2) AS [ｷｯﾁﾝ時間]"
	xStr = xStr & ",ROUND(日別実働F.ｷｯﾁﾝ人件費,0) AS [ｷｯﾁﾝ人件費]"
	xStr = xStr & "," & vintShainKbn & " AS [社員区分]"
	xStr = xStr & ",部署上位0.[部署上位名称] AS [部署上位名称0]"
	xStr = xStr & ",部署上位1.[部署上位名称] AS [部署上位名称1]"
    xStr = xStr & ",[M_勤怠基本].[勤怠使用区分]"
	'FROM句
	xStr = xStr & " FROM ("
	xStr = xStr & " SELECT"
	xStr = xStr &  " 日別実働時間.[企業CD] AS 企業CD"
	xStr = xStr &  ",日別実働時間.[店舗CD] AS 店舗CD"
	xStr = xStr &  ",日別実働時間.[年月日] AS 年月日"
	xStr = xStr &  ",SUM(日別実働時間.[人数]) AS 人数"
	Select Case vintShainKbn
	Case 0	'全員
		xStr = xStr & ",SUM(日別実働時間.[実労働時間]) AS 実労働時間"
		xStr = xStr & ",SUM(日別実働時間.[人件費]) AS 人件費"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 0 THEN 日別実働時間.[実労働時間] ELSE 0 END) AS ﾎｰﾙ時間"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 0 THEN 日別実働時間.[人件費] ELSE 0 END) AS ﾎｰﾙ人件費"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 1 THEN 日別実働時間.[実労働時間] ELSE 0 END) AS ｷｯﾁﾝ時間"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 1 THEN 日別実働時間.[人件費] ELSE 0 END) AS ｷｯﾁﾝ人件費"
	Case 1	'社員
		xStr = xStr & ",SUM(日別実働時間.[社員実労H]) AS 実労働時間"
		xStr = xStr & ",SUM(日別実働時間.[社員人件費]) AS 人件費"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 0 THEN 日別実働時間.[社員実労H] ELSE 0 END) AS ﾎｰﾙ時間"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 0 THEN 日別実働時間.[社員人件費] ELSE 0 END) AS ﾎｰﾙ人件費"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 1 THEN 日別実働時間.[社員実労H] ELSE 0 END) AS ｷｯﾁﾝ時間"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 1 THEN 日別実働時間.[社員人件費] ELSE 0 END) AS ｷｯﾁﾝ人件費"
	Case 2	'PA
		xStr = xStr & ",SUM(日別実働時間.[PA実労H]) AS 実労働時間"
		xStr = xStr & ",SUM(日別実働時間.[PA人件費]) AS 人件費"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 0 THEN 日別実働時間.[PA実労H] ELSE 0 END) AS ﾎｰﾙ時間"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 0 THEN 日別実働時間.[PA人件費] ELSE 0 END) AS ﾎｰﾙ人件費"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 1 THEN 日別実働時間.[PA実労H] ELSE 0 END) AS ｷｯﾁﾝ時間"
		xStr = xStr & ",SUM(CASE [M_部署].[部署上位CD] WHEN 1 THEN 日別実働時間.[PA人件費] ELSE 0 END) AS ｷｯﾁﾝ人件費"
	End Select
	xStr = xStr & " FROM VB_日別実働時間_月給加算 AS 日別実働時間"
	xStr = xStr & " INNER JOIN [M_部署]"
	xStr = xStr & "   ON [M_部署].[企業CD] = 日別実働時間.[企業CD]"
	xStr = xStr & "  AND [M_部署].[部署CD] = 日別実働時間.[部署CD]"
	xStr = xStr & " GROUP BY"
	xStr = xStr &  " 日別実働時間.[企業CD]"
	xStr = xStr &  ",日別実働時間.[店舗CD]"
	xStr = xStr &  ",日別実働時間.[年月日]"
	xStr = xStr & ") AS 日別実働F"
	xStr = xStr & " LEFT JOIN [M_売上基本]"
	xStr = xStr & "   ON [M_売上基本].[企業CD] = 日別実働F.[企業CD]"
	xStr = xStr & " LEFT JOIN [A_日別売上F]"
	xStr = xStr & "   ON [A_日別売上F].[企業CD] = 日別実働F.[企業CD]"
	xStr = xStr & "  AND [A_日別売上F].[店舗CD] = 日別実働F.[店舗CD]"
	xStr = xStr & "  AND [A_日別売上F].[売上日] = 日別実働F.[年月日]"
	xStr = xStr & " LEFT JOIN [M_企業]"
	xStr = xStr & "   ON [M_企業].[企業CD] = 日別実働F.[企業CD]"
	xStr = xStr & " LEFT JOIN [M_店舗]"
	xStr = xStr & "   ON [M_店舗].[企業CD] = 日別実働F.[企業CD]"
	xStr = xStr & "  AND [M_店舗].[店舗CD] = 日別実働F.[店舗CD]"
	xStr = xStr & " LEFT JOIN [M_部署上位] AS 部署上位0"
	xStr = xStr & "   ON 部署上位0.[企業CD] = 日別実働F.[企業CD]"
	xStr = xStr & "  AND 部署上位0.[部署上位CD] = 0"
	xStr = xStr & " LEFT JOIN [M_部署上位] AS 部署上位1"
	xStr = xStr & "   ON 部署上位1.[企業CD] = 日別実働F.[企業CD]"
	xStr = xStr & "  AND 部署上位1.[部署上位CD] = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = 日別実働F.[企業CD]"
	xStr = xStr & " " & vstrJoinSql
	'WHERE句
	xStr = xStr & " WHERE EXISTS ("
	xStr = xStr & " SELECT * FROM ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") TMP_店舗"
	xStr = xStr & " WHERE TMP_店舗.企業CD=[M_店舗].[企業CD]"
	xStr = xStr & "   AND TMP_店舗.店舗CD=[M_店舗].[店舗CD]"
	xStr = xStr & "   AND TMP_店舗.表示切替日 >= '" & vstrHeitenKitenDay & "'"
	If vstrKigyoCd <> "0" Then
		xStr = xStr & " AND TMP_店舗.企業CD = " & vstrKigyoCd
	End If
	If apblnIsTenpo Then
		xStr = xStr & " AND TMP_店舗.店舗CD = " & apstrLogonTenpoCd
	Else
		If vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
		End IF
	End If
	xStr = xStr & ")"
	xStr = xStr & " AND 日別実働F.[年月日] >= '" & vstrKikanFrom & "'"
	xStr = xStr & " AND 日別実働F.[年月日] <= '" & vstrKikanTo & "'"
	xStr = xStr & " AND ("
	xStr = xStr &     "(日別実働F.人数 <> 0)"
	xStr = xStr & " OR (日別実働F.[ﾎｰﾙ時間] <> 0)"
	xStr = xStr & " OR (日別実働F.[ﾎｰﾙ人件費] <> 0)"
	xStr = xStr & " OR (日別実働F.[ｷｯﾁﾝ時間] <> 0)"
	xStr = xStr & " OR (日別実働F.[ｷｯﾁﾝ人件費] <> 0)"
	xStr = xStr & ")"
	Call asOutputDebugModeSqlLogTxt("afInsertKintaiShukeiList(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertKintaiShukeiList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	If xRecCnt = 0 Then
		'データなし
		apstrMessage = MSG_INF007
		Exit Function
	End If
	
	afInsertKintaiShukeiList = True
	
End Function

Function afInsertWorkBlank(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vstrKikanFrom, ByVal vstrKikanTo, ByVal vstrKikan, ByVal vintShainKbn)
'************************************************************************
'*	関数名			: Function afInsertWorkBlank
'*	機能概要		: 対象日付の空行作成
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vstrServerName  :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vstrKikanFrom   :対象期間From(IN)
'*					: ByVal vstrKikanTo     :対象期間To(IN)
'*					: ByVal vstrKikan       :対象期間(IN)
'*					: ByVal vintShainKbn    :社員区分(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xlngKigyoCd
Dim xlngKigyoCdL
Dim xstrKigyoNmL
Dim xstrKigyoNmR
Dim xintTenpoCd
Dim xstrTenpoNm
Dim xstrTempDate
Dim xSqlYMD
Dim xRecCnt
	
	afInsertWorkBlank = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [企業CD]"
	xStr = xStr & ",ISNULL(CONVERT(VARCHAR, [企業CDL]), 'null') AS 企業CDL"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[企業名称R]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & " FROM [SVB_勤怠集計表_部署]"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & "   AND [ｻｰﾊﾞｰ名] = '" & vstrServerName & "'"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " CASE WHEN [SVB_勤怠集計表_部署].[企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE [SVB_勤怠集計表_部署].[企業CD] END"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[年月日]"
	Call asOutputDebugModeSqlLogTxt("afInsertWorkBlank(report_Control.asp)", xStr)
	
'エラー時も次のステップへ進む
'On Error Resume Next
	
	objRs.Open xStr, objConn
	
	'変数に格納
	xlngKigyoCd		 = objRs("企業CD")
	xlngKigyoCdL	 = objRs("企業CDL")
	xstrKigyoNmL	 = objRs("企業名称L")
	xstrKigyoNmR	 = objRs("企業名称R")
	xintTenpoCd		 = objRs("店舗CD")
	xstrTenpoNm		 = objRs("店舗名称")
	xstrTempDate	 = vstrKikanFrom
	xSqlYMD=""
	
	Do Until objRs.EOF
		'企業or店舗ブレイク
		If  CStr(xlngKigyoCd) <> CStr(objRs("企業CD")) OR _
			CStr(xintTenpoCd) <> CStr(objRs("店舗CD")) Then
			
			Do Until Format(xstrTempDate,"yyyymmdd") > Format(vstrKikanTo,"yyyymmdd")
				If xSqlYMD = "" Then
					xSqlYMD = "SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
				Else
					xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
				End If
				'1日加算
				xstrTempDate = DateAdd("d",1,xstrTempDate)
			Loop
			
			'空行一括作成
			If Not afInsertWorkBlank_ALL(vstrSessionId, vstrCreateDate, vstrServerName, xlngKigyoCd, xlngKigyoCdL, xstrKigyoNmL, xstrKigyoNmR, _
										 xintTenpoCd, xstrTenpoNm, vstrKikan, vintShainKbn, xSqlYMD) Then
				Exit Function
			End If
			
			'変数に格納
			xlngKigyoCd		 = objRs("企業CD")
			xlngKigyoCdL	 = objRs("企業CDL")
			xstrKigyoNmL	 = objRs("企業名称L")
			xstrKigyoNmR	 = objRs("企業名称R")
			xintTenpoCd		 = objRs("店舗CD")
			xstrTenpoNm		 = objRs("店舗名称")
			xstrTempDate	 = vstrKikanFrom
			xSqlYMD=""
		End If
		
		'日付ブレイク
		Do Until Format(xstrTempDate,"yyyymmdd") = Format(objRs("年月日"),"yyyymmdd")
			If xSqlYMD = "" Then
				xSqlYMD = "SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
			Else
				xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
			End If
			'1日加算
			xstrTempDate = DateAdd("d",1,xstrTempDate)
		Loop
		'1日加算
		xstrTempDate = DateAdd("d",1,xstrTempDate)
		
		objRs.MoveNext
		
	Loop
	'終了処理
	Do Until Format(xstrTempDate,"yyyymmdd") > Format(vstrKikanTo,"yyyymmdd")
		If xSqlYMD = "" Then
			xSqlYMD = "SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
		Else
			xSqlYMD = xSqlYMD & " UNION SELECT '" & Format(xstrTempDate,"yyyy/mm/dd") & "' AS 年月日"
		End If
		'1日加算
		xstrTempDate = DateAdd("d",1,xstrTempDate)
	Loop
	'空行一括作成
	If Not afInsertWorkBlank_ALL(vstrSessionId, vstrCreateDate, vstrServerName, xlngKigyoCd, xlngKigyoCdL, xstrKigyoNmL, xstrKigyoNmR, _
								 xintTenpoCd, xstrTenpoNm, vstrKikan, vintShainKbn, xSqlYMD) Then
		Exit Function
	End If
	
	objRs.Close
	
	afInsertWorkBlank = True
	
End Function


Function afInsertWorkBlank_ALL(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vlngKigyoCd, ByVal vlngKigyoCdL, ByVal vstrKigyoNmL, ByVal vstrKigyoNmR, _
							   ByVal vintTenpoCd, ByVal vstrTenpoNm, ByVal vstrKikan, ByVal vintShainKbn, ByVal vSqlYMD)
'************************************************************************
'*	関数名			: Function afInsertWorkBlank_ALL
'*	機能概要		: ワーク作成（空行）
'*	引数			: ByVal vstrSessionId   :セッションID(IN)
'*					: ByVal vstrCreateDate  :作成日時(IN)
'*					: ByVal vstrServerName  :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vlngKigyoCd     :企業CD(IN)
'*					: ByVal vlngKigyoCdL    :企業CDL(IN)
'*					: ByVal vstrKigyoNmL    :企業名称L(IN)
'*					: ByVal vstrKigyoNmR    :企業名称R(IN)
'*					: ByVal vintTenpoCd     :店舗CD(IN)
'*					: ByVal vstrTenpoNm     :店舗名称(IN)
'*					: ByVal vstrKikan       :期間(IN)
'*					: ByVal vintShainKbn    :社員区分(IN)
'*					: ByVal vSqlYMD         :空行登録対象の日付抽出用SQL(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	                : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
Dim xRecCnt
	
	afInsertWorkBlank_ALL = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	If vSqlYMD = "" Then
		afInsertWorkBlank_ALL = True
		Exit Function
	End If
	
	'--------------------------------------------------------------------
	'ワークに空行を挿入
	'--------------------------------------------------------------------
	xStr = "INSERT INTO [SVB_勤怠集計表_部署] "
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[ｻｰﾊﾞｰ名]"
	xStr = xStr & ",[企業CD]"
	xStr = xStr & ",[企業CDL]"
	xStr = xStr & ",[企業名称L]"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[店舗名称]"
	xStr = xStr & ",[企業名称R]"
	xStr = xStr & ",[期間]"
	xStr = xStr & ",[年月日]"
	xStr = xStr & ",[表示年月日]"
	xStr = xStr & ",[曜日]"
	xStr = xStr & ",[人数]"
	xStr = xStr & ",[実労働時間]"
	xStr = xStr & ",[人件費]"
	xStr = xStr & ",[売上]"
	xStr = xStr & ",[構成比]"
	xStr = xStr & ",[人時売上高]"
	xStr = xStr & ",[客数]"
	xStr = xStr & ",[人時接客数]"
	xStr = xStr & ",[ﾎｰﾙ時間]"
	xStr = xStr & ",[ﾎｰﾙ人件費]"
	xStr = xStr & ",[ｷｯﾁﾝ時間]"
	xStr = xStr & ",[ｷｯﾁﾝ人件費]"
	xStr = xStr & ",[社員区分]"
	xStr = xStr & ",[部署上位名称0]"
	xStr = xStr & ",[部署上位名称1]"
    xStr = xStr & ",[勤怠使用区分]"
	xStr = xStr & ") "
	xStr = xStr & "SELECT"
	xStr = xStr & " '" & vstrSessionId & "' AS [SESSIONID]"
	xStr = xStr & ",'" & vstrCreateDate & "' AS [作成日時]"
	xStr = xStr & ",'" & vstrServerName & "' AS [ｻｰﾊﾞｰ名]"
	xStr = xStr & "," & vlngKigyoCd & " AS [企業CD]"
	xStr = xStr & "," & vlngKigyoCdL & " AS [企業CDL]"
	xStr = xStr & ",'" & vstrKigyoNmL & "' AS [企業名称L]"
	xStr = xStr & "," & vintTenpoCd & " AS [店舗CD]"
	xStr = xStr & ",'" & vstrTenpoNm & "' AS [店舗名称]"
	xStr = xStr & ",'" & vstrKigyoNmR & "' AS [企業名称R]"
	xStr = xStr & ",'" & vstrKikan & "' AS [期間]"
	xStr = xStr & ",WK空行年月日.年月日 AS [年月日]"
	xStr = xStr & ",RIGHT(WK空行年月日.年月日, 2) AS [表示年月日]"
	xStr = xStr & ",LEFT(DATENAME(WEEKDAY,WK空行年月日.年月日), 1) AS [曜日]"
	xStr = xStr & ",CASE WHEN WK空行年月日.年月日 > '" & apstrSysDate & "' THEN NULL ELSE 0 END AS [人数]"
	xStr = xStr & ",CASE WHEN WK空行年月日.年月日 > '" & apstrSysDate & "' THEN NULL ELSE 0 END AS [実労働時間]"
	xStr = xStr & ",CASE WHEN WK空行年月日.年月日 > '" & apstrSysDate & "' THEN NULL ELSE 0 END AS [人件費]"
	xStr = xStr & ",NULL AS [売上]"
	xStr = xStr & ",NULL AS [構成比]"
	xStr = xStr & ",NULL AS [人時売上高]"
	xStr = xStr & ",NULL AS [客数]"
	xStr = xStr & ",NULL AS [人時接客数]"
	xStr = xStr & ",CASE WHEN WK空行年月日.年月日 > '" & apstrSysDate & "' THEN NULL ELSE 0 END AS [ﾎｰﾙ時間]"
	xStr = xStr & ",CASE WHEN WK空行年月日.年月日 > '" & apstrSysDate & "' THEN NULL ELSE 0 END AS [ﾎｰﾙ人件費]"
	xStr = xStr & ",CASE WHEN WK空行年月日.年月日 > '" & apstrSysDate & "' THEN NULL ELSE 0 END AS [ｷｯﾁﾝ時間]"
	xStr = xStr & ",CASE WHEN WK空行年月日.年月日 > '" & apstrSysDate & "' THEN NULL ELSE 0 END AS [ｷｯﾁﾝ人件費]"
	xStr = xStr & "," & vintShainKbn & " AS [社員区分]"
	xStr = xStr & ",部署上位0.[部署上位名称] AS [部署上位名称0]"
	xStr = xStr & ",部署上位1.[部署上位名称] AS [部署上位名称1]"
    xStr = xStr & ",[M_勤怠基本].[勤怠使用区分]"
	'FROM句
	xStr = xStr & " FROM (" & vSqlYMD & ") AS WK空行年月日"
	xStr = xStr & " LEFT JOIN [M_部署上位] AS 部署上位0"
	xStr = xStr & "   ON 部署上位0.[企業CD] = " & vlngKigyoCd
	xStr = xStr & "  AND 部署上位0.[部署上位CD] = 0"
	xStr = xStr & " LEFT JOIN [M_部署上位] AS 部署上位1"
	xStr = xStr & "   ON 部署上位1.[企業CD] = " & vlngKigyoCd
	xStr = xStr & "  AND 部署上位1.[部署上位CD] = 1"
	xStr = xStr & " LEFT JOIN [M_勤怠基本]"
	xStr = xStr & "   ON [M_勤怠基本].[企業CD] = " & vlngKigyoCd
	Call asOutputDebugModeSqlLogTxt("afInsertWorkBlank_ALL(report_Control.asp)", xStr)
	
	'INSERT実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afInsertWorkBlank_ALL(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afInsertWorkBlank_ALL = True
	
End Function

'************************************************************************
'*----- ワーク作成前提の関数
'************************************************************************

Function afGetWorkTenpoNameList(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkTenpoNameList
'*	機能概要		: 店舗名リストの取得処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrServerName      :ｻｰﾊﾞｰ名(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
	
	afGetWorkTenpoNameList = False
	
	'SQL文
	xStr = "SELECT DISTINCT"
	xStr = xStr & " TMP_店舗.表示順"
	xStr = xStr & ",M_店舗.店舗名称"
	xStr = xStr & " FROM [SVB_勤怠集計表_部署]"
	xStr = xStr & " INNER JOIN ("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
	xStr = xStr & ") AS TMP_店舗"
	xStr = xStr & "  ON TMP_店舗.企業CD = [SVB_勤怠集計表_部署].[企業CD]"
	xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠集計表_部署].[店舗CD]"
	xStr = xStr & " LEFT JOIN M_店舗"
	xStr = xStr & "  ON M_店舗.企業CD=TMP_店舗.企業CD"
	xStr = xStr & " AND M_店舗.店舗CD=TMP_店舗.店舗CD"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & vstrServerName & "'"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " TMP_店舗.表示順"
	Call asOutputDebugModeSqlLogTxt("afGetWorkTenpoNameList(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG,SQL_DATA_NONE
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetWorkTenpoNameList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetWorkTenpoNameList = True
	
End Function


Function afGetMeisaiDataList(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vstrTenpoIndex, ByVal vintPageBreakKbn, ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetMeisaiDataList
'*	機能概要		: 明細データリストの取得処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrServerName      :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vintPageBreakKbn    :店舗改頁区分(IN)
'*					: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
	
	afGetMeisaiDataList = False
	
	'SQL文
	xStr = afGetMeisaiSelectSql(vstrSessionId, vstrCreateDate, vstrServerName, vstrTenpoIndex, vintPageBreakKbn, False)
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiDataList(report_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetMeisaiDataList(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMeisaiDataList = True
	
End Function

Function afGetReportSelectSql(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vstrTenpoIndex, ByVal vintPageBreakKbn, ByRef rReportSelectSql)
'************************************************************************
'*	関数名			: Function afGetReportSelectSql
'*	機能概要		: ワーク抽出ＳＱＬ構築とデータの存在チェック処理
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrServerName      :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vintPageBreakKbn    :店舗改頁区分(IN)
'*					: ByRef rReportSelectSql：ワーク抽出ＳＱＬ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
	
	afGetReportSelectSql = False
	
	If Not(apblnIsTenpo) Then
		If vstrTenpoIndex <> "" And vstrTenpoIndex <> "0" Then
			'印刷対象指定
			If Not(afUpdateForReport(vstrSessionId, vstrCreateDate, vstrServerName, vstrTenpoIndex)) Then
				Exit Function
			End If
		End If
	End If
	
	'SQL文
	xStr = afGetMeisaiSelectSql(vstrSessionId, vstrCreateDate, vstrServerName, vstrTenpoIndex, vintPageBreakKbn, True)
	Call asOutputDebugModeSqlLogTxt("afGetReportSelectSql(report_Control.asp)", xStr)
	
	Select Case csIsReportDataExist(xStr, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetReportSelectSql(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		apstrMessage = MSG_INF007
		Exit Function
	Case Else
		'SQL_SUCCESS
		rReportSelectSql = xStr
	End Select
	
	afGetReportSelectSql = True
	
End Function

Function afUpdateForReport(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vstrTenpoIndex)
'************************************************************************
'*	関数名			: Function afUpdateForReport
'*	機能概要		: [SVB_勤怠集計表_部署].[帳票出力ﾌﾗｸﾞ]の更新
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrServerName      :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'************************************************************************
Dim xRecCnt
	
	afUpdateForReport = False
	
'エラー時も次のステップへ進む
On Error Resume Next
	
	'まずリセット
	If (Not(apblnIsTenpo) And vstrTenpoIndex <> "0") Then
		'SQL文
		xStr = "UPDATE [SVB_勤怠集計表_部署] SET"
		xStr = xStr & " [帳票出力ﾌﾗｸﾞ] = 0"
		xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
		xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
		xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & vstrServerName & "'"
		Call asOutputDebugModeSqlLogTxt("afUpdateForReport(report_Control.asp):Reset", xStr)
		
		'UPDATE実行
		objConn.execute xStr, xRecCnt
		
		If err<>0 Then
			'DBエラー発生時
			apstrMessage = MSG_ERR001
			apstrDetail = "afUpdateForReport(report_Control.asp):Reset:" & err.Description & "【SQL】" & xStr
			Call asErrorLogTxt(apstrDetail)
			Exit Function
		End If
	End If
	
	
	'SQL文
	xStr = "UPDATE [SVB_勤怠集計表_部署] SET"
	xStr = xStr & " [帳票出力ﾌﾗｸﾞ] = 1"
	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & vstrServerName & "'"
	If Not(apblnIsTenpo) Then
		If vstrTenpoIndex <> "" And vstrTenpoIndex <> "0" Then
			xStr = xStr & " AND EXISTS (SELECT * FROM ("
			xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
			xStr = xStr & ") AS TMP_店舗"
			xStr = xStr & " WHERE TMP_店舗.企業CD = [SVB_勤怠集計表_部署].[企業CD]"
			xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠集計表_部署].[店舗CD]"
			xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
			xStr = xStr & ")"
		End IF
	End If
	Call asOutputDebugModeSqlLogTxt("afUpdateForReport(report_Control.asp)", xStr)
	
	'UPDATE実行
	objConn.execute xStr, xRecCnt
	
	If err<>0 Then
		'DBエラー発生時
		apstrMessage = MSG_ERR001
		apstrDetail = "afUpdateForReport(report_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	End If
	
	afUpdateForReport = True
	
End Function

Function afGetMeisaiSelectSql(ByVal vstrSessionId, ByVal vstrCreateDate, ByVal vstrServerName, ByVal vstrTenpoIndex, ByVal vintPageBreakKbn, ByVal vblnForPrint)
'************************************************************************
'*	関数名			: Function afGetMeisaiSelectSql
'*	機能概要		: 明細データリストの取得SQLの取得
'*	引数			: ByVal vstrSessionId       :セッションID(IN)
'*					: ByVal vstrCreateDate      :作成日時(IN)
'*					: ByVal vstrServerName      :ｻｰﾊﾞｰ名(IN)
'*					: ByVal vstrTenpoIndex      :店舗INDEX(IN)
'*					: ByVal vintPageBreakKbn    :店舗改頁区分(IN)
'*					: ByVal vblnForPrint        :帳票用の場合true(IN)
'*	戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: Rev 12.6.11  No.362 新勤怠管理 ４次 by 吉村
'*	                : Rev 15.9.18 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	                : Rev 19.3.1   No.17_088 勤怠大改修PJ_2次（s-682） by 吉村み
'************************************************************************
	
	xStr = "SELECT"
	xStr = xStr & " [SVB_勤怠集計表_部署].[SESSIONID]"                  '0
	xStr = xStr & ",[SVB_勤怠集計表_部署].[作成日時]"                   '1
	xStr = xStr & ",[SVB_勤怠集計表_部署].[企業CD]"                     '2
	xStr = xStr & ",[SVB_勤怠集計表_部署].[企業CDL]"                    '3
	xStr = xStr & ",[SVB_勤怠集計表_部署].[企業名称L]"                  '4
	xStr = xStr & ",[SVB_勤怠集計表_部署].[店舗CD]"                     '5
	xStr = xStr & ",[SVB_勤怠集計表_部署].[店舗名称]"                   '6
	xStr = xStr & ",[SVB_勤怠集計表_部署].[企業名称R]"                  '7
	xStr = xStr & ",[SVB_勤怠集計表_部署].[期間]"                       '8
	xStr = xStr & ",[SVB_勤怠集計表_部署].[年月日]"                     '9
	xStr = xStr & ",[SVB_勤怠集計表_部署].[表示年月日]"                 '10
	xStr = xStr & ",[SVB_勤怠集計表_部署].[曜日]"                       '11
	xStr = xStr & ",[SVB_勤怠集計表_部署].[人数]"                       '12
	xStr = xStr & ",[SVB_勤怠集計表_部署].[実労働時間]"                 '13
	xStr = xStr & ",[SVB_勤怠集計表_部署].[人件費]"                     '14
	xStr = xStr & ",[SVB_勤怠集計表_部署].[売上]"                       '15
	xStr = xStr & ",[SVB_勤怠集計表_部署].[構成比]"                     '16
	xStr = xStr & ",[SVB_勤怠集計表_部署].[人時売上高]"                 '17
	xStr = xStr & ",[SVB_勤怠集計表_部署].[客数]"                       '18
	xStr = xStr & ",[SVB_勤怠集計表_部署].[人時接客数]"                 '19
	xStr = xStr & ",[SVB_勤怠集計表_部署].[ﾎｰﾙ時間]"                    '20
	xStr = xStr & ",[SVB_勤怠集計表_部署].[ﾎｰﾙ人件費]"                  '21
	xStr = xStr & ",[SVB_勤怠集計表_部署].[ｷｯﾁﾝ時間]"                   '22
	xStr = xStr & ",[SVB_勤怠集計表_部署].[ｷｯﾁﾝ人件費]"                 '23
	xStr = xStr & ",[SVB_勤怠集計表_部署].[社員区分]"                   '24
	xStr = xStr & ",[SVB_勤怠集計表_部署].[部署上位名称0]"              '25
	xStr = xStr & ",[SVB_勤怠集計表_部署].[部署上位名称1]"              '26
	xStr = xStr & ",[SVB_勤怠集計表_部署].[帳票出力ﾌﾗｸﾞ]"               '27

	If vintPageBreakKbn = 1 Then
		xStr = xStr & ",RIGHT('0000000'+convert(varchar,[SVB_勤怠集計表_部署].[企業CD]),8)"
		xStr = xStr & "+RIGHT('000'+convert(varchar,[SVB_勤怠集計表_部署].[店舗CD]),4) AS 改ページキー"                            '28
	Else
		xStr = xStr & ",RIGHT('0000000'+convert(varchar,[SVB_勤怠集計表_部署].[企業CD]),8) AS 改ページキー"                        '28
	End If
	If Not(vblnForPrint) Then
		xStr = xStr & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = [SVB_勤怠集計表_部署].[年月日])"
		xStr = xStr & " THEN 'colorHoliday'"
		xStr = xStr & " ELSE 'colorWeekday' + CAST(DATEPART(w, CAST([SVB_勤怠集計表_部署].[年月日] AS DATETIME)) AS VARCHAR)"
		xStr = xStr & " END AS cssclass"                                                                                           '29
		If apintFcMode = 3 Then
			xStr = xStr & ",convert(varchar,[SVB_勤怠集計表_部署].[企業CD]) + ' ' + ISNULL(企業R.[企業略称], '') AS 企業名称"      '30
		Else
			xStr = xStr & ",CASE WHEN [SVB_勤怠集計表_部署].[企業CD] = " & apstrLogonKigyoCd
			xStr = xStr & " THEN '(自企業)'"
			xStr = xStr & " ELSE convert(varchar,[SVB_勤怠集計表_部署].[企業CD]) + ' ' + ISNULL(企業R.[企業略称], '')"
			xStr = xStr & " END AS 企業名称"                                                                                       '30
		End If
    Else
        xStr = xStr & ",0  AS cssclass"                                                                                            '29
        xStr = xStr & ",''  AS 企業名称"                                                                                           '30
	End If

	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("SVB_勤怠集計表_部署.実労働時間","実労働時間_60")                       '31
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("SVB_勤怠集計表_部署.ﾎｰﾙ時間","ﾎｰﾙ時間_60")                             '32
	xStr = xStr & "," & cfConvertDecimalToSexagesimalSql("SVB_勤怠集計表_部署.ｷｯﾁﾝ時間","ｷｯﾁﾝ時間_60")                           '33
	xStr = xStr & ",CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WHERE [M_祝祭日].[年月日] = SVB_勤怠集計表_部署.[年月日])"        '34
	xStr = xStr & "      THEN '2'"
	xStr = xStr & "      WHEN CAST(DATEPART(w, CAST(SVB_勤怠集計表_部署.[年月日] AS DATETIME)) AS VARCHAR) = '1'"
	xStr = xStr & "      THEN '2'"
	xStr = xStr & "      WHEN CAST(DATEPART(w, CAST(SVB_勤怠集計表_部署.[年月日] AS DATETIME)) AS VARCHAR) = '7'"
	xStr = xStr & "      THEN '1'"
	xStr = xStr & "      ELSE '0'"
	xStr = xStr & " END AS [曜日区分]"
	xStr = xStr & ",店舗別勤怠設定.[時間表示方法]"                                                                               '35
    xStr = xStr & ",[SVB_勤怠集計表_部署].[勤怠使用区分]"                                                                        '36
	xStr = xStr & " FROM [SVB_勤怠集計表_部署]"
	If Not(vblnForPrint) Then
		xStr = xStr & " LEFT JOIN [M_企業] AS 企業R ON 企業R.[企業CD] = [SVB_勤怠集計表_部署].[企業CD]"
	End If
	xStr = xStr & " LEFT JOIN [VM_店舗別勤怠設定] AS 店舗別勤怠設定"
	xStr = xStr & "   ON 店舗別勤怠設定.[企業CD] = [SVB_勤怠集計表_部署].[企業CD]"
	xStr = xStr & "  AND 店舗別勤怠設定.[店舗CD] = [SVB_勤怠集計表_部署].[店舗CD]"

	xStr = xStr & " WHERE [SESSIONID] = '" & vstrSessionId & "'"
	xStr = xStr & " AND [作成日時] = '" & vstrCreateDate & "'"
	xStr = xStr & " AND [ｻｰﾊﾞｰ名] = '" & vstrServerName & "'"
	If Not(apblnIsTenpo) Then
		If vstrTenpoIndex <> "" And vstrTenpoIndex <> "0" Then
			If vblnForPrint Then
				xStr = xStr & " AND [帳票出力ﾌﾗｸﾞ] = 1"
			Else
				xStr = xStr & " AND EXISTS (SELECT * FROM ("
				xStr = xStr & cfGetTenpoSelectSqlSubQuery(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId)
				xStr = xStr & ") AS TMP_店舗"
				xStr = xStr & " WHERE TMP_店舗.企業CD = [SVB_勤怠集計表_部署].[企業CD]"
				xStr = xStr & " AND TMP_店舗.店舗CD = [SVB_勤怠集計表_部署].[店舗CD]"
				xStr = xStr & " AND TMP_店舗.表示順 IN (" & vstrTenpoIndex & ")"
				xStr = xStr & ")"
			End IF
		End If
	End If
	xStr = xStr & " ORDER BY"
	xStr = xStr & " CASE WHEN [SVB_勤怠集計表_部署].[企業CD] = " & apstrLogonKigyoCd & " THEN 0 ELSE [SVB_勤怠集計表_部署].[企業CD] END"
	xStr = xStr & ",[店舗CD]"
	xStr = xStr & ",[年月日]"
	afGetMeisaiSelectSql = xStr
	
End Function
%>
