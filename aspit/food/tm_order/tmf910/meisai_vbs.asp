<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apintMaxCount			'データ表示件数
	Dim aplngRcdNumber			'データレコード位置
	
	Dim apKigyoSyokuzaiCd		'企業食材CD
	Dim apSyokuzaiId			'食材ID
	Dim apSyokuzaiIdEda			'食材枝番
	
	Dim apKigyoSyokuzaiList()	'企業食材情報
	Dim apGyousyaSyokuzaiList()	'業者食材情報
	

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList

	'--------------------------------------------------
	'【tmf910】前画面からの引継値を取得
	'--------------------------------------------------
	'表示件数
	apintMaxCount	= cfRequestToCInt("sel_MaxCount", P_CON_MAX_COUNT_DEFAULT)
	aplngRcdNumber	= 0
	
	'★★★食材承認一覧から企業食材CD、食材IDを取得
	apKigyoSyokuzaiCd	= Trim(CStr(Request("hidSyokuzaiCD")))
	apSyokuzaiId		= Trim(CLng(Request("hidSyokuzaiID")))
	apSyokuzaiIdEda		= 1

	'--------------------------------------------------
	'【tmf910】セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If

	'地区リストの存在チェック
	If Not cfIsExistChikuList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 4
		Exit Sub
	End If

	asKigyoSyokuzai_Infomation()
	asGyousyaSyokuzai_Infomation()
	
End Sub
%>
<%
Sub asKigyoSyokuzai_Infomation()
'************************************************************************
'*  関数名      : Function asKigyoSyokuzai_Infomation()
'*  機能概要    : 企業食材情報の取得
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xListCnt

	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = Left(cfSetDatetime(),10)
    
    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "		 K_TABLE.企業食材CD "
	xSql = xSql & "		,K_TABLE.企業食材名称 +  Case When G_SYOKU.規格 = '' Then ''  Else  '【'+G_SYOKU.規格+ '】' End "
	xSql = xSql & "FROM "
	xSql = xSql & "		M_企業食材 K_TABLE "
	xSql = xSql & "LEFT JOIN "
	xSql = xSql & "		M_業者企業食材 G_SYOKU "	
	xSql = xSql & "	ON(	CASE WHEN ISNULL(K_TABLE.新仕入先開始日 , '9999/99/99') > ? "
	Call xParameterList.AddVarchar(xstrSysDate,10)
	xSql = xSql & "		THEN K_TABLE.旧食材ID "
	xSql = xSql & "		ELSE K_TABLE.新食材ID "
	xSql = xSql & "		END "
	xSql = xSql & "		) = G_SYOKU.食材ID "
	xSql = xSql & " WHERE "
	xSql = xSql & " G_SYOKU.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND	G_SYOKU.企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apKigyoSyokuzaiList ,"asKigyoSyokuzai_Infomation(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		'DBアクセスエラー
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		exit Sub
	Case SQL_DATA_NONE
		'DBアクセスエラー
		apintDefault_ErrCd = 3
		Set xParameterList = Nothing
		exit Sub
	End Select
	Set xParameterList = Nothing
	
End Sub
%>

<%
Sub asGyousyaSyokuzai_Infomation()
'************************************************************************
'*  関数名      : Function asGyousyaSyokuzai_Infomation()
'*  機能概要    : 設定業者食材情報の取得
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
'*              : Rev 16.6.28  No.16_023 発注締不正防止対応分 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xstrSysDate
	Dim xListCnt

	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
    xstrSysDate = Left(cfSetDatetime(),10)

    Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT "
	xSql = xSql & "		 ROW_NUMBER() OVER (ORDER BY 食材ID, 食材ID枝番) NO "
	xSql = xSql & "		,G_SYOKU2.食材ID "
	xSql = xSql & "		,Case When G_SYOKU2.食材ID枝番 = 0 Then 1 Else G_SYOKU2.食材ID枝番 End "
	xSql = xSql & "		,G_SYOKU2.業者名 "
	xSql = xSql & "		,G_SYOKU2.食材名 + Case When G_SYOKU2.規格 = '' Then ''  Else  '【'+G_SYOKU2.規格+ '】' End "
	xSql = xSql & "		,G_SYOKU2.発注入数 "
	xSql = xSql & "		,G_SYOKU2.発注単価 "
	xSql = xSql & "		,G_SYOKU2.発注単位名 "
	xSql = xSql & "		,G_SYOKU2.単価単位名 "
	xSql = xSql & " FROM "
	xSql = xSql & " 	(SELECT  G_1KAME.食材ID 食材ID "
	xSql = xSql & " 	 		,0 食材ID枝番 "
	xSql = xSql & " 			,G_SHIIRE.仕入先略称 業者名 "
	xSql = xSql & " 			,G_1KAME.業者食材CD 食材CD "
	xSql = xSql & " 			,G_1KAME.業者食材名称 食材名 "
	xSql = xSql & " 			,G_1KAME.規格 規格 "
	xSql = xSql & " 			,G_1KAME.発注入数 発注入数 "
	xSql = xSql & " 			,(CASE WHEN ISNULL(G_1KAME.新単価開始日, '9999/99/99') > ? "
	Call xParameterList.AddVarchar(xstrSysDate,19)
	xSql = xSql & " 				  THEN CASE WHEN G_1KAME.店舗旧単価適用区分 = 0 THEN (G_1KAME.店舗旧売価 + 100)/100 * G_1KAME.本部旧売価"
    xSql = xSql & "                        WHEN G_1KAME.店舗旧単価適用区分 = 1 THEN G_1KAME.店舗旧売価 + G_1KAME.本部旧売価 "
    xSql = xSql & "                        WHEN G_1KAME.店舗旧単価適用区分 = 2 THEN G_1KAME.店舗旧売価 END"
	xSql = xSql & " 				  ELSE CASE WHEN G_1KAME.店舗新単価適用区分 = 0 THEN (G_1KAME.店舗新売価 + 100)/100 * G_1KAME.本部新売価"
    xSql = xSql & "                        WHEN G_1KAME.店舗新単価適用区分 = 1 THEN G_1KAME.店舗新売価 + G_1KAME.本部新売価 "
    xSql = xSql & "                        WHEN G_1KAME.店舗新単価適用区分 = 2 THEN G_1KAME.店舗新売価 END"
	xSql = xSql & " 				  END ) 発注単価 "
	xSql = xSql & " 			,H_TANNI.単位名称 発注単位名 "
	xSql = xSql & " 			,T_TANNI.単位名称 単価単位名 "
	xSql = xSql & "				,G_1KAME.企業CD 企業CD "
	xSql = xSql & "				,G_1KAME.企業食材CD  企業食材CD "
	xSql = xSql & " 	FROM	M_業者企業食材 G_1KAME "
	xSql = xSql & " 	LEFT JOIN M_企業仕入先 G_SHIIRE  "
	xSql = xSql & " 		   ON G_1KAME.業者CD = G_SHIIRE.仕入先CD "
	xSql = xSql & " 		  AND G_1KAME.企業CD = G_SHIIRE.企業CD "
	xSql = xSql & " 	LEFT JOIN M_単位 H_TANNI "
	xSql = xSql & " 		   ON G_1KAME.発注単位 = H_TANNI.単位CD "
	xSql = xSql & " 	LEFT JOIN M_単位 T_TANNI "
	xSql = xSql & " 		   ON G_1KAME.単価単位 = T_TANNI.単位CD	 "
	xSql = xSql & " 	WHERE  G_1KAME.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " UNION "
	xSql = xSql & " 	SELECT   G_2KAME.食材ID 食材ID "
	xSql = xSql & " 		 	,G_2KAME.食材ID枝番 食材ID枝番 "
	xSql = xSql & " 			,G_SHIIRE.仕入先略称 業者名 "
	xSql = xSql & " 			,G_1KAME.業者食材CD 食材CD "
	xSql = xSql & " 			,G_1KAME.業者食材名称 食材名 "
	xSql = xSql & " 			,G_1KAME.規格 規格 "
	xSql = xSql & " 			,G_2KAME.発注入数 発注入数 "
	xSql = xSql & " 			,(CASE WHEN ISNULL(G_2KAME.新単価開始日, '9999/99/99') > ? "
	Call xParameterList.AddVarchar(xstrSysDate,19)
	xSql = xSql & " 				  THEN CASE WHEN G_2KAME.店舗旧単価適用区分 = 0 THEN (G_2KAME.店舗旧売価 + 100)/100 * G_2KAME.本部旧売価"
    xSql = xSql & "                        WHEN G_2KAME.店舗旧単価適用区分 = 1 THEN G_2KAME.店舗旧売価 + G_2KAME.本部旧売価 "
    xSql = xSql & "                        WHEN G_2KAME.店舗旧単価適用区分 = 2 THEN G_2KAME.店舗旧売価 END"
	xSql = xSql & " 				  ELSE CASE WHEN G_2KAME.店舗新単価適用区分 = 0 THEN (G_2KAME.店舗新売価 + 100)/100 * G_2KAME.本部新売価"
    xSql = xSql & "                        WHEN G_2KAME.店舗新単価適用区分 = 1 THEN G_2KAME.店舗新売価 + G_2KAME.本部新売価 "
    xSql = xSql & "                        WHEN G_2KAME.店舗新単価適用区分 = 2 THEN G_2KAME.店舗新売価 END"
	xSql = xSql & " 				  END ) 発注単価 "
	xSql = xSql & " 			,H_TANNI.単位名称 発注単位名 "
	xSql = xSql & " 			,T_TANNI.単位名称 単価単位名 "
	xSql = xSql & "				,G_1KAME.企業CD 企業CD "
	xSql = xSql & "				,G_1KAME.企業食材CD  企業食材CD "
	xSql = xSql & " 	FROM  	M_業者企業食材_単価 G_2KAME "
	xSql = xSql & " 	LEFT JOIN M_業者企業食材 G_1KAME "
	xSql = xSql & " 		 ON	  G_2KAME.食材ID = G_1KAME.食材ID "
	xSql = xSql & " 	LEFT JOIN M_企業仕入先 G_SHIIRE "
	xSql = xSql & " 		 ON	  G_1KAME.業者CD = G_SHIIRE.仕入先CD "
	xSql = xSql & " 		 AND  G_1KAME.企業CD = G_SHIIRE.企業CD "
	xSql = xSql & " 	LEFT JOIN M_単位 H_TANNI  "
	xSql = xSql & " 		 ON	  G_2KAME.発注単位 = H_TANNI.単位CD "
	xSql = xSql & " 	LEFT JOIN M_単位 T_TANNI "
	xSql = xSql & " 		 ON	  G_1KAME.単価単位 = T_TANNI.単位CD "
	xSql = xSql & " 	WHERE 	  G_1KAME.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " 	) G_SYOKU2 "
	xSql = xSql & " WHERE "
	xSql = xSql & "				G_SYOKU2.企業CD = ? "
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & "	AND			G_SYOKU2.企業食材CD = ? "
	Call xParameterList.AddVarchar(apKigyoSyokuzaiCd,13)
	xSql = xSql & " ORDER BY "
	xSql = xSql & "				G_SYOKU2.食材ID	 "
	xSql = xSql & "				,G_SYOKU2.食材ID枝番 "
	
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, apGyousyaSyokuzaiList ,"asGyousyaSyokuzai_Infomation(meisai_vbs.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG
		'DBアクセスエラー
		apintDefault_ErrCd = 99
		Set xParameterList = Nothing
		exit Sub
	Case SQL_DATA_NONE
		'DBアクセスエラー
		apintDefault_ErrCd = 3
		Set xParameterList = Nothing
		exit Sub
	End Select
	Set xParameterList = Nothing
	
End Sub
%>
