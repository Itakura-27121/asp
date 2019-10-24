<!-- common_ajax.asp -->
<%
Response.Charset = "Shift_JIS"
	
Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 研修者の枠組み・在籍期間の研修者データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx

	'帳票設定取得用
	Dim xJoinSql
	Dim xItemKigyoL_CD
	Dim xItemKigyoL_NM
	Dim xItemKigyoR_LB
	Dim xItemKigyoR_CD
	Dim xItemKigyoR_NM
	Dim xItemTenpoNM

	afInsertWork_MeisaiSearch = False

	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetBatchParamRptDispConf(Trim(CStr(Session("wk_ComCD"))), Trim(CStr(Session("wk_BrcCD"))), Trim(CStr(Session("wk_ComType"))), "M_店舗", "企業CD", "店舗CD" _
	                                  ,xJoinSql, xItemKigyoL_CD, xItemKigyoL_NM, xItemKigyoR_LB, xItemKigyoR_CD, xItemKigyoR_NM, xItemTenpoNM, False) Then
		Exit Function
	End If
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVB_研修者一覧] "
	xSql = xSql & "([SESSIONID]"'0
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[ｻｰﾊﾞｰ名]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業CDL]"
	xSql = xSql & ",[企業名称L]"
	xSql = xSql & ",[企業名称R]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[社員CD]"
	xSql = xSql & ",[氏名]"'10
	xSql = xSql & ",[社員区分]"
	xSql = xSql & ",[入社日]"
	xSql = xSql & ",[研修期間区分]"
	xSql = xSql & ",[研修在籍期間月日区分]"
	xSql = xSql & ",[研修期間]"
	xSql = xSql & ",[研修完了日]"
	xSql = xSql & ",[研修完了日実績値]"
	xSql = xSql & ",[前回出勤日]"
	xSql = xSql & ",[前回出勤日実績値]"
	xSql = xSql & ",[出力日]"'20
	xSql = xSql & ",[出力時点実績値]"
	xSql = xSql & ",[研修完了ﾌﾗｸﾞ]"
	xSql = xSql & ",[選択研修完了日]"'
	xSql = xSql & ",[行番号]"'24
	xSql = xSql & ",[明細罫線出力ﾌﾗｸﾞ]"'24
	xSql = xSql & ",[表示区分]"'24
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT"
	xSql = xSql & " ? AS [SESSIONID]"                                           'SESSIONID(0)
	xSql = xSql & ",? AS [作成日時]"                                            '作成日時
	xSql = xSql & ",? ｻｰﾊﾞｰ名 "                                                'ｻｰﾊﾞｰ名
	Call xParameterList.AddVarchar(Session.SessionID, 20) 'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	Call xParameterList.AddVarchar(cfGetServerName(), 20) 'ｻｰﾊﾞｰ名, varchar(20)
	xSql = xSql & ",M_社員.企業CD AS [企業CD]"                                  '企業CD
	xSql = xSql & ", " & xItemKigyoL_CD & " 企業CDL "                           '企業CDL
	xSql = xSql & ", " & xItemKigyoL_NM & " 企業名称L "                         '企業名称L
	xSql = xSql & ", " & xItemKigyoR_NM & " 企業名称R "                         '企業名称R

	xSql = xSql & ",CASE WHEN IsNull(M_社員.新店舗開始日,'9999/99/99') > 日付切替情報.出力日 "	'店舗CD
	xSql = xSql & "      THEN M_社員.店舗CD "
	xSql = xSql & "      ELSE M_社員.新店舗CD "
	xSql = xSql & "      END 店舗CD "
	
	xSql = xSql & ",M_店舗.店舗名称 店舗名称"	                                '店舗名称
	xSql = xSql & ",M_社員.社員CD 社員CD"                                       '社員CD
	xSql = xSql & ",M_社員.氏名 氏名"                                           '氏名
	xSql = xSql & ",M_社員.社員区分 社員区分"                                   '社員区分
	xSql = xSql & ",M_社員.入社年月日 入社日"                                   '入社日
	xSql = xSql & ",WK研修情報.研修期間区分  "                                  '研修期間区分
	xSql = xSql & ",WK研修情報.研修在籍期間月日区分  "                          '研修在籍期間月日区分
	xSql = xSql & ",WK研修情報.研修期間  "                                      '研修期間
	
	xSql = xSql & ",CASE WHEN WK研修情報.研修期間区分 = 0 " '[条件：在籍期間]
	xSql = xSql & "      THEN CASE WHEN WK研修情報.研修在籍期間月日区分 = 0 " '[条件：月(0)or日(1)]
	xSql = xSql & "                THEN CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(m,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN CONVERT(char,DATEADD(d,-1,DATEADD(m,WK研修情報.研修期間,M_社員.入社年月日)),111) "
	xSql = xSql & "                          ELSE '' END "
	xSql = xSql & "                ELSE CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(d,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN CONVERT(char,DATEADD(d,-1,DATEADD(d,WK研修情報.研修期間,M_社員.入社年月日)),111) "
	xSql = xSql & "                          ELSE '' END "
	xSql = xSql & "                END "
	xSql = xSql & "       ELSE '' END 研修完了日"                               '研修完了日？,M_社員.研修完了日

	xSql = xSql & ",CASE WHEN WK研修情報.研修期間区分 = 0 " '[条件：在籍期間]
	xSql = xSql & "      THEN CASE WHEN WK研修情報.研修在籍期間月日区分 = 0 " '[条件：月(0)or日(1)]
	xSql = xSql & "                THEN CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(m,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN WK研修情報.研修期間 "
	xSql = xSql & "                          ELSE 0 END "
	xSql = xSql & "                ELSE CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(d,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN WK研修情報.研修期間 "
	xSql = xSql & "                          ELSE 0 END "
	xSql = xSql & "                END "
	xSql = xSql & "       ELSE 0 END 研修完了日実績値 "                        '研修完了日実績値
	
	xSql = xSql & ",''前回出勤日"                                               '前回出勤日
	xSql = xSql & ",0 前回出勤日実績値"                                         '前回出勤日実績値
	xSql = xSql & ",日付切替情報.出力日 "                                       '出力日

	xSql = xSql & ",CASE WHEN WK研修情報.研修期間区分 = 0 " '[条件：在籍期間]
	xSql = xSql & "      THEN CASE WHEN WK研修情報.研修在籍期間月日区分 = 0 " '[条件：月(0)or日(1)]
	xSql = xSql & "                THEN  DATEDIFF(m, M_社員.入社年月日, 日付切替情報.出力日) - 1  "
	xSql = xSql & "                ELSE  DATEDIFF(d, M_社員.入社年月日, 日付切替情報.出力日)  + 1  END "
	xSql = xSql & "      WHEN WK研修情報.研修期間区分 = 1 "
	xSql = xSql & "      THEN COUNT(B勤怠F.年月日) "
	xSql = xSql & "      ELSE IsNull(SUM(B勤怠F.実労働時間),0) "
	xSql = xSql & "      END 出力時点実績値 "                                   '出力時点実績値

	xSql = xSql & ",CASE WHEN WK研修情報.研修期間区分 = 0 " '[条件：在籍期間]
	xSql = xSql & "      THEN CASE WHEN WK研修情報.研修在籍期間月日区分 = 0 " '[条件：月(0)or日(1)]
	xSql = xSql & "                THEN CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(m,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN 0 "      '研修完了
	xSql = xSql & "                          ELSE 9 END "  '研修未完了
	xSql = xSql & "                ELSE CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(d,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN 0 "	   '研修完了
	xSql = xSql & "                          ELSE 9 END "  '研修未完了
	xSql = xSql & "                END "
	xSql = xSql & "       ELSE 0 END 研修完了ﾌﾗｸﾞ "                           '研修完了ﾌﾗｸﾞ

	xSql = xSql & ",CASE WHEN WK研修情報.研修期間区分 = 0 " '[条件：在籍期間]
	xSql = xSql & "      THEN CASE WHEN WK研修情報.研修在籍期間月日区分 = 0 " '[条件：月(0)or日(1)]
	xSql = xSql & "                THEN CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(m,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN CONVERT(char,DATEADD(d,-1,DATEADD(m,WK研修情報.研修期間,M_社員.入社年月日)),111) "
	xSql = xSql & "                          ELSE '' END "
	xSql = xSql & "                ELSE CASE WHEN CONVERT(char,DATEADD(d,-1,DATEADD(d,WK研修情報.研修期間,M_社員.入社年月日)),111) <= 日付切替情報.出力日 "
	xSql = xSql & "                          THEN CONVERT(char,DATEADD(d,-1,DATEADD(d,WK研修情報.研修期間,M_社員.入社年月日)),111) "
	xSql = xSql & "                          ELSE '' END "
	xSql = xSql & "                END "
	xSql = xSql & "       ELSE '' END 選択研修完了日"                           '選択研修完了日
	
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & "           M_社員.企業CD"
	xSql = xSql & "         , CASE WHEN IsNull(M_社員.新店舗開始日, '9999/99/99') > '2014/09/10' "
    xSql = xSql & "                 THEN M_社員.店舗CD "
    xSql = xSql &                  "ELSE M_社員.新店舗CD "
    xSql = xSql & "                 END "
     xSql = xSql & "        ,M_社員.社員区分"
    xSql = xSql & "         ,M_社員.社員CD"
	xSql = xSql & ") AS 行番号"                                                 '行番号
	xSql = xSql & ",CASE WHEN "
	xSql = xSql & "             ROW_NUMBER() OVER( "
    xSql = xSql & "                PARTITION BY "
    xSql = xSql & "                    M_社員.企業CD "
    xSql = xSql & "                  , CASE WHEN IsNull(M_社員.新店舗開始日, '9999/99/99') > '2014/09/10' "
    xSql = xSql & "                         THEN M_社員.店舗CD "
    xSql = xSql & "                          ELSE M_社員.新店舗CD "
    xSql = xSql & "                          END "
    xSql = xSql & "                 ORDER BY "
    xSql = xSql & "                  M_社員.企業CD "
    xSql = xSql & "                  , CASE WHEN IsNull(M_社員.新店舗開始日, '9999/99/99') > '2014/09/10' "
    xSql = xSql & "                       THEN M_社員.店舗CD "
    xSql = xSql & "                       ELSE M_社員.新店舗CD "
    xSql = xSql & "                       END "
    xSql = xSql & "                  , M_社員.社員区分 "
    xSql = xSql & "                  , M_社員.社員CD "
    xSql = xSql & "  ) % 3 = 0 THEN 1 ELSE 0 END " 								'明細罫線出力ﾌﾗｸﾞ
    xSql = xSql & ",1 " 														'表示区分
	xSql = xSql & " FROM M_社員 WITH(NOLOCK)"
	'----------------------------------------------
	'FC店舗による日付切替時刻取得
	'----------------------------------------------
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & "             SELECT "
	xSql = xSql & "             M店舗.企業CD "
	xSql = xSql & "            ,M店舗.店舗CD "
	xSql = xSql & "			   ,LEFT(CASE WHEN M店舗.日付切替時刻 <= ?" 
	xSql = xSql & "      			 THEN CASE WHEN M店舗.日付切替区分 = 0 "
	xSql = xSql & "                            THEN ? "
	xSql = xSql & "                            ELSE CONVERT(char, DATEADD(d, +1, ?), 111) END "
	xSql = xSql & "                  ELSE CASE WHEN M店舗.日付切替区分 = 0  "
	xSql = xSql & "                            THEN CONVERT(char, DATEADD(d, -1, ?), 111) "
	xSql = xSql & "                             ELSE ? END "
	xSql = xSql & "                  END,10) 出力日 "
	Call xParameterList.AddVarchar(Mid(apstrWorkCreateDate,12,5), 5)			'作成日時, varchar(5)
	Call xParameterList.AddVarchar(LEFT(apstrWorkCreateDate, 10), 10)			'作成日時, varchar(10)
	Call xParameterList.AddVarchar(LEFT(apstrWorkCreateDate, 10), 10)			'作成日時, varchar(10)
	Call xParameterList.AddVarchar(LEFT(apstrWorkCreateDate, 10), 10)			'作成日時, varchar(10)
	Call xParameterList.AddVarchar(LEFT(apstrWorkCreateDate, 10), 10)			'作成日時, varchar(10)
	xSql = xSql & "  		   FROM( "
    xSql = xSql & "        		    SELECT "
	xSql = xSql & "            		      M_店舗.企業CD "
    xSql = xSql & "  					, M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "   					, M_店舗.店舗CD "
	xSql = xSql & "   					, M勤怠基本.日付切替時刻 "
	xSql = xSql & "   					, M勤怠基本.日付切替区分 "
	xSql = xSql & "   					, M_企業修正.FC店舗設定 "
    xSql = xSql & " 				FROM "
    xSql = xSql & "   					M_店舗 "
	xSql = xSql & " 				LEFT JOIN M_企業修正 "
	xSql = xSql & "  					   ON M_店舗.FCｵｰﾅｰ企業CD = M_企業修正.企業CD "
	xSql = xSql & " 				LEFT JOIN (SELECT 日付切替時刻,日付切替区分,M_勤怠基本.企業CD "
    xSql = xSql & "         				     FROM M_勤怠基本 "
	xSql = xSql & " 						  ) M勤怠基本 "
	xSql = xSql & " 			 	       ON M勤怠基本.企業CD = CASE WHEN M_店舗.FCｵｰﾅｰ企業CD <> 0  AND M_企業修正.FC店舗設定 =1  "
	xSql = xSql & " 						                          THEN M_店舗.FCｵｰﾅｰ企業CD  "
	xSql = xSql & " 											      ELSE M_店舗.企業CD END "
	xSql = xSql & " 			) M店舗 "
	xSql = xSql & "           ) 日付切替情報"
	xSql = xSql & " 	   ON 日付切替情報.企業CD = M_社員.企業CD "
	xSql = xSql & " 	  AND 日付切替情報.店舗CD = M_社員.店舗CD "
	'----------------------------------------------
	'研修期間・研修在籍期間月日区分・研修期間取得
	'----------------------------------------------
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql & "             SELECT M_社員.企業CD "
	xSql = xSql & "                   ,M_社員.社員CD "
	xSql = xSql & "                   ,CASE WHEN M_社員.研修期間設定区分 = 1 "                        '研修期間区分
	xSql = xSql & "                         THEN M_社員.研修期間区分 "
	xSql = xSql & "                         ELSE CASE WHEN M_社員.社員区分 = 0 THEN M_勤怠基本.社員研修期間区分 "
	xSql = xSql & "                                   WHEN M_社員.社員区分 = 1 THEN M_勤怠基本.パート研修期間区分 "
	xSql = xSql & "                                   ELSE M_勤怠基本.アルバイト研修期間区分 END "
	xSql = xSql & "                    END 研修期間区分"
	
	xSql = xSql & "                   ,CASE WHEN M_社員.研修期間設定区分 = 1 "                        '研修在籍期間月日区分
	xSql = xSql & "                         THEN M_社員.研修在籍期間月日区分 "
	xSql = xSql & "                         ELSE CASE WHEN M_社員.社員区分 = 0 THEN M_勤怠基本.社員研修在籍期間月日区分 "
	xSql = xSql & "                                   WHEN M_社員.社員区分 = 1 THEN M_勤怠基本.パート研修在籍期間月日区分 "
	xSql = xSql & "                                   ELSE M_勤怠基本.アルバイト研修在籍期間月日区分 END "
	xSql = xSql & "                    END 研修在籍期間月日区分"
	
	xSql = xSql & "                   ,CASE WHEN M_社員.研修期間設定区分 = 1 "                        '研修期間
	xSql = xSql & "                         THEN M_社員.研修期間 "
	xSql = xSql & "                         ELSE CASE WHEN M_社員.社員区分 = 0 THEN M_勤怠基本.社員研修期間 "
	xSql = xSql & "                                   WHEN M_社員.社員区分 = 1 THEN M_勤怠基本.パート研修期間 "
	xSql = xSql & "                                   ELSE M_勤怠基本.アルバイト研修期間 END "
	xSql = xSql & "                    END 研修期間"
	xSql = xSql & "               FROM M_社員 "
	xSql = xSql & "               LEFT JOIN M_勤怠基本 "
	xSql = xSql & "                      ON M_勤怠基本.企業CD = M_社員.企業CD "
	xSql = xSql & "         ) WK研修情報 "
	xSql = xSql & "        ON WK研修情報.企業CD = M_社員.企業CD "
	xSql = xSql & "       AND WK研修情報.社員CD = M_社員.社員CD "
	'----------------------------------------------
	'実労働時間取得
	'----------------------------------------------
	xSql = xSql & " LEFT JOIN  "
	xSql = xSql & "           (SELECT B_勤怠F.企業CD,B_勤怠F.店舗CD,B_勤怠F.社員CD,B_勤怠F.実労働時間,B_勤怠F.年月日 "
	xSql = xSql & "              FROM B_勤怠F "
	xSql = xSql & "                   LEFT JOIN VM_勤怠基本勤務区分設定"
	xSql = xSql & "                          ON VM_勤怠基本勤務区分設定.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "                         AND VM_勤怠基本勤務区分設定.店舗CD =B_勤怠F.店舗CD"
	xSql = xSql & "             WHERE B_勤怠F.実労働時間 >= 0 "
	xSql = xSql & "               AND VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "            ) B勤怠F "
	xSql = xSql & "        ON B勤怠F.企業CD = M_社員.企業CD "
	xSql = xSql & "       AND B勤怠F.社員CD = M_社員.社員CD "
	
	'----------------------------------------------
	'
	'----------------------------------------------
	xSql = xSql & " INNER JOIN M_店舗 "
	xSql = xSql & "        ON M_店舗.企業CD = M_社員.企業CD "
	xSql = xSql & "       AND M_店舗.店舗CD = CASE WHEN IsNull(M_社員.新店舗開始日,'9999/99/99') > 日付切替情報.出力日 THEN M_社員.店舗CD ELSE M_社員.新店舗CD END "'店舗CD
	If apintWkComType <> CON_TENPO Then
	'本部ﾛｸﾞｲﾝ
		xSql = xSql & " INNER JOIN("
	    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apintKigyoCD, apstrTenpoCD, xParameterList)
	    xSql = xSql & " ) WK_選択店舗 "
	    xSql = xSql & "          ON M_店舗.企業CD = WK_選択店舗.企業CD "
	    xSql = xSql & "         AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    End If
	
	xSql = xSql &  xJoinSql
	
	xSql = xSql & " WHERE M_社員.研修者区分 = 1 "
	
	If apintWkComType = CON_TENPO Then
	'店舗ログイン
		xSql = xSql & "   AND M_店舗.店舗CD =  ? "
		Call xParameterList.AddNumeric(apstrTenpoCD, 4, 0)			'店舗CD,Numeric(4, 0)
	End If
	
	'従業員CD指定
	If aplngJugyoinCD <> "" Then
		xSql = xSql & "   AND M_社員.社員CD = ? "
		Call xParameterList.AddNumeric(aplngJugyoinCD, 8, 0)		'従業員CD,Numeric(8, 0)
	End If
	
	'FC判断
	If apintFcMode = G_CON_FC_MODE_NORMAL Then
	'本部・店舗ログイン
		xSql = xSql & "   AND M_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)
	Else
	'FCジーログイン
		xSql = xSql & "   AND M_店舗.企業CD = ? "
		Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'選択企業CD,Numeric(8, 0)
	End If
	
	xSql = xSql & " GROUP BY "
	xSql = xSql & " M_社員.企業CD"
	xSql = xSql & " " & cfIIf(xItemKigyoL_CD = "NULL" ,"", "," & xItemKigyoL_CD)
	xSql = xSql & " " & cfIIf(xItemKigyoL_NM = "NULL" ,"", "," & xItemKigyoL_NM)
	xSql = xSql & " " & cfIIf(xItemKigyoR_NM = "NULL" ,"", "," & xItemKigyoR_NM)
	xSql = xSql & ",M_社員.新店舗開始日 "
	xSql = xSql & ",M_社員.新店舗CD "
	xSql = xSql & ",M_社員.店舗CD "
	xSql = xSql & ",M_店舗.店舗名称"
	xSql = xSql & ",M_社員.社員CD"
	xSql = xSql & ",M_社員.氏名"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",M_社員.入社年月日"
	xSql = xSql & ",WK研修情報.研修期間  "
	xSql = xSql & ",WK研修情報.研修在籍期間月日区分  "
	xSql = xSql & ",WK研修情報.研修期間区分  "
	xSql = xSql & ",日付切替情報.出力日"
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch = True
	
End Function

Function afUpdateWork_KinmuNissu()
'************************************************************************
'*  関数名      : Function afUpdateWork_KinmuNissu
'*  機能概要    : 勤務日数の研修者データを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afUpdateWork_KinmuNissu = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVB_研修者一覧] "
	xSql = xSql & "   SET [研修完了日]       = CASE WHEN B勤怠F.実績値  = SVB_研修者一覧.研修期間 THEN IsNull(B勤怠F.年月日,'') ELSE '' END  "
	xSql = xSql & "      ,[研修完了日実績値] = CASE WHEN B勤怠F.実績値  = SVB_研修者一覧.研修期間 THEN IsNull(B勤怠F.実績値,0) ELSE 0 END "
	xSql = xSql & "      ,[選択研修完了日]   = CASE WHEN B勤怠F.実績値  = SVB_研修者一覧.研修期間 THEN IsNull(B勤怠F.年月日,'') ELSE '' END "
	xSql = xSql & "      ,[研修完了ﾌﾗｸﾞ]     = CASE WHEN B勤怠F.実績値  = SVB_研修者一覧.研修期間 THEN 0 ELSE 9 END "
	xSql = xSql & "  FROM [SVB_研修者一覧] "
	
	xSql = xSql & "LEFT JOIN (SELECT B_勤怠F.企業CD "
	xSql = xSql & "                 ,B_勤怠F.社員CD "
	xSql = xSql & "                 ,B_勤怠F.年月日 "
	xSql = xSql & "                 , ROW_NUMBER() OVER (PARTITION BY B_勤怠F.企業CD,B_勤怠F.社員CD ORDER BY B_勤怠F.企業CD,B_勤怠F.社員CD,B_勤怠F.年月日) AS 実績値 "
	xSql = xSql & "            FROM B_勤怠F "
	xSql = xSql & "           INNER JOIN (SELECT * FROM SVB_研修者一覧 "
    xSql = xSql & "                        WHERE SESSIONID = ?  "
	xSql = xSql & "            	             AND 作成日時 = ? "
	xSql = xSql & "            	             AND 研修期間区分 = 1 "
	xSql = xSql & "                       ) J研修者一覧"
	xSql = xSql & "            	      ON J研修者一覧.企業CD=B_勤怠F.企業CD  "
	xSql = xSql & "            	     AND J研修者一覧.社員CD=B_勤怠F.社員CD "
	xSql = xSql & "           WHERE B_勤怠F.企業CD = ? "
	xSql = xSql & "             AND 実労働時間 <> 0 "
	xSql = xSql & "             AND 年月日 >= J研修者一覧.入社日 "
'	xSql = xSql & "             AND EXISTS (SELECT * FROM SVB_研修者一覧 "
'    xSql = xSql & "                        WHERE SESSIONID = ?  "
'	xSql = xSql & "            	             AND 作成日時 = ? "
'	xSql = xSql & "            	             AND 研修期間区分 = 1 "
'	xSql = xSql & "            	             AND SVB_研修者一覧.企業CD=B_勤怠F.企業CD  "
'	xSql = xSql & "            	             AND SVB_研修者一覧.社員CD=B_勤怠F.社員CD "
'	xSql = xSql & "                      ) "
	xSql = xSql & "           ) AS B勤怠F "
    xSql = xSql & "  ON B勤怠F.企業CD = SVB_研修者一覧.企業CD "
	xSql = xSql & "  AND B勤怠F.社員CD = SVB_研修者一覧.社員CD  "
	xSql = xSql & "  AND B勤怠F.実績値  = SVB_研修者一覧.研修期間  "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)

	xSql = xSql & " WHERE SESSIONID = ?  "
	xSql = xSql & "  AND 作成日時 = ? "
	xSql = xSql & "  AND 研修期間区分 = 1 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_KinmuNissu(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_KinmuNissu = True
	
End Function



Function afUpdateWork_KinmuTime()
'************************************************************************
'*  関数名      : Function afUpdateWork_KinmuTime
'*  機能概要    : 勤務時間の研修者データを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afUpdateWork_KinmuTime = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVB_研修者一覧] "
	xSql = xSql & "   SET [研修完了日] = IsNull(在籍期間完了想定日.年月日,'') "
	xSql = xSql & "      ,[研修完了日実績値] = IsNull(在籍期間完了想定日.総実働時間,0) "
	xSql = xSql & "      ,[選択研修完了日] = IsNull(在籍期間完了想定日.年月日,'') "
	xSql = xSql & "      ,[研修完了ﾌﾗｸﾞ]     = CASE WHEN IsNull(在籍期間完了想定日.年月日,'') = '' THEN 9 ELSE 0 END "
	xSql = xSql & "  FROM [SVB_研修者一覧] "
	
	xSql = xSql & "LEFT JOIN (SELECT 企業CD,社員CD,年月日, 総実働時間 "
	xSql = xSql & "             FROM (SELECT B_勤怠F.企業CD,B_勤怠F.社員CD,B_勤怠F.年月日, 実労働時間 "
	xSql = xSql & "                         ,(SELECT SUM(実労働時間) "
	xSql = xSql & "                             FROM B_勤怠F WK_SUM実働 "
	xSql = xSql & "           		           WHERE WK_SUM実働.企業CD=B_勤怠F.企業CD "
	xSql = xSql & "                              AND WK_SUM実働.社員CD=B_勤怠F.社員CD "
	xSql = xSql & "                              AND WK_SUM実働.年月日<=B_勤怠F.年月日 "
	xSql = xSql & "                              AND WK_SUM実働.年月日 >= J研修者一覧.入社日 "
	xSql = xSql & "                           ) AS 総実働時間 "
'	xSql = xSql & "                         ,ROW_NUMBER() OVER(PARTITION BY B_勤怠F.企業CD,B_勤怠F.社員CD  "
'	xSql = xSql & "                                            ORDER BY B_勤怠F.企業CD,B_勤怠F.社員CD,年月日)  AS 行番号"'★★★削除
	xSql = xSql & "                   FROM B_勤怠F  "
	xSql = xSql & "                  INNER JOIN (SELECT * FROM SVB_研修者一覧 "
    xSql = xSql & "                               WHERE SESSIONID = ?  "
	xSql = xSql & "            	                    AND 作成日時 = ? "
	xSql = xSql & "            	                    AND 研修期間区分 = 2 "
	xSql = xSql & "                              ) J研修者一覧"
	xSql = xSql & "            	             ON J研修者一覧.企業CD=B_勤怠F.企業CD  "
	xSql = xSql & "            	            AND J研修者一覧.社員CD=B_勤怠F.社員CD "
	xSql = xSql & "                  WHERE B_勤怠F.企業CD = ? "

'	xSql = xSql & "                    AND EXISTS (SELECT * FROM SVB_研修者一覧 "
'    xSql = xSql & "                                 WHERE SESSIONID = ?  "
'	xSql = xSql & "            	                      AND 作成日時 = ? "
'	xSql = xSql & "            	                      AND 研修期間区分 = 2 "
'	xSql = xSql & "            	                      AND SVB_研修者一覧.企業CD=B_勤怠F.企業CD  "
'	xSql = xSql & "            	                      AND SVB_研修者一覧.社員CD=B_勤怠F.社員CD "
'	xSql = xSql & "                                ) "
'	xSql = xSql & "                   AND (SELECT SUM(実労働時間) FROM B_勤怠F WK_SUM実働 "
'	xSql = xSql & "                         WHERE WK_SUM実働.企業CD=B_勤怠F.企業CD "
'	xSql = xSql & "                           AND WK_SUM実働.社員CD=B_勤怠F.社員CD "
'	xSql = xSql & "                           AND WK_SUM実働.年月日<=B_勤怠F.年月日 "
'	xSql = xSql & "                       )  >= M_社員.研修期間 " '★★★削除
	xSql = xSql & "                 ) AS 抽出データ "
'	xSql = xSql & "           WHERE 行番号=1 "'★★★削除
	xSql = xSql & "           ) AS 在籍期間完了想定日 "
	xSql = xSql & "     ON 在籍期間完了想定日.企業CD = SVB_研修者一覧.企業CD "
	xSql = xSql & "    AND 在籍期間完了想定日.社員CD = SVB_研修者一覧.社員CD  "
	xSql = xSql & "    AND 総実働時間 >= SVB_研修者一覧.研修期間 " '★★★追加
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)	'企業CD,Numeric(8, 0)

	
	xSql = xSql & " WHERE SESSIONID = ?  "
	xSql = xSql & "  AND 作成日時 = ? "
	xSql = xSql & "  AND 研修期間区分 = 2 "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_KinmuTime(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_KinmuTime = True
	
End Function


Function afUpdateWork_ZenkaiSyukkin()
'************************************************************************
'*  関数名      : Function afUpdateWork_ZenkaiSyukkin
'*  機能概要    : 前回出勤日のデータを更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx
	
	afUpdateWork_ZenkaiSyukkin = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVB_研修者一覧] "
	xSql = xSql & "   SET [前回出勤日] = IsNull(WK前回出勤日.前回出勤日,'') "
	xSql = xSql & "      ,[前回出勤日実績値] = CASE WHEN 研修期間区分 = 2 THEN IsNull(SVB_研修者一覧.研修完了日実績値 - B_勤怠F.実労働時間,0) ELSE 0 END "
	xSql = xSql & "      ,[勤怠ｴﾗｰ] = CASE WHEN IsNull(W勤怠ｴﾗｰ.社員CD,0) = 0 Then 0 Else 1 End "
	xSql = xSql & "      ,[研修完了ﾌﾗｸﾞ] = CASE WHEN IsNull(W勤怠ｴﾗｰ.社員CD,0) = 0 Then 0 Else 9 End "
	xSql = xSql & "  FROM [SVB_研修者一覧] "
	xSql = xSql & "  LEFT JOIN(  "
	xSql = xSql & "            SELECT 企業CD,社員CD,年月日 "
	xSql = xSql & "              FROM B_勤怠F "
	xSql = xSql & "             WHERE 実労働時間 <= 0 "
	xSql = xSql & "               AND 勤務区分 = 0 "
	xSql = xSql & "            ) AS W勤怠ｴﾗｰ "
	xSql = xSql & "         ON W勤怠ｴﾗｰ.企業CD = SVB_研修者一覧.企業CD "
	xSql = xSql & "        AND W勤怠ｴﾗｰ.社員CD = SVB_研修者一覧.社員CD "
	xSql = xSql & "        AND W勤怠ｴﾗｰ.年月日 < SVB_研修者一覧.出力日 "
	xSql = xSql & "  LEFT JOIN B_勤怠F"
	xSql = xSql & "         ON B_勤怠F.企業CD = SVB_研修者一覧.企業CD "
	xSql = xSql & "        AND B_勤怠F.社員CD = SVB_研修者一覧.社員CD "
	xSql = xSql & "        AND B_勤怠F.年月日 = SVB_研修者一覧.研修完了日 "
	xSql = xSql & "  LEFT JOIN(  "
	xSql = xSql & "            SELECT B_勤怠F.企業CD,B_勤怠F.社員CD,MAX(B_勤怠F.年月日) AS 前回出勤日 "
	xSql = xSql & "              FROM B_勤怠F "
	xSql = xSql & "             WHERE EXISTS  (SELECT * FROM SVB_研修者一覧 "
    xSql = xSql & "                             WHERE SESSIONID = ?  "
	xSql = xSql & "            	                  AND 作成日時 = ? "
'	xSql = xSql & "            	                  AND 研修期間区分 IN (1, 2) "
	xSql = xSql & "            	                  AND 研修期間区分 = 2 "
	xSql = xSql & "            	                  AND SVB_研修者一覧.企業CD=B_勤怠F.企業CD  "
	xSql = xSql & "            	                  AND SVB_研修者一覧.社員CD=B_勤怠F.社員CD "
	xSql = xSql & "            	                  AND ISNULL(SVB_研修者一覧.研修完了日,'') <> '' "
	xSql = xSql & "            	                  AND B_勤怠F.年月日 < SVB_研修者一覧.研修完了日 "
	xSql = xSql & "                           ) "	
'	xSql = xSql & "              AND B_勤怠F.年月日 < SVB_研修者一覧.研修完了日 "    '★★★削除
	xSql = xSql & "              AND 実労働時間 <> 0 "
	xSql = xSql & "              GROUP BY B_勤怠F.企業CD,B_勤怠F.社員CD "
	xSql = xSql & "            ) AS WK前回出勤日 "
	xSql = xSql & "         ON WK前回出勤日.企業CD = SVB_研修者一覧.企業CD "
	xSql = xSql & "        AND WK前回出勤日.社員CD = SVB_研修者一覧.社員CD "
	
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
		
	xSql = xSql & " WHERE SESSIONID = ?  "
	xSql = xSql & "  AND 作成日時 = ? "
'	xSql = xSql & "  AND 研修期間区分 = 2 "	
	xSql = xSql & "  AND ISNULL(SVB_研修者一覧.研修完了日,'') <> '' "
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)			'作成日時, varchar(19)
	
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_ZenkaiSyukkin(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_ZenkaiSyukkin = True
	
End Function



Function afUpdateWork_Input()
'************************************************************************
'*  関数名      : Function afUpdateWork_Input
'*  機能概要    : 画面の内容をワークテーブルに反映
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xlngRecordCnt
	Dim xIdx
	
	afUpdateWork_Input = False
	
	xlngRecordCnt = apRequestDataMap.GetLng("lngRecordCnt", 0)
	Call csOutputLogDebug("afUpdateWork_Input(common_ajax.asp)", err.Description & ":xlngRecordCnt=" & xlngRecordCnt, apblnConst_DebugMode)
	If xlngRecordCnt > 0 Then
		For xIdx = 0 To xlngRecordCnt - 1
			If Not afUpdateWork_Input_Sub(xIdx) Then
				Exit Function
			End If
		Next
	End If
	
	afUpdateWork_Input = True
	
End Function


Function afUpdateWork_Input_Sub(ByVal vIdx)
'************************************************************************
'*  関数名      : Function afUpdateWork_Input_Sub
'*  機能概要    : 画面の内容をワークテーブルに反映(レコード単位の処理)
'*  引数        : ByVal vIdx : 行INDEX
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xblnKensyuEndFlg
	Dim xlngJugyoinCD
	Dim xstrKensyuEndSetting
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	
	afUpdateWork_Input_Sub = False	
	
	xblnKensyuEndFlg	= apRequestDataMap.GetInt("blnKensyuEndFlg_" & vIdx, 0)			'研修完了
	xlngJugyoinCD		= apRequestDataMap.GetLng("lngJugyoinCD_" & vIdx, 0)				'従業員CD
	xstrKensyuEndSetting= apRequestDataMap.GetStr("strKensyuEndSetting_" & vIdx)		'研修完了日設定
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "UPDATE [SVB_研修者一覧] SET"
	xSql = xSql & " [研修完了ﾌﾗｸﾞ] = ?"
	Call xParameterList.AddNumeric(xblnKensyuEndFlg, 1, 0)	'研修完了ﾌﾗｸﾞ, numeric(1, 0)
	xSql = xSql & ",[選択研修完了日] = ?"
	Call xParameterList.AddVarchar(xstrKensyuEndSetting, 10)	'選択研修完了日, varchar(10)
	xSql = xSql & " WHERE [SESSIONID] = ?"
	Call xParameterList.AddVarchar(Session.SessionID, 20)		'SESSIONID, varchar(20)
	xSql = xSql & " AND [作成日時] = ?"
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)		'作成日時, varchar(19)
	xSql = xSql & " AND [社員CD] = ?"
	Call xParameterList.AddNumeric(xlngJugyoinCD, 8, 0)		'社員CDCD, numeric(8, 0)
	'UPDATE実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdateWork_Input_Sub(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afUpdateWork_Input_Sub = True	
End Function

	
Function afInsertWork_MeisaiSearch_Second()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Second
'*  機能概要    : 研修者データを再度ワークに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.9.4 新規作成 by安田
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xRcdCount
	Dim xArray
	Dim xIdx

	'帳票設定取得用
	Dim xJoinSql
	Dim xItemKigyoL_CD
	Dim xItemKigyoL_NM
	Dim xItemKigyoR_LB
	Dim xItemKigyoR_CD
	Dim xItemKigyoR_NM
	Dim xItemTenpoNM

	afInsertWork_MeisaiSearch_Second = False

	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "INSERT INTO [SVB_研修者一覧] "
	xSql = xSql & "([SESSIONID]"'0
	xSql = xSql & ",[作成日時]"
	xSql = xSql & ",[ｻｰﾊﾞｰ名]"
	xSql = xSql & ",[企業CD]"
	xSql = xSql & ",[企業CDL]"
	xSql = xSql & ",[企業名称L]"
	xSql = xSql & ",[企業名称R]"
	xSql = xSql & ",[店舗CD]"
	xSql = xSql & ",[店舗名称]"
	xSql = xSql & ",[社員CD]"
	xSql = xSql & ",[氏名]"'10
	xSql = xSql & ",[社員区分]"
	xSql = xSql & ",[入社日]"
	xSql = xSql & ",[研修期間区分]"
	xSql = xSql & ",[研修在籍期間月日区分]"
	xSql = xSql & ",[研修期間]"
	xSql = xSql & ",[研修完了日]"
	xSql = xSql & ",[研修完了日実績値]"
	xSql = xSql & ",[前回出勤日]"
	xSql = xSql & ",[前回出勤日実績値]"
	xSql = xSql & ",[出力日]"'20
	xSql = xSql & ",[出力時点実績値]"
	xSql = xSql & ",[研修完了ﾌﾗｸﾞ]"
	xSql = xSql & ",[選択研修完了日]"'
	xSql = xSql & ",[勤怠ｴﾗｰ]"'
	xSql = xSql & ",[行番号]"'24
	xSql = xSql & ",[明細罫線出力ﾌﾗｸﾞ]"'24
	xSql = xSql & ",[表示区分]"'24
	xSql = xSql & ") "
	
	xSql = xSql & "SELECT"
	xSql = xSql & "		 [SESSIONID]"'0
	xSql = xSql & "		,[作成日時]"
	xSql = xSql & "		,[ｻｰﾊﾞｰ名]"
	xSql = xSql & "		,[企業CD]"
	xSql = xSql & "		,[企業CDL]"
	xSql = xSql & "		,[企業名称L]"
	xSql = xSql & "		,[企業名称R]"
	xSql = xSql & "		,[店舗CD]"
	xSql = xSql & "		,[店舗名称]"
	xSql = xSql & "		,[社員CD]"
	xSql = xSql & "		,[氏名]"'10
	xSql = xSql & "		,[社員区分]"
	xSql = xSql & "		,[入社日]"
	xSql = xSql & "		,[研修期間区分]"
	xSql = xSql & "		,[研修在籍期間月日区分]"
	xSql = xSql & "		,[研修期間]"
	xSql = xSql & "		,[研修完了日]"
	xSql = xSql & "		,[研修完了日実績値]"
	xSql = xSql & "		,[前回出勤日]"
	xSql = xSql & "		,[前回出勤日実績値]"
	xSql = xSql & "		,[出力日]"'20
	xSql = xSql & "		,[出力時点実績値]"
	xSql = xSql & "		,[研修完了ﾌﾗｸﾞ]"
	xSql = xSql & "		,[選択研修完了日]"'	
	xSql = xSql & "		,[勤怠ｴﾗｰ]"'	
	xSql = xSql & ",ROW_NUMBER() OVER "
	xSql = xSql & "(ORDER BY"
	xSql = xSql & "           企業CD"
	xSql = xSql & "         , 店舗CD "
     xSql = xSql & "        , 社員区分"
    xSql = xSql & "         , 社員CD"
	xSql = xSql & ") AS 行番号"                                                 '行番号
	xSql = xSql & ",CASE WHEN "
	xSql = xSql & "             ROW_NUMBER() OVER( "
    xSql = xSql & "                PARTITION BY "
    xSql = xSql & "                    企業CD "
    xSql = xSql & "                  , 店舗CD "
    xSql = xSql & "                 ORDER BY "
    xSql = xSql & "                    企業CD "
    xSql = xSql & "                  , 店舗CD "
    xSql = xSql & "                  , 社員区分 "
    xSql = xSql & "                  , 社員CD "
    xSql = xSql & "  ) % 3 = 0 THEN 1 ELSE 0 END " 			'明細罫線出力ﾌﾗｸﾞ
    xSql = xSql & "	,2 "                                                        '表示区分	
	xSql = xSql & " FROM SVB_研修者一覧 WITH(NOLOCK)"

	xSql = xSql & " WHERE SESSIONID = ? "
	xSql = xSql & "   AND 作成日時  = ? "
	Call xParameterList.AddVarchar(Session.SessionID, 20)	'SESSIONID, varchar(20)
	Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)	'作成日時, varchar(19)
	xSql = xSql & "   AND ("
	If apFinishDateFrom <> "" Then
		xSql = xSql & "    研修完了日 >= ? "
		Call xParameterList.AddVarchar(apFinishDateFrom, 10)	'研修完了日From, varchar(10)
		If apFinishDateTo <> "" Then
			xSql = xSql & "   AND "
		End If
	End If
	
	If apFinishDateTo <> "" Then
		xSql = xSql & "    研修完了日 <= ? "
		Call xParameterList.AddVarchar(apFinishDateTo, 10)	'研修完了日To, varchar(10)
	End If
	xSql = xSql & " ) "
	
	'INSERT実行
	If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afInsertWork_MeisaiSearch_Second(common_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		apintResultCode = G_CON_RESULT_CODE_NG
		Set xParameterList = Nothing
		Exit Function
	End If
	
	Set xParameterList = Nothing
	
	afInsertWork_MeisaiSearch_Second = True
	
End Function

%>
