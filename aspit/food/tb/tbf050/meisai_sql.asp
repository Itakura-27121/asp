<!-- meisai_sql.asp -->
<%
'************************************************************************
'*  ファイル名  : meisai_sql.asp
'*  機能概要    : 明細部SQL
'*  備考        :
'*  更新履歴    : Rev 11.8.4 新規作成 by 西野
'*              : Rev 13.4.18 WB_勤怠ﾃﾞｰﾀ更新Fのキー項目変更対応 by 鈴木
'*              : Rev 13.9.12 データ更新時に応援Fの打刻時間が消えるﾊﾞｸﾞ対応 by 高木
'*              : Rev 14.5.22 勤怠日付切替対応 by 高木
'*              : Rev 15.2.10 エラーデータで検索時にデータなしとなるバグ対応 by 高木
'*              : Rev 15.5.22 未締なのに締済みとなってしまうバグ対応 by 高木
'*              : Rev 15.6.8  応援交通費対応 by 田中
'*              : Rev 15.8.4  エラーデータがエラーデータの検索にて表示されないバグ対応 by 高木
'*              : Rev 15.8.18 ジー企業ログインでエラーデータ検索時のバグ対応 by tamura
'*	            : Rev 15.8.28 自動チェックツールの判定箇所を修正 by 力久
'*	            : Rev 15.9.1 【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	            : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*	            : Rev 17.8.17   No17-043 エラーデータ検索時の対象期間項目修正 by 松尾
'*	            : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'*	            : Rev 20.3.23  【保守対応】No.120 勤怠の確認処理をしているが勤怠入力ができてしまう(help-5398) by 吉村み
'************************************************************************
%>

<%
Function afGetTenpoCd()
'************************************************************************
'*  関数名　　　  : Function afGetTenpoCd()
'*  機能概要　　  : 店舗CDを取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xResultCode

	afGetTenpoCd = False
	
	'店舗ﾛｸﾞｲﾝ時はﾛｸﾞｲﾝ店舗CDをｾｯﾄ
	If apintRiyosyaKbn = CON_TENPO Then
		aplngTenpoCd = aplngLogonTenpoCd
		afGetTenpoCd = True
		Exit Function		
	End If
	
	'店舗選択無しの場合は、店舗CD = 0をｾｯﾄ
	If aplngTenpoIndex = "0" Then
		aplngTenpoCd = 0
		afGetTenpoCd = True
		Exit Function
	End If
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "      ,店舗CD"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSubQuery(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, "", aplngKigyoCd, aplngTenpoIndex)
	xSql = xSql & "       ) WK_選択店舗"

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetTenpoCd(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Case SQL_DATA_NONE
			apintMsgCd = 3
			Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function

	End Select
	
	aplngTenpoCd = xData(1,0)
	
	afGetTenpoCd = True

End Function
%>

<%
Function afGetKintaiKihon()
'************************************************************************
'*  関数名　　　  : Function apKintaiKihon()
'*  機能概要　　  : 勤怠基本ﾏｽﾀを取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*          　　  : Rev 12.9.3  FCｵｰﾅｰを参照するかどうかは検索条件の店舗CDで絞らない by 西野
'*                : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*                : Rev 15. 6.8  応援交通費対応 by 田中
'*                : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xWhere
Dim xCnt
Dim xResultCode

	afGetKintaiKihon = False
	
	xSql = ""
	xSql = xSql & "SELECT ＦＣ店舗設定 "
	xSql = xSql & "      ,M_勤怠基本.企業CD "
	xSql = xSql & "      ,締日 "
	xSql = xSql & "      ,月度ﾌﾗｸﾞ "
	xSql = xSql & "      ,締日PA "
	xSql = xSql & "      ,月度ﾌﾗｸﾞPA "
	xSql = xSql & "      ,日付切替時刻 "
	xSql = xSql & "      ,出勤時間 "
	xSql = xSql & "      ,休憩時間 "
	xSql = xSql & "      ,WEB修正区分 "
	xSql = xSql & "      ,勤怠修正区分 "
	xSql = xSql & "      ,ｼﾌﾄ反映ﾌﾗｸﾞ "
	xSql = xSql & "      ,勤怠確認区分 "
	xSql = xSql & "      ,退勤時間 "		'13
	xSql = xSql & "      ,交通費加算区分 "	'14
	xSql = xSql & "      ,交通費支払元 "	'15
	xSql = xSql & "      ,部署管理単位 "	'16
	xSql = xSql & "      ,時間表示方法 "	'17
	xSql = xSql & "  FROM M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN M_企業修正 WITH(NOLOCK)"
	xSql = xSql & "    ON M_勤怠基本.企業CD = M_企業修正.企業CD "
	xWhere = ""
	xWhere = xWhere & " WHERE M_勤怠基本.企業CD = " & aplngKigyoCd
	
    xResultCode = cfSelectArrayData_CPT(xSql & xWhere, Nothing, xCnt, apKintaiKihonM, "afGetKintaiKihon(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Case SQL_DATA_NONE
			apintMsgCd = 1
			Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select
	
	'FC店舗設定が1のFC企業の勤怠基本ﾏｽﾀを取得
	apFcTenpoFlg = 0

	xWhere = ""
	xWhere = xWhere & " WHERE M_勤怠基本.企業CD IN " 
	xWhere = xWhere & "		 (SELECT FCｵｰﾅｰ企業CD FROM M_店舗 WITH(NOLOCK)"
	xWhere = xWhere & "		   WHERE 企業CD = " & aplngKigyoCd
	xWhere = xWhere & " GROUP BY FCｵｰﾅｰ企業CD) "
	xWhere = xWhere & "   AND M_企業修正.ＦＣ店舗設定 = 1 "
	
    xResultCode = cfSelectArrayData_CPT(xSql & xWhere, Nothing, xCnt, apKintaiKihonMFc, "afGetKintaiKihon(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
		Case SQL_SUCCESS
			apFcTenpoFlg = 1
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select
	
	afGetKintaiKihon = True

End Function
%>

<%
Function afGetKinmuKbn()
'************************************************************************
'*  関数名　　　  : Function afGetKinmuKbnM()
'*  機能概要　　  : 勤怠基本勤務区分設定を取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xIdx
Dim xResultCode

	afGetKinmuKbn = False

	xSql = ""
	xSql = xSql & "SELECT 企業CD, "
	xSql = xSql & "       区分, "
	xSql = xSql & "       名称, "
	xSql = xSql & "       種別  "
	xSql = xSql & "  FROM M_勤怠基本勤務区分設定 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = 0 OR 企業CD = " & aplngKigyoCd

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apKinmuKbnM, "afGetKinmuKbn(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Case SQL_DATA_NONE
			apintMsgCd = 6
			Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select
	
	'FC店舗設定が1のFC企業のM_勤怠基本勤務区分設定を取得
	If apFcTenpoFlg = 1 Then
		
		xSql = ""
		xSql = xSql & " SELECT 企業CD, "
		xSql = xSql & "        区分, "
		xSql = xSql & "        名称, "
		xSql = xSql & "        種別 "
		xSql = xSql & "   FROM M_勤怠基本勤務区分設定 WITH(NOLOCK)"
		xSql = xSql & " LEFT JOIN (SELECT FCｵｰﾅｰ企業CD FROM WB_勤怠データ更新F WITH(NOLOCK) "
		xSql = xSql & "             WHERE SESSIONID = '" &  apSessionId & "' "
		xSql = xSql & "               AND 作成日時 = '" & apCreateDate & "' "
		xSql = xSql & "               AND FC店舗設定 = 1 "
		xSql = xSql & "             GROUP BY FCｵｰﾅｰ企業CD "
		xSql = xSql & "            )WB_勤怠データ更新F "
		xSql = xSql & "        ON M_勤怠基本勤務区分設定.企業CD =  WB_勤怠データ更新F.FCｵｰﾅｰ企業CD "
		xSql = xSql & " WHERE 企業CD = 0 OR WB_勤怠データ更新F.FCｵｰﾅｰ企業CD IS NOT NULL "

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, apKinmuKbnMFc, "afGetKinmuKbn(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			Case SQL_DATA_NONE
				apintMsgCd = 6
				Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
            Exit Function
		End Select
	End If
	
	afGetKinmuKbn = True

End Function
%>

<%
Function afGetCountNm()
'************************************************************************
'*  関数名　　　  : Function afGetCountNm()
'*  機能概要　　  : ｶｳﾝﾄ名称を取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.26 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
    Dim xResultCode

	afGetCountNm = False
	
	xSql = ""
	xSql = xSql & " SELECT  "
	xSql = xSql & "        CASE WHEN ｶｳﾝﾄ1名称 IS NULL OR ｶｳﾝﾄ1名称 ='' THEN 'ｶｳﾝﾄ1' ELSE ｶｳﾝﾄ1名称 END AS ｶｳﾝﾄ1名称, "
	xSql = xSql & "        CASE WHEN ｶｳﾝﾄ2名称 IS NULL OR ｶｳﾝﾄ2名称 ='' THEN 'ｶｳﾝﾄ2' ELSE ｶｳﾝﾄ2名称 END AS ｶｳﾝﾄ2名称, "
	xSql = xSql & "        CASE WHEN ｶｳﾝﾄ3名称 IS NULL OR ｶｳﾝﾄ3名称 ='' THEN 'ｶｳﾝﾄ3' ELSE ｶｳﾝﾄ3名称 END AS ｶｳﾝﾄ3名称 "
	xSql = xSql & " FROM( "
	xSql = xSql & " SELECT ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称 "
	xSql = xSql & "   FROM M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD FROM WB_勤怠データ更新F WITH(NOLOCK)  "
	xSql = xSql & "             WHERE SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "               AND 作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "               AND FC店舗設定 = 0 "
	xSql = xSql & "               AND 応援ﾌﾗｸﾞ   = 0 "
	xSql = xSql & "             GROUP BY 企業CD  "
	xSql = xSql & "            )企業ｶｳﾝﾄ名称  "
	xSql = xSql & "        ON M_勤怠基本.企業CD =  企業ｶｳﾝﾄ名称.企業CD "
	xSql = xSql & " WHERE 企業ｶｳﾝﾄ名称.企業CD IS NOT NULL "
	xSql = xSql & " UNION ALL "
	xSql = xSql & " SELECT ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称 "
	xSql = xSql & "   FROM M_勤怠基本 WITH(NOLOCK)"
	xSql = xSql & " LEFT JOIN (SELECT FCｵｰﾅｰ企業CD FROM WB_勤怠データ更新F WITH(NOLOCK)  "
	xSql = xSql & "             WHERE SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "               AND 作成日時 = '" & apCreateDate & "' "
	xSql = xSql & "               AND FC店舗設定 = 1 "
	xSql = xSql & "               AND 応援ﾌﾗｸﾞ   = 0 "
	xSql = xSql & "             GROUP BY FCｵｰﾅｰ企業CD  "
	xSql = xSql & "            )FC企業ｶｳﾝﾄ名称 "
	xSql = xSql & "        ON M_勤怠基本.企業CD =  FC企業ｶｳﾝﾄ名称.FCｵｰﾅｰ企業CD "
	xSql = xSql & " WHERE FC企業ｶｳﾝﾄ名称.FCｵｰﾅｰ企業CD IS NOT NULL "
	xSql = xSql & " )ｶｳﾝﾄ名称 "
	xSql = xSql & " GROUP BY ｶｳﾝﾄ1名称,ｶｳﾝﾄ2名称,ｶｳﾝﾄ3名称 "

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetCountNm(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
		Case SQL_SUCCESS
			If xCnt > 1 Then
				apCountNm(0) = "ｶｳﾝﾄ1"
				apCountNm(1) = "ｶｳﾝﾄ2"
				apCountNm(2) = "ｶｳﾝﾄ3"
			Else
				apCountNm(0) = Cstr(xData(0,0))
				apCountNm(1) = Cstr(xData(1,0))
				apCountNm(2) = Cstr(xData(2,0))
			End If
    Case SQL_DATA_NONE
		apCountNm(0) = "ｶｳﾝﾄ1"
		apCountNm(1) = "ｶｳﾝﾄ2"
		apCountNm(2) = "ｶｳﾝﾄ3"
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select
	
	'正常終了
	afGetCountNm = True

End Function


Function afDeleteWork_BeforeInsert(ByVal vstrWorkCreateDate)
'************************************************************************
'*  関数名      : Function afDeleteWork_BeforeInsert
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : ByVal vstrWorkCreateDate : 作成日時
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】新規作成 by 吉村
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xRcdCount
    Dim xResultCode
    
    afDeleteWork_BeforeInsert = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)   'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(vstrWorkCreateDate, 19)  '作成日時, varchar(19)
    
    'DELETE実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRcdCount, "afDeleteWork_BeforeInsert(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        afDeleteWork_BeforeInsert = True
    Case Else
        'SQL_NG
        afDeleteWork_BeforeInsert = False
        If cfSystemRetryPossible(xResultCode) Then
            apintMsgCd = P_CON_ERROR_RETRY
        Else
            apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
    End Select
    Set xParameterList = Nothing
    
End Function



Function afInsertSyainData()
'************************************************************************
'*  関数名      : Function afInsertSyainData()
'*  機能概要    : 年月日検索:社員情報をWB_勤怠ﾃﾞｰﾀ更新Fへ登録
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 11.12.7 新規作成 by 西野
'*              : Rev 13.4.18 WB_勤怠ﾃﾞｰﾀ更新Fのキー項目変更対応 by 鈴木
'*              : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*              : Rev 15. 6.8  応援交通費対応 by 田中
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	            : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】エラー改善を実施 by 吉村
'*	            : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xSql2
    Dim xCnt
    Dim xIdx
    Dim xShainMonth    '選択企業社員月度
    Dim xPAMonth       '選択企業PA月度
    Dim xDateFrom      '検索日1週間前日付(前後1週間以内に在籍している社員を対象とする為)
    Dim xDateTo        '検索日1週間後日付
    Dim xToday
    Dim xResultCode
    
    afInsertSyainData = False
    
    '検索日前後1週間の日付を取得
    xDateFrom = Format(DateAdd("d", -7, apstrKensakuYMD), "yyyy/mm/dd")
    xDateTo   = Format(DateAdd("d", 7, apstrKensakuYMD), "yyyy/mm/dd")
    
    '月度取得
    Call csGetGetudo(apstrKensakuYMD,apKintaiKihonM(2,0),apKintaiKihonM(3,0),xShainMonth)
    Call csGetGetudo(apstrKensakuYMD,apKintaiKihonM(4,0),apKintaiKihonM(5,0),xPAMonth)
    
    '当日度を取得
    Call csGetTodayDate(now,apKintaiKihonM(6,0),xToday) 
    
    'SQL文(キー項目をメインに登録)
    xSql = ""
    xSql = xSql & "INSERT INTO WB_勤怠ﾃﾞｰﾀ更新F "
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 対象ﾌﾗｸﾞ"
    xSql = xSql & "     , 応援ﾌﾗｸﾞ"
    xSql = xSql & "     , 勤怠ﾁｪｯｸ区分"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , FCｵｰﾅｰ企業CD"
    xSql = xSql & "     , ＦＣ店舗設定"
    xSql = xSql & "     , 社員CD"
    xSql = xSql & "     , 氏名"
    xSql = xSql & "     , 社員区分"
    xSql = xSql & "     , 年月日"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 部署CD"
    xSql = xSql & "     , 業態CD"
    xSql = xSql & "     , 勤務区分"
    xSql = xSql & "     , 出勤ﾌﾗｸﾞ"
    xSql = xSql & "     , 打刻出勤時間"
    xSql = xSql & "     , 打刻退勤時間"
    xSql = xSql & "     , 打刻休憩1開始時間"
    xSql = xSql & "     , 打刻休憩1終了時間"
    xSql = xSql & "     , 打刻休憩2開始時間"
    xSql = xSql & "     , 打刻休憩2終了時間"
    xSql = xSql & "     , 打刻休憩3開始時間"
    xSql = xSql & "     , 打刻休憩3終了時間"
    xSql = xSql & "     , 出勤時間"
    xSql = xSql & "     , 退勤時間"
    xSql = xSql & "     , 休憩1開始時間"
    xSql = xSql & "     , 休憩1終了時間"
    xSql = xSql & "     , 休憩2開始時間"
    xSql = xSql & "     , 休憩2終了時間"
    xSql = xSql & "     , 休憩3開始時間"
    xSql = xSql & "     , 休憩3終了時間"
    xSql = xSql & "     , 実労働時間"
    xSql = xSql & "     , 単価1時間"
    xSql = xSql & "     , 単価2時間"
    xSql = xSql & "     , 単価3時間"
    xSql = xSql & "     , 単価4時間"
    xSql = xSql & "     , 休憩1時間"
    xSql = xSql & "     , 休憩2時間"
    xSql = xSql & "     , 休憩3時間"
    xSql = xSql & "     , ｶｳﾝﾄ1"
    xSql = xSql & "     , ｶｳﾝﾄ2"
    xSql = xSql & "     , ｶｳﾝﾄ3"
    xSql = xSql & "     , 応援区分"
    xSql = xSql & "     , 応援ﾃﾞｰﾀﾌﾗｸﾞ"
    xSql = xSql & "     , WEB修正区分"
    xSql = xSql & "     , 出勤時間まるめ"
    xSql = xSql & "     , 休憩時間まるめ"
    xSql = xSql & "     , 日付切替時刻"
    xSql = xSql & "     , ｼﾌﾄ反映ﾌﾗｸﾞ"
    xSql = xSql & "     , 退勤時間まるめ"
    xSql = xSql & "     , 交通費区分"
    xSql = xSql & "     , 社員交通費"
    xSql = xSql & "     , 交通費加算区分"
    xSql = xSql & "     , 部署管理単位"
    xSql = xSql & "     , 時間表示方法"
    xSql = xSql & "     , ﾕｰｻﾞID "
    xSql = xSql & "     ) "
    xSql = xSql & "SELECT '" & apSessionId & "'"
    xSql = xSql & "     , '" & apCreateDate & "'"
    xSql = xSql & "     , 0 AS 更新対象ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 応援ﾌﾗｸﾞ"
    xSql = xSql & "     , " & apKintaiKihonM(12,0) & " AS 勤怠ﾁｪｯｸ区分"
    xSql = xSql & "     , M_社員.企業CD"
    xSql = xSql & "     , M_店舗.FCｵｰﾅｰ企業CD"
    xSql = xSql & "     , 0 AS FC店舗設定"
    xSql = xSql & "     , M_社員.社員CD"
    xSql = xSql & "     , M_社員.氏名"
    xSql = xSql & "     , M_社員.社員区分"
    xSql = xSql & "     , '" & apstrKensakuYMD & "'"
    xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= '" & apstrKensakuYMD & "' THEN 新店舗CD ELSE M_社員.店舗CD END) AS 店舗CD"
    xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= '" & apstrKensakuYMD & "' THEN 新部署CD ELSE M_社員.部署CD END) AS 部署CD"
    xSql = xSql & "     , M_店舗.業態CD"
    xSql = xSql & "     , (CASE WHEN 勤務区分 IS NULL THEN 2 ELSE 勤務区分 END) AS 勤務区分"
    xSql = xSql & "     , (CASE WHEN VM_勤怠基本勤務区分設定.企業CD IS NULL THEN 1 ELSE 0 END) AS 出勤ﾌﾗｸﾞ"
    xSql = xSql & "     , 打刻出勤時間"
    xSql = xSql & "     , 打刻退勤時間"
    xSql = xSql & "     , 打刻休憩1開始時間"
    xSql = xSql & "     , 打刻休憩1終了時間"
    xSql = xSql & "     , 打刻休憩2開始時間"
    xSql = xSql & "     , 打刻休憩2終了時間"
    xSql = xSql & "     , 打刻休憩3開始時間"
    xSql = xSql & "     , 打刻休憩3終了時間"
    xSql = xSql & "     , (CASE WHEN 出勤時間 IS NULL THEN ' ' ELSE 出勤時間 END) AS 出勤時間"
    xSql = xSql & "     , IsNull(退勤時間, '') AS 退勤時間"
    xSql = xSql & "     , 休憩1開始時間"
    xSql = xSql & "     , 休憩1終了時間"
    xSql = xSql & "     , 休憩2開始時間"
    xSql = xSql & "     , 休憩2終了時間"
    xSql = xSql & "     , 休憩3開始時間"
    xSql = xSql & "     , 休憩3終了時間"
    xSql = xSql & "     , (CASE WHEN 実労働時間 IS NULL THEN 0 ELSE 実労働時間 END) AS 実労働時間"
    xSql = xSql & "     , (CASE WHEN 単価1時間  IS NULL THEN 0 ELSE 単価1時間  END) AS 単価1時間"
    xSql = xSql & "     , (CASE WHEN 単価2時間  IS NULL THEN 0 ELSE 単価2時間  END) AS 単価2時間"
    xSql = xSql & "     , (CASE WHEN 単価3時間  IS NULL THEN 0 ELSE 単価3時間  END) AS 単価3時間"
    xSql = xSql & "     , (CASE WHEN 単価4時間  IS NULL THEN 0 ELSE 単価4時間  END) AS 単価4時間"
    xSql = xSql & "     , (CASE WHEN 休憩1時間  IS NULL THEN 0 ELSE 休憩1時間  END) AS 休憩1時間"
    xSql = xSql & "     , (CASE WHEN 休憩2時間  IS NULL THEN 0 ELSE 休憩2時間  END) AS 休憩2時間"
    xSql = xSql & "     , (CASE WHEN 休憩3時間  IS NULL THEN 0 ELSE 休憩3時間  END) AS 休憩3時間"
    xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ1 IS NULL THEN 0 ELSE ｶｳﾝﾄ1 END) AS ｶｳﾝﾄ1"
    xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ2 IS NULL THEN 0 ELSE ｶｳﾝﾄ2 END) AS ｶｳﾝﾄ2"
    xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ3 IS NULL THEN 0 ELSE ｶｳﾝﾄ3 END) AS ｶｳﾝﾄ3"
    xSql = xSql & "     , M_社員.応援区分"
    Select Case apintrdoOuen
    Case "0" '有
        xSql = xSql & " , 1 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
    Case "1" '無
        xSql = xSql & " , 0 AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
    Case "2" '全て
        xSql = xSql & " , CASE WHEN EXISTS (SELECT * FROM B_応援F WITH(NOLOCK) WHERE B_応援F.企業CD = " & aplngKigyoCd & " AND B_応援F.年月日 = '" & apstrKensakuYMD & "' AND B_応援F.社員CD = B_勤怠F.社員CD)"
        xSql = xSql & "   THEN 1 ELSE 0 END AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
    End Select
    If apintRiyosyaKbn = CON_TENPO Then
        xSql = xSql & "     , " & apKintaiKihonM(9,0) & " AS WEB修正区分"
    Else
        xSql = xSql & "     , 0 AS WEB修正区分"
    End If
    xSql = xSql & "     , " & apKintaiKihonM(7,0) & " AS 出勤時間まるめ"
    xSql = xSql & "     , " & apKintaiKihonM(8,0) & " AS 休憩時間まるめ"
    xSql = xSql & "     , '" & apKintaiKihonM(6,0) & "' AS 日付切替時刻"
    xSql = xSql & "     , " & apKintaiKihonM(11,0) & " AS ｼﾌﾄ反映ﾌﾗｸﾞ"
    xSql = xSql & "     , " & apKintaiKihonM(13,0) & " AS 退勤時間まるめ"
    xSql = xSql & "     , M_社員.交通費区分 AS 交通費区分"
    xSql = xSql & "     ,CASE WHEN 新交通費開始日 > '" & apstrKensakuYMD & "' THEN M_社員.交通費 ELSE M_社員.新交通費 END AS 社員交通費"
    If apFcTenpoFlg = 0 Then
        xSql = xSql & "     , " & apKintaiKihonM(14,0) & " AS 交通費加算区分"
    Else
        xSql = xSql & "     , " & apKintaiKihonMFc(14,0) & " AS 交通費加算区分"
    End If
    xSql = xSql & "     , " & apKintaiKihonM(16,0) & " AS 部署管理単位"
    xSql = xSql & "     , " & apKintaiKihonM(17,0) & " AS 時間表示方法"
    xSql = xSql & "     , '" & apstrLogonUserId & "'"
    xSql = xSql & "  FROM M_社員 WITH(NOLOCK)"
    '==B_勤怠F==============================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM B_勤怠F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "           AND 年月日 = '" & apstrKensakuYMD & "'"
    xSql = xSql & "       )B_勤怠F "
    xSql = xSql & "    ON M_社員.企業CD = B_勤怠F.企業CD "
    xSql = xSql & "   AND M_社員.社員CD = B_勤怠F.社員CD "
    '==M_店舗===============================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, 業態CD, FCｵｰﾅｰ企業CD"
    xSql = xSql & "          FROM M_店舗 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "       )M_店舗 "
    xSql = xSql & "    ON M_社員.企業CD = M_店舗.企業CD "
    xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= '" & apstrKensakuYMD & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = M_店舗.店舗CD "
    '==VM_勤怠基本勤務区分設定=================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, 区分 "
    xSql = xSql & "          FROM VM_勤怠基本勤務区分設定 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "           AND 種別 = 0 "
    xSql = xSql & "       )VM_勤怠基本勤務区分設定 "
    xSql = xSql & "    ON B_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
    xSql = xSql & "   AND B_勤怠F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
    xSql = xSql & "   AND B_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
    '==WHERE句================================================================
    xSql = xSql & " WHERE M_社員.企業CD = " & aplngKigyoCd
    'ｼﾞｰﾛｸﾞｲﾝ時
    If apintFcMode = "1" then
    xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
    End If
    '検索年月日前後一週間に在籍している社員を対象とする
    xSql = xSql & "   AND M_社員.入社年月日  <= '" & xDateTo & "' "
    xSql = xSql & "   AND (M_社員.退社年月日 >= '" & xDateFrom & "' OR M_社員.退社年月日 ='') "
    '店舗選択
    If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO then
    xSql = xSql & "   AND (((CASE WHEN M_社員.新店舗開始日 <= '" & apstrKensakuYMD & "' THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = " & aplngTenpoCd & ") "
    xSql = xSql & "    OR   (M_社員.応援区分 =1 AND EXISTS (SELECT * FROM B_応援F WITH(NOLOCK) WHERE B_応援F.企業CD = " & aplngKigyoCd & " AND B_応援F.店舗CD = " & aplngTenpoCd & " AND B_応援F.年月日 = '" & apstrKensakuYMD & "' AND B_応援F.社員CD = B_勤怠F.社員CD))) "
    End If
    '部署選択
    If aplngBusyoCd <> "0" then
    xSql = xSql & "   AND (((CASE WHEN M_社員.新店舗開始日 <= '" & apstrKensakuYMD & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END) = " & Clng(Right(aplngBusyoCd,4)) & ") "
    xSql = xSql & " )"
    End If
    '勤怠ﾃﾞｰﾀ(無:B_勤怠Fが存在しない もしくは公休ﾃﾞｰﾀ)
    Select Case apintrdoKintai
    Case "0"
        xSql = xSql & "AND NOT(B_勤怠F.企業CD IS NULL OR B_勤怠F.勤務区分=2) "
    Case "1"
        xSql = xSql & "AND (B_勤怠F.企業CD IS NULL OR B_勤怠F.勤務区分=2) "
    End Select
    '応援ﾃﾞｰﾀ(無:B_応援Fが存在しない)
    Select Case apintrdoOuen
    Case "0" '有
        xSql = xSql & "AND EXISTS (SELECT * FROM B_応援F WITH(NOLOCK) WHERE B_応援F.企業CD = " & aplngKigyoCd & " AND B_応援F.年月日 = '" & apstrKensakuYMD & "' AND B_応援F.社員CD = B_勤怠F.社員CD) "
    Case "1" '無
        xSql = xSql & "AND NOT EXISTS (SELECT * FROM B_応援F WITH(NOLOCK) WHERE B_応援F.企業CD = " & aplngKigyoCd & " AND B_応援F.年月日 = '" & apstrKensakuYMD & "' AND B_応援F.社員CD = B_勤怠F.社員CD) "
    End Select
    '社員ｺｰﾄﾞ検索時
    If aplngSyainCd <> "" Then
        xSql = xSql & " AND M_社員.社員CD = " & aplngSyainCd 
    End If
    '店舗ﾛｸﾞｲﾝ時に社員表示制御
    If apintRiyosyaKbn = CON_TENPO Then
        If apFcTenpoFlg = 1 Then
        'FC店舗設定を参照する場合
            xSql2 = ""
            For xIdx = 0 To Ubound(apKintaiKihonMFc,2)
                If CLng(apKintaiKihonMFc(10,xIdx)) = 1 Then
                    xSql = xSql & "    AND (CASE WHEN M_店舗.FCｵｰﾅｰ企業CD = " & apKintaiKihonMFc(1,xIdx) & " AND M_社員.社員区分 = 0 THEN 0 ELSE 1 END) > 0"
                End If
                xSql2 = xSql2 & apKintaiKihonMFc(1,xIdx) & ","
            Next
            xSql2 = Left(Trim(xSql2),Len(Trim(xSql2))-1)
            If CLng(apKintaiKihonM(10,0)) = 1 Then
                xSql = xSql & "    AND (CASE WHEN M_店舗.FCｵｰﾅｰ企業CD NOT IN (" & xSql2 & ") AND M_社員.社員区分= 0 THEN 0 ELSE 1 END) > 0 "
            End If
        'FC店舗設定を参照しない場合
        Elseif CLng(apKintaiKihonM(10,0)) = 1 Then
            xSql = xSql & "    AND M_社員.社員区分 > 0"
        End If
    End If
    '従業員区分の絞込
	Select Case apintShainKbn
	Case 0
		xSql = xSql & " AND [M_社員].[社員区分] = 0"
	Case 1
		xSql = xSql & " AND [M_社員].[社員区分] > 0"
	Case 9
	End Select    
    
    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsertSyainData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintMsgCd = P_CON_ERROR_RETRY
        Else
            apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select
    
    '対象ﾃﾞｰﾀ無し
    If xCnt = 0 Then
        apintMsgCd = 10
        Exit Function
    End If
    
    
    Set xParameterList = New ParameterList
    'SQL文(残りの項目を登録)
    xSql = ""
    xSql = xSql & "UPDATE [WB_勤怠ﾃﾞｰﾀ更新F] SET"
    xSql = xSql & "      [確認ﾌﾗｸﾞ] = TMP.[確認ﾌﾗｸﾞ]"
    xSql = xSql & "     ,[勤怠締集計] = TMP.[勤怠締集計]"
    xSql = xSql & "     ,[勤怠締企業] = TMP.[勤怠締企業]"
    xSql = xSql & "     ,[勤怠締店舗] = TMP.[勤怠締店舗]"
    xSql = xSql & "     ,[勤怠ｺﾝﾄﾛｰﾙ企業] = TMP.[勤怠ｺﾝﾄﾛｰﾙ企業]"
    xSql = xSql & "     ,[勤怠ｺﾝﾄﾛｰﾙ店舗] = TMP.[勤怠ｺﾝﾄﾛｰﾙ店舗]"
    xSql = xSql & "     ,[店舗確認済] = TMP.[店舗確認済]"
    xSql = xSql & "     ,[打刻差異] = TMP.[打刻差異]"
    xSql = xSql & "     ,[自店交通費] = TMP.[自店交通費]"
    xSql = xSql & "     ,[修正ﾌﾗｸﾞ] = TMP.[修正ﾌﾗｸﾞ]"
    xSql = xSql & "     ,[交通費変更フラグ] = TMP.[交通費変更フラグ]"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & "      [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[応援ﾌﾗｸﾞ]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[出勤時間]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[退勤時間]"
    xSql = xSql & "     ,(CASE WHEN B_勤怠修正F.確認ﾌﾗｸﾞ IS NULL THEN 0 ELSE B_勤怠修正F.確認ﾌﾗｸﾞ END) AS 確認ﾌﾗｸﾞ"
    xSql = xSql & "     ,(CASE WHEN 勤怠締集計CHK.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠締集計"
    xSql = xSql & "     ,(CASE WHEN 勤怠締企業CHK.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠締企業"
    xSql = xSql & "     ,(CASE WHEN 勤怠締店舗CHK.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠締店舗"
    xSql = xSql & "     ,(CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD IS NULL THEN 0 WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.区分 = 0 OR [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] > 勤怠ｺﾝﾄﾛｰﾙ企業.日付 THEN 1 ELSE 2 END) AS 勤怠ｺﾝﾄﾛｰﾙ企業"
    xSql = xSql & "     ,(CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗.企業CD IS NULL THEN 0 WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗.区分 = 0 OR [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] > 勤怠ｺﾝﾄﾛｰﾙ店舗.日付 THEN 1 ELSE 2 END) AS 勤怠ｺﾝﾄﾛｰﾙ店舗"
    xSql = xSql & "     ,CASE WHEN 店舗確認済.企業CD IS NULL THEN 0 ELSE 1 END AS 店舗確認済"
    xSql = xSql & "     ,(CASE WHEN B_勤怠修正F.修正ﾌﾗｸﾞ IS NULL THEN 0 ELSE B_勤怠修正F.修正ﾌﾗｸﾞ END) AS 打刻差異"
    xSql = xSql & "     ,CASE WHEN B_勤怠ｻﾌﾞF.交通費 IS NULL"
    xSql = xSql & "           THEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員交通費] "
    xSql = xSql & "           ELSE CASE WHEN B_勤怠ｻﾌﾞF.交通費 = 0 AND ISNULL(B_勤怠修正F.交通費変更フラグ,0) = 0"
    xSql = xSql & "                     THEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員交通費]"
    xSql = xSql & "                     ELSE B_勤怠ｻﾌﾞF.交通費"
    xSql = xSql & "                     END"
    xSql = xSql & "           END AS 自店交通費"
    xSql = xSql & "     ,ISNULL(B_勤怠修正F.修正ﾌﾗｸﾞ, 0) AS 修正ﾌﾗｸﾞ"
    xSql = xSql & "     ,ISNULL(B_勤怠修正F.交通費変更フラグ, 0) AS 交通費変更フラグ"
    xSql = xSql & "  FROM [WB_勤怠ﾃﾞｰﾀ更新F] WITH(NOLOCK)"
    '===B_勤怠ｻﾌﾞF========================================================
    xSql = xSql & "  LEFT JOIN B_勤怠ｻﾌﾞF WITH(NOLOCK) "
    xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = [WB_勤怠ﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & "   AND B_勤怠ｻﾌﾞF.企業CD = ?"
    xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrKensakuYMD, 10) '年月日, varchar(10)
    '==B_勤怠修正F==========================================================
    xSql = xSql & "  LEFT JOIN B_勤怠修正F WITH(NOLOCK)"
    xSql = xSql & "    ON B_勤怠修正F.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND B_勤怠修正F.社員CD = [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "   AND B_勤怠修正F.年月日 = [WB_勤怠ﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & "   AND B_勤怠修正F.企業CD = ?"
    xSql = xSql & "   AND B_勤怠修正F.年月日 = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(apstrKensakuYMD, 10) '年月日, varchar(10)
    '==B_勤怠締集計F=========================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 社員CD, MAX(年月) AS 締年月"
    xSql = xSql & "          FROM B_勤怠締集計F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "         GROUP BY 社員CD,企業CD "
    xSql = xSql & "       )勤怠締集計CHK "
    xSql = xSql & "    ON 勤怠締集計CHK.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND 勤怠締集計CHK.社員CD = [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "   AND 勤怠締集計CHK.締年月 >= (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN ? ELSE ? END)"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(xShainMonth, 7)      '年月, varchar(7)
    Call xParameterList.AddVarchar(xPAMonth, 7)         '年月, varchar(7)
    '==B_勤怠締F(企業締)=====================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 締年月度, 締年月度PA"
    xSql = xSql & "          FROM B_勤怠締F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "           AND 店舗CD = 0 "
    xSql = xSql & "       )勤怠締企業CHK "
    xSql = xSql & "    ON 勤怠締企業CHK.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 勤怠締企業CHK.締年月度 ELSE 勤怠締企業CHK.締年月度PA END) >= (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN ? ELSE ? END)"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(xShainMonth, 7)      '年月, varchar(7)
    Call xParameterList.AddVarchar(xPAMonth, 7)         '年月, varchar(7)
    '==B_勤怠締F(店舗締)=====================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, 締年月度, 締年月度PA"
    xSql = xSql & "          FROM B_勤怠締F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "           AND 店舗CD <> 0 "
    xSql = xSql & "       )勤怠締店舗CHK "
    xSql = xSql & "    ON 勤怠締店舗CHK.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND 勤怠締店舗CHK.店舗CD = [WB_勤怠ﾃﾞｰﾀ更新F].[店舗CD]"
    xSql = xSql & "   AND (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 勤怠締店舗CHK.締年月度 ELSE 勤怠締店舗CHK.締年月度PA END) >= (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN ? ELSE ? END)"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(xShainMonth, 7)      '年月, varchar(7)
    Call xParameterList.AddVarchar(xPAMonth, 7)         '年月, varchar(7)
    '==B_勤怠ｺﾝﾄﾛｰﾙ(企業)=====================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, PA識別ﾌﾗｸﾞ, 区分"
    xSql = xSql & "             , (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, ?) WHEN 区分=2 THEN 日付 END)日付 "
    xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "           AND 店舗CD = 0"
    xSql = xSql & "       )勤怠ｺﾝﾄﾛｰﾙ企業 "
    xSql = xSql & "    ON 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND 勤怠ｺﾝﾄﾛｰﾙ企業.PA識別ﾌﾗｸﾞ = (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 0 ELSE 1 END)"
    Call xParameterList.AddVarchar(xToday, 10)          '日付, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    '==B_勤怠ｺﾝﾄﾛｰﾙ(店舗)======================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, PA識別ﾌﾗｸﾞ, 区分"
    xSql = xSql & "             , (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, ?) WHEN 区分=2 THEN 日付 END)日付 "
    xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "           AND 店舗CD <> 0"
    xSql = xSql & "       )勤怠ｺﾝﾄﾛｰﾙ店舗 "
    xSql = xSql & "    ON 勤怠ｺﾝﾄﾛｰﾙ店舗.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND 勤怠ｺﾝﾄﾛｰﾙ店舗.店舗CD = [WB_勤怠ﾃﾞｰﾀ更新F].[店舗CD]"
    xSql = xSql & "   AND 勤怠ｺﾝﾄﾛｰﾙ店舗.PA識別ﾌﾗｸﾞ = (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 0 ELSE 1 END)"
    Call xParameterList.AddVarchar(xToday, 10)          '日付, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    '==店舗確認済======================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, 月度, 確認日時, 月度PA, 確認日時PA "
    xSql = xSql & "          FROM B_勤怠確認F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "       )店舗確認済 "
    xSql = xSql & "    ON 店舗確認済.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND 店舗確認済.店舗CD = [WB_勤怠ﾃﾞｰﾀ更新F].[店舗CD]"
    xSql = xSql & "   AND (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 店舗確認済.月度 ELSE 店舗確認済.月度PA END) >= (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN ? ELSE ? END)"
    xSql = xSql & "   AND ((CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 店舗確認済.確認日時 ELSE 店舗確認済.確認日時PA END) IS NOT NULL"
    xSql = xSql & "    OR  (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 店舗確認済.確認日時 ELSE 店舗確認済.確認日時PA END) <> '')"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)  '企業CD, numeric(8, 0)
    Call xParameterList.AddVarchar(xShainMonth, 7)      '年月, varchar(7)
    Call xParameterList.AddVarchar(xPAMonth, 7)         '年月, varchar(7)
    '==WHERE句================================================================
    xSql = xSql & " WHERE [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].[作成日時] = ?"
    Call xParameterList.AddVarchar(apSessionId, 20)     'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apCreateDate, 19)    '作成日時, varchar(19)
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[応援ﾌﾗｸﾞ] = TMP.[応援ﾌﾗｸﾞ]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD] = TMP.[社員CD]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] = TMP.[年月日]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[出勤時間] = TMP.[出勤時間]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[退勤時間] = TMP.[退勤時間]"
    
    'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertSyainData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintMsgCd = P_CON_ERROR_RETRY
        Else
            apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    '正常終了
    afInsertSyainData = True
    
End Function
%>

<%
Function afUpdateFCInfo()
'************************************************************************
'*  関数名　　　  : Function afUpdateFCInfo()
'*  機能概要　　  : FC企業の設定を参照する場合、設定情報を更新する
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*                : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx
	Dim xFcIdx
	Dim xFCShainMonth    '社員月度
	Dim xFCPAMonth       'PA月度
	Dim xToday           '当日度
    Dim xResultCode
	
    afUpdateFCInfo = False
    
    'FC企業の設定を参照しない場合は、処理不要
    If apFcTenpoFlg <> 1 Then
		afUpdateFCInfo = True
		Exit Function
    End If
    
    'FC企業の設定を参照する企業分、更新処理を実施する   
    For xFcIdx = 0 To Ubound(apKintaiKihonMFc,2)
        
		'===年月日検索時：月度取得======
		Call csGetGetudo(apstrKensakuYMD,apKintaiKihonMFc(2,xFcIdx),apKintaiKihonMFc(3,xFcIdx),xFCShainMonth)
		Call csGetGetudo(apstrKensakuYMD,apKintaiKihonMFc(4,xFcIdx),apKintaiKihonMFc(5,xFcIdx),xFCPAMonth)
		
		'当日度を取得
		Call csGetTodayDate(now,apKintaiKihonMFc(6,xFcIdx),xToday) 
        
		xSql = xSql & "UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
		xSql = xSql & "   SET 勤怠ﾁｪｯｸ区分   = " & apKintaiKihonMFc(12,xFcIdx)
		xSql = xSql & "     , FC店舗設定     = " & apKintaiKihonMFc(0,xFcIdx)
		xSql = xSql & "     , ｼﾌﾄ反映ﾌﾗｸﾞ    = " & apKintaiKihonMFc(11,xFcIdx)
		xSql = xSql & "     , 勤怠締集計     = 更新元TBL.勤怠締集計"
		xSql = xSql & "     , 勤怠締企業     = 更新元TBL.勤怠締企業"
		xSql = xSql & "     , 勤怠締店舗     = 更新元TBL.勤怠締店舗"
		xSql = xSql & "     , 勤怠ｺﾝﾄﾛｰﾙ企業 = 更新元TBL.勤怠ｺﾝﾄﾛｰﾙ企業"
		xSql = xSql & "     , 勤怠ｺﾝﾄﾛｰﾙ店舗 = 更新元TBL.勤怠ｺﾝﾄﾛｰﾙ店舗"
		xSql = xSql & "     , WEB修正区分    = 更新元TBL.WEB修正区分"
		xSql = xSql & "     , 店舗確認済     = 更新元TBL.店舗確認済"
		xSql = xSql & "     , 出勤時間まるめ = " & apKintaiKihonMFc(7,xFcIdx)
		xSql = xSql & "     , 休憩時間まるめ = " & apKintaiKihonMFc(8,xFcIdx)
	    xSql = xSql & "     , 日付切替時刻   = '" & apKintaiKihonMFc(6,xFcIdx) & "'"
	    xSql = xSql & "     , 退勤時間まるめ = " & apKintaiKihonMFc(13,xFcIdx)
	    xSql = xSql & "     , 部署管理単位   = " & apKintaiKihonMFc(16,xFcIdx)
	    xSql = xSql & "     , 時間表示方法   = " & apKintaiKihonMFc(17,xFcIdx)
		xSql = xSql & "  FROM (SELECT WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
		xSql = xSql & "	            , WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
		xSql = xSql & "	            , WB_勤怠ﾃﾞｰﾀ更新F.年月日" 
		xSql = xSql & "	            , (CASE WHEN 勤怠締集計CHK.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠締集計"
		xSql = xSql & "	            , (CASE WHEN 勤怠締企業CHK.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠締企業"
		xSql = xSql & "	            , (CASE WHEN 勤怠締店舗CHK.企業CD IS NULL THEN 0 ELSE 1 END) AS 勤怠締店舗"
		xSql = xSql & "	            , (CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD IS NULL THEN 0 WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.区分 = 0 OR '" & apstrKensakuYMD & "' > 勤怠ｺﾝﾄﾛｰﾙ企業.日付 THEN 1 ELSE 2 END) AS 勤怠ｺﾝﾄﾛｰﾙ企業"
		xSql = xSql & "	            , (CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗.企業CD IS NULL THEN 0 WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗.区分 = 0 OR '" & apstrKensakuYMD & "' > 勤怠ｺﾝﾄﾛｰﾙ店舗.日付 THEN 1 ELSE 2 END) AS 勤怠ｺﾝﾄﾛｰﾙ店舗"
		If apintRiyosyaKbn = CON_TENPO Then
			xSql = xSql & "	            , " & apKintaiKihonMFc(9,xFcIdx) & " AS WEB修正区分"
		Else
			xSql = xSql & "	            , 0 AS WEB修正区分"
		End If
		xSql = xSql & "	            , (CASE WHEN 店舗確認済.企業CD IS NULL THEN 0 ELSE 1 END) AS 店舗確認済 "
		xSql = xSql & "          FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
		'==B_勤怠締集計F=========================================================
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT 企業CD,社員CD,MAX(年月) AS 締年月 FROM B_勤怠締集計F WITH(NOLOCK)"
		xSql = xSql & "						WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "						GROUP BY 社員CD,企業CD "
		xSql = xSql & "					   )勤怠締集計CHK "
		xSql = xSql & "				   ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 勤怠締集計CHK.企業CD "
		xSql = xSql & "               AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 勤怠締集計CHK.社員CD "
		xSql = xSql & "               AND (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN '" & xFCShainMonth & "' ELSE '"& xFCPAMonth & "' END) <= 勤怠締集計CHK.締年月 "
  		'==B_勤怠締F(企業締)=====================================================
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT 企業CD,締年月度,締年月度PA"
		xSql = xSql & "                  FROM B_勤怠締F WITH(NOLOCK)"
		xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "                   AND 店舗CD = 0 "
		xSql = xSql & "               )勤怠締企業CHK "
		xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 勤怠締企業CHK.企業CD "
		xSql = xSql & "           AND (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN '" & xFCShainMonth & "' ELSE '"& xFCPAMonth & "' END) "
		xSql = xSql & "				   <= (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN 勤怠締企業CHK.締年月度 ELSE 勤怠締企業CHK.締年月度PA END) "
  		'==B_勤怠締F(店舗締)=====================================================
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT 企業CD,店舗CD,締年月度,締年月度PA"
		xSql = xSql & "                  FROM B_勤怠締F WITH(NOLOCK)"
		xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "                   AND 店舗CD <> 0 "
		xSql = xSql & "               )勤怠締店舗CHK "
		xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 勤怠締店舗CHK.企業CD "
		xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = 勤怠締店舗CHK.店舗CD "
		xSql = xSql & "           AND (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN '" & xFCShainMonth & "' ELSE '"& xFCPAMonth & "' END) "
		xSql = xSql & "				   <= (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN 勤怠締店舗CHK.締年月度 ELSE 勤怠締店舗CHK.締年月度PA END) "
  		'==B_勤怠ｺﾝﾄﾛｰﾙ(企業)=====================================================
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT 企業CD,店舗CD,PA識別ﾌﾗｸﾞ,区分"
		xSql = xSql & "                     , (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, '" & xToday & "') WHEN 区分=2 THEN 日付 END)日付 "
		xSql = xSql & "				     FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
		xSql = xSql & "                 WHERE 企業CD = " & apKintaiKihonMFc(1,xFcIdx)
		xSql = xSql & "                   AND 店舗CD = 0 "
		xSql = xSql & "               )勤怠ｺﾝﾄﾛｰﾙ企業 "
		xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.FCｵｰﾅｰ企業CD = 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD "
		xSql = xSql & "           AND (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN 0 ELSE 1 END) = 勤怠ｺﾝﾄﾛｰﾙ企業.PA識別ﾌﾗｸﾞ "
  		'==B_勤怠ｺﾝﾄﾛｰﾙ(店舗)======================================================
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT 企業CD,店舗CD,PA識別ﾌﾗｸﾞ,区分"
		xSql = xSql & "                     , (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, '" & xToday & "') WHEN 区分=2 THEN 日付 END)日付 "
		xSql = xSql & "				     FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
		xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "                   AND 店舗CD <> 0 "
		xSql = xSql & "               )勤怠ｺﾝﾄﾛｰﾙ店舗 "
		xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 勤怠ｺﾝﾄﾛｰﾙ店舗.企業CD "
		xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = 勤怠ｺﾝﾄﾛｰﾙ店舗.店舗CD "
		xSql = xSql & "           AND (CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN 0 ELSE 1 END) = 勤怠ｺﾝﾄﾛｰﾙ店舗.PA識別ﾌﾗｸﾞ "
		'==店舗確認済======================================================
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               (SELECT 企業CD,店舗CD,月度,確認日時,月度PA,確認日時PA "
		xSql = xSql & "				     FROM B_勤怠確認F WITH(NOLOCK)"
		xSql = xSql & "                 WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "               )店舗確認済 "
		xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 店舗確認済.企業CD "
		xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = 店舗確認済.店舗CD "
		xSql = xSql & "           AND CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN '" & xFCShainMonth & "' ELSE '"& xFCPAMonth & "' END"
		xSql = xSql & "                <= CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN 店舗確認済.月度 ELSE 店舗確認済.月度PA END"
		xSql = xSql & "           AND (   CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN 店舗確認済.確認日時 ELSE 店舗確認済.確認日時PA END IS NOT NULL"
		xSql = xSql & "                OR CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.社員区分 = 0 THEN 店舗確認済.確認日時 ELSE 店舗確認済.確認日時PA END <> ''"
		xSql = xSql & "               )"
		'==更新元TBLWHERE句================================================================		
		xSql = xSql & "         WHERE SESSIONID = '" & apSessionId & "'"
		xSql = xSql & "           AND 作成日時 = '" & apCreateDate & "'"
		xSql = xSql & "           AND 応援ﾌﾗｸﾞ = 0 " 
		xSql = xSql & "           AND FCｵｰﾅｰ企業CD = " & apKintaiKihonMFc(1,xFcIdx)
		xSql = xSql & "       )更新元TBL "
		'==WHERE句================================================================
		xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 更新元TBL.企業CD "
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 更新元TBL.社員CD "
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 更新元TBL.年月日 "
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
		
        xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateFCInfo(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
		End If
            Exit Function
        End Select	
	Next
    
    '正常終了
    afUpdateFCInfo = True   

End Function
%>

<%
Function afUpdateSearchInfo()
'************************************************************************
'*  関数名      : Function afUpdateSearchInfo()
'*  機能概要    : WB_勤怠ﾃﾞｰﾀ更新F(検索ﾃﾞｰﾀ取得更新)
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 15. 6.8 新規作成 応援交通費対応 by 田中
'*	            : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xSearchData()     '検索ﾃﾞｰﾀ
    Dim xResultCode
	
    afUpdateSearchInfo = False
    
    'SQL文生成
	xSql = ""
	xSql = xSql & "UPDATE WB_勤怠ﾃﾞｰﾀ更新F "
	xSql = xSql & "   SET "
	xSql = xSql & "       交通費加算区分 = 更新元TBL.交通費加算区分"
	xSql = xSql & " FROM (SELECT "
	xSql = xSql & "        企業CD"
	xSql = xSql & "      , FCｵｰﾅｰ企業CD"
	xSql = xSql & "      , 社員CD"
	xSql = xSql & "      , 年月日"
	xSql = xSql & "      , FC店舗設定"
	xSql = xSql & "      , CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.FC店舗設定 = 1 "
	xSql = xSql & "        THEN (SELECT 交通費加算区分 FROM M_勤怠基本 WITH(NOLOCK) WHERE M_勤怠基本.企業CD = WB_勤怠ﾃﾞｰﾀ更新F.FCｵｰﾅｰ企業CD) "
	xSql = xSql & "        ELSE (SELECT 交通費加算区分 FROM M_勤怠基本 WITH(NOLOCK) WHERE M_勤怠基本.企業CD = '" & aplngKigyoCd & "') END AS 交通費加算区分 "
	xSql = xSql & " FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "       )更新元TBL "
	'==WHERE句================================================================
	xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 更新元TBL.企業CD "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 更新元TBL.社員CD "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 更新元TBL.年月日 "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.応援ﾌﾗｸﾞ = 0 "

	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afUpdateSearchInfo(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
		Exit Function
    End Select

    '正常終了
    afUpdateSearchInfo = true

End Function
%>

<%
Function afInsertDateData()
'************************************************************************
'*  関数名      : Function afInsertDateData()
'*  機能概要    : 社員情報をWB_勤怠ﾃﾞｰﾀ更新Fへ登録
'*  引数        : 無し
'*  戻り値      : True:成功 / False:失敗
'*  備考        : 
'*  更新履歴    : Rev 11.12.7 新規作成 by 西野
'*              : Rev 13.4.18 WB_勤怠ﾃﾞｰﾀ更新Fのキー項目変更対応 by 鈴木
'*              : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*              : Rev 15. 6.8  応援交通費対応 by 田中
'*	            : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	            : Rev 15.11.13   No15-053 勤怠強制更新 by 力久]
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xSyainData()     '社員ﾃﾞｰﾀ
	Dim xGetudoStartDay  '月度開始日
	Dim xGetudoEndtDay   '月度終了日
	Dim xStartDay        '検索開始日
	Dim xEndDay          '検索終了日
	Dim xToday           '当日度
    Dim xResultCode

    afInsertDateData = False
    
    'SQL分生成
	xSql = ""
	xSql = xSql & " SELECT 締日"
	xSql = xSql & "      , 月度ﾌﾗｸﾞ"
	xSql = xSql & "      , 日付切替時刻"
	xSql = xSql & "      , 新店舗開始日"
	xSql = xSql & "      , 店舗CD"
	xSql = xSql & "      , 新店舗CD"
	xSql = xSql & "      , CASE WHEN FCｵｰﾅｰ企業CD IS NOT NULL THEN FCｵｰﾅｰ企業CD ELSE ISNULL(新FCｵｰﾅｰ企業CD, 0) END"
	xSql = xSql & "      , CASE WHEN FCｵｰﾅｰ企業CD IS NOT NULL THEN ISNULL(FCｵｰﾅｰ企業修正.FC店舗設定,0) ELSE ISNULL(新FCｵｰﾅｰ企業修正.FC店舗設定,0) END"
	xSql = xSql & "      , 社員区分 "
	xSql = xSql & "      , CASE WHEN VM_社員設定.新店舗CD = 0 THEN VM_社員設定.勤怠修正区分 ELSE VM_社員設定.新勤怠修正区分 END "	
	xSql = xSql & "   FROM VM_社員設定 WITH(NOLOCK)"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正 FCｵｰﾅｰ企業修正 WITH(NOLOCK)"
	xSql = xSql & "    ON VM_社員設定.FCｵｰﾅｰ企業CD = FCｵｰﾅｰ企業修正.企業CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正 新FCｵｰﾅｰ企業修正 WITH(NOLOCK)"
	xSql = xSql & "    ON VM_社員設定.新FCｵｰﾅｰ企業CD = 新FCｵｰﾅｰ企業修正.企業CD "
	xSql = xSql & " WHERE VM_社員設定.企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND VM_社員設定.社員CD = " & aplngSyainCd

	'SQL実行

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xSyainData, "afInsertDateData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
		Case SQL_SUCCESS
		    '店舗ﾛｸﾞｲﾝ時に社員表示制御
   			If apintRiyosyaKbn = CON_TENPO And CLng(xSyainData(8,0)) = 0 And CLng(xSyainData(9,0)) = 1 Then
   				apintMsgCd = 10
				Exit Function
		End If
    Case SQL_DATA_NONE
		apintMsgCd = 5
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
			End If
        Exit Function
	End Select
	
	'検索月度の取得処理
	If afGetSpan (xSyainData,xGetudoStartDay,xGetudoEndtDay,xStartDay,xEndDay,xToday) = False Then
		Exit Function
	End If
	
	'SQL分生成
	xSql = ""
	xSql = xSql & "INSERT INTO WB_勤怠ﾃﾞｰﾀ更新F "
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 応援ﾌﾗｸﾞ"
	xSql = xSql & "     , 勤怠ﾁｪｯｸ区分"
	xSql = xSql & "     , 確認ﾌﾗｸﾞ"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , ＦＣ店舗設定"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 氏名"
	xSql = xSql & "     , 社員区分"
	xSql = xSql & "     , 年月日"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 部署CD"
	xSql = xSql & "     , 業態CD"
	xSql = xSql & "     , 勤務区分"
	xSql = xSql & "     , 出勤ﾌﾗｸﾞ"
	xSql = xSql & "     , 打刻出勤時間"
	xSql = xSql & "     , 打刻退勤時間"
	xSql = xSql & "     , 打刻休憩1開始時間"
	xSql = xSql & "     , 打刻休憩1終了時間"
	xSql = xSql & "     , 打刻休憩2開始時間"
	xSql = xSql & "     , 打刻休憩2終了時間"
	xSql = xSql & "     , 打刻休憩3開始時間"
	xSql = xSql & "     , 打刻休憩3終了時間"
	xSql = xSql & "     , 出勤時間"
	xSql = xSql & "     , 退勤時間"
	xSql = xSql & "     , 休憩1開始時間"
	xSql = xSql & "     , 休憩1終了時間"
	xSql = xSql & "     , 休憩2開始時間"
	xSql = xSql & "     , 休憩2終了時間"
	xSql = xSql & "     , 休憩3開始時間"
	xSql = xSql & "     , 休憩3終了時間"
	xSql = xSql & "     , 実労働時間"
	xSql = xSql & "     , 単価1時間"
	xSql = xSql & "     , 単価2時間"
	xSql = xSql & "     , 単価3時間"
	xSql = xSql & "     , 単価4時間"
	xSql = xSql & "     , 休憩1時間"
	xSql = xSql & "     , 休憩2時間"
	xSql = xSql & "     , 休憩3時間"
	xSql = xSql & "     , ｶｳﾝﾄ1"
	xSql = xSql & "     , ｶｳﾝﾄ2"
	xSql = xSql & "     , ｶｳﾝﾄ3"
	xSql = xSql & "     , 応援区分"
	xSql = xSql & "     , 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "     , 勤怠締集計"
	xSql = xSql & "     , 勤怠締企業"
	xSql = xSql & "     , 勤怠締店舗"
	xSql = xSql & "     , 勤怠ｺﾝﾄﾛｰﾙ企業"
	xSql = xSql & "     , 勤怠ｺﾝﾄﾛｰﾙ店舗"
	xSql = xSql & "     , WEB修正区分"
	xSql = xSql & "     , 店舗確認済"
	xSql = xSql & "     , 打刻差異"
	xSql = xSql & "     , 出勤時間まるめ"
	xSql = xSql & "     , 休憩時間まるめ"
	xSql = xSql & "     , 日付切替時刻"
	xSql = xSql & "     , ｼﾌﾄ反映ﾌﾗｸﾞ"
	xSql = xSql & "     , 退勤時間まるめ"
	xSql = xSql & "     , 交通費区分"
	xSql = xSql & "     , 社員交通費"
	xSql = xSql & "     , 自店交通費"
	xSql = xSql & "     , 交通費加算区分"
	xSql = xSql & "     , 修正ﾌﾗｸﾞ"
	xSql = xSql & "     , 部署管理単位"
	xSql = xSql & "     , 時間表示方法"
	xSql = xSql & "     , 交通費変更フラグ"
	xSql = xSql & "     , ﾕｰｻﾞID "
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & apSessionId & "'"
	xSql = xSql & "     , '" & apCreateDate & "'"
	xSql = xSql & "     , 0 AS 更新対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 応援ﾌﾗｸﾞ"
	xSql = xSql & "     , VM_社員設定.勤怠確認区分"
	xSql = xSql & "     , (CASE WHEN B_勤怠修正F.確認ﾌﾗｸﾞ IS NULL THEN 0 ELSE B_勤怠修正F.確認ﾌﾗｸﾞ END) AS 確認ﾌﾗｸﾞ"
	xSql = xSql & "     , VM_社員設定.企業CD"
	xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= Z_年月日.年月日 THEN 新FCｵｰﾅｰ企業CD ELSE FCｵｰﾅｰ企業CD END) AS FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , " & xSyainData(7,0) & " AS FC店舗設定"
	xSql = xSql & "     , VM_社員設定.社員CD"
	xSql = xSql & "     , VM_社員設定.氏名"
	xSql = xSql & "     , VM_社員設定.社員区分"
	xSql = xSql & "     , Z_年月日.年月日"
	xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= Z_年月日.年月日 THEN VM_社員設定.新店舗CD ELSE VM_社員設定.店舗CD END) AS 店舗CD"
	xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= Z_年月日.年月日 THEN VM_社員設定.新部署CD ELSE VM_社員設定.部署CD END) AS 部署CD"
	xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= Z_年月日.年月日 THEN VM_社員設定.新業態CD ELSE VM_社員設定.業態CD END) AS 業態CD"
	xSql = xSql & "     , (CASE WHEN 勤務区分 IS NULL THEN 2 ELSE 勤務区分 END) AS 勤務区分"
	xSql = xSql & "     , (CASE WHEN VM_勤怠基本勤務区分設定.企業CD IS NULL THEN 1 ELSE 0 END) AS 出勤ﾌﾗｸﾞ"
	xSql = xSql & "     , 打刻出勤時間"
	xSql = xSql & "     , 打刻退勤時間"
	xSql = xSql & "     , 打刻休憩1開始時間"
	xSql = xSql & "     , 打刻休憩1終了時間"
	xSql = xSql & "     , 打刻休憩2開始時間"
	xSql = xSql & "     , 打刻休憩2終了時間"
	xSql = xSql & "     , 打刻休憩3開始時間"
	xSql = xSql & "     , 打刻休憩3終了時間"
	xSql = xSql & "     , (CASE WHEN 出勤時間 IS NULL THEN ' ' ELSE 出勤時間 END) AS 出勤時間"
	xSql = xSql & "     , IsNull(退勤時間, '') AS 退勤時間"
	xSql = xSql & "     , 休憩1開始時間"
	xSql = xSql & "     , 休憩1終了時間"
	xSql = xSql & "     , 休憩2開始時間"
	xSql = xSql & "     , 休憩2終了時間"
	xSql = xSql & "     , 休憩3開始時間"
	xSql = xSql & "     , 休憩3終了時間"
	xSql = xSql & "     , (CASE WHEN 実労働時間 IS NULL THEN 0 ELSE 実労働時間 END) AS 実労働時間"
	xSql = xSql & "     , (CASE WHEN 単価1時間  IS NULL THEN 0 ELSE 単価1時間  END) AS 単価1時間"
	xSql = xSql & "     , (CASE WHEN 単価2時間  IS NULL THEN 0 ELSE 単価2時間  END) AS 単価2時間"
	xSql = xSql & "     , (CASE WHEN 単価3時間  IS NULL THEN 0 ELSE 単価3時間  END) AS 単価3時間"
	xSql = xSql & "     , (CASE WHEN 単価4時間  IS NULL THEN 0 ELSE 単価4時間  END) AS 単価4時間"
	xSql = xSql & "     , (CASE WHEN 休憩1時間  IS NULL THEN 0 ELSE 休憩1時間  END) AS 休憩1時間"
	xSql = xSql & "     , (CASE WHEN 休憩2時間  IS NULL THEN 0 ELSE 休憩2時間  END) AS 休憩2時間"
	xSql = xSql & "     , (CASE WHEN 休憩3時間  IS NULL THEN 0 ELSE 休憩3時間  END) AS 休憩3時間"
	xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ1      IS NULL THEN 0 ELSE ｶｳﾝﾄ1      END) AS ｶｳﾝﾄ1"
	xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ2      IS NULL THEN 0 ELSE ｶｳﾝﾄ2      END) AS ｶｳﾝﾄ2"
	xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ3      IS NULL THEN 0 ELSE ｶｳﾝﾄ3      END) AS ｶｳﾝﾄ3"
	xSql = xSql & "     , VM_社員設定.応援区分"
	xSql = xSql & "     , (CASE WHEN B_応援F.企業CD       IS NOT NULL THEN 1 ELSE 0 END) AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
	xSql = xSql & "     , (CASE WHEN 勤怠締集計CHK.企業CD IS NULL     THEN 0 ELSE 1 END) AS 勤怠締集計"
	xSql = xSql & "     , (CASE WHEN 勤怠締企業CHK.企業CD IS NULL     THEN 0 ELSE 1 END) AS 勤怠締企業"
	xSql = xSql & "     , CASE WHEN CASE WHEN 新店舗開始日 <= Z_年月日.年月日"
	xSql = xSql & "                      THEN 勤怠締新店舗CHK.企業CD"
	xSql = xSql & "                      ELSE 勤怠締旧店舗CHK.企業CD"
	xSql = xSql & "                  END IS NULL"
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE 1"
	xSql = xSql & "        END AS 勤怠締店舗"
	xSql = xSql & "     , CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD IS NULL THEN 0"
	xSql = xSql & "            WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.区分 = 0 OR Z_年月日.年月日 > 勤怠ｺﾝﾄﾛｰﾙ企業.日付 THEN 1"
	xSql = xSql & "            ELSE 2"
	xSql = xSql & "        END AS 勤怠ｺﾝﾄﾛｰﾙ企業"
	xSql = xSql & "     , CASE WHEN 新店舗開始日 <= Z_年月日.年月日"
	xSql = xSql & "            THEN CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ新店舗.企業CD IS NULL THEN 0  "
	xSql = xSql & "                      WHEN 勤怠ｺﾝﾄﾛｰﾙ新店舗.区分 = 0 OR Z_年月日.年月日 > 勤怠ｺﾝﾄﾛｰﾙ新店舗.日付 THEN 1"
	xSql = xSql & "                      ELSE 2"
	xSql = xSql & "                  END "
	xSql = xSql & "            ELSE CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ旧店舗.企業CD IS NULL THEN 0 "
	xSql = xSql & "                      WHEN 勤怠ｺﾝﾄﾛｰﾙ旧店舗.区分 = 0 OR Z_年月日.年月日 > 勤怠ｺﾝﾄﾛｰﾙ旧店舗.日付 THEN 1"
	xSql = xSql & "                      ELSE 2"
	xSql = xSql & "                  END "
	xSql = xSql & "        END AS 勤怠ｺﾝﾄﾛｰﾙ店舗"
	If apintRiyosyaKbn = CON_TENPO Then
	xSql = xSql & "     , VM_社員設定.WEB修正区分"
	Else
	xSql = xSql & "     , 0 AS WEB修正区分"
	End If
	xSql = xSql & "     , CASE WHEN CASE WHEN 新店舗開始日 <= Z_年月日.年月日"
	xSql = xSql & "                      THEN 店舗確認済新店舗.企業CD"
	xSql = xSql & "                      ELSE 店舗確認済旧店舗.企業CD"
	xSql = xSql & "                  END IS NULL"
	xSql = xSql & "            THEN 0"
	xSql = xSql & "            ELSE 1"
	xSql = xSql & "        END AS 店舗確認済"
	xSql = xSql & "     , CASE WHEN B_勤怠修正F.修正ﾌﾗｸﾞ IS NULL THEN 0 ELSE B_勤怠修正F.修正ﾌﾗｸﾞ END AS 打刻差異"
	xSql = xSql & "     , VM_社員設定.出勤時間まるめ分"
	xSql = xSql & "     , VM_社員設定.休憩時間まるめ分"
	xSql = xSql & "     , VM_社員設定.日付切替時刻"
	xSql = xSql & "     , VM_社員設定.ｼﾌﾄ反映ﾌﾗｸﾞ"
	xSql = xSql & "     , VM_社員設定.退勤時間まるめ分"
	xSql = xSql & "     , VM_社員設定.交通費区分 AS 交通費区分"
	xSql = xSql & "     , CASE WHEN 新交通費開始日 > Z_年月日.年月日 THEN VM_社員設定.交通費 ELSE VM_社員設定.新交通費 END AS 社員交通費 "
	xSql = xSql & "      ,CASE WHEN B_勤怠ｻﾌﾞF.交通費 IS NULL THEN "
	xSql = xSql & "         CASE WHEN 新交通費開始日 > Z_年月日.年月日 THEN VM_社員設定.交通費 ELSE VM_社員設定.新交通費 END "
	xSql = xSql & "       ELSE "
	xSql = xSql & "         CASE WHEN B_勤怠ｻﾌﾞF.交通費 = 0 AND ISNULL(B_勤怠修正F.交通費変更フラグ,0) = 0 THEN "
	xSql = xSql & "             CASE WHEN 新交通費開始日 > Z_年月日.年月日 THEN VM_社員設定.交通費 ELSE VM_社員設定.新交通費 END"
	xSql = xSql & "         ELSE"
	xSql = xSql & "             B_勤怠ｻﾌﾞF.交通費"
	xSql = xSql & "         END"
	xSql = xSql & "       END AS 自店交通費"

    If apFcTenpoFlg = 0 Then
	    xSql = xSql & "     , " & apKintaiKihonM(14,0) & " AS 交通費加算区分"
    Else
    	xSql = xSql & "     , " & apKintaiKihonMFc(14,0) & " AS 交通費加算区分"
    End If
	xSql = xSql & "     , ISNULL(B_勤怠修正F.修正ﾌﾗｸﾞ, 0) AS 修正ﾌﾗｸﾞ"
	xSql = xSql & "     , VM_社員設定.部署管理単位"
	xSql = xSql & "     , VM_社員設定.時間表示方法"
	xSql = xSql & "     , ISNULL(B_勤怠修正F.交通費変更フラグ, 0) AS 交通費変更フラグ"
	xSql = xSql & "     , '" & apstrLogonUserId & "'"
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM VM_社員設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 社員CD = " & aplngSyainCd
	xSql = xSql & "       ) VM_社員設定 "
	'===Z_年月日========================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       Z_年月日 WITH(NOLOCK)"
	xSql = xSql & "    ON Z_年月日.年月日 >= '" & xStartDay & "'"
	xSql = xSql & "   AND Z_年月日.年月日 <= '" & xEndDay & "'"
	'===B_勤怠F========================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM B_勤怠F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 社員CD = " & aplngSyainCd
	xSql = xSql & "           AND 年月日 >= '" & xStartDay & "'"
	xSql = xSql & "           AND 年月日 <= '" & xEndDay & "'"
	xSql = xSql & "       ) B_勤怠F  "
	xSql = xSql & "    ON VM_社員設定.企業CD = B_勤怠F.企業CD "
	xSql = xSql & "   AND VM_社員設定.社員CD = B_勤怠F.社員CD "
	xSql = xSql & "   AND Z_年月日.年月日 = B_勤怠F.年月日 "
	'==B_勤怠ｻﾌﾞF==============================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM B_勤怠ｻﾌﾞF WITH(NOLOCK)"
	xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 社員CD = " & aplngSyainCd
	xSql = xSql & "           AND 年月日 >= '" & xStartDay & "'"
	xSql = xSql & "           AND 年月日 <= '" & xEndDay & "'"
	xSql = xSql & "       )B_勤怠ｻﾌﾞF "
	xSql = xSql & "    ON B_勤怠F.企業CD = B_勤怠ｻﾌﾞF.企業CD "
	xSql = xSql & "   AND B_勤怠F.社員CD = B_勤怠ｻﾌﾞF.社員CD "
	xSql = xSql & "   AND B_勤怠F.年月日 = B_勤怠ｻﾌﾞF.年月日 "
	'===B_応援F========================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 社員CD, 年月日"
	xSql = xSql & "          FROM B_応援F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 社員CD = " & aplngSyainCd
	xSql = xSql & "           AND 年月日 >= '" & xStartDay & "'"
	xSql = xSql & "           AND 年月日 <= '" & xEndDay & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD, 社員CD, 年月日"
	xSql = xSql & "       ) B_応援F  "
	xSql = xSql & "    ON B_勤怠F.企業CD = B_応援F.企業CD  "
	xSql = xSql & "   AND B_勤怠F.社員CD = B_応援F.社員CD  "
	xSql = xSql & "   AND B_勤怠F.年月日 = B_応援F.年月日  "
	'===自店舗への応援F================================================
	If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT 企業CD, 社員CD, 年月日"
		xSql = xSql & "          FROM B_応援F WITH(NOLOCK) "
		xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "           AND 店舗CD = " & aplngTenpoCd
		xSql = xSql & "           AND 社員CD = " & aplngSyainCd
		xSql = xSql & "           AND 年月日 >= '" & xStartDay & "'"
		xSql = xSql & "           AND 年月日 <= '" & xEndDay & "'"
		xSql = xSql & "         GROUP BY"
		xSql = xSql & "               企業CD ,社員CD ,年月日"
		xSql = xSql & "       ) 自店舗応援F  "
		xSql = xSql & "    ON B_勤怠F.企業CD = 自店舗応援F.企業CD "
		xSql = xSql & "   AND B_勤怠F.社員CD = 自店舗応援F.社員CD "
		xSql = xSql & "   AND B_勤怠F.年月日 = 自店舗応援F.年月日 "
	End If
	'===B_勤怠修正F========================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,社員CD,年月日,修正ﾌﾗｸﾞ,確認ﾌﾗｸﾞ,交通費変更フラグ"
	xSql = xSql & "          FROM B_勤怠修正F WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 社員CD = " & aplngSyainCd
	xSql = xSql & "           AND 年月日 >= '" & xStartDay & "'"
	xSql = xSql & "           AND 年月日 <= '" & xEndDay & "'"
	xSql = xSql & "       ) B_勤怠修正F  "
	xSql = xSql & "    ON B_勤怠F.企業CD = B_勤怠修正F.企業CD "
	xSql = xSql & "   AND B_勤怠F.社員CD = B_勤怠修正F.社員CD "
	xSql = xSql & "   AND B_勤怠F.年月日 = B_勤怠修正F.年月日 "
	'==B_勤怠締集計F=========================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 社員CD, MAX(年月) AS 締年月"
	xSql = xSql & "          FROM B_勤怠締集計F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "           AND 社員CD = " & aplngSyainCd
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               社員CD, 企業CD "
	xSql = xSql & "       ) 勤怠締集計CHK "
	xSql = xSql & "    ON VM_社員設定.企業CD = 勤怠締集計CHK.企業CD "
	xSql = xSql & "   AND VM_社員設定.社員CD = 勤怠締集計CHK.社員CD "
	xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= 勤怠締集計CHK.締年月 "
  	'==B_勤怠締F(企業締)=====================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 締年月度, 締年月度PA"
	xSql = xSql & "          FROM B_勤怠締F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 店舗CD = 0 "
	xSql = xSql & "       ) 勤怠締企業CHK"
	xSql = xSql & "    ON VM_社員設定.企業CD = 勤怠締企業CHK.企業CD "
	xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= (CASE WHEN VM_社員設定.社員区分 = 0 THEN 勤怠締企業CHK.締年月度 ELSE 勤怠締企業CHK.締年月度PA END) "
  	'==B_勤怠締F(旧店舗締)===================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD, 締年月度, 締年月度PA"
	xSql = xSql & "          FROM B_勤怠締F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 店舗CD <> 0  "
	xSql = xSql & "       ) 勤怠締旧店舗CHK "
	xSql = xSql & "    ON VM_社員設定.企業CD = 勤怠締旧店舗CHK.企業CD "
	xSql = xSql & "   AND VM_社員設定.店舗CD = 勤怠締旧店舗CHK.店舗CD "
	xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= (CASE WHEN VM_社員設定.社員区分 = 0 THEN 勤怠締旧店舗CHK.締年月度 ELSE 勤怠締旧店舗CHK.締年月度PA END) "
  	'==B_勤怠締F(新店舗締)===================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD, 締年月度, 締年月度PA"
	xSql = xSql & "          FROM B_勤怠締F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 店舗CD <> 0  "
	xSql = xSql & "       ) 勤怠締新店舗CHK  "
	xSql = xSql & "    ON VM_社員設定.企業CD   = 勤怠締新店舗CHK.企業CD "
	xSql = xSql & "   AND VM_社員設定.新店舗CD = 勤怠締新店舗CHK.店舗CD "
	xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= (CASE WHEN VM_社員設定.社員区分 = 0 THEN 勤怠締新店舗CHK.締年月度 ELSE 勤怠締新店舗CHK.締年月度PA END) "
  	'==勤怠ｺﾝﾄﾛｰﾙ(企業)======================================================
    'FCｵｰﾅｰ企業CD=0 またはFC店舗設定=0
    If Clng(xSyainData(6,0)) = 0 OR CLng(xSyainData(7,0)) = 0 Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT 企業CD, 店舗CD, PA識別ﾌﾗｸﾞ, 区分"
		xSql = xSql & "				, (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, '" & xToday & "') WHEN 区分=2 THEN 日付 END)日付 "
		xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
		xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
		xSql = xSql & "           AND 店舗CD = 0 "
		xSql = xSql & "       )勤怠ｺﾝﾄﾛｰﾙ企業  "
		xSql = xSql & "    ON VM_社員設定.企業CD = 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD "
		xSql = xSql & "   AND (CASE WHEN VM_社員設定.社員区分 = 0 THEN 0 ELSE 1 END) = 勤怠ｺﾝﾄﾛｰﾙ企業.PA識別ﾌﾗｸﾞ "
	Else
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       (SELECT 企業CD, 店舗CD, PA識別ﾌﾗｸﾞ, 区分"
		xSql = xSql & "				, (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, '" & xToday & "') WHEN 区分=2 THEN 日付 END)日付 "
		xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
		xSql = xSql & "         WHERE 企業CD = " & Clng(xSyainData(6,0))
		xSql = xSql & "           AND 店舗CD = 0 "
		xSql = xSql & "       )勤怠ｺﾝﾄﾛｰﾙ企業  "
		xSql = xSql & "    ON (CASE WHEN 新店舗開始日 <= Z_年月日.年月日 THEN 新FCｵｰﾅｰ企業CD ELSE FCｵｰﾅｰ企業CD END) = 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD "
		xSql = xSql & "   AND (CASE WHEN VM_社員設定.社員区分 = 0 THEN 0 ELSE 1 END) = 勤怠ｺﾝﾄﾛｰﾙ企業.PA識別ﾌﾗｸﾞ "
	End If
  	'==勤怠ｺﾝﾄﾛｰﾙ(旧店舗)======================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD, PA識別ﾌﾗｸﾞ, 区分"
    xSql = xSql & "             , (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, '" & xToday & "') WHEN 区分=2 THEN 日付 END)日付 "
	xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 店舗CD <> 0  "
	xSql = xSql & "       ) 勤怠ｺﾝﾄﾛｰﾙ旧店舗  "
	xSql = xSql & "    ON VM_社員設定.企業CD = 勤怠ｺﾝﾄﾛｰﾙ旧店舗.企業CD "
	xSql = xSql & "   AND VM_社員設定.店舗CD = 勤怠ｺﾝﾄﾛｰﾙ旧店舗.店舗CD "
	xSql = xSql & "   AND (CASE WHEN VM_社員設定.社員区分 = 0 THEN 0 ELSE 1 END) = 勤怠ｺﾝﾄﾛｰﾙ旧店舗.PA識別ﾌﾗｸﾞ "
  	'==勤怠ｺﾝﾄﾛｰﾙ(新店舗)======================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD, PA識別ﾌﾗｸﾞ, 区分"
    xSql = xSql & "             , (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, '" & xToday & "') WHEN 区分=2 THEN 日付 END)日付 "
	xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "           AND 店舗CD <> 0  "
	xSql = xSql & "       ) 勤怠ｺﾝﾄﾛｰﾙ新店舗 "
	xSql = xSql & "    ON VM_社員設定.企業CD   = 勤怠ｺﾝﾄﾛｰﾙ新店舗.企業CD "
	xSql = xSql & "   AND VM_社員設定.新店舗CD = 勤怠ｺﾝﾄﾛｰﾙ新店舗.店舗CD "
	xSql = xSql & "   AND (CASE WHEN VM_社員設定.社員区分 = 0 THEN 0 ELSE 1 END) = 勤怠ｺﾝﾄﾛｰﾙ新店舗.PA識別ﾌﾗｸﾞ "
    '==店舗確認済(旧店舗)======================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, 月度, 確認日時, 月度PA, 確認日時PA "
    xSql = xSql & "          FROM B_勤怠確認F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "       )店舗確認済旧店舗 "
	xSql = xSql & "    ON VM_社員設定.企業CD = 店舗確認済旧店舗.企業CD "
	xSql = xSql & "   AND VM_社員設定.店舗CD = 店舗確認済旧店舗.店舗CD "
	If CLng(xSyainData(8,0)) = 0 Then
		xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= 店舗確認済旧店舗.月度 "
		xSql = xSql & "   AND (店舗確認済旧店舗.確認日時 IS NOT NULL OR 店舗確認済旧店舗.確認日時 <> '' )"
    Else
		xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= 店舗確認済旧店舗.月度PA "
		xSql = xSql & "   AND (店舗確認済旧店舗.確認日時PA IS NOT NULL OR 店舗確認済旧店舗.確認日時PA <> '' )"    
    End If
    '==店舗確認済(新店舗)======================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD, 店舗CD, 月度, 確認日時, 月度PA, 確認日時PA"
    xSql = xSql & "          FROM B_勤怠確認F WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "       ) 店舗確認済新店舗 "
	xSql = xSql & "    ON VM_社員設定.企業CD = 店舗確認済新店舗.企業CD "
	xSql = xSql & "   AND VM_社員設定.新店舗CD = 店舗確認済新店舗.店舗CD "
	If CLng(xSyainData(8,0)) = 0 Then
		xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= 店舗確認済新店舗.月度 "
		xSql = xSql & "   AND (店舗確認済新店舗.確認日時 IS NOT NULL OR 店舗確認済新店舗.確認日時 <> '' )"
    Else
		xSql = xSql & "   AND '" & Format(apstrKensakuYMD,"yyyy/mm") & "' <= 店舗確認済新店舗.月度PA "
		xSql = xSql & "   AND (店舗確認済新店舗.確認日時PA IS NOT NULL OR 店舗確認済新店舗.確認日時PA <> '' )"    
    End If
  	'==VM_勤怠基本勤務区分設定=================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD, 区分 "
	xSql = xSql & "          FROM VM_勤怠基本勤務区分設定 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "           AND 種別 = 0 "
	xSql = xSql & "       ) VM_勤怠基本勤務区分設定 "
	xSql = xSql & "    ON B_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "   AND B_勤怠F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "   AND B_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	'==WHERE句================================================================
	xSql = xSql & "  WHERE VM_社員設定.企業CD = " & aplngKigyoCd
	xSql = xSql & "    AND VM_社員設定.社員CD = " & aplngSyainCd
	'ｼﾞｰﾛｸﾞｲﾝ時
	If apintFcMode = "1" Then
		xSql = xSql & "    AND (CASE WHEN 新店舗開始日 <= Z_年月日.年月日 THEN 新FCｵｰﾅｰ企業CD ELSE FCｵｰﾅｰ企業CD END) = " & aplngLogonKigyoCd
	End If
	'検索年月日前後一週間に在籍している社員を対象とする
	xSql = xSql & "    AND VM_社員設定.入社年月日  <= '" & Format(DateAdd("d", +7, xGetudoEndtDay), "yyyy/mm/dd") & "' "
	xSql = xSql & "    AND (VM_社員設定.退社年月日 >= '" & Format(DateAdd("d", -7, xGetudoStartDay), "yyyy/mm/dd") & "' OR VM_社員設定.退社年月日 ='') "
	'店舗選択(所属店舗で勤怠Fが存在する/応援Fが存在する/月度開始日-7日に店舗が存在する/月度終了日+7日に店舗が存在する)
	If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
		xSql = xSql & "   AND (   (CASE WHEN VM_社員設定.新店舗開始日 <= Z_年月日.年月日 THEN VM_社員設定.新店舗CD ELSE VM_社員設定.店舗CD END = " & aplngTenpoCd & ")"
		xSql = xSql & "        OR (VM_社員設定.応援区分 =1 AND 自店舗応援F.企業CD IS NOT NULL) "
		If apintFcMode = "0" Then
			xSql = xSql & "        OR (   (CASE WHEN 新店舗開始日<='" & Format(DateAdd("d", +7, xGetudoEndtDay), "yyyy/mm/dd") & "' THEN 新店舗CD ELSE VM_社員設定.店舗CD END) = " & aplngTenpoCd 
			xSql = xSql & "            OR (CASE WHEN 新店舗開始日 >'" & Format(DateAdd("d", -7, xGetudoStartDay), "yyyy/mm/dd") & "' THEN VM_社員設定.店舗CD ELSE 新店舗CD END) = " & aplngTenpoCd
			xSql = xSql & "           )"
		End If
		xSql = xSql & "       )"
	End If
	'部署選択(所属部署で勤怠Fが存在する/応援Fが存在する/月度開始日-7日に部署が存在する/月度終了日+7日に部署が存在する
	If aplngBusyoCd <> "0" Then
		xSql = xSql & "   AND (   (CASE WHEN VM_社員設定.新店舗開始日 <= Z_年月日.年月日 THEN VM_社員設定.新部署CD ELSE VM_社員設定.部署CD END = " & Clng(Right(aplngBusyoCd,4)) & ") "
		If apintFcMode = "0" Then
			xSql = xSql & "        OR (   (CASE WHEN 新店舗開始日<='" & Format(DateAdd("d", +7, xGetudoEndtDay), "yyyy/mm/dd") & "' THEN 新部署CD ELSE VM_社員設定.部署CD END) = " & Clng(Right(aplngBusyoCd,4)) 
			xSql = xSql & "            OR (CASE WHEN 新店舗開始日 >'" & Format(DateAdd("d", -7, xGetudoStartDay), "yyyy/mm/dd") & "' THEN VM_社員設定.部署CD ELSE 新部署CD END) = " & Clng(Right(aplngBusyoCd,4))
			xSql = xSql & "           )"
		End If
		xSql = xSql & "        )"
    End If
	
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsertDateData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
		Exit Function
    End Select

	If xCnt = 0 Then
		apintMsgCd = 10
		Exit Function
	End If
	
	'正常終了
	afInsertDateData = True
	
End Function
%>

<%
Function afGetSpan(Byval vSyainData(),Byref vGetudoStartDay,Byref vGetudoEndtDay, Byref vStartDay,Byref vEndDay,Byref vToday)
'************************************************************************
'*  関数名　　　  : Function afGetpan()
'*  機能概要　　  : 従業員検索時、検索の開始日/終了日を取得する
'*  引数　　　　  : vSyainData：社員ﾃﾞｰﾀ 
'*  　　　　      : vGetudoStartDay:月度開始日 vStartDay:検索開始日 vToday：当日度
'*      　　　　  : vGetudoEndtDay :月度終了日 vEndDay  :検索終了日
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 14.5.22 勤怠日付切替対応 by 高木
'************************************************************************

    afGetSpan = False
    
	'①月度開始日/月度終了日を取得
	Call csGetGetudoDate(apstrKensakuYMD,vSyainData(0,0),vSyainData(1,0),vGetudoStartDay,vGetudoEndtDay)
	
	'②検索開始日、検索終了日に月度開始日、月度終了日をｾｯﾄ
	vStartDay = vGetudoStartDay
	vEndDay   = vGetudoEndtDay
	
	'③当日度を取得
	'-- 検索条件で取得の本日日付を当日度としてセット（日付切替区分考慮）
	vToday = Request("hidDate")
	If vToday = "" Or IsNull(vToday) Then
		Call csGetTodayDate(now,vSyainData(2,0),vToday)
	End If
	
	'③当日度より月度終了日が大きい場合、当日度を検索終了日とする
	If Format(vToday, "yyyy/mm/dd") < vGetudoEndtDay Then
	    vEndDay = Format(vToday, "yyyy/mm/dd")
	End If
	
	'④本部・店舗ﾛｸﾞｲﾝ時かつ店舗選択有りの場合、新店舗開始日を考慮する
	If apintFcMode = 0 And aplngTenpoIndex > 0 Then
	    '旧店舗CDが選択店舗で、新店舗開始日+7日が月度終了日より小さい場合は、終了日を新店舗開始日+6日に置き換える
		If Clng(vSyainData(4,0)) = Clng(aplngTenpoCd) And Clng(vSyainData(4,0)) <> Clng(vSyainData(5,0)) then
			If vSyainData(3,0)<>"9999/99/99" Then
				If vEndDay >= Format(Dateadd("d",7,vSyainData(3,0)),"yyyy/mm/dd") Then
					vEndDay = Format(Dateadd("d",6,vSyainData(3,0)),"yyyy/mm/dd")
				End If
			End if

		ElseIf Clng(vSyainData(5,0)) = Clng(aplngTenpoCd) And Clng(vSyainData(4,0)) <> Clng(vSyainData(5,0)) then
		'新店舗CDが選択店舗で、新店舗開始日-7日が月度開始日より大きい場合は、開始日を新店舗開始日-7日に置き換える
			If vStartDay < Format(Dateadd("d",-7,vSyainData(3,0)),"yyyy/mm/dd") Then
				vStartDay = Format(Dateadd("d",-7,vSyainData(3,0)),"yyyy/mm/dd")
			End If

		End If
	End If
	
	'検索終了日より、検索開始日が小さい場合は対象外
	If vStartDay > vEndDay Then
		apintMsgCd = 10
		Exit Function
	End If
    
    afGetSpan = True   

End Function
%>

<%
Function afErrorData()
'************************************************************************
'*  関数名　　　  : Function afErrorData()
'*  機能概要　　  : 社員情報を取得
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 15.8.18 ジー企業ログインでエラーデータ検索時のバグ対応 by tamura
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xIdx
Dim xCnt
Dim xTotalCnt
Dim xData()
Dim xResultCode

    afErrorData = False   '戻値初期
    
    xTotalCnt = 0
    
    'FCジー準拠でFCジーログイン時の場合、この処理は行わない(空回りとなるので)
    If apFcTenpoFlg = 0 or CLng(apintFcMode) = G_CON_FC_MODE_NORMAL Then
        '自企業分のｴﾗｰﾃﾞｰﾀを登録
	    If Not afInsertErrorData(apKintaiKihonM,0,0,xCnt) Then
		    Exit Function
	    End If
	    xTotalCnt = xTotalCnt + xCnt
    End If
	
	'FC設定を参照する企業が存在する店舗のｴﾗｰﾃﾞｰﾀを登録
	If apFcTenpoFlg = 1 Then
		For xIdx = 0 To Ubound(apKintaiKihonMFc,2)
			If Not afInsertErrorData(apKintaiKihonMFc,xIdx,1,xCnt) Then
				Exit Function
			End If
			xTotalCnt = xTotalCnt + xCnt
		Next
    End If
    
    If xTotalCnt = 0 Then
		'対象ﾃﾞｰﾀはありませんでした
		apintMsgCd = 10
		Exit Function
    Else
    	
    	xSql = ""
		xSql = xSql & "SELECT MIN(年月日) "
		xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
		xSql = xSql & " WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
		xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"

        xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afErrorData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
        Case SQL_DATA_NONE
			apintMsgCd = P_CON_ERROR_RETRY
				Exit Function
        Case Else
            'SQL_NG
            If cfSystemRetryPossible(xResultCode) Then
			    apintMsgCd = P_CON_ERROR_RETRY
            Else
			    apintMsgCd = P_CON_ERROR_NOT_RETRY
            End If
				Exit Function
		End Select
    
    End If
    
	afErrorData = True
	
End Function
%>

<%
Function afInsertErrorData(ByVal vKihonM(), ByVal vIndex, ByVal vFcflg, ByRef rCnt)
'************************************************************************
'*  関数名      : Function afInsertErrorData()
'*  機能概要    : 日跨/ｴﾗｰﾃﾞｰﾀの場合の社員情報登録処理
'*  引数        : ByVal vKihonM : [M_勤怠基本]＆[M_企業修正]情報
'*              : ByVal vIndex  : FC企業の場合のINDEX
'*              : ByVal vFcflg  : 0:ログイン企業、1:FCｵｰﾅｰ企業
'*              : ByRef rCnt    : 登録件数（※登録有無チェック用）
'*  戻り値      : True:成功 / False:失敗
'*  備考        : ★メモ★
'*              : apintrdoKensakuの値が以下の場合に呼ばれる。
'*              : ・2（日付跨ぎ）…………………………期間指定なし
'*              : ・3（エラーデータ）……………………{apstrKensakuYMD}～{apstrKensakuYMD_To}
'*              : ・4（応援先部署不明エラーデータ）…{apstrKensakuYMD}～{apstrKensakuYMD_To}
'*              : ★タイムアウト対策★
'*              : INSERTの参照メインテーブルを[B_勤怠F]に変更。
'*              : [M_社員]なしレコードはINSERT後にDELETEする。
'*  更新履歴    : Rev 11.12.7 新規作成 by 西野
'*              : Rev 12.9.3  条件に対象期間を追加 by 西野
'*              : Rev 15.2.10 エラーデータで検索時にデータなしとなるバグ対応 by 高木
'*              : Rev 15. 6.8  応援交通費対応 by 田中
'*              : Rev 15.8.4  エラーデータがエラーデータの検索にて表示されないバグ対応 by 高木
'*              : Rev 15.8.18 ジー企業ログインでエラーデータ検索時のバグ対応 by tamura
'*              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*              : Rev 17.4.24  No.17_011 【タイムアウト・内部エラー改善②】エラー改善を実施 by 吉村
'*              : Rev 17.8.17  No.17_043 エラーデータの絞り込み条件に日付Fromを追加 by 松尾
'*	            : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'*	            : Rev 20.3.23  【保守対応】No.120 勤怠の確認処理をしているが勤怠入力ができてしまう(help-5398) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xFcIndex
    Dim xToday
    Dim xResultTbl()
    Dim xResultCode
    Dim xCnt
    Dim xIdx
    
    afInsertErrorData = False   '戻値初期
    rCnt = 0
    
    'SQL文(キー項目をメインに登録)
    xSql = ""
    xSql = xSql & "INSERT INTO WB_勤怠ﾃﾞｰﾀ更新F "
    xSql = xSql & "     ( SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 対象ﾌﾗｸﾞ"
    xSql = xSql & "     , 応援ﾌﾗｸﾞ"
    xSql = xSql & "     , 勤怠ﾁｪｯｸ区分"
    xSql = xSql & "     , 企業CD"
    xSql = xSql & "     , FCｵｰﾅｰ企業CD"
    xSql = xSql & "     , ＦＣ店舗設定"
    xSql = xSql & "     , 社員CD"
    xSql = xSql & "     , 氏名"
    xSql = xSql & "     , 社員区分"
    xSql = xSql & "     , 年月日"
    xSql = xSql & "     , 店舗CD"
    xSql = xSql & "     , 部署CD"
    xSql = xSql & "     , 業態CD"
    xSql = xSql & "     , 勤務区分"
    xSql = xSql & "     , 出勤ﾌﾗｸﾞ"
    xSql = xSql & "     , 打刻出勤時間"
    xSql = xSql & "     , 打刻退勤時間"
    xSql = xSql & "     , 打刻休憩1開始時間"
    xSql = xSql & "     , 打刻休憩1終了時間"
    xSql = xSql & "     , 打刻休憩2開始時間"
    xSql = xSql & "     , 打刻休憩2終了時間"
    xSql = xSql & "     , 打刻休憩3開始時間"
    xSql = xSql & "     , 打刻休憩3終了時間"
    xSql = xSql & "     , 出勤時間"
    xSql = xSql & "     , 退勤時間"
    xSql = xSql & "     , 休憩1開始時間"
    xSql = xSql & "     , 休憩1終了時間"
    xSql = xSql & "     , 休憩2開始時間"
    xSql = xSql & "     , 休憩2終了時間"
    xSql = xSql & "     , 休憩3開始時間"
    xSql = xSql & "     , 休憩3終了時間"
    xSql = xSql & "     , 実労働時間"
    xSql = xSql & "     , 単価1時間"
    xSql = xSql & "     , 単価2時間"
    xSql = xSql & "     , 単価3時間"
    xSql = xSql & "     , 単価4時間"
    xSql = xSql & "     , 休憩1時間"
    xSql = xSql & "     , 休憩2時間"
    xSql = xSql & "     , 休憩3時間"
    xSql = xSql & "     , ｶｳﾝﾄ1"
    xSql = xSql & "     , ｶｳﾝﾄ2"
    xSql = xSql & "     , ｶｳﾝﾄ3"
    xSql = xSql & "     , 応援区分"
    xSql = xSql & "     , 勤怠締集計"
    xSql = xSql & "     , 勤怠締企業"
    xSql = xSql & "     , 勤怠締店舗"
    xSql = xSql & "     , WEB修正区分"
    xSql = xSql & "     , 出勤時間まるめ"
    xSql = xSql & "     , 休憩時間まるめ"
    xSql = xSql & "     , 日付切替時刻"
    xSql = xSql & "     , ｼﾌﾄ反映ﾌﾗｸﾞ"
    xSql = xSql & "     , 退勤時間まるめ"
    xSql = xSql & "     , 交通費区分"
    xSql = xSql & "     , 社員交通費"
    xSql = xSql & "     , 交通費加算区分"
    xSql = xSql & "     , 部署管理単位"
    xSql = xSql & "     , 時間表示方法"
    xSql = xSql & "     , ﾕｰｻﾞID "
    xSql = xSql & "     ) "
    xSql = xSql & "SELECT '" & apSessionId & "'"
    xSql = xSql & "     , '" & apCreateDate & "'"
    xSql = xSql & "     , 0 AS 更新対象ﾌﾗｸﾞ"
    xSql = xSql & "     , 0 AS 応援ﾌﾗｸﾞ"
    xSql = xSql & "     , " & vKihonM(12,vIndex) & " AS 勤怠ﾁｪｯｸ区分"
    xSql = xSql & "     , B_勤怠F.企業CD"
    xSql = xSql & "     , M_店舗.FCｵｰﾅｰ企業CD"
    If vFcflg = 0 Then
        xSql = xSql & "     , 0 AS FC店舗設定"
    Else
        xSql = xSql & "     , 1 AS FC店舗設定"
    End If
    xSql = xSql & "     , B_勤怠F.社員CD"
    xSql = xSql & "     , M_社員.氏名"
    xSql = xSql & "     , M_社員.社員区分"
    xSql = xSql & "     , B_勤怠F.年月日"
    xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= B_勤怠F.年月日 THEN 新店舗CD ELSE M_社員.店舗CD END) AS 店舗CD"
    xSql = xSql & "     , (CASE WHEN 新店舗開始日 <= B_勤怠F.年月日 THEN 新部署CD ELSE M_社員.部署CD END) AS 部署CD"
    xSql = xSql & "     , M_店舗.業態CD"
    xSql = xSql & "     , (CASE WHEN 勤務区分 IS NULL THEN 2 ELSE 勤務区分 END) AS 勤務区分"
    xSql = xSql & "     , (CASE WHEN VM_勤怠基本勤務区分設定.企業CD IS NULL THEN 1 ELSE 0 END) AS 出勤ﾌﾗｸﾞ"
    xSql = xSql & "     , 打刻出勤時間"
    xSql = xSql & "     , 打刻退勤時間"
    xSql = xSql & "     , 打刻休憩1開始時間"
    xSql = xSql & "     , 打刻休憩1終了時間"
    xSql = xSql & "     , 打刻休憩2開始時間"
    xSql = xSql & "     , 打刻休憩2終了時間"
    xSql = xSql & "     , 打刻休憩3開始時間"
    xSql = xSql & "     , 打刻休憩3終了時間"
    xSql = xSql & "     , (CASE WHEN 出勤時間 IS NULL THEN ' ' ELSE 出勤時間 END) AS 出勤時間"
    xSql = xSql & "     , IsNull(退勤時間, '')"
    xSql = xSql & "     , 休憩1開始時間"
    xSql = xSql & "     , 休憩1終了時間"
    xSql = xSql & "     , 休憩2開始時間"
    xSql = xSql & "     , 休憩2終了時間"
    xSql = xSql & "     , 休憩3開始時間"
    xSql = xSql & "     , 休憩3終了時間"
    xSql = xSql & "     , (CASE WHEN 実労働時間 IS NULL THEN 0 ELSE 実労働時間 END) AS 実労働時間"
    xSql = xSql & "     , (CASE WHEN 単価1時間  IS NULL THEN 0 ELSE 単価1時間  END) AS 単価1時間"
    xSql = xSql & "     , (CASE WHEN 単価2時間  IS NULL THEN 0 ELSE 単価2時間  END) AS 単価2時間"
    xSql = xSql & "     , (CASE WHEN 単価3時間  IS NULL THEN 0 ELSE 単価3時間  END) AS 単価3時間"
    xSql = xSql & "     , (CASE WHEN 単価4時間  IS NULL THEN 0 ELSE 単価4時間  END) AS 単価4時間"
    xSql = xSql & "     , (CASE WHEN 休憩1時間  IS NULL THEN 0 ELSE 休憩1時間  END) AS 休憩1時間"
    xSql = xSql & "     , (CASE WHEN 休憩2時間  IS NULL THEN 0 ELSE 休憩2時間  END) AS 休憩2時間"
    xSql = xSql & "     , (CASE WHEN 休憩3時間  IS NULL THEN 0 ELSE 休憩3時間  END) AS 休憩3時間"
    xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ1 IS NULL THEN 0 ELSE ｶｳﾝﾄ1 END) AS ｶｳﾝﾄ1"
    xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ2 IS NULL THEN 0 ELSE ｶｳﾝﾄ2 END) AS ｶｳﾝﾄ2"
    xSql = xSql & "     , (CASE WHEN ｶｳﾝﾄ3 IS NULL THEN 0 ELSE ｶｳﾝﾄ3 END) AS ｶｳﾝﾄ3"
    xSql = xSql & "     , M_社員.応援区分"
    xSql = xSql & "     , 0 AS 勤怠締集計"
    xSql = xSql & "     , 0 AS 勤怠締企業"
    xSql = xSql & "     , 0 AS 勤怠締店舗"
    If apintRiyosyaKbn = CON_TENPO Then
        xSql = xSql & "     , " & vKihonM(9,vIndex) & " AS WEB修正区分"
    Else
        xSql = xSql & "     , 0 AS WEB修正区分"
    End If
    xSql = xSql & "     , "  & vKihonM(7,vIndex) & "  AS 出勤時間まるめ"
    xSql = xSql & "     , "  & vKihonM(8,vIndex) & "  AS 休憩時間まるめ"
    xSql = xSql & "     , '" & vKihonM(6,vIndex) & "' AS 日付切替時間"
    xSql = xSql & "     , "  & vKihonM(11,vIndex) & " AS ｼﾌﾄ反映ﾌﾗｸﾞ"
    xSql = xSql & "     , "  & vKihonM(13,vIndex) & " AS 退勤時間まるめ"
    xSql = xSql & "     , M_社員.交通費区分 AS 交通費区分"
    xSql = xSql & "     , M_社員.交通費 AS 社員交通費"
    xSql = xSql & "     , "  & vKihonM(14,0) & " AS 交通費加算区分"
    xSql = xSql & "     , "  & vKihonM(16,vIndex) & "  AS 部署管理単位"
    xSql = xSql & "     , "  & vKihonM(17,vIndex) & "  AS 時間表示方法"
    xSql = xSql & "     , '" & apstrLogonUserId & "'"
    xSql = xSql & "  FROM B_勤怠F WITH(NOLOCK) "
    '===M_社員========================================================
    xSql = xSql & "  LEFT JOIN M_社員 WITH(NOLOCK) "
    xSql = xSql & "    ON M_社員.企業CD = B_勤怠F.企業CD  "
    xSql = xSql & "   AND M_社員.社員CD = B_勤怠F.社員CD  "
    '===自店舗への応援F================================================
    If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT 企業CD,社員CD,年月日"
        xSql = xSql & "          FROM B_応援F WITH(NOLOCK)  "
        xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
        xSql = xSql & "           AND 店舗CD = " & aplngTenpoCd
        xSql = xSql & "         GROUP BY 企業CD,社員CD,年月日  "
        xSql = xSql & "       )自店舗応援F  "
        xSql = xSql & "    ON B_勤怠F.企業CD = 自店舗応援F.企業CD "
        xSql = xSql & "   AND B_勤怠F.社員CD = 自店舗応援F.社員CD "
        xSql = xSql & "   AND B_勤怠F.年月日 = 自店舗応援F.年月日 "
    End If
    '===M_店舗==========================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD,店舗CD,業態CD,FCｵｰﾅｰ企業CD"
    xSql = xSql & "          FROM M_店舗 WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "       )M_店舗  "
    xSql = xSql & "    ON M_社員.企業CD = M_店舗.企業CD  "
    xSql = xSql & "   AND (CASE WHEN M_社員.新店舗開始日 <= B_勤怠F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END) = M_店舗.店舗CD  "
    '===勤怠締企業CHK=====================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD,締年月度,締年月度PA"
    xSql = xSql & "          FROM B_勤怠締F WITH(NOLOCK)  "
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "           AND 店舗CD = 0 "
    xSql = xSql & "       )勤怠締企業CHK  "
    xSql = xSql & "    ON M_社員.企業CD = 勤怠締企業CHK.企業CD  "
    '==B_勤怠締集計F=========================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD,社員CD,MAX(年月) AS 締年月"
    xSql = xSql & "          FROM B_勤怠締集計F WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "         GROUP BY 社員CD,企業CD "
    xSql = xSql & "       )勤怠締集計CHK "
    xSql = xSql & "    ON M_社員.企業CD = 勤怠締集計CHK.企業CD "
    xSql = xSql & "   AND M_社員.社員CD = 勤怠締集計CHK.社員CD "
    '==VM_勤怠基本勤務区分設定=================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD,店舗CD,区分"
    xSql = xSql & "          FROM VM_勤怠基本勤務区分設定 WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
    xSql = xSql & "           AND 種別 = 0 "
    xSql = xSql & "       )VM_勤怠基本勤務区分設定 "
    xSql = xSql & "    ON B_勤怠F.企業CD   = VM_勤怠基本勤務区分設定.企業CD "
    xSql = xSql & "   AND B_勤怠F.店舗CD   = VM_勤怠基本勤務区分設定.店舗CD "
    xSql = xSql & "   AND B_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
    '===M_店舗部署設定========================================================
    If apintrdoKensaku = 4 Then '応援先部署不明ｴﾗｰﾃﾞｰﾀ
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT"
        xSql = xSql & "           B_応援F.企業CD"
        xSql = xSql & "          ,B_応援F.社員CD"
        xSql = xSql & "          ,B_応援F.年月日"
        xSql = xSql & "          ,MAX(ISNULL(CONVERT(numeric, M_店舗部署設定.部署表示順), 99999)) AS 部署表示順"
        xSql = xSql & "          ,MAX("
        xSql = xSql & "               CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 1 THEN"
        xSql = xSql & "                         CASE WHEN M_店舗部署設定.部署表示順 IS NULL THEN 1"
        xSql = xSql & "                              ELSE 0"
        xSql = xSql & "                         END"
        xSql = xSql & "                    ELSE 0"
        xSql = xSql & "               END"
        xSql = xSql & "              ) AS 応援先部署不明区分"
        xSql = xSql & "          FROM B_応援F WITH(NOLOCK) "
        xSql = xSql & "          LEFT JOIN M_店舗部署設定 WITH(NOLOCK) "
        xSql = xSql & "            ON B_応援F.企業CD = M_店舗部署設定.企業CD  "
        xSql = xSql & "           AND B_応援F.店舗CD = M_店舗部署設定.店舗CD  "
        xSql = xSql & "           AND B_応援F.部署CD = M_店舗部署設定.部署CD  "
        xSql = xSql & "          LEFT JOIN VM_店舗別勤怠設定 WITH(NOLOCK) "
        xSql = xSql & "            ON B_応援F.企業CD = VM_店舗別勤怠設定.企業CD  "
        xSql = xSql & "           AND B_応援F.店舗CD = VM_店舗別勤怠設定.店舗CD  "
        xSql = xSql & "         WHERE B_応援F.企業CD = " & aplngKigyoCd
        xSql = xSql & "         GROUP BY "
        xSql = xSql & "           B_応援F.企業CD"
        xSql = xSql & "          ,B_応援F.社員CD"
        xSql = xSql & "          ,B_応援F.年月日"
        xSql = xSql & "       )M_店舗部署設定 "
        xSql = xSql & "    ON B_勤怠F.企業CD = M_店舗部署設定.企業CD  "
        xSql = xSql & "   AND B_勤怠F.社員CD = M_店舗部署設定.社員CD  "
        xSql = xSql & "   AND B_勤怠F.年月日 = M_店舗部署設定.年月日  "
    End If  
    '==WHERE句================================================================
    xSql = xSql & " WHERE B_勤怠F.企業CD = " & aplngKigyoCd
    'ｼﾞｰﾛｸﾞｲﾝ時
    If CLng(apintFcMode) = G_CON_FC_MODE_SEE Then
        xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & aplngLogonKigyoCd
    End If  
    'FC企業の設定参照必要有で、自企業のﾃﾞｰﾀ登録時
    If apFcTenpoFlg = "1" And vFcflg = "0" Then
        For xFcIndex = 0 To Ubound(apKintaiKihonMFc,2)
            xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD <> " & apKintaiKihonMFc(1,xFcIndex)
        Next
    End If
    If apFcTenpoFlg = "1" And vFcflg = "1" Then
        xSql = xSql & "   AND M_店舗.FCｵｰﾅｰ企業CD = " & vKihonM(1,vIndex)
    End If
    '店舗選択(所属店舗で勤怠Fが存在する/応援Fが存在する)
    If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
        xSql = xSql & "    AND ((B_勤怠F.店舗CD = " & aplngTenpoCd
        xSql = xSql & "     OR  (M_社員.応援区分 = 1 AND 自店舗応援F.企業CD IS NOT NULL)) "
        '部署選択(所属部署で勤怠Fが存在する/応援Fが存在する)
        If aplngBusyoCd <> "0" Then
            xSql = xSql & "    AND B_勤怠F.部署CD = " & Clng(Right(aplngBusyoCd,4))
        End If
        xSql = xSql & " )"
    End If
    '企業の勤怠締日以降のB_勤怠Fであること(勤怠締企業CHK.締年月度 + 締日)
    xSql = xSql & "    AND (CASE WHEN M_社員.社員区分 = 0  "
    xSql = xSql & "              THEN (CASE WHEN 勤怠締企業CHK.締年月度 IS NULL OR 勤怠締企業CHK.締年月度 ='' "
    xSql = xSql & "                    THEN '1999/01' "
    If CLng(vKihonM(3,vIndex)) = 0 And CLng(vKihonM(2,vIndex)) <> 99 Then '社員:月度ﾌﾗｸﾞが開始月で締日が月末でない場合、月度終了日は+1ヶ月して算出する
        xSql = xSql & "                    ELSE LEFT(CONVERT(char,DATEADD(M,+1,勤怠締企業CHK.締年月度 + '/01'),111),7) END) "
    Else
        xSql = xSql & "                    ELSE 勤怠締企業CHK.締年月度 END) "
    End If
    xSql = xSql & "              ELSE (CASE WHEN 勤怠締企業CHK.締年月度PA IS NULL OR 勤怠締企業CHK.締年月度PA ='' "
    xSql = xSql & "                    THEN '1999/01' "
    If CLng(vKihonM(5,vIndex)) = 0 And CLng(vKihonM(4,vIndex)) <> 99 Then 'PA:月度ﾌﾗｸﾞが開始月で締日が月末でない場合、月度終了日は+1ヶ月して算出する
        xSql = xSql & "                    ELSE LEFT(CONVERT(char,DATEADD(M,+1,勤怠締企業CHK.締年月度PA + '/01'),111),7) END) "
    Else
        xSql = xSql & "                    ELSE 勤怠締企業CHK.締年月度PA END) "
    End If
    xSql = xSql & "          END "
    xSql = xSql & "          + (CASE WHEN M_社員.社員区分 = 0 "
    xSql = xSql & "                  THEN '/" & Right("0" & Cstr(vKihonM(2,vIndex)),2) & "' "
    xSql = xSql & "                  ELSE '/" & Right("0" & Cstr(vKihonM(4,vIndex)),2) & "' END) "
    xSql = xSql & "          ) < B_勤怠F.年月日 "
    '店舗の勤怠締日以降のB_勤怠Fであること(勤怠締集計CHK.締年月度 + 締日)
    xSql = xSql & "    AND ((CASE WHEN 勤怠締集計CHK.締年月 IS NULL "
    xSql = xSql & "              THEN '1999/01' "
    xSql = xSql & "              ELSE (CASE WHEN M_社員.社員区分 = 0 "
    xSql = xSql & "                       THEN "
    If CLng(vKihonM(3,vIndex)) = 0 And CLng(vKihonM(2,vIndex)) <> 99 Then '社員:月度ﾌﾗｸﾞが開始月で締日が月末でない場合、月度終了日は+1ヶ月して算出する
    xSql = xSql & "                            LEFT(CONVERT(char,DATEADD(M,+1,勤怠締集計CHK.締年月 + '/01'),111),7) "
    Else
    xSql = xSql & "                            勤怠締集計CHK.締年月 "
    End If
    xSql = xSql & "                       ELSE "
    If CLng(vKihonM(5,vIndex)) = 0 And CLng(vKihonM(4,vIndex)) <> 99 Then 'PA:月度ﾌﾗｸﾞが開始月で締日が月末でない場合、月度終了日は+1ヶ月して算出する
    xSql = xSql & "                            LEFT(CONVERT(char,DATEADD(M,+1,勤怠締集計CHK.締年月 + '/01'),111),7) "
    Else
    xSql = xSql & "                            勤怠締集計CHK.締年月 "
    End If
    xSql = xSql & "                       END) "
    xSql = xSql & "              END) "
    xSql = xSql & "          + (CASE WHEN M_社員.社員区分 = 0 "
    xSql = xSql & "                  THEN '/" & Right("0" & Cstr(vKihonM(2,vIndex)),2) & "' "
    xSql = xSql & "                  ELSE '/" & Right("0" & Cstr(vKihonM(4,vIndex)),2) & "' END) "
    xSql = xSql & "          ) < B_勤怠F.年月日 "
    
    Select Case apintrdoKensaku
    Case 2
        '日跨のﾃﾞｰﾀ
        xSql = xSql & "    AND 実労働時間 > 0 "
        xSql = xSql & "    AND ((出勤時間 = 退勤時間 ) OR "
        xSql = xSql & "         (出勤時間 > 退勤時間 AND (出勤時間 < '"& Cstr(vKihonM(6,vIndex)) & "' OR 退勤時間 > '"& Cstr(vKihonM(6,vIndex)) & "')) OR  "
        xSql = xSql & "         (出勤時間 < 退勤時間 AND 出勤時間 < '"& Cstr(vKihonM(6,vIndex)) & "' AND 退勤時間 >'"& Cstr(vKihonM(6,vIndex)) & "'))  "
    Case 3
        'ｴﾗｰﾃﾞｰﾀ
        xSql = xSql & "    AND B_勤怠F.実労働時間 <= 0 "
        xSql = xSql & "    AND VM_勤怠基本勤務区分設定.企業CD IS NOT NULL "
        '-- エラーデータの場合のみ、指定日付が条件となる（日付跨ぎは日付の条件なし）
        xSql = xSql & "    AND B_勤怠F.年月日 <='" & apstrKensakuYMD_To & "'"
        xSql = xSql & "    AND B_勤怠F.年月日 >='" & apstrKensakuYMD & "'"
    Case 4
        '応援先部署不明ｴﾗｰﾃﾞｰﾀ
        xSql = xSql & "    AND ISNULL(M_店舗部署設定.応援先部署不明区分, 0) = 1"
        xSql = xSql & "    AND B_勤怠F.年月日 BETWEEN '" & apstrKensakuYMD & "' AND '" & apstrKensakuYMD_To & "'"
    End Select
    '店舗ﾛｸﾞｲﾝ時に社員表示制御
    If apintRiyosyaKbn = CON_TENPO And CLng(vKihonM(10,vIndex)) = 1 Then
        xSql = xSql & "    AND M_社員.社員区分 > 0"
    End If
    '従業員区分の絞込
	Select Case apintShainKbn
	Case 0
		xSql = xSql & " AND [M_社員].[社員区分] = 0"
	Case 1
		xSql = xSql & " AND [M_社員].[社員区分] > 0"
	Case 9
	End Select   
        
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, rCnt, "afInsertErrorData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintMsgCd = P_CON_ERROR_RETRY
        Else
            apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
    End Select
    
    
    Set xParameterList = New ParameterList
    'SQL文([M_社員]の無いレコードを削除 ※前SQLをINNER JOIN [M_社員]だと遅くなるため分割)
    xSql = ""
    xSql = xSql & "DELETE FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
    xSql = xSql & " WHERE [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[作成日時] = ?"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[氏名] IS NULL"
    Call xParameterList.AddVarchar(apSessionId, 20)     'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apCreateDate, 19)    '作成日時, varchar(19)
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertErrorData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '登録件数から減算
        rCnt = rCnt - xCnt
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintMsgCd = P_CON_ERROR_RETRY
        Else
            apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear
    
    
    '当日度を取得
    Call csGetTodayDate(now,vKihonM(6,vIndex),xToday)
    
    'SQL文(残りの項目を登録)
    xSql = ""
    xSql = xSql & "UPDATE [WB_勤怠ﾃﾞｰﾀ更新F] SET"
    xSql = xSql & "      [確認ﾌﾗｸﾞ] = TMP.[確認ﾌﾗｸﾞ]"
    xSql = xSql & "     ,[応援ﾃﾞｰﾀﾌﾗｸﾞ] = TMP.[応援ﾃﾞｰﾀﾌﾗｸﾞ]"
    xSql = xSql & "     ,[勤怠ｺﾝﾄﾛｰﾙ企業] = TMP.[勤怠ｺﾝﾄﾛｰﾙ企業]"
    xSql = xSql & "     ,[勤怠ｺﾝﾄﾛｰﾙ店舗] = TMP.[勤怠ｺﾝﾄﾛｰﾙ店舗]"
    xSql = xSql & "     ,[店舗確認済] = TMP.[店舗確認済]"
    xSql = xSql & "     ,[打刻差異] = TMP.[打刻差異]"
    xSql = xSql & "     ,[自店交通費] = TMP.[自店交通費]"
    xSql = xSql & "     ,[修正ﾌﾗｸﾞ] = TMP.[修正ﾌﾗｸﾞ]"
    xSql = xSql & " FROM "
    xSql = xSql & "(SELECT"
    xSql = xSql & "      [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[作成日時]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[応援ﾌﾗｸﾞ]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[年月日]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[出勤時間]"
    xSql = xSql & "     ,[WB_勤怠ﾃﾞｰﾀ更新F].[退勤時間]"
    xSql = xSql & "     ,(CASE WHEN B_勤怠修正F.確認ﾌﾗｸﾞ IS NULL THEN 0 ELSE B_勤怠修正F.確認ﾌﾗｸﾞ END) AS 確認ﾌﾗｸﾞ"
    xSql = xSql & "     ,CASE WHEN B_応援F.企業CD IS NOT NULL THEN 1 ELSE 0 END AS 応援ﾃﾞｰﾀﾌﾗｸﾞ"
    xSql = xSql & "     ,(CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD IS NULL THEN 0 WHEN 勤怠ｺﾝﾄﾛｰﾙ企業.区分 = 0 OR [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] > 勤怠ｺﾝﾄﾛｰﾙ企業.日付 THEN 1 ELSE 2 END) AS 勤怠ｺﾝﾄﾛｰﾙ企業"
    xSql = xSql & "     ,(CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗.企業CD IS NULL THEN 0 WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗.区分 = 0 OR [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] > 勤怠ｺﾝﾄﾛｰﾙ店舗.日付 THEN 1 ELSE 2 END) AS 勤怠ｺﾝﾄﾛｰﾙ店舗"
    xSql = xSql & "     ,(CASE WHEN 店舗確認済.企業CD IS NULL THEN 0 ELSE 1 END) AS 店舗確認済"
    xSql = xSql & "     ,(CASE WHEN B_勤怠修正F.修正ﾌﾗｸﾞ IS NULL THEN 0 ELSE B_勤怠修正F.修正ﾌﾗｸﾞ END) AS 打刻差異"
    xSql = xSql & "     ,ISNULL(B_勤怠ｻﾌﾞF.交通費, [WB_勤怠ﾃﾞｰﾀ更新F].[社員交通費]) AS 自店交通費"
    xSql = xSql & "     ,ISNULL(B_勤怠修正F.修正ﾌﾗｸﾞ, 0) AS 修正ﾌﾗｸﾞ"
    xSql = xSql & "  FROM [WB_勤怠ﾃﾞｰﾀ更新F]"
    '===B_勤怠ｻﾌﾞF========================================================
    xSql = xSql & "  LEFT JOIN B_勤怠ｻﾌﾞF WITH(NOLOCK) "
    xSql = xSql & "    ON B_勤怠ｻﾌﾞF.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND B_勤怠ｻﾌﾞF.社員CD = [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "   AND B_勤怠ｻﾌﾞF.年月日 = [WB_勤怠ﾃﾞｰﾀ更新F].[年月日]"
    '===B_応援F========================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD,社員CD,年月日"
    xSql = xSql & "          FROM B_応援F WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "         GROUP BY 企業CD,社員CD,年月日  "
    xSql = xSql & "       )B_応援F  "
    xSql = xSql & "    ON B_応援F.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND B_応援F.社員CD = [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "   AND B_応援F.年月日 = [WB_勤怠ﾃﾞｰﾀ更新F].[年月日]"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)   '企業CD, numeric(8, 0)
    '===B_勤怠修正F=====================================================
    xSql = xSql & "  LEFT JOIN B_勤怠修正F WITH(NOLOCK) "
    xSql = xSql & "    ON B_勤怠修正F.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND B_勤怠修正F.社員CD = [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD]"
    xSql = xSql & "   AND B_勤怠修正F.年月日 = [WB_勤怠ﾃﾞｰﾀ更新F].[年月日]"
    '===勤怠ｺﾝﾄﾛｰﾙ企業=====================================================
    If vFcflg = 0 Then
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT 企業CD,店舗CD,PA識別ﾌﾗｸﾞ,区分,  "
        xSql = xSql & "                       (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, ?) WHEN 区分=2 THEN 日付 END)日付"
        xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ  WITH(NOLOCK) "
        xSql = xSql & "         WHERE 企業CD = ?"
        xSql = xSql & "           AND 店舗CD = 0"
        xSql = xSql & "       )勤怠ｺﾝﾄﾛｰﾙ企業  "
        xSql = xSql & "    ON 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
        xSql = xSql & "   AND 勤怠ｺﾝﾄﾛｰﾙ企業.PA識別ﾌﾗｸﾞ = (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 0 ELSE 1 END)"
        Call xParameterList.AddVarchar(xToday, 10)              '日付, varchar(10)
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Else
        xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "       (SELECT 企業CD,店舗CD,PA識別ﾌﾗｸﾞ,区分,  "
        xSql = xSql & "                       (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, ?) WHEN 区分=2 THEN 日付 END)日付"
        xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK)  "
        xSql = xSql & "         WHERE 企業CD = ?"
        xSql = xSql & "           AND 店舗CD = 0"
        xSql = xSql & "       )勤怠ｺﾝﾄﾛｰﾙ企業  "
        xSql = xSql & "    ON 勤怠ｺﾝﾄﾛｰﾙ企業.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[FCｵｰﾅｰ企業CD]"
        xSql = xSql & "   AND 勤怠ｺﾝﾄﾛｰﾙ企業.PA識別ﾌﾗｸﾞ = (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 0 ELSE 1 END)"
        Call xParameterList.AddVarchar(xToday, 10)              '日付, varchar(10)
        Call xParameterList.AddNumeric(vKihonM(1,vIndex), 8, 0) '企業CD, numeric(8, 0)
    End If
    '===勤怠ｺﾝﾄﾛｰﾙ店舗=====================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT 企業CD,店舗CD,PA識別ﾌﾗｸﾞ,区分,  "
    xSql = xSql & "                       (CASE WHEN 区分=1 THEN DATEADD(d, 日数 * -1, ?) WHEN 区分=2 THEN 日付 END)日付"
    xSql = xSql & "          FROM M_勤怠ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = ?"
    xSql = xSql & "           AND 店舗CD <> 0"
    xSql = xSql & "       )勤怠ｺﾝﾄﾛｰﾙ店舗 "
    xSql = xSql & "    ON 勤怠ｺﾝﾄﾛｰﾙ店舗.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND 勤怠ｺﾝﾄﾛｰﾙ店舗.店舗CD = [WB_勤怠ﾃﾞｰﾀ更新F].[店舗CD]"
    xSql = xSql & "   AND 勤怠ｺﾝﾄﾛｰﾙ店舗.PA識別ﾌﾗｸﾞ = (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 0 ELSE 1 END)"
    Call xParameterList.AddVarchar(xToday, 10)              '日付, varchar(10)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    '==店舗確認済======================================================
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT"
    xSql = xSql & "           企業CD"
    xSql = xSql & "          ,店舗CD"
    xSql = xSql & "          ,月度"
    xSql = xSql & "          ,確認日時"
    xSql = xSql & "          ,(CASE WHEN B_勤怠確認F.月度 IS NULL OR B_勤怠確認F.月度 ='' "
    xSql = xSql & "                 THEN '1999/01' "
    If CLng(vKihonM(3,vIndex)) = 0 And CLng(vKihonM(2,vIndex)) <> 99 Then '社員:月度ﾌﾗｸﾞが開始月で締日が月末でない場合、月度終了日は+1ヶ月して算出する
        xSql = xSql & "             ELSE LEFT(CONVERT(char,DATEADD(M,+1,B_勤怠確認F.月度 + '/01'),111),7)"
    Else
        xSql = xSql & "             ELSE B_勤怠確認F.月度"
    End If
    xSql = xSql & "                 END) "
    xSql = xSql & "           + '/' + ? AS 確認用年月日"
    Call xParameterList.AddVarchar(Right("0" & Cstr(vKihonM(2,vIndex)),2), 2)   '日, varchar(2)
    xSql = xSql & "          ,月度PA"
    xSql = xSql & "          ,確認日時PA"
    xSql = xSql & "          ,(CASE WHEN B_勤怠確認F.月度PA IS NULL OR B_勤怠確認F.月度PA ='' "
    xSql = xSql & "                 THEN '1999/01' " 
    If CLng(vKihonM(5,vIndex)) = 0 And CLng(vKihonM(4,vIndex)) <> 99 Then 'PA:月度ﾌﾗｸﾞが開始月で締日が月末でない場合、月度終了日は+1ヶ月して算出する
        xSql = xSql & "             ELSE LEFT(CONVERT(char,DATEADD(M,+1,B_勤怠確認F.月度PA + '/01'),111),7)"
    Else
        xSql = xSql & "             ELSE B_勤怠確認F.月度PA"
    End If
    xSql = xSql & "                 END) "
    xSql = xSql & "           + '/' + ? AS 確認用年月日PA"
    Call xParameterList.AddVarchar(Right("0" & Cstr(vKihonM(4,vIndex)),2), 2)   '日, varchar(2)
    xSql = xSql & "          FROM B_勤怠確認F WITH(NOLOCK) "
    xSql = xSql & "         WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "       )店舗確認済 "
    xSql = xSql & "    ON 店舗確認済.企業CD = [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD]"
    xSql = xSql & "   AND 店舗確認済.店舗CD = [WB_勤怠ﾃﾞｰﾀ更新F].[店舗CD]"
    xSql = xSql & "   AND (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 店舗確認済.確認用年月日 ELSE 店舗確認済.確認用年月日PA END) >= [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] "
    xSql = xSql & "   AND (CASE WHEN [WB_勤怠ﾃﾞｰﾀ更新F].[社員区分] = 0 THEN 店舗確認済.確認日時 ELSE 店舗確認済.確認日時PA END) IS NOT NULL  "
    '==WHERE句================================================================
    xSql = xSql & " WHERE [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID] = ?"
    xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].[作成日時] = ?"
    Call xParameterList.AddVarchar(apSessionId, 20)     'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apCreateDate, 19)    '作成日時, varchar(19)
    If vFcflg = 0 Then
        xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].[FC店舗設定] = 0"
    Else
        xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].[FC店舗設定] = 1"
        xSql = xSql & "   AND [WB_勤怠ﾃﾞｰﾀ更新F].[FCｵｰﾅｰ企業CD] = ?"
        Call xParameterList.AddNumeric(vKihonM(1,vIndex), 8, 0)     'FCｵｰﾅｰ企業CD, numeric(8, 0)
    End If
    xSql = xSql & ") AS TMP"
    xSql = xSql & " WHERE [WB_勤怠ﾃﾞｰﾀ更新F].[SESSIONID] = TMP.[SESSIONID]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[作成日時] = TMP.[作成日時]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[応援ﾌﾗｸﾞ] = TMP.[応援ﾌﾗｸﾞ]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[企業CD] = TMP.[企業CD]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[社員CD] = TMP.[社員CD]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[年月日] = TMP.[年月日]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[出勤時間] = TMP.[出勤時間]"
    xSql = xSql & " AND [WB_勤怠ﾃﾞｰﾀ更新F].[退勤時間] = TMP.[退勤時間]"
    
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xCnt, "afInsertErrorData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintMsgCd = P_CON_ERROR_RETRY
        Else
            apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    '正常終了
    afInsertErrorData = True
    
End Function
%>

<%
Function afInsertOuenData()
'************************************************************************
'*  関数名　　　  : Function afInsertOuenData()
'*  機能概要　　  : 応援ﾃﾞｰﾀの登録
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*                : Rev 13.9.12 データ更新時に応援Fの打刻時間が消えるﾊﾞｸﾞ対応 by 高木
'*                : Rev 15.5.22 未締なのに締済みとなってしまうバグ対応 by 高木
'*        　      : Rev 15.6.8  応援交通費対応 by 田中
'*	              : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xCnt
    Dim xResultCode
	
    afInsertOuenData = False
    
    'SQL文生成
	xSql = ""
	xSql = xSql & "INSERT INTO WB_勤怠ﾃﾞｰﾀ更新F "
	xSql = xSql & "		( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 応援ﾌﾗｸﾞ"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 社員CD"
	xSql = xSql & "     , 社員区分"
	xSql = xSql & "     , 年月日"
	'--▼ Rev 13.9.12 データ更新時に応援Fの打刻時間が消えるﾊﾞｸﾞ対応 by 高木
	xSql = xSql & "     , 打刻出勤時間"
	xSql = xSql & "     , 打刻退勤時間"
	'--▲ Rev 13.9.12
	xSql = xSql & "     , 出勤時間"
	xSql = xSql & "     , 退勤時間"
	xSql = xSql & "     , 応援区分"
	xSql = xSql & "     , 応援先店舗CD"
	xSql = xSql & "     , 応援先部署CD"
	xSql = xSql & "     , 応援先業態CD"
	xSql = xSql & "     , 応援先FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , 応援交通費"
	xSql = xSql & "     , 交通費支払元"
	xSql = xSql & "     , 交通費区分"
	xSql = xSql & "     , 社員交通費"
	xSql = xSql & "     , 自店交通費"
	xSql = xSql & "     , 交通費加算区分"
	xSql = xSql & "     , 修正ﾌﾗｸﾞ"
	xSql = xSql & "     , 部署管理単位"
	xSql = xSql & "     , 時間表示方法"
	xSql = xSql & "     , 応援交通費変更フラグ"
	xSql = xSql & "     , 交通費支払元変更フラグ"
	xSql = xSql & "     , ﾕｰｻﾞID "
	xSql = xSql & "		) "
	xSql = xSql & "SELECT '" & apSessionId & "'"
	xSql = xSql & "     , '" & apCreateDate & "'"
	xSql = xSql & "     , 0 AS 対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 1 AS 応援ﾌﾗｸﾞ"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.社員区分"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.年月日"
	'--▼ Rev 13.9.12 データ更新時に応援Fの打刻時間が消えるﾊﾞｸﾞ対応 by 高木
	xSql = xSql & "     , 打刻応援開始時間 AS 打刻出勤時間"
	xSql = xSql & "     , 打刻応援終了時間 AS 打刻退勤時間"
	'--▲ Rev 13.9.12
	xSql = xSql & "     , 応援開始時間 AS 出勤時間"
	xSql = xSql & "     , 応援終了時間 AS 退勤時間"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.応援区分"
	xSql = xSql & "     , B_応援F.店舗CD AS 応援先店舗CD"
	xSql = xSql & "     , B_応援F.部署CD AS 応援先部署CD"
	xSql = xSql & "     , VM_店舗別勤怠設定.業態CD AS 応援先業態CD"
	xSql = xSql & "     , VM_店舗別勤怠設定.FCｵｰﾅｰ企業CD AS 応援先FCｵｰﾅｰ企業CD"
	xSql = xSql & "     , B_応援F.応援交通費"
	xSql = xSql & "     , B_応援F.交通費支払元"
	xSql = xSql & "     , 交通費区分"
	xSql = xSql & "     , 社員交通費"
	xSql = xSql & "     , 自店交通費"
	xSql = xSql & "     , WB_勤怠ﾃﾞｰﾀ更新F.交通費加算区分"
	xSql = xSql & "     , 修正ﾌﾗｸﾞ"
	xSql = xSql & "     , VM_店舗別勤怠設定.部署管理単位"
	xSql = xSql & "     , VM_店舗別勤怠設定.時間表示方法"
	xSql = xSql & "     , ISNULL(B_応援F.応援交通費変更フラグ, 0)"
	xSql = xSql & "     , ISNULL(B_応援F.交通費支払元変更フラグ, 0)"
	xSql = xSql & "     , B_応援F.ﾕｰｻﾞID"
	xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK) "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       B_応援F WITH(NOLOCK) "
	xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = B_応援F.企業CD "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = B_応援F.社員CD "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = B_応援F.年月日 "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_店舗別勤怠設定 WITH(NOLOCK) "
	xSql = xSql & "    ON B_応援F.企業CD = VM_店舗別勤怠設定.企業CD "
	xSql = xSql & "   AND B_応援F.店舗CD = VM_店舗別勤怠設定.店舗CD "
	xSql = xSql & " WHERE SESSIONID = '" & apSessionId & "' "
	xSql = xSql & "   AND 作成日時  = '" & apCreateDate & "' "
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, xCnt, "afInsertOuenData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
		Exit Function
    End Select
    
    '正常終了
	afInsertOuenData = True
	
End Function
%>

<%
Function afGetYMD(Byref vSartDay ,Byref vEndDay)
'************************************************************************
'*  関数名　　　  : Function afGetData()
'*  機能概要　　  : 表示勤怠ﾃﾞｰﾀ取得処理
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xData()
    Dim xResultCode

	afGetYMD = False
	
	xSql = ""
	xSql = xSql & "SELECT MIN(年月日)"
	xSql = xSql & "     , MAX(年月日)"
	xSql = xSql & "  FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)"
	xSql = xSql & "  WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "    AND 応援ﾌﾗｸﾞ = 0 "

	'表示勤怠ﾃﾞｰﾀ取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, xCnt, xData, "afGetYMD(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
		Case SQL_SUCCESS
		vSartDay = xData(0,0)
		vEndDay  = xData(1,0)
    Case SQL_DATA_NONE
		apintMsgCd = P_CON_ERROR_RETRY
		Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select
	
	'正常終了
	afGetYMD = True

End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　　  : Function afGetData()
'*  機能概要　　  : 表示勤怠ﾃﾞｰﾀ取得処理
'*  引数　　　　  : 無し
'*  戻り値　　　  : True:成功 / False:失敗
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 11.12.7 新規作成 by 西野
'*          　　  : Rev 12.9.3  所属店舗名、所属部署名の取得処理追加 by 西野
'*                : Rev 14. 7.16 勤怠データ（退勤時間）の端数処理機能追加 by 安田
'*                : Rev 15.9.1【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'************************************************************************
Dim xSql
Dim xCnt
Dim xResultCode

	afGetData = False
	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID, " '0
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.作成日時, "  
	xSql = xSql & "     勤怠ﾁｪｯｸ区分, "               
	xSql = xSql & "     確認ﾌﾗｸﾞ, "                   
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.企業CD, "    
	xSql = xSql & "     FCｵｰﾅｰ企業CD, "               
	xSql = xSql & "     FC店舗設定, "                 
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.社員CD, "                     
	xSql = xSql & "     氏名, "                       
	xSql = xSql & "     CASE WHEN 社員区分=0 THEN '社' WHEN 社員区分=1 THEN 'P' ELSE 'A' END AS 社員区分名, " 
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.年月日, "   '10
	xSql = xSql & "     LEFT(DATENAME(weekday, WB_勤怠ﾃﾞｰﾀ更新F.年月日),1) AS 曜日, " 
	xSql = xSql & "     CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 'colorHoliday' ELSE 'colorWeekday' + CAST(DATEPART(w, CAST(WB_勤怠ﾃﾞｰﾀ更新F.年月日 AS DATETIME)) AS VARCHAR) END AS cssclass, " 
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.店舗CD, " 
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.部署CD, " 
	xSql = xSql & "     勤務区分, " 
	xSql = xSql & "     出勤ﾌﾗｸﾞ, " 
	xSql = xSql & "     出勤時間, " 
	xSql = xSql & "     退勤時間, "     
	xSql = xSql & "     休憩1開始時間, "
	xSql = xSql & "     休憩1終了時間, "             '20
	xSql = xSql & "     休憩2開始時間, "
	xSql = xSql & "     休憩2終了時間, "
	xSql = xSql & "     休憩3開始時間, "
	xSql = xSql & "     休憩3終了時間, " 
	xSql = xSql & "     実労働時間, " 
	xSql = xSql & "     単価1時間, "  
	xSql = xSql & "     単価2時間, "     
	xSql = xSql & "     単価3時間, "     
	xSql = xSql & "     単価4時間, "     
	xSql = xSql & "     ｶｳﾝﾄ1, "                     '30
	xSql = xSql & " 	ｶｳﾝﾄ2, "
	xSql = xSql & " 	ｶｳﾝﾄ3, "
	xSql = xSql & "     休憩1時間, " 
	xSql = xSql & "     休憩2時間, " 
	xSql = xSql & "     休憩3時間, " 
	xSql = xSql & "     単価1開始時間, " 
	xSql = xSql & "     単価2開始時間, " 
	xSql = xSql & "     単価3開始時間, " 
	xSql = xSql & "     単価4開始時間, " 
	xSql = xSql & "     出勤時間まるめ, "            '40
	xSql = xSql & "     休憩時間まるめ, " 
	xSql = xSql & "     日付切替時刻, " 
	xSql = xSql & "     CASE WHEN 応援区分 = 0 THEN 0 WHEN 応援ﾃﾞｰﾀﾌﾗｸﾞ=0 THEN 1 ELSE 2 END AS 応援表示区分, " 
	xSql = xSql & "     ｼﾌﾄ反映ﾌﾗｸﾞ, " 
	xSql = xSql & "     CASE WHEN 勤怠締集計 = 1 OR 勤怠締企業 = 1 OR 勤怠締店舗 = 1 OR  "
	xSql = xSql & "     WEB修正区分 = 2 OR (社員区分=0 AND WEB修正区分 = 1) OR (勤怠ﾁｪｯｸ区分 > 0 AND 店舗確認済 = 1) OR " 
	xSql = xSql & "     (CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗 = 0 THEN 勤怠ｺﾝﾄﾛｰﾙ企業 ELSE 勤怠ｺﾝﾄﾛｰﾙ店舗 END ) = 2 THEN 1 ELSE 0 END AS 入力制御, " 
	xSql = xSql & "     打刻差異, " 
	xSql = xSql & "     (CASE WHEN 出勤ﾌﾗｸﾞ = 1 THEN 0 WHEN 実労働時間 > 0 THEN 0 ELSE 1 END) AS ｴﾗｰﾌﾗｸﾞ, " 
	If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
	xSql = xSql & "     CASE WHEN 応援区分 = 0 THEN 0 WHEN WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = " & aplngTenpoCd & " THEN 0 ELSE 1 END AS 応援者, "
	Else
	xSql = xSql & "     0 AS 応援者, "
	End If
	xSql = xSql & " 	(CASE WHEN ｼﾌﾄ反映ﾎﾞﾀﾝ表示.表示ﾌﾗｸﾞ IS NULL OR ｼﾌﾄ反映ﾎﾞﾀﾝ表示.表示ﾌﾗｸﾞ = 0 THEN 0 ELSE 1 END) AS ｼﾌﾄ反映ﾎﾞﾀﾝ表示, " 
	xSql = xSql & "     (CASE WHEN 更新ﾎﾞﾀﾝ表示.表示ﾌﾗｸﾞ = 全件数.表示ﾌﾗｸﾞ THEN 0 ELSE 1 END) AS 更新ﾎﾞﾀﾝ表示, "      '50
	xSql = xSql & "     (CASE WHEN 確認ﾁｪｯｸ表示.表示ﾌﾗｸﾞ IS NULL THEN 0 ELSE 確認ﾁｪｯｸ表示.表示ﾌﾗｸﾞ END) AS 確認ﾁｪｯｸ表示, " 
	xSql = xSql & "     出勤合計," 
	xSql = xSql & "     ｴﾗｰ合計," 
	xSql = xSql & "     ｶｳﾝﾄ1合計," 
	xSql = xSql & "     ｶｳﾝﾄ2合計," 
	xSql = xSql & "     ｶｳﾝﾄ3合計," 
	xSql = xSql & "     単価1時間合計," 
	xSql = xSql & "     単価2時間合計,"
	xSql = xSql & "     単価3時間合計," 
	xSql = xSql & "     単価4時間合計,"    '60
	xSql = xSql & "     実労働時間合計," 
	xSql = xSql & "     所属店舗名TBL.店舗名称, "     
	xSql = xSql & "     所属部署名TBL.部署名称, " 
	xSql = xSql & "     退勤時間まるめ, "
	xSql = xSql & "     WB_勤怠ﾃﾞｰﾀ更新F.時間表示方法, "
	xSql = xSql & "     ISNULL(店舗部署設定TBL.応援先部署不明区分, 0) AS 応援先部署不明区分,"
	xSql = xSql & "     ISNULL(ﾍｯﾀﾞｰTBL.時間表示方法, 0) AS  ﾍｯﾀﾞｰTBL_時間表示方法"              '67
	xSql = xSql & " FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK) "
	
  	'==ｼﾌﾄ反映対象が1件もなければ、ｼﾌﾄ反映ﾎﾞﾀﾝを表示させない===========================================
	xSql = xSql & "     LEFT JOIN (SELECT SESSIONID,作成日時,COUNT(企業CD) 表示ﾌﾗｸﾞ "
	xSql = xSql & "                  FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)  "
	xSql = xSql & "                 WHERE SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "                   AND 作成日時 ='" & apCreateDate & "'"
	xSql = xSql & "                   AND 応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "                   AND ｼﾌﾄ反映ﾌﾗｸﾞ = 1 "
	xSql = xSql & "                 GROUP BY SESSIONID,作成日時 "
	xSql = xSql & "                )ｼﾌﾄ反映ﾎﾞﾀﾝ表示 "
	xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = ｼﾌﾄ反映ﾎﾞﾀﾝ表示.SESSIONID "
	xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = ｼﾌﾄ反映ﾎﾞﾀﾝ表示.作成日時 "
  	'==更新対象が1件もなければ、更新ﾎﾞﾀﾝ/強制更新ﾎﾞﾀﾝを表示させない===================================
	xSql = xSql & "      LEFT JOIN (SELECT SESSIONID,作成日時,COUNT(企業CD) 表示ﾌﾗｸﾞ "
	xSql = xSql & " 			      FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)  "
	xSql = xSql & " 			     WHERE SESSIONID = '" & apSessionId & "'"
	xSql = xSql & " 			       AND 作成日時 ='" & apCreateDate & "'"
	xSql = xSql & " 			       AND 応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & " 			       AND ( 勤怠締集計 = 1 OR 勤怠締企業 = 1 OR 勤怠締店舗 = 1 OR "
	xSql = xSql & "                          WEB修正区分 = 2 OR (社員区分 = 0 AND WEB修正区分 = 1) OR (勤怠ﾁｪｯｸ区分 > 0 AND 店舗確認済 = 1) OR "
	xSql = xSql & " 				       (CASE WHEN 勤怠ｺﾝﾄﾛｰﾙ店舗 = 0 THEN 勤怠ｺﾝﾄﾛｰﾙ企業 ELSE 勤怠ｺﾝﾄﾛｰﾙ店舗 END ) = 2) "
	xSql = xSql & " 			     GROUP BY SESSIONID,作成日時 "
	xSql = xSql & " 			    )更新ﾎﾞﾀﾝ表示 "
	xSql = xSql & " 		   ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 更新ﾎﾞﾀﾝ表示.SESSIONID "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = 更新ﾎﾞﾀﾝ表示.作成日時 "
	xSql = xSql & "      LEFT JOIN (SELECT SESSIONID,作成日時,COUNT(企業CD) 表示ﾌﾗｸﾞ "
	xSql = xSql & " 			      FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)  "
	xSql = xSql & " 			     WHERE SESSIONID = '" & apSessionId & "'"
	xSql = xSql & " 			       AND 作成日時 ='" & apCreateDate & "'"
	xSql = xSql & " 			       AND 応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & " 			     GROUP BY SESSIONID,作成日時 "
	xSql = xSql & " 			    )全件数 "
	xSql = xSql & " 		   ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 全件数.SESSIONID "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = 全件数.作成日時 "
  	'==従業員ﾁｪｯｸ更新対象が1件もなければ、ﾁｪｯｸ項目を表示させない===================================
	xSql = xSql & "      LEFT JOIN (SELECT SESSIONID,作成日時,COUNT(勤怠ﾁｪｯｸ区分) 表示ﾌﾗｸﾞ "
	xSql = xSql & " 			      FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK)  "
	xSql = xSql & " 			     WHERE SESSIONID = '" & apSessionId & "'"
	xSql = xSql & " 			       AND 作成日時 ='" & apCreateDate & "'"
	xSql = xSql & " 			       AND 応援ﾌﾗｸﾞ = 0 "
	xSql = xSql & "                    AND 勤怠ﾁｪｯｸ区分 = 1 "
	xSql = xSql & " 			     GROUP BY SESSIONID,作成日時 "
	xSql = xSql & " 			    )確認ﾁｪｯｸ表示 "
	xSql = xSql & " 		   ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 確認ﾁｪｯｸ表示.SESSIONID "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = 確認ﾁｪｯｸ表示.作成日時 "
  	'==単価時間設定のJOIN==========================================================================
	xSql = xSql & "      LEFT JOIN (SELECT SESSIONID,作成日時,年月日,企業CD,店舗CD,単価1開始時間,単価2開始時間,単価3開始時間,単価4開始時間 "
	xSql = xSql & " 			      FROM WM_単価時間設定 WITH(NOLOCK) "
	xSql = xSql & " 			     WHERE SESSIONID = '" & apSessionId & "'"
    xSql = xSql & " 			       AND 作成日時 ='" & apCreateDate & "'"
	xSql = xSql & " 			    )単価時間設定 "
	xSql = xSql & " 		   ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = 単価時間設定.SESSIONID "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = 単価時間設定.作成日時 "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.年月日  = 単価時間設定.年月日 "
	xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.企業CD  = 単価時間設定.企業CD "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD  = 単価時間設定.店舗CD "
	'===M_祝祭日==========================================================
	xSql = xSql & "     LEFT JOIN M_祝祭日 WITH(NOLOCK) "
	xSql = xSql & "            ON M_祝祭日.年月日 = WB_勤怠ﾃﾞｰﾀ更新F.年月日 "
	'==ｿｰﾄ順==================================================================
	xSql = xSql & "      LEFT JOIN (SELECT 企業CD,社員CD AS ｿｰﾄ社員CD,ｶﾅ氏名 "
	xSql = xSql & " 			      FROM M_社員 WITH(NOLOCK) "	
	xSql = xSql & " 			     WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " 			    )ｿｰﾄ社員M "
	xSql = xSql & " 		   ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = ｿｰﾄ社員M.企業CD "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD  = ｿｰﾄ社員M.ｿｰﾄ社員CD "
  	'==ﾍｯﾀﾞｰ表示のJOIN=======================================================
    '選択無しが選択された場合、ログイン企業の時間表示方法を使用する
	xSql = xSql & "      LEFT JOIN (SELECT SESSIONID,作成日時, "
	xSql = xSql & " 			           SUM(CASE WHEN 出勤ﾌﾗｸﾞ = 0 THEN 1 ELSE 0 END) AS 出勤合計, "
	xSql = xSql & " 			           SUM(CASE WHEN 出勤ﾌﾗｸﾞ = 1 THEN 0 WHEN 実労働時間 > 0 THEN 0 ELSE 1 END) AS ｴﾗｰ合計, "
	xSql = xSql & " 			           SUM(ｶｳﾝﾄ1) AS ｶｳﾝﾄ1合計,SUM(ｶｳﾝﾄ2) AS ｶｳﾝﾄ2合計,SUM(ｶｳﾝﾄ3) AS ｶｳﾝﾄ3合計, "
	xSql = xSql & " 			           SUM(単価1時間) AS 単価1時間合計,SUM(単価2時間) AS 単価2時間合計,SUM(単価3時間) AS 単価3時間合計,SUM(単価4時間) AS 単価4時間合計, "
	xSql = xSql & " 			           SUM(実労働時間) AS 実労働時間合計, "
    If aplngTenpoIndex > 0 Then
	    xSql = xSql & " 			       MAX(時間表示方法) AS 時間表示方法 "
    Else
	    xSql = xSql & " 			       MAX(勤怠基本_時間表示方法.時間表示方法) AS 時間表示方法 "
    End If
	xSql = xSql & " 			      FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK) "
    If aplngTenpoIndex = 0 Then
	    xSql = xSql & " 			  LEFT JOIN ( "
	    xSql = xSql & " 			            SELECT "
	    xSql = xSql & " 			                    企業CD "
	    xSql = xSql & " 			                   ,時間表示方法"
	    xSql = xSql & " 			               FROM M_勤怠基本 WITH(NOLOCK)"
	    xSql = xSql & " 			              WHERE 企業CD = " & aplngLogonKigyoCd
	    xSql = xSql & " 			            ) 勤怠基本_時間表示方法"
	    xSql = xSql & " 			         ON 勤怠基本_時間表示方法.企業CD = WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
    End If
	xSql = xSql & " 			     WHERE SESSIONID = '" & apSessionId & "'"
    xSql = xSql & " 			       AND 作成日時 ='" & apCreateDate & "'"
    xSql = xSql & " 			       AND 応援ﾌﾗｸﾞ = 0" 
 	xSql = xSql & " 			     GROUP BY SESSIONID,作成日時 "
	xSql = xSql & " 			    )ﾍｯﾀﾞｰTBL "
	xSql = xSql & " 		   ON WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = ﾍｯﾀﾞｰTBL.SESSIONID "
	xSql = xSql & " 	      AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時  = ﾍｯﾀﾞｰTBL.作成日時 "
	'==所属店舗名のJOIN=======================================================
	xSql = xSql & "     LEFT JOIN (SELECT 企業CD,店舗CD,店舗名称 "
	xSql = xSql & " 			     FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & " 			    WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " 			   )所属店舗名TBL "		
	xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 所属店舗名TBL.企業CD "
	xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = 所属店舗名TBL.店舗CD "
	'==所属部署名のJOIN=======================================================
	xSql = xSql & "     LEFT JOIN (SELECT 企業CD,部署CD,部署名称 "
	xSql = xSql & " 			     FROM M_部署 WITH(NOLOCK)"
	xSql = xSql & " 			    WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & " 			   )所属部署名TBL "		
	xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 所属部署名TBL.企業CD "
	xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.部署CD = 所属部署名TBL.部署CD "
	'===M_店舗部署設定(応援ﾃﾞｰﾀ不明区分取得用)========================================================
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT"
	xSql = xSql & "           WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
	xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
	xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.年月日"
	xSql = xSql & "          ,MAX("
	xSql = xSql & "               CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.部署管理単位 = 1 THEN"
	xSql = xSql & "                    CASE WHEN M_店舗部署設定.部署表示順 IS NULL THEN 1"
	xSql = xSql & "                         ELSE 0"
	xSql = xSql & "                    END"
	xSql = xSql & "               ELSE 0"
	xSql = xSql & "               END"
	xSql = xSql & "               ) AS 応援先部署不明区分"
	xSql = xSql & "          FROM WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK) "
	xSql = xSql & "          LEFT JOIN M_店舗部署設定 WITH(NOLOCK) "
	xSql = xSql & "            ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD       = M_店舗部署設定.企業CD  "
	xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.応援先店舗CD = M_店舗部署設定.店舗CD  "
	xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.応援先部署CD = M_店舗部署設定.部署CD  "
	xSql = xSql & "         WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "           AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "           AND 応援ﾌﾗｸﾞ = 1 "
	xSql = xSql & "         GROUP BY "
	xSql = xSql & "           WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
	xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
	xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.年月日"
	xSql = xSql & "       )店舗部署設定TBL "
	xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 店舗部署設定TBL.企業CD  "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 店舗部署設定TBL.社員CD  "
	xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 店舗部署設定TBL.年月日  "
	'===M_店舗部署設定(表示順取得用)========================================================
    If apintrdoKensaku = 0 Then
	    xSql = xSql & "  LEFT JOIN"
	    xSql = xSql & "       (SELECT"
	    xSql = xSql & "           WB_勤怠ﾃﾞｰﾀ更新F.企業CD AS 企業CD"
	    xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.社員CD AS 社員CD"
	    xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.年月日 AS 年月日"
	    xSql = xSql & "          ,M_店舗部署設定.部署表示順"
	    xSql = xSql & "        FROM      WB_勤怠ﾃﾞｰﾀ更新F WITH(NOLOCK) "
	    xSql = xSql & "        LEFT JOIN M_店舗部署設定 WITH(NOLOCK) "
	    xSql = xSql & "          ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = M_店舗部署設定.企業CD "
	    xSql = xSql & "         AND WB_勤怠ﾃﾞｰﾀ更新F.店舗CD = M_店舗部署設定.店舗CD "
	    xSql = xSql & "         AND WB_勤怠ﾃﾞｰﾀ更新F.部署CD = M_店舗部署設定.部署CD "
	    xSql = xSql & "       WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
	    xSql = xSql & "         AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
	    xSql = xSql & "         AND 応援ﾌﾗｸﾞ = 0 "
	    xSql = xSql & "       GROUP BY"
	    xSql = xSql & "           WB_勤怠ﾃﾞｰﾀ更新F.企業CD"
	    xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.社員CD"
	    xSql = xSql & "          ,WB_勤怠ﾃﾞｰﾀ更新F.年月日"
	    xSql = xSql & "          ,M_店舗部署設定.部署表示順"
	    xSql = xSql & "       )店舗部署表示順TBL "
	    xSql = xSql & "    ON WB_勤怠ﾃﾞｰﾀ更新F.企業CD = 店舗部署表示順TBL.企業CD  "
	    xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.社員CD = 店舗部署表示順TBL.社員CD  "
	    xSql = xSql & "   AND WB_勤怠ﾃﾞｰﾀ更新F.年月日 = 店舗部署表示順TBL.年月日  "
    End If
	'==WHERE句================================================================
	xSql = xSql & "  WHERE WB_勤怠ﾃﾞｰﾀ更新F.SESSIONID = '" & apSessionId & "'"
	xSql = xSql & "    AND WB_勤怠ﾃﾞｰﾀ更新F.作成日時 = '" & apCreateDate & "'"
	xSql = xSql & "    AND 応援ﾌﾗｸﾞ = 0 "
	'==表示順================================================================
	If apintrdoKensaku = 0 Then
	    If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
		    xSql = xSql & " ORDER BY 応援者 DESC"
            xSql = xSql & "         ,社員区分"
            xSql = xSql & "         ,店舗CD"
            If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
                xSql = xSql & "         ,CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.部署管理単位 = 0 THEN 99999"
                xSql = xSql & "          ELSE ISNULL(CONVERT(numeric, 店舗部署表示順TBL.部署表示順), 99999)"
                xSql = xSql & "          END"
            End If
            xSql = xSql & "         ,部署CD"
            xSql = xSql & "         ,社員CD"
            xSql = xSql & "         ,ｶﾅ氏名 "
		Else
		    xSql = xSql & " ORDER BY 社員区分"
            xSql = xSql & "         ,店舗CD"
            If aplngTenpoIndex > 0 Or apintRiyosyaKbn = CON_TENPO Then
                xSql = xSql & "         ,CASE WHEN WB_勤怠ﾃﾞｰﾀ更新F.部署管理単位 = 0 THEN 99999"
                xSql = xSql & "          ELSE ISNULL(CONVERT(numeric, 店舗部署表示順TBL.部署表示順), 99999)"
                xSql = xSql & "          END"
            End If
            xSql = xSql & "         ,部署CD"
            xSql = xSql & "         ,ｶﾅ氏名 "
		End If
	ElseIf apintrdoKensaku = 1 Then 
		xSql = xSql & " ORDER BY 年月日 "
	Else
		xSql = xSql & " ORDER BY 応援区分,年月日,社員CD "
	End If

	'表示勤怠ﾃﾞｰﾀ取得
    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, apKintaiDataCnt, apKintaiData, "afGetData(meisai_sql.asp)", SESSION("PROCID"), apblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
		Case SQL_DATA_NONE
			apintMsgCd = 10
			Exit Function
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
			apintMsgCd = P_CON_ERROR_RETRY
        Else
			apintMsgCd = P_CON_ERROR_NOT_RETRY
        End If
        Exit Function
	End Select
	
	'正常終了
	afGetData = True

End Function
%>