<%
'************************************************************************
'*  ファイル名　  : vbscript.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 栄養成分単位変換マスタでの使用関数をモジュール化
'*  備考　　　　　:
'*  更新履歴	  : 2009/12/04 Rev 9.11.9 新規作成 by 清家
'*              　: 2010/08/16 Rev 10.8.16 情報公開可能年月日を加味しないよう修正  by 土井
'*              　: 2010/11/16 Rev 10.11.16 自社登録商品以外の企業関連付けデータ取得処理追加  by 土井
'*			　　  : 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'************************************************************************
%>

<%
Function afFDBdataSearch(vstrKigyoCd, vstrTenpoCd, vstrSysDate)
'************************************************************************
'*  関数名　　: afFDBdataSearch()
'*  版数　　　: 001
'*  機能概要　: 検索データを取得し、ワークテーブルに登録
'*  引数　　　: vstrKigyoCd : 企業CD
'*      　　　: vstrTenpoCd : 店舗CD
'*      　　　: vstrSysDate : ワーク作成システム日付
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 新規作成  by 清家
'************************************************************************
	Dim xflgResult
	Dim xstrNewDate
	
On Error Resume Next

	afFDBdataSearch = False
	
	'----------------------------------------------
	'　ワークデータ削除
	'----------------------------------------------
	If Not afDeleteWkData(vstrSysDate) Then
		Exit Function
	End If
	'----------------------------------------------
	'　検索対象データをワークに登録する
	'----------------------------------------------
	
	xflgResult = afInsertWkData_Kigyo(vstrKigyoCd,vstrTenpoCd,vstrSysDate)
	
	If Not xflgResult Then
		'エラー
		Exit Function
	End If
	
	'正常終了
	afFDBdataSearch = True
	
End Function
%>

<%
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                            ワークデータ操作
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
%>

<%
Function afInsertWkData_Kigyo(vstrKigyoCd, vstrTenpoCd,vstrSysDate)
'************************************************************************
'*  関数名　　: afInsertWkData_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索対象データをワークテーブルに登録(企業/FDBログイン)
'*  引数　　　: vstrKigyoCd : 企業CD
'*      　　　: vstrTenpoCd : 店舗CD
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 新規作成  by 清家
'*          　: 2010/08/16 Rev 10.8.16 情報公開可能年月日を加味しないよう修正  by 土井
'*          　: 2010/11/16 Rev 10.11.16 自社登録商品以外の企業関連付けデータ取得処理追加  by 土井
'*			　: 2012/02/10 Rev 12.2.10  検索条件にASPIT使用期間を追加 by 酒匂
'*			　: 2014/09/17 Rev 14.9.17  食材は商品情報管理区分=対象のものだけを表示 by 西野
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xblnFlgFinet	'Finet参加ﾌﾗｸﾞ

On Error Resume Next

	afInsertWkData_Kigyo = False
	
	'----------------------------------------------
	'　SQL作成に必要な情報を取得する
	'----------------------------------------------
	'ファイネットに参加しているかどうかを取得
	If Not afIsFinet_Kigyo(vstrKigyoCd, xblnFlgFinet) Then
		Exit Function
	End If
	'----------------------------------------------
	'　商品情報登録者の企業区分ごとに処理を行う
	'----------------------------------------------
	'Rev 10.11.16 edit by doi
	'For xIdx = 0 To 1
		'xidx = 0 の場合 ⇒ メーカー/卸登録商品情報
		'xidx = 1 の場合 ⇒ 企業が関連付けを行った、ﾒｰｶｰ/卸登録商品
		'xidx = 2 の場合 ⇒ 自企業登録商品情報
	For xIdx = 0 To 2		
		'----------------------------------------------
		'　検索対象データをワークテーブルに挿入する(SQL作成)
		'----------------------------------------------
		xSql = afGetSqlInsert()
		xSql = xSql & " Select distinct	"
		xSql = xSql & "		'" & Session.SessionID & "'		AS SESSIONID "
		xSql = xSql & " ,	'" & vstrSysDate & "'			AS 作成日時 "
		xSql = xSql & " ,	" & Session("wk_ComCd") & "		AS 企業CD "
		xSql = xSql & " ,	M_業者企業食材.企業食材CD		AS 企業食材CD "
		xSql = xSql & " ,	M_企業食材.企業食材名称			AS 企業食材名称 "
		xSql = xSql & " ,	M_業者企業食材.業者CD			AS 業者CD "
		xSql = xSql & " ,	M_業者企業食材.業者食材CD		AS 業者食材CD "
		xSql = xSql & " ,	M_業者企業食材.業者食材名称		AS 業者食材名称 "
		xSql = xSql & " ,	M_仕入先.仕入先名称				AS 仕入先名称 "
		xSql = xSql & " ,	M_FDB商品情報_商品基本他.メーカーコード"
		xSql = xSql & " ,	M_FDB商品情報_商品基本他.メーカープライベートコード"
		xSql = xSql & " ,	M_FDB商品情報_商品基本他.共通商品コード"
		xSql = xSql & " ,	M_単位.単位名称					AS 調理単位 "
		'If xIdx = 0 Then
		If xIdx <> 2 Then
			xSql = xSql & " ,	M_FDB商品情報_計算用栄養成分.[計算用栄養成分：分析・計算単位] "
			xSql = xSql & "										AS 計算単位 "
		else
			xSql = xSql & " ,	M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：分析・計算単位] 	"
			xSql = xSql & "										AS 計算単位 "
		end if
		xSql = xSql & " ,	M_FDB栄養成分単位変換.変換倍率  AS 変換倍率 "
		'If xIdx = 0 Then
		If xIdx <> 2 Then
			xSql = xSql & " ,	case when M_FDB商品情報_計算用栄養成分.[計算用栄養成分：分析・計算単位] <> M_FDB栄養成分単位変換.計算単位 " 
			xSql = xSql & "		then 1	else 0 end "
			xSql = xSql & "										AS 不一致フラグ "
		else
			xSql = xSql & " ,	case when M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：分析・計算単位] <> M_FDB栄養成分単位変換.計算単位 " 
			xSql = xSql & "		then 1	else 0 end "
			xSql = xSql & "										AS 不一致フラグ "
		end if
		'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
		If xIdx = 0 Then
			'メーカー/卸登録商品情報の場合
			xSql = xSql & "  FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
			'▼M_FDBﾒｰｶｰ登録商品　Join▼
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBﾒｰｶｰ登録商品.メーカーコード"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBﾒｰｶｰ登録商品.共通商品コード"
			'▼M_FDB商品関連を企業優先でJoin▼
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT CASE WHEN WKTBL_FDB商品関連.企業CD <> 0"
			xSql = xSql & "                    THEN WKTBL_FDB商品関連.企業CD "
			xSql = xSql & "                    ELSE " & vstrKigyoCd & " END AS 企業CD"
			xSql = xSql & "             , WKTBL_FDB商品関連.業者CD"
			xSql = xSql & "             , CASE WHEN WKTBL_FDB商品関連.FDBFLG = 0"
			xSql = xSql & "                    THEN WKTBL_FDB商品関連.業者CD "
			xSql = xSql & "                    ELSE 0 END AS 変換業者CD"
			xSql = xSql & "             , WKTBL_FDB商品関連.業者食材CD"
			xSql = xSql & "             , WKTBL_FDB商品関連.メーカーコード"
			xSql = xSql & "             , WKTBL_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "             , WKTBL_FDB商品関連.共通商品コード"
			xSql = xSql & "		from ( "
			'▼企業コード優先のM_FDB商品関連▼
			xSql = xSql & "          SELECT CASE WHEN M_FDB商品関連.企業CD <> 0"
			xSql = xSql & "                    THEN M_FDB商品関連.企業CD "
			xSql = xSql & "                    ELSE " & vstrKigyoCd & " END AS 企業CD"
			xSql = xSql & "             , M_FDB商品関連.業者CD"
			xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 0"
			xSql = xSql & "                    THEN M_FDB商品関連.業者CD "
			xSql = xSql & "                    ELSE 0 END AS 変換業者CD"
			xSql = xSql & "				, M_FDB商品関連.FDBFLG "
			xSql = xSql & "             , M_FDB商品関連.業者食材CD"
			xSql = xSql & "             , M_FDB商品関連.メーカーコード"
			xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "             , M_FDB商品関連.共通商品コード"
			'▼自社企業コード優先▼
			xSql = xSql & "          FROM (SELECT MAX(企業CD) AS 企業CD"
			xSql = xSql & "                     , 業者CD"
			xSql = xSql & "                     , 業者食材CD"
			xSql = xSql & "                  FROM M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "                 WHERE 企業CD = 0"
			xSql = xSql & "                    OR 企業CD = " & vstrKigyoCd
			xSql = xSql & "                 GROUP BY"
			xSql = xSql & "                       業者CD"
			xSql = xSql & "                     , 業者食材CD"
			xSql = xSql & "               ) TBL_FDB商品関連"
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "            ON TBL_FDB商品関連.業者CD     = M_FDB商品関連.業者CD"
			xSql = xSql & "           AND TBL_FDB商品関連.企業CD     = M_FDB商品関連.企業CD"
			xSql = xSql & "           AND TBL_FDB商品関連.業者食材CD = M_FDB商品関連.業者食材CD"
			xSql = xSql & "			) WKTBL_FDB商品関連"
			'▼M_FDB商品関連_企業 Join▼
			xSql = xSql & "          LEFT JOIN"
			xSql = xSql & "               M_FDB商品関連_企業 WITH(NOLOCK)"
			xSql = xSql & "            ON WKTBL_FDB商品関連.業者CD     = M_FDB商品関連_企業.業者CD"
			xSql = xSql & "           AND WKTBL_FDB商品関連.企業CD     = M_FDB商品関連_企業.企業CD"
			xSql = xSql & "           AND WKTBL_FDB商品関連.業者食材CD = M_FDB商品関連_企業.業者食材CD"
			xSql = xSql & "         WHERE M_FDB商品関連_企業.業者CD Is Null"	'← 企業が商品情報登録を行っていない業者食材のみを対象とする
			xSql = xSql & "       ) M_FDB商品関連"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
		Elseif xIdx = 1 then
			'自企業登録商品以外の企業関連付け情報の場合
			xSql = xSql & "  FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_FDB商品関連_企業 M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "    ON (M_FDB商品情報_商品基本他.業者CD                    = M_FDB商品関連.業者CD OR M_FDB商品情報_商品基本他.業者CD = 0)"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
		Else
			'自企業登録商品情報の場合
			xSql = xSql & "  FROM M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       M_FDB商品関連_企業 M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品関連.企業CD"
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
			xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
		End If
		'▼M_業者企業食材 join▼
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
		xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
		xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
 		'▼M_企業食材 Join▼
 		xSql = xSql & "  INNER JOIN"
		xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
		xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
		xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
		'▼M_仕入先 join▼
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
 		xSql = xSql & "    ON M_FDB商品関連.業者CD = M_仕入先.仕入先CD "
		'▼M_単位 Join▼
		xSql = xSql & "	LEFT JOIN	M_単位 "
		xSql = xSql & "	ON			M_企業食材.調理単位CD		= M_単位.単位CD "
		'If xIdx = 0 Then
		If xIdx <> 2 Then
			xSql = xSql & afGetSqlJoinFoodInfo(0)	'← FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
		else
			xSql = xSql & afGetSqlJoinFoodInfo(1)	'← FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN(企業登録)
		end if
		'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
		'★ ログオン種別別の検索条件
		If xIdx = 0 Then
			'メーカー/卸登録商品情報の場合
			xSql = xSql & " WHERE  (      M_業者企業食材.企業CD = " & vstrKigyoCd	'←自社関連食材
			'                         メーカーがASPIT上で登録した情報で業者企業食材と結びついている情報
			xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD  = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ     = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ     = 0"
			xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.指定業者CD     = 0"
			xSql = xSql & "            AND M_業者企業食材.企業CD            Is Not Null"
			xSql = xSql & "           )"
			If xblnFlgFinet Then
				'                         ファイネット登録情報(企業がファイネットに参加している場合)
				xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD = 0"
				xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ    = 1"
				xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ    = 0"
				xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD   = 0"
				xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.指定業者CD    = 0"
				xSql = xSql & "           )"
			End If
			xSql = xSql & "			)"
		ElseIf xIdx = 1 Then
			'自企業登録商品以外の企業関連付け情報の場合
			xSql = xSql & " WHERE M_業者企業食材.企業CD = '" & vstrKigyoCd & "'"
			xSql = xSql & "   AND M_FDB商品関連.TBLFLG=0"
		Else
			'自企業登録商品情報の場合
			xSql = xSql & " WHERE M_業者企業食材.企業CD = '" & vstrKigyoCd & "'"
			xSql = xSql & "   AND M_FDB商品関連.TBLFLG=1"
		End If
		xSql = xSql & "   AND CASE WHEN M_FDBASPIT使用期間.ASPIT使用開始日 IS NULL OR M_FDBASPIT使用期間.ASPIT使用開始日 = ''"
		xSql = xSql & "            THEN '0000/00/00'"
		xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
		xSql = xSql & "        END <= '" & Format(now(),"yyyy/mm/dd") & "'"
		xSql = xSql & "   AND CASE WHEN M_FDBASPIT使用期間.ASPIT使用終了日 IS NULL OR M_FDBASPIT使用期間.ASPIT使用終了日 = ''"
		xSql = xSql & "            THEN '9999/99/99'"
		xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
		'Rev 12.2.10 自企業情報以外　使用開始日～使用終了日
		'　　　　　　自企業情報　　　使用開始日～使用開始日＋1年
		'xSql = xSql & "        END >= '" & Format(now(),"yyyy/mm/dd") & "'"
		If xIdx <> 2 Then
			xSql = xSql & "        END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'"
		else
			xSql = xSql & "        END >= '" & Format(now(),"yyyy/mm/dd") & "'"
		end if		
		'Rev 10.8.16 by doi
		''情報公開可能年月日
		'xSql = xSql & "   AND CASE WHEN M_FDB商品情報_商品基本他.情報公開可能年月日 Is Null OR M_FDB商品情報_商品基本他.情報公開可能年月日 = ''"
		'xSql = xSql & "            THEN '0000/00/00'"
		'xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.情報公開可能年月日"
		'xSql = xSql & "        END <= '" & Format(now(),"yyyy/mm/dd") & "'"
		'If xIdx = 0 Then
		If xIdx <> 2 Then
			xSql = xSql & " AND M_FDB商品情報_計算用栄養成分.[計算用栄養成分：エネルギー（ｋｃａｌ）] is not null "
		else
			xSql = xSql & " AND M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：エネルギー（ｋｃａｌ）] is not null "
		end if
		xSql = xSql & "     AND M_業者企業食材.商品情報管理区分 = 0 "
		'★ ログオン種別共通の検索条件
		xSql = xSql & afGetSqlCommonWhere(xidx)
		
		'----------------------------------------------
		'　SQL実行
		'----------------------------------------------
		objConn.EXECUTE xSql
		If err <> 0 Then
			Response.Write xIdx & "<br>"
			Response.Write xSql & "<br><br>"
			'エラー
'		    apintErrCd = 99
			Call csOutputLogTxt(err.number, "afInsertWkData_Kigyo(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf150")
'			Exit Function
		End If
	
	Next
	
	'正常終了
	afInsertWkData_Kigyo = True
End Function
%>

<%
Function afDeleteWkData(vstrSysDate)
'************************************************************************
'*  関数名　　: afDeleteWkData() 
'*  版数　　　: 001
'*  機能概要　: 指定作成日時のワークデータを削除する
'*  引数　　　: vstrSysDate : 作成日時
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 新規作成  by 清家
'************************************************************************
	Dim xSql
	Dim xstrNewStrTime

On Error Resume Next

	afDeleteWkData = False
	
	xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_FDB栄養成分単位変換 "
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & vstrSysDate & "'"
	'SQL実行	
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afDeleteWkData(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf150")
		Exit Function
	End If
	
	'正常終了
	afDeleteWkData = True
End Function
%>

<%
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                              SQL取得
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
%>

<%
Function afGetSqlInsert()
'************************************************************************
'*  関数名　　: afGetSqlInsert() 
'*  版数　　　: 001
'*  機能概要　: SQLのINSERT部を生成する
'*  引数　　　: 無し
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 新規作成  by 清家
'************************************************************************
	Dim xSql
	afGetSqlInsert = ""
	xSql = ""
	'▼Insert対象▼
	xSql = xSql & " Insert	Into	WM_FDB栄養成分単位変換 "
	'▼項目セレクト▼
	xSql = xSql & " ( "
	xSql = xSql & "		SESSIONID "
	xSql = xSql & " ,	作成日時 "
	xSql = xSql & " ,	企業CD "
	xSql = xSql & " ,	企業食材CD "
	xSql = xSql & " ,	企業食材名称 "
	xSql = xSql & " ,	業者CD "
	xSql = xSql & " ,	業者食材CD "
	xSql = xSql & " ,	業者食材名称 "
	xSql = xSql & " ,	仕入先名称 "
	xSql = xSql & " ,	メーカーコード "
	xSql = xSql & " ,	メーカープライベートコード "
	xSql = xSql & " ,	共通商品コード "
	xSql = xSql & " ,	調理単位 "
	xSql = xSql & " ,	計算単位 "
	xSql = xSql & " ,	変換倍率 "
	xSql = xSql & " ,	不一致フラグ "
	xSql = xSql & " ) "
	afGetSqlInsert = xSql
End Function
%>

<%
Function afGetSqlJoinFoodInfo(vintKigyoFlg)
'************************************************************************
'*  関数名　　: afGetSqlJoinFoodInfo() 
'*  版数　　　: 001
'*  機能概要　: SQLのFDB情報テーブルJOIN部を取得する
'*  引数　　　: vintKigyoFlg : 企業登録情報ﾌﾗｸﾞ(0:卸/ﾒｰｶｰ登録情報 1:企業登録情報)
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 新規作成  by 清家
'************************************************************************
	Dim xSql
	afGetSqlJoinFoodInfo = ""
	xSql = ""
	'▼M_FDB栄養成分単位変換▼
	xSql = xSql	& " left join	M_FDB栄養成分単位変換 "
	'■M_業者企業食材とJoin■
	xSql = xSql	& " on	M_FDB栄養成分単位変換.企業CD	 = M_業者企業食材.企業CD "
	xSql = xSql	& " and	M_FDB栄養成分単位変換.企業食材CD = M_業者企業食材.企業食材CD "
	xSql = xSql	& " and	M_FDB栄養成分単位変換.業者CD	 = M_業者企業食材.業者CD "
	xSql = xSql	& " and	M_FDB栄養成分単位変換.業者食材CD = M_業者企業食材.業者食材CD "
	If vintKigyoFlg = 0 Then
		xSql = xSql	& " and	M_FDB栄養成分単位変換.業者CD						= M_FDB商品関連.業者CD "
		xSql = xSql	& " and	M_FDB栄養成分単位変換.メーカーコード				= M_FDB商品関連.メーカーコード "
		xSql = xSql	& " and	M_FDB栄養成分単位変換.メーカープライベートコード	= M_FDB商品関連.メーカープライベートコード "
		xSql = xSql	& " and	M_FDB栄養成分単位変換.共通商品コード				= M_FDB商品関連.共通商品コード "
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " M_FDBASPIT使用期間 WITH(NOLOCK) "
		xSql = xSql & " ON  M_FDB商品情報_商品基本他.業者CD                     = M_FDBASPIT使用期間.業者CD "
		xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード "
		xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
		xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード "
		xSql = xSql	& " left join	M_FDB商品情報_計算用栄養成分 "
		xSql = xSql	& " on			M_FDB商品情報_商品基本他.業者CD						= M_FDB商品情報_計算用栄養成分.業者CD "
		xSql = xSql	& " and			M_FDB商品情報_商品基本他.メーカーコード				= M_FDB商品情報_計算用栄養成分.メーカーコード "
		xSql = xSql	& " and			M_FDB商品情報_商品基本他.メーカープライベートコード	= M_FDB商品情報_計算用栄養成分.メーカープライベートコード "
		xSql = xSql	& " and			M_FDB商品情報_商品基本他.共通商品コード				= M_FDB商品情報_計算用栄養成分.共通商品コード "
	Else
		xSql = xSql	& " and	M_FDB栄養成分単位変換.企業CD						= M_FDB商品関連.企業CD	"
		xSql = xSql	& " and	M_FDB栄養成分単位変換.メーカーコード				= M_FDB商品関連.メーカーコード	 "
		xSql = xSql	& " and	M_FDB栄養成分単位変換.メーカープライベートコード	= M_FDB商品関連.メーカープライベートコード	 "
		xSql = xSql	& " and	M_FDB栄養成分単位変換.共通商品コード				= M_FDB商品関連.共通商品コード "
		xSql = xSql & " LEFT JOIN "
		xSql = xSql & " M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間 WITH(NOLOCK)"
		xSql = xSql & " ON M_FDB商品情報_商品基本他.企業CD						= M_FDBASPIT使用期間.企業CD"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
		xSql = xSql	& " left join	M_FDB商品情報_計算用栄養成分_企業 "
		xSql = xSql	& " on			M_FDB商品情報_商品基本他.企業CD						= M_FDB商品情報_計算用栄養成分_企業.企業CD "
		xSql = xSql	& " and			M_FDB商品情報_商品基本他.メーカーコード				= M_FDB商品情報_計算用栄養成分_企業.メーカーコード "
		xSql = xSql	& " and			M_FDB商品情報_商品基本他.メーカープライベートコード	= M_FDB商品情報_計算用栄養成分_企業.メーカープライベートコード "
		xSql = xSql	& " and			M_FDB商品情報_商品基本他.共通商品コード				= M_FDB商品情報_計算用栄養成分_企業.共通商品コード "
	End If
	afGetSqlJoinFoodInfo = xSql
End Function
%>

<%
Function afGetSqlCommonWhere(xidx)
'************************************************************************
'*  関数名　　: afGetSqlCommonWhere() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の共通部分のSQLを返却する
'*  引数　　　: 無し
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 新規作成  by 清家
'*          　: 2010/08/16 Rev 10.8.16 情報公開可能年月日を加味しないよう修正  by 土井
'************************************************************************
	Dim xSql
	
	afGetSqlCommonWhere = ""
	
	xSql = ""
	'Rev 10.8.16 by doi
	''情報公開可能年月日
	'xSql = xSql & "   AND CASE WHEN M_FDB商品情報_商品基本他.情報公開可能年月日 Is Null OR M_FDB商品情報_商品基本他.情報公開可能年月日 = ''"
	'xSql = xSql & "            THEN '0000/00/00'"
	'xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.情報公開可能年月日"
	'xSql = xSql & "        END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	'▼仕入先名▼
	If aplngSiireSakiCd <> "NOSELECT" Then
		xSql = xSql & " AND M_業者企業食材.業者CD = '" & aplngSiireSakiCd & "'"
	End If
	'▼大分類名▼
	If aplngDaiBunruiCd <> "NOSELECT" Then
		xSql = xSql & " AND M_業者企業食材.大分類CD = '" & aplngDaiBunruiCd & "'"
	End If
	'▼中分類名▼
	If aplngTyuBunruiCd <> "NOSELECT" Then
		xSql = xSql & " AND M_業者企業食材.中分類CD = '" & aplngTyuBunruiCd & "'"
	End If
	'▼コードFrom▼
	If apStrCdFrom <> "" Then
		xSql = xSql & " AND M_業者企業食材.企業食材CD >= '" & apStrCdFrom & "'"
	End If
	'▼コードTo▼
	If apStrCdTo <> "" Then
		xSql = xSql & " AND M_業者企業食材.企業食材CD <= '" & apStrCdTo & "'"
	End If
	'▼名称▼
	If apStrName <> "" Then
		xSql = xSql & " AND M_業者企業食材.企業食材名称 LIKE '%" & apStrName & "%'"
	End If
	'▼対象▼
	Select Case apStrTaisho
	Case 0 '全て
	Case 1 '設定済分
		xSql = xSql & " AND M_FDB栄養成分単位変換.変換倍率 IS NOT NULL"
	Case 2 '未設定分
		xSql = xSql & " AND M_FDB栄養成分単位変換.変換倍率 IS NULL"
	End Select
	'▼計算単位不一致▼
	if apStrChange<>"" then
		'if xIdx = 0 then
		if xIdx <> 2 then
			xSql = xSql & " AND case when M_FDB商品情報_計算用栄養成分.[計算用栄養成分：分析・計算単位] <> M_FDB栄養成分単位変換.計算単位 " 
			xSql = xSql & "		then 1	else 0 end = 1 "
		else
			xSql = xSql & "	AND	case when M_FDB商品情報_計算用栄養成分_企業.[計算用栄養成分：分析・計算単位] <> M_FDB栄養成分単位変換.計算単位 " 
			xSql = xSql & "		then 1	else 0 end	= 1"
		end if
	end if
	
	afGetSqlCommonWhere = xSql
End Function
%>

<%
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
'                              データ取得
'□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
%>

<%
Function afIsFinet_Kigyo(vstrKigyoCd, ByRef vblnFinetFlg)
'************************************************************************
'*  関数名　　: afIsFinet_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: Finet参加企業かどうかを取得する
'*  引数　　　: vstrKigyoCd  : 対象企業CD
'*      　　　: vblnFinetFlg : Finet参加区分(OUT) -- True:参加 False:不参加
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/12/04 Ver 001 新規作成  by 清家
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()
	
	afIsFinet_Kigyo = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "  FROM M_企業修正 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = " & vstrKigyoCd
	xSql = xSql & "   AND FDB加入区分 = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp,False)
		Case SQL_NG
			'異常終了
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afIsFinet_Kigyo(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf150")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し ⇒ 参加していない
			vblnFinetFlg = False
		Case SQL_SUCCESS
			'データあり ⇒ 参加している
			vblnFinetFlg = True
	End Select
	
	'正常終了
	afIsFinet_Kigyo = True
End Function
%>