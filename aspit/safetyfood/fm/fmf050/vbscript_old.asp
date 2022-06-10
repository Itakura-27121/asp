<%
'※ 2010/10/20 速度改善のための大幅改版により廃止
%>


<%
'************************************************************************
'*  ファイル名	: vbscript.asp
'*  機能概要	: 商品データ照会での使用関数をモジュール化
'*  備考		:
'*  更新履歴	: 2009/11/09 Rev 9.11.9   新規作成 by 鈴木
'*				: 2010/10/18 Rev 10.10.18 検索条件SQL作成を外部関数化を追加 by 鈴木
'*              : Rev 22.6.10  V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
	
	'■ 定数宣言
	Const P_CON_WK_DATE = "9999/99/99 99:99:99"	'ワーク仮登録用作成日時
	
	Const P_CON_SEARCH_REPLACE = "___REPLACE___"	'検索条件作成時の置換文字列
	Const P_CON_SEARCH_KUBUN_AND  = "0"	'検索条件区分(AND)
	Const P_CON_SEARCH_KUBUN_OR   = "1"	'検索条件区分(OR)
	Const P_CON_SEARCH_KUBUN_NONE = "2"	'検索条件区分(含まない)
%>


<%
Function afFDBdataSearch2(vstrKigyoCd, vstrTenpoCd, vstrSysDate)
'************************************************************************
'*  関数名　　: afFDBdataSearch2()
'*  版数　　　: 001
'*  機能概要　: 検索データを取得し、ワークテーブルに登録
'*  引数　　　: vstrKigyoCd : 企業CD
'*      　　　: vstrTenpoCd : 店舗CD
'*      　　　: vstrSysDate : ワーク作成システム日付
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xflgResult
	Dim xintMode
	Dim xstrNewDate
	
On Error Resume Next

	afFDBdataSearch2 = False
	
	'----------------------------------------------
	'　ワーク操作のモード設定(2:仕入先ログイン 3:企業/FDBログイン 6:メーカーログイン)
	'----------------------------------------------
	If Trim(CStr(Session("wk_ComType"))) = CON_SIIRE Then
		xintMode = 2
	ElseIf (Trim(CStr(Session("wk_ComType"))) = CON_HONBU) _
			 Or (Trim(CStr(Session("wk_ComType"))) = CON_TENPO) _
			 Or (Trim(CStr(Request("hidKbn"))) = "1") Then
		xintMode = 3
	Else
		xintMode = 6
	End If
	
	'----------------------------------------------
	'　ワークデータ削除
	'----------------------------------------------
	If Not afDeleteWkData(P_CON_WK_DATE) Then
		Exit Function
	End If
	If Not afDeleteWkData(vstrSysDate) Then
		Exit Function
	End If
	
	'----------------------------------------------
	'　検索対象データをワークに登録する
	'----------------------------------------------
	Select Case xintMode
		Case 2
			xflgResult = afInsertWkData_Shiire(vstrKigyoCd)
		Case 3
			xflgResult = afInsertWkData_Kigyo(vstrKigyoCd,vstrTenpoCd)
		Case 6
			xflgResult = afInsertWkData_Maker(vstrKigyoCd)
	End Select
	If Not xflgResult Then
		'エラー
		Exit Function
	End If
	
	'----------------------------------------------
	'　検索条件に応じて新たなワークデータを作成する
	'----------------------------------------------
	'ワークデータ作成実行
	If Not afInsertSearchWkData(xintMode, vstrKigyoCd, vstrSysDate) Then
		'エラー
		Exit Function
	End If
	'企業ログインの場合、企業登録情報の検索のためもう一回ワークデータ作成を実行
	If (Trim(CStr(Session("wk_ComType"))) = CON_HONBU) Or (Trim(CStr(Session("wk_ComType"))) = CON_TENPO) Then
		If Not afInsertSearchWkData(4, vstrKigyoCd, vstrSysDate) Then
			'エラー
			Exit Function
		End If
	End If
	
	'正常終了
	afFDBdataSearch2 = True
	
End Function
%>





<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                            ワークデータ操作
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
%>

<%
Function afInsertWkData_Shiire(vstrShiireCd)
'************************************************************************
'*  関数名		: afInsertWkData_Shiire() 
'*  版数		: 003
'*  機能概要	: 検索対象データをワークテーブルに登録(仕入先)
'*  引数		: vstrShiireCd : 仕入先CD
'*  戻り値		: True:処理成功 False:処理失敗
'*  備考		:
'*  更新履歴	: 2009/11/09 Ver 001 新規作成  by 鈴木
'*				: 2010/08/16 Ver 002 情報公開可能年月日を加味しないよう修正  by 土井
'*				: 2010/10/06 Ver 003 取扱終了日を検索条件とする場合の条件を修正 by 鈴木
'************************************************************************
	Dim xSql
	Dim xblnFlgGFood	'業者食材検索フラグ
	Dim xblnFlgFinet	'Finet参加ﾌﾗｸﾞ

On Error Resume Next

	afInsertWkData_Shiire = False
	xblnFlgGFood = False
	
	'----------------------------------------------
	' SQL作成に必要なデータを取得
	'----------------------------------------------
	'ファイネットに参加しているかどうかを取得
	If Not afIsFinet_Shiire(vstrShiireCd, xblnFlgFinet) Then
		Exit Function
	End If
	
	'----------------------------------------------
	'　SQL作成 (検索対象データをワークテーブルに挿入する)
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
	xSql = afGetSqlInsert()	'←【共通】INSERT文
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & Session.SessionID & "'"
    xSql = xSql & "     , '" & P_CON_WK_DATE & "'"
    xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長]"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END AS JICFSコード"
	xSql = xSql & "     , M_FDB商品情報_価格他.メーカー希望小売価格"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量"
	xSql = xSql & "     , M_FDB内容量単位.単位名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付"
	xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS FDBFLG"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.業者CD"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ存在ﾌﾗｸﾞ"
	xSql = xSql & "     , 0"
	'検索条件(原産国) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If (Trim(CStr(Request("selGensanCu"))) <> "") Or (Trim(CStr(Request("txtGensanCu"))) <> "") Then
		xSql = xSql & "     , M_FDB商品情報_表示1.原産国"
	Else
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyo"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_品質詳細.[原材料(個別)]"
		xSql = xSql & "     , M_FDB商品情報_表示1.[一括表示:原材料名]"
	Else
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料産地) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyoGensanCu"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_表示2.産地表示対象原材料の産地 + M_FDB商品情報_表示1.[一括表示:原料原産地名]"
	Else
		xSql = xSql & "     , NULL"
	End If
	xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "            THEN M_FDBﾒｰｶｰ登録商品.品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "            ELSE 0 END AS 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "            THEN M_FDBﾒｰｶｰ登録商品.価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "            ELSE 0 END AS 価格非公開ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
	xSql = xSql & "  LEFT JOIN"	'※M_FDBﾒｰｶｰ登録商品で指定業者CDが0と自社CDと両方のデータがある場合、自社CDのデータを優先して取得する
	xSql = xSql & "       (SELECT M_FDBﾒｰｶｰ登録商品.*"
	xSql = xSql & "          FROM M_FDBﾒｰｶｰ登録商品 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_FDBﾒｰｶｰ登録商品 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_FDBﾒｰｶｰ登録商品.メーカーコード             = WK_TBL.メーカーコード"
	xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.メーカープライベートコード = WK_TBL.メーカープライベートコード"
	xSql = xSql & "                   AND M_FDBﾒｰｶｰ登録商品.共通商品コード             = WK_TBL.共通商品コード"
	xSql = xSql & "                   AND (   WK_TBL.指定業者CD = " & vstrShiireCd
	xSql = xSql & "                        OR WK_TBL.指定業者CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_FDBﾒｰｶｰ登録商品.指定業者CD = MAX(WK_TBL.指定業者CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_FDBﾒｰｶｰ登録商品"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = 0"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBﾒｰｶｰ登録商品.メーカーコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBﾒｰｶｰ登録商品.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBﾒｰｶｰ登録商品.共通商品コード"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾒｰｶｰ WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_ﾒｰｶｰ.ﾒｰｶｰCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾕｰｻﾞ関連付け"
	xSql = xSql & "    ON M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = M_ﾕｰｻﾞ関連付け.関連企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品関連 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = CASE WHEN M_FDB商品関連.FDBFLG =1 THEN 0 ELSE M_FDB商品関連.業者CD END"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード"
	xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 業者CD = " & vstrShiireCd
    xSql = xSql & "       ) M_業者企業食材"
	xSql = xSql & "    ON M_FDB商品関連.業者CD     = M_業者企業食材.業者CD"
	xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD"
	xSql = xSql & afGetSqlJoinFoodInfo(0)	'← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
	'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
	xSql = xSql & " WHERE ("
	'                         自社登録情報
	xSql = xSql & "           M_FDB商品情報_商品基本他.業者CD = " & vstrShiireCd
	'                         メーカーがASPIT上で登録して、公開設定されている情報
	xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD  = 0"
	xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ     = 0"
	xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ     = 0"
	xSql = xSql & "            AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
	xSql = xSql & "                     THEN '0000/00/00'"
	xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
	xSql = xSql & "                 END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql & "            AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
	xSql = xSql & "                     THEN '9999/99/99'"
	xSql = xSql & "                     ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
	xSql = xSql & "                 END >= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql & "           )"
	'                         関連づいているメーカーがASPIT上で登録した情報
	xSql = xSql & "        OR (    M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & "            AND M_ﾕｰｻﾞ関連付け.企業CD =  " & vstrShiireCd
	xSql = xSql & "           )"
	If xblnFlgFinet Then
		'                         ファイネットからの登録情報 ※業者がファイネットに参加している場合のみ表示
		xSql = xSql & "        OR (    M_FDB商品情報_商品基本他.業者CD  = 0"
		xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ﾌｧｲﾈｯﾄﾌﾗｸﾞ     = 1"
		xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.非公開ﾌﾗｸﾞ     = 0"
		xSql = xSql & "            AND M_FDBﾒｰｶｰ登録商品.ASPITﾒｰｶｰCD    = 0"
		xSql = xSql & "           )"
	End If
	xSql = xSql & "       )"
	'↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ↓↓↓↓↓
    '企業名称
    If (Trim(Request("selKigyo")) <> "") And (Trim(Request("selKigyo")) <> "NOSELECT") Then
		xSql = xSql & "   AND M_業者企業食材.企業CD = " & Trim(Request("selKigyo"))
		xblnFlgGFood = True
    End If
    '業者食材コード - From
    If Trim(Request("txtGFoodCDFr")) <> "" Then
		xSql = xSql & "   AND M_業者企業食材.業者食材CD >= '" & Trim(Request("txtGFoodCDFr")) & "'"
		xblnFlgGFood = True
    End If
    '業者食材コード - To
    If Trim(Request("txtGFoodCDTo")) <> "" Then
		xSql = xSql & "   AND M_業者企業食材.業者食材CD <= '" & Trim(Request("txtGFoodCDTo")) & "'"
		xblnFlgGFood = True
    End If
    '業者食材名称
    If Trim(Request("txtGFoodName")) <> "" Then
		xblnFlgGFood = True
    End If
    '取扱終了日
	If (Trim(CStr(Request("chkAddNotHandling"))) <> "ON") And (xblnFlgGFood = True) Then
		'チェックが無いかつ業者企業食材の情報による検索が行われる場合のみ、取扱日も検索条件とする
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(Now(), "yyyy/mm/dd") & "'"
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	End If
	'Rev 10.8.16 情報公開可能年月日は考慮しない by doi
	''情報公開可能年月日(自社登録商品は考慮しない)
	'xSql = xSql & "   AND (   M_FDB商品情報_商品基本他.業者CD = " & vstrShiireCd
	'xSql = xSql & "        OR CASE WHEN IsNull(M_FDB商品情報_商品基本他.情報公開可能年月日, '') = ''"
	'xSql = xSql & "                  THEN '0000/00/00'"
	'xSql = xSql & "                  ELSE M_FDB商品情報_商品基本他.情報公開可能年月日"
	'xSql = xSql & "              END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	'xSql = xSql & "       )"
	xSql = xSql & afGetSqlCommonWhere()	'←【共通】検索実行 
	
	'----------------------------------------------
	'　SQL実行
	'----------------------------------------------
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Shiire(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	afInsertWkData_Shiire = True
End Function
%>

<%
Function afInsertWkData_Kigyo(vstrKigyoCd, vstrTenpoCd)
'************************************************************************
'*  関数名　　: afInsertWkData_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索対象データをワークテーブルに登録(企業/FDBログイン)
'*  引数　　　: vstrKigyoCd : 企業CD
'*      　　　: vstrTenpoCd : 店舗CD
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'*          　: 2010/08/16 Rev 10.8.16 情報公開可能年月日を加味しないよう修正  by 土井
'************************************************************************
	Dim xSql
	Dim xblnFlgGFood		'業者食材検索フラグ
	Dim xblnFlgFinet		'Finet参加ﾌﾗｸﾞ
	Dim xstrTenpoFcKbn		'FC店舗ﾌﾗｸﾞ
	
On Error Resume Next

	afInsertWkData_Kigyo = False
	xblnFlgGFood = False
	
	'----------------------------------------------
	'　SQL作成に必要な情報を取得する
	'----------------------------------------------
	'ファイネットに参加しているかどうかを取得
	If Not afIsFinet_Kigyo(vstrKigyoCd, xblnFlgFinet) Then
		Exit Function
	End If
	'店舗ログインの場合、FC区分を取得
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		If Not afGetFcKbn(vstrKigyoCd, vstrTenpoCd, xstrTenpoFcKbn) Then
			Exit Function
		End If
	End If
	
	'----------------------------------------------
	'　① 自社登録商品情報をワークに追加
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
	xSql = afGetSqlInsert()	'←【共通】INSERT文
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & P_CON_WK_DATE & "'"
	xSql = xSql & "     , IsNull(M_業者企業食材.業者食材CD, '')"
	xSql = xSql & "     , IsNull(M_業者企業食材.業者食材名称, '')"
	xSql = xSql & "     , IsNull(M_業者企業食材.業者CD, 0)"
	xSql = xSql & "     , M_仕入先.仕入先略称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.企業CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長]"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END AS JICFS名称"
	xSql = xSql & "     , M_FDB商品情報_価格他.メーカー希望小売価格"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量"
	xSql = xSql & "     , M_FDB内容量単位.単位名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付"
	xSql = xSql & "     , 0 AS FDBFLG"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.企業CD Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.企業CD"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , 1 AS 企業登録ﾌﾗｸﾞ"
	'検索条件(原産国) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If (Trim(CStr(Request("selGensanCu"))) <> "") Or (Trim(CStr(Request("txtGensanCu"))) <> "") Then
		xSql = xSql & "     , M_FDB商品情報_表示1.原産国"
	Else
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyo"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_品質詳細.[原材料(個別)]"
		xSql = xSql & "     , M_FDB商品情報_表示1.[一括表示:原材料名]"
	Else
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料産地) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyoGensanCu"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_表示2.産地表示対象原材料の産地 + M_FDB商品情報_表示1.[一括表示:原料原産地名]"
	Else
		xSql = xSql & "     , NULL"
	End If
	xSql = xSql & "     , 0 AS 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 価格非公開ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT " & vstrKigyoCd & " AS 企業CD"
	xSql = xSql & "             , M_FDB商品関連.業者CD"
	xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 0"
	xSql = xSql & "                    THEN M_FDB商品関連.企業CD "
	xSql = xSql & "                    ELSE 0 END AS 変換企業CD"
	xSql = xSql & "             , M_FDB商品関連.業者食材CD"
	xSql = xSql & "             , M_FDB商品関連.メーカーコード"
	xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
	xSql = xSql & "             , M_FDB商品関連.共通商品コード"
	xSql = xSql & "          FROM M_FDB商品関連_企業 M_FDB商品関連 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_FDB商品関連_企業 WK_TBL WITH(NOLOCK)"
	xSql = xSql & "                 WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
	xSql = xSql & "                   AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql & "                   AND (   WK_TBL.企業CD = " & vstrKigyoCd
	xSql = xSql & "                        OR WK_TBL.企業CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_FDB商品関連"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品関連.変換企業CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
	xSql = xSql & afGetSqlJoinFoodInfo(1)	'← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN(企業登録)
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
	xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
	xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
 	xSql = xSql & "    ON M_FDB商品関連.業者CD = M_仕入先.仕入先CD "
 	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	'店舗ログイン時のみの表示条件
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		'非表示設定商品を取得
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報条件設定_非公開商品"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報条件設定_非公開商品.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報条件設定_非公開商品.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報条件設定_非公開商品.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報条件設定_非公開商品.共通商品コード"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業CD             = " & vstrKigyoCd
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業登録ﾌﾗｸﾞ       = 1"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.FC区分            IN (9," & xstrTenpoFcKbn & ")"
		'自店舗で使用可能な食材のみ表示
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       VM_企業店舗食材"
		xSql = xSql & "    ON M_業者企業食材.業者食材CD = VM_企業店舗食材.業者食材CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業CD    = " & vstrKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD    = " & vstrTenpoCd
	End If
	'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
	xSql = xSql & " WHERE ("
	'                         自社登録情報
	xSql = xSql & "           M_FDB商品情報_商品基本他.企業CD = " & vstrKigyoCd
	'                         自社取扱商品と結びついている商品情報
	xSql = xSql & "        OR M_業者企業食材.企業CD = " & vstrKigyoCd
	xSql = xSql & "       )"
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		'店舗ログイン時、非表示設定商品を対象から除く
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.業者CD Is Null "
	End If
	'↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ↓↓↓↓↓
	'FDBログイン時のみ
	If CStr(request("hidKbn")) = "1"  Then
	    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
	End If
	'仕入先名称
	If (Trim(CStr(Request("selSiire"))) <> "NOSELECT") And (Trim(CStr(Request("selSiire"))) <> "") Then
	    xSql = xSql & " AND M_業者企業食材.業者CD = '" & Trim(Request("selSiire")) & "'"
	    xblnFlgGFood = True
	End If
	'大分類
	If (Trim(Request("selMacroTax")) <> "") And (Trim(Request("selMacroTax")) <> "NOSELECT") Then
	    xSql = xSql & " AND M_企業食材.大分類CD = " & Trim(Request("selMacroTax"))
	    xblnFlgGFood = True
	End If
	'企業食材コード - From
	If Trim(Request("txtKFoodCDFr")) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD >= '" & Trim(Request("txtKFoodCDFr")) & "'"
	    xblnFlgGFood = True
	End If
	'企業食材コード - To
	If Trim(Request("txtKFoodCDTo")) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD <= '" & Trim(Request("txtKFoodCDTo")) & "'"
	    xblnFlgGFood = True
	End If
	'FDB商品関連付有無
	Select Case Trim(CStr(Request("rdoShohinExist")))
		Case "0"	'有
			xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
		Case "1"	'無
			xSql = xSql & "   AND (   M_業者企業食材.商品情報管理区分 = 1"
			xSql = xSql & "        OR M_業者企業食材.企業CD Is Null"
			xSql = xSql & "       )"
	End Select
    '取扱終了日
	If (Trim(CStr(Request("chkAddNotHandling"))) <> "ON") And (xblnFlgGFood = True) Then
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(Now(), "yyyy/mm/dd") & "'"
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	End If
	xSql = xSql & afGetSqlCommonWhere()	'←【共通】検索実行
		
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Kigyo(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	
	'自社登録商品のみ出力する場合は、以降の処理を行わない
	If Trim(CStr(Request("chkOnlySelfRegist"))) = "ON" Then
		afInsertWkData_Kigyo = True
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　② M_FDB公開商品からワークに追加
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
	xSql = afGetSqlInsert()	'←【共通】INSERT文
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & P_CON_WK_DATE & "'"
	xSql = xSql & "     , ISNULL(M_業者企業食材.業者食材CD, '') AS 業者食材CD"
	xSql = xSql & "     , ISNULL(M_業者企業食材.業者食材名称, '') AS 業者食材名称"
	xSql = xSql & "     , ISNULL(M_業者企業食材.業者CD, 0) AS 業者CD"
	xSql = xSql & "     , ISNULL(M_仕入先.仕入先略称, '') AS 仕入先略称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長]"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END AS JICFS名称"
	xSql = xSql & "     , M_FDB商品情報_価格他.メーカー希望小売価格"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量"
	xSql = xSql & "     , M_FDB内容量単位.単位名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付"
	xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS FDBFLG"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.業者CD"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END AS 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 企業登録ﾌﾗｸﾞ"
	'検索条件(原産国) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If (Trim(CStr(Request("selGensanCu"))) <> "") Or (Trim(CStr(Request("txtGensanCu"))) <> "") Then
		xSql = xSql & "     , M_FDB商品情報_表示1.原産国"
	Else
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyo"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_品質詳細.[原材料(個別)]"
		xSql = xSql & "     , M_FDB商品情報_表示1.[一括表示:原材料名]"
	Else
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料産地) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyoGensanCu"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_表示2.産地表示対象原材料の産地 + M_FDB商品情報_表示1.[一括表示:原料原産地名]"
	Else
		xSql = xSql & "     , NULL"
	End If
	xSql = xSql & "     , M_FDB公開商品.品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , M_FDB公開商品.価格非公開ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM (SELECT M_FDB公開商品.*"
	xSql = xSql & "          FROM M_FDB公開商品 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_FDB公開商品 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_FDB公開商品.業者CD                     = WK_TBL.業者CD"
	xSql = xSql & "                   AND M_FDB公開商品.メーカーコード             = WK_TBL.メーカーコード"
	xSql = xSql & "                   AND M_FDB公開商品.メーカープライベートコード = WK_TBL.メーカープライベートコード"
	xSql = xSql & "                   AND M_FDB公開商品.共通商品コード             = WK_TBL.共通商品コード"
	xSql = xSql & "                   AND (   WK_TBL.企業CD = " & vstrKigyoCd
	xSql = xSql & "                        OR WK_TBL.企業CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_FDB公開商品.企業CD = MAX(WK_TBL.企業CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_FDB公開商品"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_FDB商品情報_商品基本他"
	xSql = xSql & "    ON M_FDB公開商品.業者CD                     = M_FDB商品情報_商品基本他.業者CD"
	xSql = xSql & "   AND M_FDB公開商品.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "   AND M_FDB公開商品.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB公開商品.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT " & vstrKigyoCd & " AS 企業CD"
	xSql = xSql & "             , M_FDB商品関連.業者CD"
	xSql = xSql & "             , M_FDB商品関連.業者食材CD"
	xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 0"
	xSql = xSql & "                    THEN M_FDB商品関連.業者CD "
	xSql = xSql & "                    ELSE 0 END AS 変換業者CD"
	xSql = xSql & "             , M_FDB商品関連.メーカーコード"
	xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
	xSql = xSql & "             , M_FDB商品関連.共通商品コード"
	xSql = xSql & "          FROM M_FDB商品関連 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_FDB商品関連 WK_TBL WITH(NOLOCK)"
	xSql = xSql & "                 WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
	xSql = xSql & "                   AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql & "                   AND (   WK_TBL.企業CD = " & vstrKigyoCd
	xSql = xSql & "                        OR WK_TBL.企業CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_FDB商品関連"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品関連.変換業者CD"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品関連.メーカーコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品関連.共通商品コード "
	xSql = xSql & afGetSqlJoinFoodInfo(0)	'← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
	xSql = xSql & "  LEFT JOIN "
	xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
	xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
	xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_仕入先 WITH(NOLOCK)"
 	xSql = xSql & "    ON M_FDB商品関連.業者CD = M_仕入先.仕入先CD "
 	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
	xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB商品関連_企業 WITH(NOLOCK)"
	xSql = xSql & "    ON M_業者企業食材.業者CD     = M_FDB商品関連_企業.業者CD"
	xSql = xSql & "   AND M_業者企業食材.企業CD     = M_FDB商品関連_企業.企業CD"
	xSql = xSql & "   AND M_業者企業食材.業者食材CD = M_FDB商品関連_企業.業者食材CD"
	'店舗ログイン時のみの表示条件
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		'非表示設定商品を取得
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報条件設定_非公開商品"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報条件設定_非公開商品.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報条件設定_非公開商品.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報条件設定_非公開商品.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報条件設定_非公開商品.共通商品コード"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業CD             = " & vstrKigyoCd
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.企業登録ﾌﾗｸﾞ       = 0"
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.FC区分            IN (9," & xstrTenpoFcKbn & ")"
		'自店舗で使用可能な食材のみ表示
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       VM_企業店舗食材"
		xSql = xSql & "    ON M_業者企業食材.業者食材CD = VM_企業店舗食材.業者食材CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業CD    = " & vstrKigyoCd
		xSql = xSql & "   AND VM_企業店舗食材.店舗CD    = " & vstrTenpoCd
	End If
	'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
	'自企業が商品情報登録を行っていない業者食材のみ対象 ※自企業登録商品情報を優先
	xSql = xSql & " WHERE M_FDB商品関連_企業.業者CD Is Null"
	'関連付有無の設定に応じて抽出条件を変更
	Select Case Trim(CStr(Request("rdoShohinExist")))
		Case "0"
			'関連付け"有"の場合、関連付けのあるデータのみ抽出する
			xSql = xSql & "   AND M_業者企業食材.企業CD Is Not Null"
			xSql = xSql & "   AND M_業者企業食材.商品情報管理区分 = 0"
		Case "1"
			'関連付け"無"の場合、関連付けのないデータのみ抽出する
			xSql = xSql & "   AND M_FDB商品関連.メーカーコード Is Null"
		Case Else
			'関連付け"全て"の場合、表示可能な全てのデータを抽出する
			xSql = xSql & "   AND (   (    M_業者企業食材.企業CD Is Not Null"
			xSql = xSql & "            AND M_業者企業食材.商品情報管理区分 = 0"
			xSql = xSql & "           )"
			xSql = xSql & "        OR M_FDB商品関連.メーカーコード Is Null"
			xSql = xSql & "       )"
	End Select
	'ASPIT使用期間内の商品のみ対象
	xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
	xSql = xSql & "            THEN '0000/00/00'"
	xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
	xSql = xSql & "        END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql & "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
	xSql = xSql & "            THEN '9999/99/99'"
	xSql = xSql & "            ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
	xSql = xSql & "        END >= '" & Format(now(),"yyyy/mm/dd") & "'"
	If Trim(CStr(Session("WK_ComType"))) = CON_TENPO Then
		'店舗ログイン時、非表示設定商品は対象外
		xSql = xSql & "   AND M_FDB商品情報条件設定_非公開商品.業者CD Is Null "
	End If
	'↓↓↓↓↓ INDEXが効く項目のみ先に絞り込んでおく ↓↓↓↓↓
	'FDBログイン時のみ
	If CStr(request("hidKbn")) = "1"  Then
	    xSql = xSql & " AND M_業者企業食材.業者CD IN (SELECT 企業CD FROM M_FDBﾄｰﾎｰ企業CD)"
	End If
	'仕入先名称
	If (Trim(CStr(Request("selSiire"))) <> "NOSELECT") And (Trim(CStr(Request("selSiire"))) <> "") Then
	    xSql = xSql & " AND M_業者企業食材.業者CD = '" & Trim(Request("selSiire")) & "'"
	End If
	'取扱終了日
	If Trim(CStr(Request("chkAddNotHandling"))) <> "ON" Then
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱開始日, '0000/00/00') <= '" & Format(Now(), "yyyy/mm/dd") & "'"
		xSql = xSql & " AND IsNull(M_業者企業食材.取扱終了日, '9999/99/99') >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	End If
	'大分類
	If (Trim(CStr(Request("selMacroTax"))) <> "") And (Trim(CStr(Request("selMacroTax"))) <> "NOSELECT") Then
	    xSql = xSql & " AND M_企業食材.大分類CD = " & Trim(Request("selMacroTax"))
	End If
	'企業食材コード - From
	If Trim(CStr(Request("txtKFoodCDFr"))) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD >= '" & Trim(Request("txtKFoodCDFr")) & "'"
	End If
	'企業食材コード - To
	If Trim(CStr(Request("txtKFoodCDTo"))) <> "" Then
	    xSql = xSql & " AND M_企業食材.企業食材CD <= '" & Trim(Request("txtKFoodCDTo")) & "'"
	End If
	'Rev 10.8.16 情報公開可能年月日は考慮しない　by doi
	''情報公開可能年月日
	'xSql = xSql & "   AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.情報公開可能年月日, '') = ''"
	'xSql = xSql & "            THEN '0000/00/00'"
	'xSql = xSql & "            ELSE M_FDB商品情報_商品基本他.情報公開可能年月日"
	'xSql = xSql & "        END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql & afGetSqlCommonWhere()	'←【共通】検索実行
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Kigyo(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	afInsertWkData_Kigyo = True
End Function
%>

<%
Function afInsertWkData_Maker(vstrMakerCd)
'************************************************************************
'*  関数名　　: afInsertWkData_Maker() 
'*  版数　　　: 001
'*  機能概要　: 検索対象データをワークテーブルに登録(メーカー)
'*  引数　　　: vstrMakerCd : メーカーコード
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
On Error Resume Next

	afInsertWkData_Maker = False
	
	'----------------------------------------------
	'　検索対象データをワークテーブルに挿入する(SQL作成)
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
	xSql = afGetSqlInsert()	'←【共通】INSERT文
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & Session.SessionID & "'"
    xSql = xSql & "     , '" & P_CON_WK_DATE & "'"
    xSql = xSql & "     , ''"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , 0"
	xSql = xSql & "     , ''"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.業者CD"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカーコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカープライベートコード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.共通商品コード"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.[商品名・長]"
	xSql = xSql & "     , CASE WHEN IsNull(M_FDB_JICFSコード大分類.大分類名称, '') <> ''"
	xSql = xSql & "            THEN M_FDB_JICFSコード大分類.大分類名称 + '/' + M_FDB_JICFSコード中分類.中分類名称 + '/' + M_FDB_JICFSコード小分類.小分類名称 + '/' + M_FDB_JICFSコード細分類.細分類名称"
	xSql = xSql & "            ELSE '' END"
	xSql = xSql & "     , M_FDB商品情報_価格他.メーカー希望小売価格"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.内容量"
	xSql = xSql & "     , M_FDB内容量単位.単位名称"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.メーカー発売日"
	xSql = xSql & "     , M_FDB商品情報_商品基本他.最新変更日付"
	xSql = xSql & "     , CASE WHEN M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.業者CD Is Not Null"
	xSql = xSql & "            THEN M_FDB画像情報.業者CD"
	xSql = xSql & "            ELSE 0 END"
	xSql = xSql & "     , CASE WHEN M_FDB画像情報.画像ファイル Is Not Null"
	xSql = xSql & "            THEN 1"
	xSql = xSql & "            ELSE 0 END"
	xSql = xSql & "     , 0"
	'検索条件(原産国) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If (Trim(CStr(Request("selGensanCu"))) <> "") Or (Trim(CStr(Request("txtGensanCu"))) <> "") Then
		xSql = xSql & "     , M_FDB商品情報_表示1.原産国"
	Else
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyo"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_品質詳細.[原材料(個別)]"
		xSql = xSql & "     , M_FDB商品情報_表示1.[一括表示:原材料名]"
	Else
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
	End If
	'検索条件(原材料産地) -- 検索条件入力がある場合のみ、後で検索条件として利用するために登録
	If Trim(CStr(Request("txtGenzairyoGensanCu"))) <> "" Then
		xSql = xSql & "     , M_FDB商品情報_表示2.産地表示対象原材料の産地"
	Else
		xSql = xSql & "     , NULL"
	End If
	xSql = xSql & "     , 0"
	xSql = xSql & "     , 0"
	'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM M_FDB商品情報_商品基本他 WITH(NOLOCK)"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_ﾒｰｶｰ WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD = 0"
	xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード = M_ﾒｰｶｰ.ﾒｰｶｰCD"
	xSql = xSql & afGetSqlJoinFoodInfo(0)	'← 【共通】FDB情報を保持する各種ﾃｰﾌﾞﾙをJOIN
	'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
	xSql = xSql & " WHERE M_ﾒｰｶｰ.ASPITﾒｰｶｰCD = " & vstrMakerCd
	xSql = xSql & afGetSqlCommonWhere()	'←【共通】検索実行
	
	'----------------------------------------------
	'　SQL実行
	'----------------------------------------------
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWkData_Maker(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	afInsertWkData_Maker = True

End Function
%>



<%
Function afInsertSearchWkData(vintMode, vstrKigyoCd, vstrSysDate)
'************************************************************************
'*  関数名　　: afInsertSearchWkData() 
'*  版数　　　: 001
'*  機能概要　: 検索対象ワークデータを元に、検索条件に応じて新たなワークデータを登録
'*  引数　　　: vintMode    : 2 - 仕入先ログイン
'*            :             : 3 - 企業(メーカー・卸登録情報)/FDBログイン
'*            :             : 4 - 企業ログイン(自社登録情報)
'*            :             : 6 - メーカーログイン
'*      　　　: vstrKigyoCd : 企業CD
'*      　　　: vstrSysDate : ワーク作成システム日付
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'*			  : 2010/07/12 Rev 10.7.12 PB/NB分類項目追加　by 神田
'*			  : 2010/09/09 Rev 10.9.9 原材料に「含まない」追加対応　by 樋野
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xSqlTemp
	
	
On Error Resume Next

	afInsertSearchWkData = False
	
	'----------------------------------------------
	'　ワークに登録された検索対象データに検索条件を適用し
	'　ワークの再作成を行う
	'----------------------------------------------
	'◆◇◆◇◆◇◆↓INSERT句↓◆◇◆◇◆◇◆
	xSql = afGetSqlInsert()	'←【共通】INSERT文
	'◆◇◆◇◆◇◆↓SELECT句↓◆◇◆◇◆◇◆
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       WM_FDB商品情報.SESSIONID"
    xSql = xSql & "     , '" & vstrSysDate & "'"
    xSql = xSql & "     , WM_FDB商品情報.業者食材CD"
    xSql = xSql & "     , WM_FDB商品情報.業者食材名称"
    xSql = xSql & "     , WM_FDB商品情報.業者CD"
    xSql = xSql & "     , WM_FDB商品情報.業者名称"
	xSql = xSql & "     , WM_FDB商品情報.商品情報業者CD"
	xSql = xSql & "     , WM_FDB商品情報.メーカーコード"
	xSql = xSql & "     , WM_FDB商品情報.メーカープライベートコード"
	xSql = xSql & "     , WM_FDB商品情報.共通商品コード"
	xSql = xSql & "     , WM_FDB商品情報.メーカー名"
	xSql = xSql & "     , WM_FDB商品情報.商品名"
	xSql = xSql & "     , WM_FDB商品情報.JICFS名称"
	xSql = xSql & "     , WM_FDB商品情報.希望小売価格"
	xSql = xSql & "     , WM_FDB商品情報.内容量"
	xSql = xSql & "     , WM_FDB商品情報.内容量単位 "
	xSql = xSql & "     , WM_FDB商品情報.発売日"
	xSql = xSql & "     , WM_FDB商品情報.最新更新日付"
	xSql = xSql & "     , WM_FDB商品情報.FDBFLG"
	xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , WM_FDB商品情報.画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , WM_FDB商品情報.企業登録ﾌﾗｸﾞ"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , NULL"
	xSql = xSql & "     , WM_FDB商品情報.品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , WM_FDB商品情報.価格非公開ﾌﾗｸﾞ"
	'◆◇◆◇◆◇◆↓From句↓◆◇◆◇◆◇◆
	xSql = xSql & "  FROM WM_FDB商品情報 WITH(NOLOCK)"
	'検索条件として用いるため、情報を保持するﾃｰﾌﾞﾙとJOIN
	Select Case vintMode
		Case 2
			'仕入先ログオンの場合
			' WM_FDB商品情報 ← M_FDB商品情報_***
			'                ← M_FDB商品関連 ← M_業者企業食材
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD "
			xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
			xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
			xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_FDB商品情報.業者CD                     = CASE WHEN M_FDB商品関連.FDBFLG =1 THEN 0 ELSE M_FDB商品関連.業者CD END"
			xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品関連.メーカーコード"
			xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品関連.共通商品コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_業者企業食材"
			xSql = xSql & "    ON M_FDB商品関連.業者CD     = M_業者企業食材.業者CD"
			xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD"
		Case 3
			'企業ログオンの場合(卸/ﾒｰｶｰ登録商品情報)
			' WM_FDB商品情報 ← M_FDB商品情報_***
			'                ← M_FDB商品関連(企業CD<>0を優先) ← M_業者企業食材 ← M_企業食材
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD "
			xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
			xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
			xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       (SELECT CASE WHEN M_FDB商品関連.企業CD <> 0"
			xSql = xSql & "                    THEN M_FDB商品関連.企業CD "
			xSql = xSql & "                    ELSE " & vstrKigyoCd & " END AS 企業CD"
			xSql = xSql & "             , M_FDB商品関連.業者CD"
			xSql = xSql & "             , CASE WHEN M_FDB商品関連.FDBFLG = 0"
			xSql = xSql & "                    THEN M_FDB商品関連.業者CD "
			xSql = xSql & "                    ELSE 0 END AS 変換業者CD"
			xSql = xSql & "             , M_FDB商品関連.業者食材CD"
			xSql = xSql & "             , M_FDB商品関連.メーカーコード"
			xSql = xSql & "             , M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "             , M_FDB商品関連.共通商品コード"
			xSql = xSql & "          FROM M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "         WHERE EXISTS"
			xSql = xSql & "               (SELECT *"
			xSql = xSql & "                  FROM M_FDB商品関連 WK_TBL WITH(NOLOCK) "
			xSql = xSql & "                 WHERE M_FDB商品関連.業者CD     = WK_TBL.業者CD"
			xSql = xSql & "                   AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
			xSql = xSql & "                   AND (   WK_TBL.企業CD = " & vstrKigyoCd
			xSql = xSql & "                        OR WK_TBL.企業CD = 0"
			xSql = xSql & "                       )"
			xSql = xSql & "                HAVING M_FDB商品関連.企業CD = MAX(WK_TBL.企業CD)"
			xSql = xSql & "               )"
			xSql = xSql & "       ) M_FDB商品関連"
			xSql = xSql & "    ON WM_FDB商品情報.業者CD                     = M_FDB商品関連.業者CD"
			xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品関連.メーカーコード "
			xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
			xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品関連.共通商品コード "
			xSql = xSql & "  LEFT JOIN "    
			xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
			xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
			xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
 			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
			xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
			xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
		Case 4
			'企業ログオンの場合(企業登録商品情報)
			' WM_FDB商品情報 ← M_FDB商品情報_***_企業
			'                ← M_FDB商品関連_企業 ← M_業者企業食材 ← M_企業食材
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDB商品情報_商品基本他_企業 M_FDB商品情報_商品基本他 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.企業CD "
			xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
			xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
			xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDB商品関連_企業 M_FDB商品関連 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_FDB商品情報.業者CD                     = CASE WHEN M_FDB商品関連.FDBFLG =1 THEN 0 ELSE M_FDB商品関連.業者CD END"
			xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品関連.メーカーコード"
			xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード"
			xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品関連.共通商品コード"
			xSql = xSql & "   AND M_FDB商品関連.企業CD = " & Session("wk_ComCd")
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_業者企業食材 WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品関連.企業CD     = M_業者企業食材.企業CD "
			xSql = xSql & "   AND M_FDB商品関連.業者CD     = M_業者企業食材.業者CD "
			xSql = xSql & "   AND M_FDB商品関連.業者食材CD = M_業者企業食材.業者食材CD "
 			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_企業食材 WITH(NOLOCK)"
			xSql = xSql & "    ON M_業者企業食材.企業CD     = M_企業食材.企業CD"
			xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
		Case Else
			'メーカーログオンの場合
			' WM_FDB商品情報 ← M_FDB商品情報_***
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_FDB商品情報_商品基本他 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_FDB商品情報.商品情報業者CD             = M_FDB商品情報_商品基本他.業者CD "
			xSql = xSql & "   AND WM_FDB商品情報.メーカーコード             = M_FDB商品情報_商品基本他.メーカーコード "
			xSql = xSql & "   AND WM_FDB商品情報.メーカープライベートコード = M_FDB商品情報_商品基本他.メーカープライベートコード "
			xSql = xSql & "   AND WM_FDB商品情報.共通商品コード             = M_FDB商品情報_商品基本他.共通商品コード "
	End Select
	'↓【共通】FDB情報保持テーブルをJOIN
	If vintMode <> 4 Then
		xSql = xSql & afGetSqlJoinSearchFdbInfo(0)
	Else
		xSql = xSql & afGetSqlJoinSearchFdbInfo(1)
	End If
	'◆◇◆◇◆◇◆↓Where句↓◆◇◆◇◆◇◆
	xSql = xSql & " WHERE WM_FDB商品情報.SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "   AND WM_FDB商品情報.作成日時  = '" & P_CON_WK_DATE & "'"
    If vintMode <> 4 Then
		xSql = xSql & "   AND WM_FDB商品情報.企業登録ﾌﾗｸﾞ = 0"
    Else
		xSql = xSql & "   AND WM_FDB商品情報.企業登録ﾌﾗｸﾞ = 1"
    End If
    '▽ 業者食材名称
    If vintMode = 2 Then
		Dim xstrTxtGFoodName	'あいまい検索テキスト入力
		xstrTxtGFoodName = Trim(CStr(Request("txtGFoodName")))
		xSql = xSql & afGetSearchSql_GFoodName(xstrTxtGFoodName)
    End If
    '▽ 企業食材名称
    If (vintMode = 3) Or (vintMode = 4) Then
		Dim xstrTxtShokuzaiName	'あいまい検索テキスト入力
		xstrTxtShokuzaiName = Trim(CStr(Request("txtShokuzaiName")))
		xSql = xSql & afGetSearchSql_ShokuzaiName(xstrTxtShokuzaiName)
    End If
    '▽ 商品名称
    Dim xstrTxtShohinName	'あいまい検索テキスト入力
    Dim xstrRdoShohinName	'検索区分
    xstrTxtShohinName = Trim(CStr(Request("txtShohinName")))
    xstrRdoShohinName = Trim(CStr(Request("rdoShohinName")))
    xSql = xSql & afGetSearchSql_ShohinName(xstrTxtShohinName, xstrRdoShohinName)
    '▽ 規格
    Dim xstrTxtKikaku		'あいまい検索テキスト入力
    Dim xstrRdoKikaku		'検索区分
    xstrTxtKikaku = Trim(CStr(Request("txtKikaku")))
    xstrRdoKikaku = Trim(CStr(Request("rdoKikaku")))
    xSql = xSql & afGetSearchSql_Kikaku(xstrTxtKikaku, xstrRdoKikaku)
    '▽ メーカー名
    Dim xstrMakerName		'マルチセレクト選択項目リスト
    xstrMakerName = Trim(CStr(Request("hidMakerName")))
    xSql = xSql & afGetSearchSql_MakerName(xstrMakerName)
    '▽ JICFSカテゴリ
    Dim xstrJicfs			'マルチセレクト選択項目リスト
    xstrJicfs = Trim(CStr(Request("hidJICFS")))
    xSql = xSql & afGetSearchSql_Jicfs(xstrJicfs)
    '▽ アレルゲン
    Dim xstrSelAllergen		'検索区分
    Dim xstrChkAllergen		'チェック項目リスト
    Dim xstrChkContami		'コンタミ検索チェック
    xstrSelAllergen = Trim(CStr(Request("selAllergen")))
    xstrChkAllergen = Trim(Cstr(Request("checkAllergen")))
    xstrChkContami  = Trim(CStr(Request("chkContami")))
    xSql = xSql & afGetSearchSql_Allergen(xstrSelAllergen, xstrChkAllergen, xstrChkContami)
    '▽ 原産国
    Dim xstrSelGensanCu		'セレクトボックス選択項目
    Dim xstrTxtGensanCu		'あいまい検索テキスト入力
    Dim xstrChkGensanCu		'含まないチェック
    xstrSelGensanCu = Trim(CStr(Request("selGensanCu")))
    xstrTxtGensanCu = Trim(CStr(Request("txtGensanCu")))
    xstrChkGensanCu = Trim(CStr(Request("chkGensanCu")))
    xSql = xSql & afGetSearchSql_GensanCu(xstrSelGensanCu, xstrTxtGensanCu, xstrChkGensanCu, False)
    '▽ 原材料
    Dim xstrTxtGenzairyo	'あいまい検索テキスト入力
    Dim xstrRdoGenzairyo	'検索区分
    xstrTxtGenzairyo = Trim(CStr(Request("txtGenzairyo")))
    xstrRdoGenzairyo = Trim(CStr(Request("rdoGenzairyo")))
    xSql = xSql & afGetSearchSql_Genzairyo(xstrTxtGenzairyo, xstrRdoGenzairyo, False)
    '▽ 原材料原産地
    Dim xstrTxtGenzairyoGensanCu	'あいまい検索テキスト入力
    Dim xstrRdoGenzairyoGensanCu	'検索区分
    xstrTxtGenzairyoGensanCu = Trim(CStr(Request("txtGenzairyoGensanCu")))
    xstrRdoGenzairyoGensanCu = Trim(CStr(Request("rdoGenzairyoGensanCu")))
    xSql = xSql & afGetSearchSql_GenzairyoGensanCu(xstrTxtGenzairyoGensanCu, xstrRdoGenzairyoGensanCu, False)
    '▽ 主原料
    Dim xstrSelShgenryo			'セレクトボックス選択項目
    xstrSelShgenryo = Trim(CStr(Request("selShgenryo")))
    xSql = xSql & afGetSearchSql_Shgenryo(xstrSelShgenryo)
    '▽ 最終更新日付
    Dim xstrTxtLastUpdateYear	'セレクトボックス選択項目
    Dim xstrSelLastUpdateMonth	'セレクトボックス選択項目
    Dim xstrSelLastUpdateDay	'セレクトボックス選択項目
    xstrTxtLastUpdateYear  = Trim(CStr(Request("txtLastUpdateYear")))
    xstrSelLastUpdateMonth = Trim(CStr(Request("selLastUpdateMonth")))
    xstrSelLastUpdateDay   = Trim(CStr(Request("selLastUpdateDay")))
    xSql = xSql & afGetSearchSql_LastUpdateDate(xstrTxtLastUpdateYear, xstrSelLastUpdateMonth, xstrSelLastUpdateDay)
    '▽ 必須項目絞込
    Dim xstrChkMustItemInputed		'チェックボックス
    Dim xstrChkMustItemUnInputed	'チェックボックス
    xstrChkMustItemInputed   = Trim(CStr(Request("chkMustItemInputed")))
    xstrChkMustItemUnInputed = Trim(CStr(Request("chkMustItemUnInputed")))
    xSql = xSql & afGetSearchSql_MustItem(vstrSysDate, xstrChkMustItemInputed, xstrChkMustItemUnInputed)
    '▽ PB/NB分類CD項目絞込 ※企業食材マスタ画面からの利用時のみ有効
    Dim xstrRdoPBNB
    xstrRdoPBNB = Trim(CStr(Request("rdoPBNB")))
    xSql = xSql & afGetSearchSql_PbNb(xstrRdoPBNB)
	
	'----------------------------------------------
	'　SQL実行
	'----------------------------------------------
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	afInsertSearchWkData = True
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
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xstrNewStrTime

On Error Resume Next

	afDeleteWkData = False
	
	xSql = ""
    xSql = xSql & "DELETE "
    xSql = xSql & "  FROM WM_FDB商品情報"
    xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
    xSql = xSql & "   AND 作成日時  = '" & vstrSysDate & "'"
	'SQL実行	
	objConn.EXECUTE xSql
	If err <> 0 Then
		'エラー
	    apintErrCd = 99
		Call csOutputLogTxt(err.number, "afDeleteWkData(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		Exit Function
	End If
	
	'正常終了
	afDeleteWkData = True
End Function
%>




<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                              データ取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
%>

<%
Function afGetMustItemList(vstrSysDate, ByRef vlngDataCnt, ByRef varrDataTbl())
'************************************************************************
'*  関数名　　: afGetMustItemList() 
'*  版数　　　: 001
'*  機能概要　: 検索に用いる必須項目の一覧を取得する
'*  引数　　　: vstrSysDate   : 必須項目ワークの作成日時
'*      　　　: vlngDataCnt   : 必須項目の件数(OUT)
'*      　　　: varrDataTbl() : 必須項目のリスト(OUT)
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()

On Error Resume Next
	
	'戻値のクリア
	afGetMustItemList = False
	vlngDataCnt = 0
	Erase varrDataTbl
	
	If Trim(CStr(Request("chkMustItemAnother"))) = "ON" Then
		'----------------------------------------------
		'　自社以外の必須項目を利用する場合
		'----------------------------------------------
		'取引先区分、CDの設定を行う
		Dim xstrAiteCd
		Dim xintAiteKbn
		Select Case Trim(CStr(Session("wk_ComType")))
			Case "2"
				xintAiteKbn = 3
			Case "6"
				xintAiteKbn = 2
		End Select
		xstrAiteCd = Trim(CStr(Request("selKigyo")))
		If (xstrAiteCd = "") Or (xstrAiteCd = "NOSELECT") Then
			xstrAiteCd = "0"
		End If
		'ワークから必須項目一覧を取得
		xSql = ""
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 + '.[' + M_FDBﾏｽﾀ項目名管理.項目名 + ']'"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
		xSql = xSql & "     , IsNull(M_FDBﾏｽﾀ項目名管理.未入力値, ' ')"
		xSql = xSql & "  FROM WM_FDB商品情報条件設定_項目設定 WITH(NOLOCK)"
		xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "   (SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	    xSql = xSql & "         UNION ALL "
	    xSql = xSql & "        SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	    xSql = xSql & "         WHERE EXISTS"
	    xSql = xSql & "               (SELECT *"
	    xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	    xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	    xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	    xSql = xSql & "               )"
	    xSql = xSql & "    ) AS M_FDBﾏｽﾀ項目名管理"	
		xSql = xSql & "    ON WM_FDB商品情報条件設定_項目設定.ﾏｽﾀ識別CD  = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.項目連番   = M_FDBﾏｽﾀ項目名管理.項目連番"
		xSql = xSql & " WHERE WM_FDB商品情報条件設定_項目設定.SESSIONID  = '" & Session.SessionID & "'"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.作成日時   = '" & vstrSysDate & "'"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.取引先CD   =  " & xstrAiteCd
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.取引先区分 =  " & xintAiteKbn
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.照会ﾌﾗｸﾞ   = 1"
		xSql = xSql & "   AND WM_FDB商品情報条件設定_項目設定.選択ﾌﾗｸﾞ   = 1"
		'SQL実行
		Select Case cfMkArraySearchData(xSql,vlngDataCnt,varrDataTbl,False)
			Case SQL_NG
				'異常終了
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afGetMustItemList(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
					
			Case SQL_DATA_NONE
				'データ無しの場合、ワークが未作成なので指定取引先のマスタから取得
				xSql = ""
				xSql = xSql & "SELECT DISTINCT M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 + '.[' + M_FDBﾏｽﾀ項目名管理.項目名 + ']'"
				xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
				xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
				xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
				xSql = xSql & "     , IsNull(M_FDBﾏｽﾀ項目名管理.未入力値, ' ')"
				xSql = xSql & "  FROM M_FDB商品情報条件設定_必須項目 WITH(NOLOCK)"
				xSql = xSql & "  LEFT JOIN"
                xSql = xSql & "   (SELECT *"
	            xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	            xSql = xSql & "         UNION ALL "
	            xSql = xSql & "        SELECT *"
	            xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	            xSql = xSql & "         WHERE EXISTS"
	            xSql = xSql & "               (SELECT *"
	            xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	            xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	            xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	            xSql = xSql & "               )"
	            xSql = xSql & "    ) AS M_FDBﾏｽﾀ項目名管理"	
				xSql = xSql & "    ON M_FDB商品情報条件設定_必須項目.ﾏｽﾀ識別CD  = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
				xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.項目連番   = M_FDBﾏｽﾀ項目名管理.項目連番"
				xSql = xSql & " WHERE M_FDB商品情報条件設定_必須項目.企業区分 = " & xintAiteKbn
				If xstrAiteCd <> "0" Then
					xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業CD   = " & xstrAiteCd
				Else
					xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業CD IN ( "
					If xintAiteKbn = 3 Then
						xSql = xSql & "SELECT M_企業.企業CD"
						xSql = xSql & "  FROM M_企業選択"
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       M_企業"
						xSql = xSql & "    ON M_企業選択.企業CD = M_企業.企業CD"
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       M_企業修正"
						xSql = xSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
						xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCd")
						xSql = xSql & "   AND M_企業修正.食の安心情報ｻｰﾋﾞｽ使用区分 = 1"
					Else
						xSql = xSql & "SELECT 関連仕入先CD"
						xSql = xSql & "  FROM M_ﾒｰｶｰ仕入先 WITH(NOLOCK)"
						xSql = xSql & " WHERE ASPITﾒｰｶｰCD = " & Session("wk_ComCd")
					End If
					xSql = xSql & "       ) "
				End If
				'SQL実行
				Select Case cfMkArraySearchData(xSql,vlngDataCnt,varrDataTbl,False)
					Case SQL_NG
						'異常終了
						apintErrCd = 99
						Call csOutputLogTxt(err.number, "afGetMustItemList(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
						Exit Function
				End Select
					
			Case SQL_SUCCESS
				'成功
		End Select
		
	Else
		'----------------------------------------------
		'　自社の必須項目を利用する場合
		'----------------------------------------------
		xSql = ""
		xSql = xSql & "SELECT DISTINCT M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名 + '.[' + M_FDBﾏｽﾀ項目名管理.項目名 + ']'"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目連番"
		xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
		xSql = xSql & "     , IsNull(M_FDBﾏｽﾀ項目名管理.未入力値, ' ')"
		xSql = xSql & "  FROM M_FDB商品情報条件設定_必須項目 WITH(NOLOCK)"
		xSql = xSql & "  LEFT JOIN"
        xSql = xSql & "   (SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	    xSql = xSql & "         UNION ALL "
	    xSql = xSql & "        SELECT *"
	    xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	    xSql = xSql & "         WHERE EXISTS"
	    xSql = xSql & "               (SELECT *"
	    xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	    xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	    xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	    xSql = xSql & "               )"
	    xSql = xSql & "    ) AS M_FDBﾏｽﾀ項目名管理"	
		xSql = xSql & "    ON M_FDB商品情報条件設定_必須項目.ﾏｽﾀ識別CD  = M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD"
		xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.項目連番   = M_FDBﾏｽﾀ項目名管理.項目連番"
		If Trim(CStr(Session("wk_ComType"))) <> "4" Then
			xSql = xSql & " WHERE M_FDB商品情報条件設定_必須項目.企業区分 = " & Session("wk_ComType")
		Else
			xSql = xSql & " WHERE M_FDB商品情報条件設定_必須項目.企業区分 = 3"
		End If
		xSql = xSql & "   AND M_FDB商品情報条件設定_必須項目.企業CD   = " & Session("wk_ComCd")
		'SQL実行
		Select Case cfMkArraySearchData(xSql,vlngDataCnt,varrDataTbl,False)
			Case SQL_NG
				'異常終了
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afGetMustItemList(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				Exit Function
		End Select
			
	End If
	
	'正常終了
	afGetMustItemList = True
End Function
%>


<%
Function afGetWkDataCnt(vstrSysDate, ByRef vlngDataCnt)
'************************************************************************
'*  関数名　　: afGetWkDataCnt() 
'*  版数　　　: 001
'*  機能概要　: ワークデータの件数を取得する
'*  引数　　　: vstrSysDate : 作成日時
'*      　　　: vlngDataCnt : データ件数(OUT)
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()

On Error Resume Next

	afGetWkDataCnt = False
	
	xSql = ""
	xSql = xSql & "SELECT COUNT(*)"
	xSql = xSql & "  FROM WM_FDB商品情報"
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & vstrSysDate & "'"
	'SQL実行	
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp, False)
		Case SQL_NG
			Exit Function
		Case SQL_SUCCESS
			vlngDataCnt = CLng(xarrTemp(0,0))
	End Select
	
	'正常終了
	afGetWkDataCnt = True
End Function
%>

<%
Function afIsFinet_Shiire(vstrSiireCd, ByRef vblnFinetFlg)
'************************************************************************
'*  関数名　　: afIsFinet_Shiire() 
'*  版数　　　: 001
'*  機能概要　: Finet参加仕入先かどうかを取得する
'*  引数　　　: vstrSiireCd  : 対象仕入先CD
'*      　　　: vblnFinetFlg : Finet参加区分(OUT) -- True:参加 False:不参加
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()

	afIsFinet_Shiire = False
	
	xSql = ""
	xSql = xSql & "SELECT 仕入先CD"
	xSql = xSql & "  FROM M_仕入先 WITH(NOLOCK)"
	xSql = xSql & " WHERE 仕入先CD = " & vstrSiireCd
	xSql = xSql & "   AND FINET使用区分 = 1"
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp,False)
		Case SQL_NG
			'異常終了
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afIsFinet_Shiire(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し ⇒ 参加していない
			vblnFinetFlg = False
		Case SQL_SUCCESS
			'データあり ⇒ 参加している
			vblnFinetFlg = True
	End Select
	
	'正常終了
	afIsFinet_Shiire = True
End Function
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
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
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
			Call csOutputLogTxt(err.number, "afIsFinet_Kigyo(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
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


<%
Function afGetFcKbn(vstrKigyoCd, vstrTenpoCd, ByRef vstrFcKbn)
'************************************************************************
'*  関数名　　: afGetFcKbn() 
'*  版数　　　: 001
'*  機能概要　: 指定外食店舗のFC区分を取得する
'*  引数　　　: vstrKigyoCd  : 対象企業CD
'*      　　　: vstrTenpoCd  : 対象店舗CD
'*      　　　: vstrFcKbn    : FC区分(OUT) -- 0:直営店舗 1:FC店舗
'*  戻り値　　: True:処理成功 False:処理失敗
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xintTemp
	Dim xarrTemp()
	
	afGetFcKbn = False
	
	xSql = ""
	xSql = xSql & "SELECT 真FC区分"
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & vstrKigyoCd
	xSql = xSql & "   AND 店舗CD = " & vstrTenpoCd
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xintTemp,xarrTemp,False)
		Case SQL_NG
			'異常終了
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afGetFcKbn(vbscript.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し(マスタデータ不備)
			apintErrCd = 80
			Exit Function
		Case SQL_SUCCESS
			'データあり
			vstrFcKbn = CStr(xarrTemp(0, 0))
	End Select
	
	'正常終了
	afGetFcKbn = True
End Function
%>






<%
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'                             共通SQL取得
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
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
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql

	afGetSqlInsert = ""
	xSql = ""
	xSql = xSql & "INSERT INTO WM_FDB商品情報 ("
    xSql = xSql & "       SESSIONID"
    xSql = xSql & "     , 作成日時"
    xSql = xSql & "     , 業者食材CD"
    xSql = xSql & "     , 業者食材名称"
    xSql = xSql & "     , 業者CD"
    xSql = xSql & "     , 業者名称"
    xSql = xSql & "     , 商品情報業者CD"
	xSql = xSql & "     , メーカーコード"
	xSql = xSql & "     , メーカープライベートコード"
	xSql = xSql & "     , 共通商品コード"
	xSql = xSql & "     , メーカー名"
	xSql = xSql & "     , 商品名"
	xSql = xSql & "     , JICFS名称"
	xSql = xSql & "     , 希望小売価格"
	xSql = xSql & "     , 内容量"
	xSql = xSql & "     , 内容量単位 "
	xSql = xSql & "     , 発売日"
	xSql = xSql & "     , 最新更新日付"
	xSql = xSql & "     , FDBFLG"
	xSql = xSql & "     , 画像ﾌｧｲﾙ業者CD"
	xSql = xSql & "     , 画像ﾌｧｲﾙﾌﾗｸﾞ"
	xSql = xSql & "     , 企業登録ﾌﾗｸﾞ"
	xSql = xSql & "     , 検索_原産国"
	xSql = xSql & "     , [検索_原材料(個別)]"
	xSql = xSql & "     , [検索_一括表示:原材料名]"
	xSql = xSql & "     , 検索_原材料原産地"
	xSql = xSql & "     , 品質非公開ﾌﾗｸﾞ"
	xSql = xSql & "     , 価格非公開ﾌﾗｸﾞ"
	xSql = xSql & "       ) "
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
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	afGetSqlJoinFoodInfo = ""
	xSql = ""
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード大分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード大分類.大分類CD " 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード中分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード中分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード中分類.中分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード小分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード小分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード小分類.中分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード小分類.小分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB_JICFSコード細分類 WITH(NOLOCK)"
	xSql = xSql & "    ON SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],1,1) = M_FDB_JICFSコード細分類.大分類CD " 
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],2,1) = M_FDB_JICFSコード細分類.中分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],3,2) = M_FDB_JICFSコード細分類.小分類CD "
	xSql = xSql & "   AND SUBSTRING(M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）],5,2) = M_FDB_JICFSコード細分類.細分類CD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_FDB内容量単位 WITH(NOLOCK)"
	xSql = xSql & "    ON M_FDB商品情報_商品基本他.内容量単位コード = M_FDB内容量単位.単位CD"
	If vintKigyoFlg = 0 Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_表示1 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_表示1.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示1.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示1.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示1.共通商品コード"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_表示2 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_表示2.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示2.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示2.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示2.共通商品コード"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_品質詳細 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_品質詳細.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_品質詳細.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_品質詳細.共通商品コード"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_価格他 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_価格他.メーカーコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD                     = M_FDB商品情報_価格他.業者CD "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_価格他.メーカープライベートコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_価格他.共通商品コード "
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB画像情報 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.業者CD                     = M_FDB画像情報.業者CD "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDBASPIT使用期間 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = M_FDBASPIT使用期間.業者CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
	Else
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_表示1_企業 M_FDB商品情報_表示1 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_表示1.企業CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示1.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示1.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示1.共通商品コード"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_表示2_企業 M_FDB商品情報_表示2 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_表示2.企業CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_表示2.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_表示2.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_表示2.共通商品コード"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_品質詳細_企業 M_FDB商品情報_品質詳細 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_品質詳細.企業CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_品質詳細.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_品質詳細.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_品質詳細.共通商品コード"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB商品情報_価格他_企業 M_FDB商品情報_価格他 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.メーカーコード             = M_FDB商品情報_価格他.メーカーコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.企業CD                     = M_FDB商品情報_価格他.企業CD "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品情報_価格他.メーカープライベートコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB商品情報_価格他.共通商品コード "
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDB画像情報_企業 M_FDB画像情報 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB画像情報.画像区分 = 'G01' "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.企業CD                     = M_FDB画像情報.企業CD "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDB画像情報.メーカーコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB画像情報.メーカープライベートコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDB画像情報.共通商品コード "
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間 WITH(NOLOCK)"
		xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = M_FDBASPIT使用期間.企業CD"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = M_FDBASPIT使用期間.メーカーコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = M_FDBASPIT使用期間.共通商品コード"
	End If
	afGetSqlJoinFoodInfo = xSql
End Function
%>


<%
Function afGetSqlJoinSearchFdbInfo(vintKigyoFlg)
'************************************************************************
'*  関数名　　: afGetSqlJoinSearchFdbInfo() 
'*  版数　　　: 001
'*  機能概要　: SQLの検索用FDB情報テーブルJOIN部を取得する
'*  引数　　　: vintKigyoFlg : 企業登録情報ﾌﾗｸﾞ(0:卸/ﾒｰｶｰ登録情報 1:企業登録情報)
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xarrFdbTable(12)
	xarrFdbTable(0)  = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
	xarrFdbTable(1)  = "M_FDB商品情報_価格他"
	xarrFdbTable(2)  = "M_FDB商品情報_品質詳細"
	xarrFdbTable(3)  = "M_FDB商品情報_品質一般"
	xarrFdbTable(4)  = "M_FDB商品情報_表示1"
	xarrFdbTable(5)  = "M_FDB商品情報_表示2"
	xarrFdbTable(6)  = "M_FDB商品情報_表示用栄養成分"
	xarrFdbTable(7)  = "M_FDB商品情報_計算用栄養成分"
	xarrFdbTable(8)  = "M_FDBASPIT使用期間"
	xarrFdbTable(9)  = "M_FDBITF情報"
	xarrFdbTable(10) = "M_FDB内訳情報"
	xarrFdbTable(11) = "M_FDB画像情報"
    xarrFdbTable(12) = "M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"
	afGetSqlJoinSearchFdbInfo = ""
	
	xSql = ""
	For xIdx = 0 To UBound(xarrFdbTable)
		xSql = xSql & "  LEFT JOIN"
		If vintKigyoFlg <> 1 Then
			'卸/ﾒｰｶｰ登録
			xSql = xSql & "       " & xarrFdbTable(xIdx) & " WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.業者CD                     = " & xarrFdbTable(xIdx) & ".業者CD "
			
		Else
			'企業登録
			xSql = xSql & "       " & xarrFdbTable(xIdx) & "_企業"
			xSql = xSql & "       " & xarrFdbTable(xIdx) & " WITH(NOLOCK)"
			xSql = xSql & "    ON M_FDB商品情報_商品基本他.企業CD                     = " & xarrFdbTable(xIdx) & ".企業CD "
		End If
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード             = " & xarrFdbTable(xIdx) & ".メーカーコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード = " & xarrFdbTable(xIdx) & ".メーカープライベートコード "
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード             = " & xarrFdbTable(xIdx) & ".共通商品コード "
	    If xIdx = 12 Then
            xSql = xSql	& "   AND EXISTS"
	        xSql = xSql	& "     (SELECT *"
	        xSql = xSql	& "      FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	        xSql = xSql	& "      WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSql = xSql	& "      AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSql = xSql	& "      )"	
        End If
	Next
	
	afGetSqlJoinSearchFdbInfo = xSql
End Function
%>


<%
Function afGetSqlCommonWhere()
'************************************************************************
'*  関数名　　: afGetSqlCommonWhere() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の共通部分のSQLを返却する
'*  引数　　　: 無し
'*  戻り値　　: Sql文字列
'*  備考　　　:
'*  更新履歴　: 2009/11/09 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	afGetSqlCommonWhere = ""
	
	xSql = ""
	'メーカーコード - From
    If Trim(Request("txtMakerCDFr")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード >= '" & Trim(Request("txtMakerCDFr")) & "'"
    End If
    'メーカーコード - To
    If Trim(Request("txtMakerCDTo")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカーコード <= '" & Trim(Request("txtMakerCDTo")) & "'"
    End If
	'メーカープライベートコード - From
    If Trim(Request("txtMakerPrivateCDFr")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード >= '" & Trim(Request("txtMakerPrivateCDFr")) & "'"
    End If
    'メーカープライベートコード - To
    If Trim(Request("txtMakerPrivateCDTo")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.メーカープライベートコード <= '" & Trim(Request("txtMakerPrivateCDTo")) & "'"
    End If
    '共通商品コード - From
    If Trim(Request("txtCommonGoodsCDFr")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード >= '" & Trim(Request("txtCommonGoodsCDFr")) & "'"
    End If
    '共通商品コード - To
    If Trim(Request("txtCommonGoodsCDTo")) <> "" Then
		xSql = xSql & "   AND M_FDB商品情報_商品基本他.共通商品コード <= '" & Trim(Request("txtCommonGoodsCDTo")) & "'"
    End If
	'最終更新日付
	If IsDate(Trim(CStr(Request("txtLastUpdateYear"))) & "/" & Trim(CStr(Request("selLastUpdateMonth"))) & "/" & Trim(CStr(Request("selLastUpdateDay")))) Then
		xSql = xSql & " AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.最新変更日付, '') <> ''"
		xSql = xSql & "          THEN M_FDB商品情報_商品基本他.最新変更日付"
		xSql = xSql & "          ELSE CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') <> ''"
		xSql = xSql & "                    THEN M_FDB商品情報_商品基本他.更新日付"
		xSql = xSql & "                    ELSE '9999/99/99'"
		xSql = xSql & "                END "
		xSql = xSql & "      END >= '" & Format(Request("txtLastUpdateYear") & "/" & Request("selLastUpdateMonth") & "/" & Request("selLastUpdateDay"), "yyyy/mm/dd") & "'"
	End If
	
	afGetSqlCommonWhere = xSql
End Function
%>



<%
Function afGetSearchSql_GFoodName(vstrInputText)
'************************************************************************
'*  関数名　　: afGetSearchSql_GFoodName() 
'*  版数　　　: 001
'*  機能概要　: 業者食材名称の検索条件SQLを取得する
'*  引数　　　: vstrInputText : あいまい検索テキスト入力
'*  戻り値　　: " AND (条件) "という型式のSQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If vstrInputText <> "" Then
		xSql = xSql & " AND (   M_業者企業食材.業者食材名称   Like '%" & vstrInputText & "%'"
		xSql = xSql & "      OR M_業者企業食材.業者食材ｶﾅ名称 Like '%" & vstrInputText & "%'"
		xSql = xSql & "     )"
	End If
	
	'SQL文を返却
	afGetSearchSql_GFoodName = xSql
	
End Function
%>

<%
Function afGetSearchSql_ShokuzaiName(vstrInputText)
'************************************************************************
'*  関数名　　: afGetSearchSql_ShokuzaiName() 
'*  版数　　　: 001
'*  機能概要　: 企業食材名称の検索条件SQLを取得する
'*  引数　　　: vstrInputText : あいまい検索テキスト入力
'*  戻り値　　: " AND (条件) "という型式のSQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If vstrInputText <> "" Then
		xSql = xSql & " AND (   M_企業食材.企業食材名称   Like '%" & vstrInputText & "%'"
		xSql = xSql & "      OR M_企業食材.企業食材ｶﾅ名称 Like '%" & vstrInputText & "%'"
		xSql = xSql & "     )"
	End If
	
	'SQL文を返却
	afGetSearchSql_ShokuzaiName = xSql
	
End Function
%>

<%
Function afGetSearchSql_ShohinName(vstrInputText, vstrSearchKubun)
'************************************************************************
'*  関数名		: afGetSearchSql_ShohinName() 
'*  版数		: 001
'*  機能概要	: 商品名称の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrInputText <> "" Then
		Select Case vstrSearchKubun
			Case P_CON_SEARCH_KUBUN_AND, P_CON_SEARCH_KUBUN_OR 'ANDまたはOR
				xSqlTemp = xSqlTemp & "(   M_FDB商品情報_商品基本他.[メーカー正式商品名]         Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名(漢字)]               Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・長]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・短]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・長]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・短]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
			Case P_CON_SEARCH_KUBUN_NONE '含まない
				xSqlTemp = xSqlTemp & "(    M_FDB商品情報_商品基本他.[メーカー正式商品名]         Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名(漢字)]               Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・長]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・短]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・長]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・短]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
		End Select
		xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_ShohinName = xSql
	
End Function
%>

<%
Function afGetSearchSql_Kikaku(vstrInputText, vstrSearchKubun)
'************************************************************************
'*  関数名		: afGetSearchSql_Kikaku() 
'*  版数		: 001
'*  機能概要	: 規格の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrInputText <> "" Then
		Select Case vstrSearchKubun
			Case P_CON_SEARCH_KUBUN_AND, P_CON_SEARCH_KUBUN_OR 'ANDまたはOR
				xSqlTemp = xSqlTemp & "(   M_FDB商品情報_商品基本他.[メーカー正式商品名]         Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名(漢字)]               Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・長]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品名・短]                 Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・長]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_商品基本他.[商品カナ名・短]             Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " OR M_FDB商品情報_表示1.[一括表示：内容量]                Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
			Case P_CON_SEARCH_KUBUN_NONE '含まない
				xSqlTemp = xSqlTemp & "(    M_FDB商品情報_商品基本他.[メーカー正式商品名]         Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）] Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名(漢字)]               Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・長]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品名・短]                 Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・長]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_商品基本他.[商品カナ名・短]             Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & " AND M_FDB商品情報_表示1.[一括表示：内容量]                Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
				xSqlTemp = xSqlTemp & ")"
		End Select
		xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_Kikaku = xSql
	
End Function
%>

<%
Function afGetSearchSql_MakerName(vstrSelectCsv)
'************************************************************************
'*  関数名		: afGetSearchSql_MakerName() 
'*  版数		: 001
'*  機能概要	: メーカー名の検索条件SQLを取得する
'*  引数		: vstrSelectCsv : 選択メーカー名のCSV
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrSelectCsv <> "" Then
		If Trim(CStr(SESSION("PROCID"))) = "fmf050" Then
			'商品情報照会画面の場合、完全一致
			xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] = '" & P_CON_SEARCH_REPLACE & "'"
			xSqlTemp = xSqlTemp & ")"
        Else
			'それ以外の場合、部分一致
			xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）] Like '%" & P_CON_SEARCH_REPLACE & "%'"
			xSqlTemp = xSqlTemp & ")"
        End If
		xSqlSearch = afGetMultiSerchSql(vstrSelectCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_MakerName = xSql
	
End Function
%>

<%
Function afGetSearchSql_Jicfs(vstrSelectCsv)
'************************************************************************
'*  関数名		: afGetSearchSql_Jicfs() 
'*  版数		: 001
'*  機能概要	: JICFSの検索条件SQLを取得する
'*  引数		: vstrSelectCsv : 選択JICFSコードのCSV
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrSelectCsv <> "" Then
		xSqlTemp = xSqlTemp & "( M_FDB商品情報_商品基本他.[ＪＩＣＦＳコード（標準分類）] Like '" & P_CON_SEARCH_REPLACE & "%'"
		xSqlTemp = xSqlTemp & ")"
		xSqlSearch = afGetMultiSerchSql(vstrSelectCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
    End If
	
	'SQL文を返却
	afGetSearchSql_Jicfs = xSql
	
End Function
%>

<%
Function afGetSearchSql_Allergen(vstrSearcKubun, vstrCheckedCsv, vstrChkContami)
'************************************************************************
'*  関数名		: afGetSearchSql_Allergen() 
'*  版数		: 001
'*  機能概要	: アレルゲンの検索条件SQLを取得する
'*  引数		: vstrSearcKubun : アレルゲン検索区分
'*				: vstrCheckedCsv : 非選択アレルゲン名のCSV
'*				: vstrChkContami : コンタミ検索チェック
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearchA
	Dim xSqlSearchC
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearchA = ""
	xSqlSearchC = ""
	If (vstrSearcKubun <> "") And (vstrCheckedCsv <> "") Then
		'★ 通常条件
		xSqlTemp = ""
		If vstrSearcKubun = "0" Then
			'アレルゲン検索条件が『未入力』の場合、Nullデータも含む
			xSqlTemp = xSqlTemp & "(   M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '0'"
			xSqlTemp = xSqlTemp & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] Is Null"
    		xSqlTemp = xSqlTemp & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '0'"
    		xSqlTemp = xSqlTemp & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] Is Null"
			xSqlTemp = xSqlTemp & ")"
        Else
			xSqlTemp = xSqlTemp & "(   M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '" & vstrSearcKubun & "'"
    		xSqlTemp = xSqlTemp & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.[アレルギー物質：" & P_CON_SEARCH_REPLACE & "] = '" & vstrSearcKubun & "'"
			xSqlTemp = xSqlTemp & ")"
        End If
		If vstrSearcKubun = "2" Then
			xSqlSearchA = afGetMultiSerchSql(vstrCheckedCsv, xSqlTemp, P_CON_SEARCH_KUBUN_AND)
		Else
			xSqlSearchA = afGetMultiSerchSql(vstrCheckedCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		End If
		
		'★ コンタミ注意喚起条件
		xSqlTemp = ""
		If vstrChkContami = "ON" Then
			xSqlTemp = xSqlTemp & "( M_FDB商品情報_品質詳細.製造工場のアレルゲンコンタミ注意喚起 Like '%" & P_CON_SEARCH_REPLACE & "%'"
			xSqlTemp = xSqlTemp & ")"
			xSqlSearchC = afGetMultiSerchSql(vstrCheckedCsv, xSqlTemp, P_CON_SEARCH_KUBUN_OR)
		End If
		
		'SQL文を結合
		If (xSqlSearchA <> "") And (xSqlSearchC <> "") Then
			xSql = xSql & " AND (( " & xSqlSearchA & " ) OR ( " & xSqlSearchC & " )) "
		ElseIf (xSqlSearchA = "") And (xSqlSearchC <> "") Then
			xSql = xSql & " AND ( " & xSqlSearchC & " ) "
		ElseIf (xSqlSearchA <> "") And (xSqlSearchC = "") Then
			xSql = xSql & " AND ( " & xSqlSearchA & " ) "
		End If
		
	End If
	
	'SQL文を返却
	afGetSearchSql_Allergen = xSql
	
End Function
%>

<%
Function afGetSearchSql_GensanCu(vstrSelCode, vstrInputText, vstrNoneCheck, xblnMailFlag)
'************************************************************************
'*  関数名		: afGetSearchSql_GensanCu() 
'*  版数		: 001
'*  機能概要	: 原産国の検索条件SQLを取得する
'*  引数		: vstrSelCode   : 選択国コード
'*				: vstrInputText : あいまい検索テキスト入力
'*				: vstrNoneCheck : 含まないチェック
'*				: xblnMailFlag  : メール送信画面フラグ
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xSqlTemp
	Dim xItemName
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	
	If xblnMailFlag = True Then
		xItemName = " M_FDB商品情報_表示2.産地表示対象原材料の産地 "
	Else
		xItemName = " WM_FDB商品情報.検索_原産国 "
	End If
	
	'SQL文を生成
	xSql = ""
	If (vstrSelCode <> "") Or (vstrInputText <> "") Then
		xSql = xSql &" AND ( "
		
		'★ 原産国選択による条件
		Select Case vstrSelCode
			Case ""
				'『全て』選択 → 条件無し
			Case "NULL"
				'『未入力』選択 → 原産国コード未入力データ
				xSql = xSql & " (   M_FDB商品情報_表示1.原産国コード = '' "
				xSql = xSql & "  OR M_FDB商品情報_表示1.原産国コード Is Null"
				xSql = xSql & " ) " 
			Case Else
				'選択している場合 → 選択国で絞り込み
				If vstrNoneCheck <> "ON" Then
					xSql = xSql & " M_FDB商品情報_表示1.原産国コード = '" & vstrSelCode & "'"
				Else
					'『含まない』にチェック有の場合、コード未入力のデータは含まない
					xSql = xSql & " (    M_FDB商品情報_表示1.原産国コード <> '" & vstrSelCode & "'"
					xSql = xSql & "  AND M_FDB商品情報_表示1.原産国コード <> ''"
					xSql = xSql & "  AND M_FDB商品情報_表示1.原産国コード Is Not Null"
					xSql = xSql & " ) "
				End If
		End Select
		
		'★ あいまい入力による条件
		If vstrInputText <> "" Then
			'原産国選択による条件との連結が必要な場合、ORを付加
			If vstrSelCode <> "" Then
				xSql = xSql & " OR ("
			Else
				xSql = xSql & " ( "
			End If
			
			'****** 検索SQL作成用の情報を取得 ******
			Dim xstrCountryCdCsv
			Dim xstrCountryWordCsv
			'検索対象となる国コード一覧を取得
			Erase xarrTempDataTbl
			xSqlTemp = ""
			xSqlTemp = xSqlTemp & "SELECT DISTINCT"
			xSqlTemp = xSqlTemp & "       国ｺｰﾄﾞ"
			xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
			xSqlTemp = xSqlTemp & " WHERE 検索ｷｰﾜｰﾄﾞ LIKE '%" & vstrInputText & "%'"
			xSqlTemp = xSqlTemp & " UNION "
			xSqlTemp = xSqlTemp & "SELECT M_FDBマスタコードリスト.コード値"
			xSqlTemp = xSqlTemp & "  FROM M_FDBマスタコードリスト"
			xSqlTemp = xSqlTemp & " INNER JOIN"
            xSqlTemp = xSqlTemp & "   (SELECT *"
	        xSqlTemp = xSqlTemp & "          FROM M_FDBﾏｽﾀ項目名管理 WITH(NOLOCK) "
	        xSqlTemp = xSqlTemp & "         UNION ALL "
	        xSqlTemp = xSqlTemp & "        SELECT *"
	        xSqlTemp = xSqlTemp & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 WITH(NOLOCK) "
	        xSqlTemp = xSqlTemp & "         WHERE EXISTS"
	        xSqlTemp = xSqlTemp & "               (SELECT *"
	        xSqlTemp = xSqlTemp & "                  FROM MNT_FDB特定ﾕｰｻﾞ WITH(NOLOCK)"
	        xSqlTemp = xSqlTemp & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	        xSqlTemp = xSqlTemp & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	        xSqlTemp = xSqlTemp & "               )"
	        xSqlTemp = xSqlTemp & "    ) AS M_FDBﾏｽﾀ項目名管理"		
			xSqlTemp = xSqlTemp & "    ON M_FDBマスタコードリスト.ﾏｽﾀ識別CD = M_FDBマスタ項目名管理.ﾏｽﾀ識別CD"
			xSqlTemp = xSqlTemp & "   AND M_FDBマスタコードリスト.項目連番  = M_FDBマスタ項目名管理.項目連番"
			xSqlTemp = xSqlTemp & " WHERE M_FDBマスタ項目名管理.項目名 = '原産国コード' "
			xSqlTemp = xSqlTemp & "   AND M_FDBマスタコードリスト.コード名称 LIKE '%" & vstrInputText & "%'"
			Select Case cfMkArraySearchData(xSqlTemp, xintTempDataCnt, xarrTempDataTbl, False)
				Case SQL_NG
					'エラー
					apintErrCd = 99
					Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSqlTemp, "Error","fmf050")
					Exit Function
				Case SQL_DATA_NONE
					'データ無しの場合
					xstrCountryCdCsv = ""
				Case SQL_SUCCESS
					'国ｺｰﾄﾞのCsv文字列を作成
					xstrCountryCdCsv = ""
					For xIdx = 0 To xintTempDataCnt - 1
						If xstrCountryCdCsv <> "" Then
							xstrCountryCdCsv = xstrCountryCdCsv & ","
						End If
						xstrCountryCdCsv = xstrCountryCdCsv & xarrTempDataTbl(0, xIdx)
					Next
			End Select
			'検索対象となる国検索ｷｰﾜｰﾄﾞ一覧を取得
			If xstrCountryCdCsv <> "" Then
				Erase xarrTempDataTbl
				xSqlTemp = ""
				xSqlTemp = xSqlTemp & "SELECT DISTINCT"
				xSqlTemp = xSqlTemp & "       検索ｷｰﾜｰﾄﾞ"
				xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
				xSqlTemp = xSqlTemp & " WHERE 国ｺｰﾄﾞ IN (" & xstrCountryCdCsv & ")"
				Select Case cfMkArraySearchData(xSqlTemp, xintTempDataCnt, xarrTempDataTbl, False)
					Case SQL_NG
						'エラー
						apintErrCd = 99
						Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSqlTemp, "Error","fmf050")
						Exit Function
					Case SQL_DATA_NONE
						'データ無しの場合
						xstrCountryWordCsv = vstrInputText
					Case SQL_SUCCESS
						'国検索ｷｰﾜｰﾄﾞのCsv文字列を作成(もともと入力された文字列を含む)
						xstrCountryWordCsv = vstrInputText
						For xIdx = 0 To xintTempDataCnt - 1
							xstrCountryWordCsv = xstrCountryWordCsv & "," & xarrTempDataTbl(0, xIdx)
						Next
				End Select
			Else
				xstrCountryWordCsv = vstrInputText
			End If
			
			'****** 検索SQL作成 ******
			Dim vstrJoinWord	'条件連結子
			Dim vstrSqlLike		'Like条件文字列
			Dim vstrSqlIn		'In条件文字列
			If vstrNoneCheck <> "ON" Then
				'通常の場合
				vstrJoinWord = " OR "
				vstrSqlLike  = " Like "
				vstrSqlIn    = " In "
			Else
				'『含まない』にチェックがある場合
				vstrJoinWord = " AND "
				vstrSqlLike  = " Not Like "
				vstrSqlIn    = " Not In "
			End If
			'国ｺｰﾄﾞによる検索実行
			If xstrCountryCdCsv <> "" Then
				xSql = xSql & " M_FDB商品情報_表示1.原産国ｺｰﾄﾞ " & vstrSqlIn & " (" & xstrCountryCdCsv & ") "
			End If
			'検索ｷｰﾜｰﾄﾞによる検索実行
			If xstrCountryWordCsv <> "" Then
				'国ｺｰﾄﾞによる検索と連結が必要な場合、条件連結子を付加
				If xstrCountryCdCsv <> "" Then
					xSql = xSql & vstrJoinWord
				End If
				'検索ｷｰﾜｰﾄﾞCSVを配列化し、順次条件として設定
				Dim xarrCountryWord
				xarrCountryWord = Split(xstrCountryWordCsv, ",")
				'▽▽▽ 検索ｷｰﾜｰﾄﾞの分だけループ ▽▽▽
				For xIdx = 0 To UBound(xarrCountryWord)
					If xIdx <> 0 Then
						xSql = xSql & vstrJoinWord
					End If
					xSql = xSql & xItemName & vstrSqlLike & " '%" & xarrCountryWord(xIdx) & "%' "
				Next
				'△△△ ループここまで △△△
			End If
			xSql = xSql & " ) "
		End If
		xSql = xSql &" ) "
    End If
	
	'SQL文を返却
	afGetSearchSql_GensanCu = xSql
	
End Function
%>

<%
Function afGetSearchSql_Genzairyo(vstrInputText, vstrSearchKubun, xblnMailFlag)
'************************************************************************
'*  関数名		: afGetSearchSql_Genzairyo() 
'*  版数		: 001
'*  機能概要	: 原材料の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*				: xblnMailFlag    : メール送信画面フラグ
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	Dim xSqlTemp
	Dim xSqlSearch
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	xSqlSearch = ""
	If vstrInputText <> "" Then
		Select Case vstrSearchKubun
			Case P_CON_SEARCH_KUBUN_AND, P_CON_SEARCH_KUBUN_OR 'ANDまたはOR
				If xblnMailFlag = True Then
					xSqlTemp = xSqlTemp & "(M_FDB商品情報_品質詳細.[原材料（個別）] Like '%" & P_CON_SEARCH_REPLACE & "%'"
					xSqlTemp = xSqlTemp & ")"
				Else
					xSqlTemp = xSqlTemp & "(   WM_FDB商品情報.[検索_原材料（個別）]    Like '%" & P_CON_SEARCH_REPLACE & "%'"
					xSqlTemp = xSqlTemp & " OR WM_FDB商品情報.[検索_一括表示:原材料名] Like '%" & P_CON_SEARCH_REPLACE & "%'"
					xSqlTemp = xSqlTemp & ")"
				End If
			Case P_CON_SEARCH_KUBUN_NONE '含まない
				If xblnMailFlag = True Then
					xSqlTemp = xSqlTemp & "(M_FDB商品情報_品質詳細.[原材料（個別）] Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
					xSqlTemp = xSqlTemp & ")"
				Else
					xSqlTemp = xSqlTemp & "(    WM_FDB商品情報.[検索_原材料（個別）]    Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
					xSqlTemp = xSqlTemp & " AND WM_FDB商品情報.[検索_一括表示:原材料名] Not Like '%" & P_CON_SEARCH_REPLACE & "%'"
					xSqlTemp = xSqlTemp & ")"
				End If
		End Select
		xSqlSearch = afGetMultiSerchSql(vstrInputText, xSqlTemp, vstrSearchKubun)
		If xSqlSearch <> "" Then
			xSql = xSql & " AND ( " & xSqlSearch & " ) "
		End If
	End If
	
	'SQL文を返却
	afGetSearchSql_Genzairyo = xSql
	
End Function
%>

<%
Function afGetSearchSql_GenzairyoGensanCu(vstrInputText, vstrSearchKubun, xblnMailFlag)
'************************************************************************
'*  関数名		: afGetSearchSql_GenzairyoGensanCu() 
'*  版数		: 001
'*  機能概要	: 原材料原産地の検索条件SQLを取得する
'*  引数		: vstrInputText   : あいまい検索テキスト入力
'*				: vstrSearchKubun : 検索区分
'*				: xblnMailFlag    : メール送信画面フラグ
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xSqlTemp
	Dim xItemName
	Dim xintTempDataCnt
	Dim xarrTempDataTbl()
	
	'項目名を設定
	If xblnMailFlag = True Then
		xItemName = " M_FDB商品情報_表示2.産地表示対象原材料の産地 "
	Else
		xItemName = " WM_FDB商品情報.検索_原材料原産地 "
	End If
	
	'SQL文を生成
	xSql = ""
	xSqlTemp = ""
	If vstrInputText <> "" Then
		'入力原材料文字列をスペースを区切りとして配列化
		Dim xarrMaterialCountry
		Dim xblnOutputFlg_MaterialCountry
		vstrInputText = Replace(vstrInputText," ", ",")		'半角スペース → 『,』
		vstrInputText = Replace(vstrInputText,"　", ",")		'全角スペース → 『,』
		xarrMaterialCountry = Split(vstrInputText, ",")
		'検索SQL作成用に検索ｷｰﾜｰﾄﾞを取得
		Erase xarrTempDataTbl
		xSqlTemp = ""
		xblnOutputFlg_MaterialCountry = False
		For xIdx = 0 To UBound(xarrMaterialCountry)
			If xarrMaterialCountry(xIdx) <> "" Then
				If xblnOutputFlg_MaterialCountry Then
					xSqlTemp = xSqlTemp & " UNION "
				End If
				xSqlTemp = xSqlTemp & "SELECT DISTINCT"
				xSqlTemp = xSqlTemp & "       検索ｷｰﾜｰﾄﾞ"
				xSqlTemp = xSqlTemp & "  FROM M_FDB原材料産地検索"
				xSqlTemp = xSqlTemp & " WHERE 国ｺｰﾄﾞ IN (SELECT 国ｺｰﾄﾞ"
				xSqlTemp = xSqlTemp & "                    FROM M_FDB原材料産地検索"
				xSqlTemp = xSqlTemp & "                   WHERE 検索ｷｰﾜｰﾄﾞ Like '%" & xarrMaterialCountry(xIdx) & "%')"
				xblnOutputFlg_MaterialCountry = True
			End If
		Next
		Select Case cfMkArraySearchData(xSqlTemp, xintTempDataCnt, xarrTempDataTbl, False)
			Case SQL_NG			'異常終了
				apintErrCd = 99
				Call csOutputLogTxt(err.number, "afInsertSearchWkData(vbscript.asp):" & err.Description & "【SQL】" & xSqlTemp, "Error","fmf050")
				Exit Function
			Case SQL_DATA_NONE	'データ無し
			Case SQL_SUCCESS	'成功
				'入力原材料文字列の配列に取得検索ｷｰﾜｰﾄﾞを付加する
				For xIdx = 0 To xintTempDataCnt - 1
					Redim Preserve xarrMaterialCountry(UBound(xarrMaterialCountry) + 1)
					xarrMaterialCountry(UBound(xarrMaterialCountry)) = xarrTempDataTbl(0, xIdx)
				Next
		End Select
		'検索SQL作成準備
		Dim xstrJoinWord
		If vstrSearchKubun = P_CON_SEARCH_KUBUN_OR Then
			'『OR』の場合
			xstrJoinWord = " OR "
		Else
			'『AND』、『含まない』の場合
			xstrJoinWord = " AND "
		End If
		xblnOutputFlg_MaterialCountry = False
		'検索SQL作成
		xSql = xSql & " AND ( "
		For xIdx = 0 To UBound(xarrMaterialCountry)
			If Trim(xarrMaterialCountry(xIdx)) <> "" Then
				'2つめ以降の条件の場合、条件連結
				If xblnOutputFlg_MaterialCountry Then
					xSql = xSql &  xstrJoinWord
				End If
				'検索条件記入
				If vstrSearchKubun <> P_CON_SEARCH_KUBUN_NONE Then
					xSql = xSql & xItemName &  " Like '%" & xarrMaterialCountry(xIdx) & "%'"
				Else
					'『含まない』の場合、Not Likeで検索
					xSql = xSql & xItemName & " Not Like '%" & xarrMaterialCountry(xIdx) & "%'"
				End If
				xblnOutputFlg_MaterialCountry = True
			End If
		Next
		xSql = xSql & " ) "
	End If
	
	'SQL文を返却
	afGetSearchSql_GenzairyoGensanCu = xSql
	
End Function
%>

<%
Function afGetSearchSql_Shgenryo(vstrSelShgenryo)
'************************************************************************
'*  関数名		: afGetSearchSql_Shgenryo() 
'*  版数		: 001
'*  機能概要	: 主原料の検索条件SQLを取得する
'*  引数		: vstrSelShgenryo : 主原料
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If vstrSelShgenryo <> "" Then
		xSql = xSql & " AND ( "
		If vstrSelShgenryo = "null" Then
		    xSql = xSql & "    M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 Is Null "
		    xSql = xSql & " OR M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 = ''"
        Else
		    xSql = xSql & " M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.主原料の遺伝子組み換え区分 = '" & vstrSelShgenryo & "'"
	    End If
	    xSql = xSql & " ) "
	End If
	
	'SQL文を返却
	afGetSearchSql_Shgenryo = xSql
	
End Function
%>

<%
Function afGetSearchSql_LastUpdateDate(vstrTxtLastUpdateYear, vstrSelLastUpdateMonth, vstrSelLastUpdateDay)
'************************************************************************
'*  関数名		: afGetSearchSql_LastUpdateDate() 
'*  版数		: 001
'*  機能概要	: 最終更新日付の検索条件SQLを取得する
'*  引数		: vstrTxtLastUpdateYear  : 最終更新年
'*				: vstrSelLastUpdateMonth : 最終更新月
'*				: vstrSelLastUpdateDay   : 採取更新日
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文を生成
	xSql = ""
	If IsDate(vstrTxtLastUpdateYear & "/" & vstrSelLastUpdateMonth & "/" & vstrSelLastUpdateDay) Then
		xSql = xSql & " AND CASE WHEN IsNull(M_FDB商品情報_商品基本他.最新変更日付, '') <> ''"
		xSql = xSql & "          THEN M_FDB商品情報_商品基本他.最新変更日付"
		xSql = xSql & "          ELSE CASE WHEN IsNull(M_FDB商品情報_商品基本他.更新日付, '') <> ''"
		xSql = xSql & "                    THEN M_FDB商品情報_商品基本他.更新日付"
		xSql = xSql & "                    ELSE '9999/99/99'"
		xSql = xSql & "                END "
		xSql = xSql & "      END >= '" & Format(vstrTxtLastUpdateYear & "/" & vstrSelLastUpdateMonth & "/" & vstrSelLastUpdateDay, "yyyy/mm/dd") & "'"
	End If
	
	'SQL文を返却
	afGetSearchSql_LastUpdateDate = xSql
	
End Function
%>

<%
Function afGetSearchSql_MustItem(vstrSysDate, vstrChkMustItemInputed, vstrChkMustItemUnInputed)
'************************************************************************
'*  関数名		: afGetSearchSql_MustItem() 
'*  版数		: 001
'*  機能概要	: 必須項目絞込の検索条件SQLを取得する
'*  引数		: vstrSysDate   : 必須項目ワークの作成日時
'*				: vstrChkMustItemInputed   : 全て入力済みのチェック
'*				: vstrChkMustItemUnInputed : 一部未入力のチェック
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xintMustItemCnt
	Dim xarrMustItemTbl()
	
	'SQL文を生成
	xSql = ""
	If ((vstrChkMustItemInputed = "ON" And vstrChkMustItemUnInputed <> "ON") _
			Or (vstrChkMustItemInputed <> "ON" And vstrChkMustItemUnInputed = "ON")) Then
		'『全て入力済み』、『一部未入力』のどちらか一方にチェックがある場合のみ
		
		'必須項目一覧を取得
		xintMustItemCnt = 0
		If Not afGetMustItemList(vstrSysDate, xintMustItemCnt, xarrMustItemTbl) Then
			afGetSearchSql_MustItem = ""
			Exit Function
		End If
		
		If xintMustItemCnt > 0 Then
			'必須項目設定が存在する場合
			xSql = xSql & " AND ( "
			For xIdx = 0 To xintMustItemCnt - 1
				Dim xstrItemName
				xstrItemName = xarrMustItemTbl(0,xIdx)
				If vstrChkMustItemInputed = "ON" Then
					'『全て入力済み』の場合
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & " ( "
					xSql = xSql &  xstrItemName & " Is Not Null "
					If Trim(CStr(xarrMustItemTbl(4, xIdx))) <> "" Then
						'未入力値の設定がある場合、その値でチェックを行う
						xSql = xSql & " AND "
						xSql = xSql &  xstrItemName & " <> " & xarrMustItemTbl(4, xIdx)
					End If
					If Trim(CStr(xarrMustItemTbl(3,xIdx))) = "1" Then
						'文字型の場合、空文字もチェック
						xSql = xSql & " AND "
						xSql = xSql &  xstrItemName & " <> '' "
					End If
					xSql = xSql & " ) "
				Else
					'『一部未入力』の場合
					If xIdx <> 0 Then
						xSql = xSql & " OR "
					End If
					xSql = xSql & " ( "
					xSql = xSql &  xstrItemName & " Is Null "
					If Trim(CStr(xarrMustItemTbl(4, xIdx))) <> "" Then
						'未入力値の設定がある場合、その値でチェックを行う
						xSql = xSql & " OR "
						xSql = xSql &  xstrItemName & " = " & xarrMustItemTbl(4, xIdx)
					End If
					If Trim(CStr(xarrMustItemTbl(3, xIdx))) = "1" Then
						'文字型の場合、空文字もチェック
						xSql = xSql & " OR "
						xSql = xSql &  xstrItemName & " = '' "
					End If
					xSql = xSql & " ) "
				End If
			Next
			xSql = xSql & " ) "
		Else
			'必須項目設定が存在しないかつ『一部未入力』にチェックがある場合、抽出を行わない
			xSql = xSql & " AND 1 = 0"
		End If
	End If
	
	'SQL文を返却
	afGetSearchSql_MustItem = xSql
	
End Function
%>

<%
Function afGetSearchSql_PbNb(vstrRdoPBNB)
'************************************************************************
'*  関数名		: afGetSearchSql_PbNb() 
'*  版数		: 001
'*  機能概要	: PB/NB分類の検索条件SQLを取得する
'*  引数		: vstrRdoPBNB : PB/NB分類
'*  戻り値		: " AND (条件) "という型式のSQL文
'*  備考		:
'*  更新履歴	: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xSql
	
	'SQL文の生成
	xSql = ""
	If vstrRdoPBNB <> "" And vstrRdoPBNB <> "9" Then
		'PB/NB分類が指定された場合のみ
		xSql = xSql & " AND M_FDB商品情報_商品基本他.[PB/NB分類ｺｰﾄﾞ] = '" & vstrRdoPBNB & "'"
	End If
	
	'SQL文の返却
	afGetSearchSql_PbNb = xSql
	
End Function
%>



<%
Function afGetMultiSerchSql(vstrInputString, vstrSourceSql, vstrSearchKubun)
'************************************************************************
'*  関数名　　: afGetMultiSerchSql() 
'*  版数　　　: 001
'*  機能概要　: 複数単語指定の検索条件SQL文の生成を行う
'*  引数　　　: vstrInputString : 画面の入力文字列(スペース区切りで複数文字列指定可)
'*      　　　: vstrSourceSql   : 元となる検索条件SQL文(検索条件置換文字列を含む)
'*      　　　: vstrSearchKubun : 検索区分(0:AND, 1:OR, 2:含まない)
'*  戻り値　　: 検索条件SQL文
'*  備考　　　:
'*  更新履歴　: 2010/10/18 Ver 001 新規作成  by 鈴木
'************************************************************************
	Dim xIdx
	Dim xSqlReturn
	Dim xSearchTxt 
	
	afGetMultiSerchSql = ""
	
	'未入力チェック
	vstrInputString = Trim(CStr(vstrInputString))
	If vstrInputString = "" Then
		Exit Function
	End If
	
	'入力あいまい検索文字列の半角・全角スペースを区切り文字に置換
	vstrInputString = Replace(vstrInputString," ", ",")		'半角スペース → 『,』
	vstrInputString = Replace(vstrInputString,"　", ",")	'全角スペース → 『,』
	
	'複数入力検索条件を指定方法で連結
	xSqlReturn = ""
	For xIdx = 0 To UBound(Split(vstrInputString, ","))
		xSearchTxt = Split(vstrInputString, ",")(xIdx)
		If xSearchTxt <> "" Then
			If xSqlReturn <> "" Then
				If vstrSearchKubun = P_CON_SEARCH_KUBUN_OR Then
					xSqlReturn = xSqlReturn & " OR "
				Else
					xSqlReturn = xSqlReturn & " AND "
				End If
			End If
			xSqlReturn = xSqlReturn & Replace(vstrSourceSql, P_CON_SEARCH_REPLACE, xSearchTxt)
		End If
	Next
	
	'作成した文字列の返却
	afGetMultiSerchSql = xSqlReturn
	
End Function
%>
