<!-- meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	Dim apstrShiteiDateFrom	        '仕入日(From)
	Dim apstrShiteiDateTo  	        '仕入日(To)
	Dim apstrRabel                  'ラベル名
	Dim apblnBumonFlg               '部門存在フラグ
	Dim apblnShukeiFlg              '集計分類存在フラグ
	'■変数宣言(ajax処理用)
	Dim apintResultCode				'結果コード
	Dim apstrSysDateTime			'ワーク作成日時
	Dim aplngDataCount				'データ件数
	Dim aplngRecordCnt				'表示レコード件数
	Dim aparrRecordTbl()			'表示レコード配列
	Dim apstrSourceId				'イベント起動元ID
	
	Dim apstrPdfName		        'PDFファイル名
	Dim apstrMessage		        '結果メッセージ（正常時は空文字）
    Dim apstrSessionId              'セッションID

	Dim apintShukeiTani             '集計単位(0:大分類 1:集計分類)
	Dim apintShutsuryokuTani		'出力単位(0:地区計 1:業態計)
	Dim apintMeisai		            '明細(0:店舗 1:部門 2:店舗/部門 3:無)
	Dim apintChiku		            '地区/業態計(0:有 1:無)	
	Dim apintGoukei		            '企業合計(0:有 1:無)
	Dim apintKamoku		            '科目集計(0:有(科目構成比) 1:有 2:無)
	Dim apstrSelKigyoCd	            '選択企業CD(0:選択なし それ以外:選択企業CD)
	Dim apstrSelTenpoCd	            '選択店舗CD(NOSELECT:選択なし それ以外:選択店舗CD)
	Dim apstrSelectChikuCd          '選択地区CD(セレクトボックス)
	Dim apstrSelectTenpoCd          '選択店舗CD(セレクトボックス)
	Dim apstrSelectBumonCd          '選択部門CD(セレクトボックス)

	Dim apintKikan       '期間指定
	
	Dim apintSelectMode
	 '--地区セレクト
	Dim apintChikuCnt			 '地区件数
    Dim apstrSelChikuData()      '地区セレクトボックス用データ	
    Dim apintChikuIndex          '地区セレクタインデックス
	'--明細店舗セレクト
	Dim apintTenpoCnt			 '店舗件数
    Dim apstrSelTenpoData()      '店舗セレクトボックス用データ

    '--部門セレクト
    Dim apintBumonCnt            '部門件数 
    Dim apstrSelBumonData()      '部門セレクトボックス用データ
    Dim apintBumonIndex          '部門セレクタインデックス
    
    Dim apintPrevOrNext

	Dim apRequestDataMap

Sub asInitialize_Meisai()
'************************************************************************
'*  関数名      : Function asInitialize_Meisai()
'*  機能概要    : 明細検索・表示画面の初期処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
	
	'--------------------------------------------------
	'変数初期化処理
	'--------------------------------------------------

	apstrShiteiDateFrom	        = ""
	apstrShiteiDateTo  	        = ""
	apintShukeiTani             = P_CON_SHUKEI_DAIBUNRUI
	apintShutsuryokuTani        = P_CON_SORT_CHIKU
	apintMeisai                 = P_CON_MEISAI_TENPO
	apintChiku                  = P_CON_CHIKU_ON
	apintGoukei                 = P_CON_SUM_ON
	apintKamoku                 = P_CON_KAMOKU_OFF
	apintKikan                  = P_CON_KIKAN_RANGE
	

	'--------------------------------------------------
	'セレクトボックス・検索レイヤー用
	'--------------------------------------------------
	'決算日＆月度ﾌﾗｸﾞを取得
	If Not(afGetKessanDayGatsudoFlg(apintKessanDay, apintGatsudoFlg)) Then
		apintDefault_ErrCd = 1
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
	Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrKitenDay, apstrEndDay)
	apstrShiteiDateFrom = apstrKitenDay
    apstrShiteiDateTo = apstrEndDay
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If
	'仕入日ラベルの取得
	If Not afGetShiireRabel(apstrRabel) Then
	    apintDefault_ErrCd = 99	    
	    Exit Sub
	End If
    
	'店舗リストの存在チェック
	If Not cfIsExistTenpoList_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode) Then
		apintDefault_ErrCd = 2
		Exit Sub
	End If	
	'部門リストの存在チェック
	apblnBumonFlg = cfIsExistBumonList_Param(apintFcMode, aplngLogonKigyoCd , apstrLogonUserId, apintTenpoKbn, apstrKitenDay, apblnConst_DebugMode)

	'集計分類の存在チェック
	apblnShukeiFlg = afIsExitShukeiBunrui()
	
End Sub


Function afGetShiireRabel(ByRef vstrRabel)
'************************************************************************
'*  関数名      : Function afGetShiireRabel()
'*  機能概要    : 仕入ラベルの取得処理
'*  引数        : ByRef vstrRabel : ラベル(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResult
    
    afGetShiireRabel = False

    Set xParameterList = New ParameterList
    
	xSql = ""
	xSql = xSql & " SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & " FROM MNT_特別ﾗﾍﾞﾙ置換 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業区分 = 3"
	xSql = xSql & " AND 企業CD = ?"
	xSql = xSql & " AND 元ﾗﾍﾞﾙ = '仕入日'"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)

	'SQL実行
    Select Case cfGetSearchData_Param(xSql, xParameterList, xResult,"afGetShiireRabel(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apintDefault_ErrCd = 99
	    Exit Function    
	Case SQL_DATA_NONE
	    'ラベル名"仕入日"をセット
		vstrRabel = "仕入日"
	Case Else
		'SQL_SUCCESS
	    '金額表示区分表示
		vstrRabel = xResult
	End Select
    Set xParameterList = Nothing
    
    afGetShiireRabel = True
    
End Function


Function afIsExitShukeiBunrui()
'************************************************************************
'*  関数名      : Function afIsExitShukeiBunrui()
'*  機能概要    : 集計分類の存在チェック
'*  引数        : 無し
'*  戻り値      : 集計分類の存在フラグ 0:無 1:有
'*  備考        :
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
'************************************************************************
    Dim xSql
    Dim xParameterList
    
    Set xParameterList = New ParameterList
    	
	xSql = ""
	xSql = xSql & " SELECT M_集計分類.集計分類CD"
	xSql = xSql & " FROM M_集計分類 WITH(NOLOCK)"
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	If apintFcMode = G_CON_FC_MODE_SEE Then     'FCジーログイン
    	xSql = xSql & " AND EXISTS("
	    xSql = xSql & " SELECT *"
	    xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"
	    xSql = xSql & " WHERE FCｵｰﾅｰ企業CD = ?"
	    xSql = xSql & " AND M_店舗.企業CD = M_集計分類.企業CD)"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	ElseIf apintFcMode = G_CON_FC_MODE_SER Then 'FCザーログイン
    	xSql = xSql & " AND EXISTS("
	    xSql = xSql & " SELECT *"
	    xSql = xSql & " FROM M_店舗 WITH(NOLOCK)"
	    xSql = xSql & " WHERE (M_店舗.企業CD = ?"
	    xSql = xSql & " OR  M_店舗.FCｻﾞｰ企業CD = ?)"
	    xSql = xSql & " AND M_店舗.企業CD = M_集計分類.企業CD)"
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	ElseIf apintFcMode = G_CON_FC_MODE_SVR Then 'SVRログイン
    	xSql = xSql & " AND EXISTS("
	    xSql = xSql & " SELECT *"
	    xSql = xSql & " FROM M_SVR担当店舗 WITH(NOLOCK)"
	    xSql = xSql & " WHERE (M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD = ?"
	    xSql = xSql & " OR M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = ?)"
	    xSql = xSql & " AND M_SVR担当店舗.企業CD = M_集計分類.企業CD)"	    
	    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'企業CD:Numeric(8, 0)
	    Call xParameterList.AddVarchar(apstrLogonUserId, 8)		'ﾛｸﾞｲﾝﾕｰｻﾞID:varchar(8)
	End If
	
	'SQL実行
    Select Case cfIsExistData_Param(xSql, xParameterList, "afIsExitShukeiBunrui(meisai_vbs.asp)",apstrLogName,apblnConst_DebugMode)
    Case SQL_NG
		apstrMessage = MSG_ERR001
	Case SQL_DATA_NONE
	    '集計分類の存在チェックを偽にする
		afIsExitShukeiBunrui = 0
	Case Else
		'SQL_SUCCESS
	    '集計分類の存在チェックを真にする
		afIsExitShukeiBunrui = 1
	End Select
	
	Set xParameterList = Nothing
	
End Function


Function afIsExsistData
'************************************************************************
'*  関数名      : Function afIsExsistData()
'*  版数        : 001
'*  機能概要    : 実績データの存在チェック
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  更新履歴    : Rev 14.7.15 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xTempTbl()
	Dim xTempCnt
	Dim xParameterList
	
	Set xParameterList = New ParameterList
		
	afIsExsistData = False
	
	'仕入日日次実績ファイルの該当データチェック
	xSql = ""
	xSql = xSql & "SELECT DISTINCT S_仕入日次実績F.企業CD"
	xSql = xSql & "  FROM S_仕入日次実績F "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD"
	xSql = xSql & "          FROM M_店舗 WITH(NOLOCK)"
	xSql = xSql & "         WHERE 1=1"
	If apstrSelKigyoCd <> "0" Then
		xSql = xSql & "           AND 企業CD = ?"
		Call xParameterList.AddNumeric(apstrSelKigyoCd, 8, 0)	'企業CD, numeric(8, 0)
	End If

	xSql = xSql & "       ) M_店舗 "
	xSql = xSql & "    ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"

    xSql = xSql & " INNER JOIN("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrShiteiDateFrom, apstrSelKigyoCd, apstrSelTenpoCd, xParameterList)

    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
	if apintKikan = P_CON_KIKAN_RANGE Then
    	xSql = xSql & " WHERE 仕入日 BETWEEN ? AND ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	'仕入日FROM, varchar(10)
	    Call xParameterList.AddVarchar(apstrShiteiDateTo, 10)	'仕入日To, varchar(10)
	Else
	    xSql = xSql & " WHERE 仕入日 = ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	'仕入日FROM, varchar(10)
    End If
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql,xParameterList,xTempCnt,xTempTbl,"afIsExsistData(preview_ajax.asp)",apstrLogName,apblnConst_DebugMode)
		Case SQL_NG
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			apstrMessage = MSG_INF007
			Set xParameterList = Nothing
			Exit Function
	End Select	
	Set xParameterList = Nothing
	
	'正常終了
	afIsExsistData = True
	
End Function


Function afCreateWkData
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : レポート発行用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        : 
'*  更新履歴　　: Rev 14.7.15 新規作成 by 末永
'************************************************************************
	
	afCreateWkData = False
	
	'★ 集計の度合別に分けて、登録処理を個別に実行する ★
	
	'① 部門別データを登録
	If apintMeisai = P_CON_MEISAI_BUMON Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then
		If Not afInsertWorkData(1) Then
			Exit Function
		End If
	End If

	
	'② 店舗別データを登録
	If apintMeisai = P_CON_MEISAI_TENPO Or apintMeisai = P_CON_MEISAI_TENPOANDBUMON Then
		If Not afInsertWorkData(2) Then
			Exit Function
		End If
	End If
	
	
	'③ 地区/業態合計データを登録
	If apintChiku = P_CON_CHIKU_ON Then
		If Not afInsertWorkData(3) Then
			Exit Function
		End If
	End If
	
	
	'④ 企業合計データを登録
	If apintGoukei = P_CON_SUM_ON Then
		If Not afInsertWorkData(4) Then
			Exit Function
		End If
	End If

	'正常終了
	afCreateWkData = True
	
End Function


Function afInsertWorkData(vType)
'************************************************************************
'*  関数名　　: function afInsertWorkData
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータをワークにinsert
'*  引数　　　: vType(1:部門別 2:店舗別 3:地区/業態合計 4:企業合計)
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 14.7.15 新規作成 by 末永
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xSql
	Dim ySql
    Dim xRcdCount
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xParameterList

	Set xParameterList = New ParameterList	
	
	afInsertWorkData = False
	
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'    ⇒ 実績ﾃﾞｰﾀ登録と同時に表示企業名も登録する
	'----------------------------------------------
	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngLogonKigyoCd, aplngLogonTenpoCd, Session("Wk_ComType"), "M_店舗", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		Call csOutputLogTxt(err.number, "afInsertWorkData(preview_ajax.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",apstrLogName)
		apstrMessage = MSG_ERR001
		Exit Function
	End If
	
	
	'----------------------------------------------
	'　大分類を明細とする実績金額取得SQLを生成
	'    ⇒ 引数値に応じて集計の度合いを変更する
	'----------------------------------------------
	xSql = ""
	If vType = 1 Then
		xSql = xSql & "SELECT "
	Else
		xSql = xSql & "SELECT DISTINCT"
	End If
	xSql = xSql & "       M_店舗.企業CD"
    xSql = xSql & "     , IsNull(" & xstrItemKigyoCD_L &   ", 0) AS 企業CDL"
	xSql = xSql & "     , IsNull(" & xstrItemKigyoNM_L &   ", '') AS 企業名称L"
	xSql = xSql & "     , IsNull(" & xstrItemKigyoDisp_R & ", '') AS 企業名称R"
    Select Case vType
		Case 1	'部門別
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "     , M_店舗.地区CD AS 地区CD"
			    xSql = xSql & "     , M_地区.地区名称"
			Else
			    xSql = xSql & "     , M_店舗.業態CD AS 地区CD"
			    xSql = xSql & "     , M_業態.業態名称"
			End If
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , IsNull(" & xstrItemTenpoNM & ", '') AS 店舗名称"
			xSql = xSql & "     , CASE WHEN M_部門.部門CD IS NULL THEN 0 ELSE M_部門.部門CD END AS 部門CD"
			xSql = xSql & "     , M_部門.部門名称 AS 部門名称"
		Case 2	'店舗別
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "     , M_店舗.地区CD AS 地区CD"
			    xSql = xSql & "     , M_地区.地区名称"
			Else
			    xSql = xSql & "     , M_店舗.業態CD AS 地区CD"
			    xSql = xSql & "     , M_業態.業態名称"
			End If
			xSql = xSql & "     , M_店舗.店舗CD"
			xSql = xSql & "     , IsNull(" & xstrItemTenpoNM & ", '') AS 店舗名称"
			xSql = xSql & "     , 99999 AS 部門CD"	'部門CDを99999とする
			xSql = xSql & "     , '' AS 部門名称"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "     , M_店舗.地区CD AS 地区CD"
			    xSql = xSql & "     , M_地区.地区名称"
			    xSql = xSql & "     , 99999 AS 店舗CD"
			    xSql = xSql & "     , '地区合計' AS 店舗名称"
			Else
			    xSql = xSql & "     , M_店舗.業態CD AS 地区CD"
			    xSql = xSql & "     , M_業態.業態名称"
			    xSql = xSql & "     , 99999 AS 店舗CD"
			    xSql = xSql & "     , '業態合計' AS 店舗名称"
			End If

			xSql = xSql & "     , 99999 AS 部門CD"
			xSql = xSql & "     , '合計' AS 部門名称"
		Case 4	'企業合計
			xSql = xSql & "     , 99999 AS 地区CD"	'地区CDを99999とする
			xSql = xSql & "     , '総合計' AS 地区名称"
			xSql = xSql & "     , 99999 AS 店舗CD"
			xSql = xSql & "     , '総合計' AS 店舗名称"
			xSql = xSql & "     , 99999 AS 部門CD"
			xSql = xSql & "     , '合計' AS 部門名称"
	End Select
	If apintKamoku = P_CON_KAMOKU_OFF then
		xSql = xSql & "     , 0 AS 科目CD"
		xSql = xSql & "     , '' AS 科目名" 
	Else
		xSql = xSql & "     , M_大分類.科目CD AS 科目CD"
		xSql = xSql & "     , M_科目.科目名称 AS 科目名" 
	End If
	xSql = xSql & "     , CASE WHEN WK_店舗別実績.仕入実績金額 IS NULL THEN 0 ELSE WK_店舗別実績.仕入実績金額 END AS 店舗合計金額"
	xSql = xSql & "     , CASE WHEN WK_科目別実績.仕入実績金額 IS NULL THEN 0 ELSE WK_科目別実績.仕入実績金額 END AS 科目合計金額"
	xSql = xSql & "     , M_大分類.大分類CD"
	xSql = xSql & "     , M_大分類.大分類名称"
	xSql = xSql & "     , CASE WHEN WK_大分類別実績.仕入実績金額  IS NULL THEN 0 ELSE WK_大分類別実績.仕入実績金額  END AS 仕入実績金額"
	xSql = xSql & "     , CASE WHEN M_大分類.大分類CD = 0 THEN 99999 ELSE M_大分類.大分類CD END ｿｰﾄ用分類CD"
	
	xSql = xSql & "  FROM M_店舗 WITH(NOLOCK)"

    xSql = xSql & " INNER JOIN("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrShiteiDateFrom, apstrSelKigyoCd, apstrSelTenpoCd, xParameterList)

    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "

	xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       M_店舗詳細 WITH(NOLOCK)"
    xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
    xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
    xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業修正 WITH(NOLOCK)"
	xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
 	If apintShukeiTani = P_CON_SHUKEI_DAIBUNRUI Then	'集計単位=大分類
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_大分類 WITH(NOLOCK)"
	Else							'集計単位=集計分類
		xSql = xSql & "  LEFT JOIN (" 
		xSql = xSql & "       SELECT DISTINCT "
		xSql = xSql & "        M_大分類.企業CD"
		xSql = xSql & "       ,ISNULL(M_集計分類関連.集計分類CD,0) as 大分類CD"
		xSql = xSql & "       ,ISNULL(M_集計分類.集計分類名称,'未設定') as 大分類名称"
		If apintKamoku = P_CON_KAMOKU_OFF then
			xSql = xSql & "       ,0 AS 科目CD"
		Else
			xSql = xSql & "       ,M_大分類.科目CD"
		End If
		xSql = xSql & "       FROM M_大分類 WITH(NOLOCK)" 
		xSql = xSql & "       LEFT JOIN M_集計分類関連 WITH(NOLOCK)"
		xSql = xSql & "         ON  M_大分類.企業CD=M_集計分類関連.企業CD"
		xSql = xSql & "         AND M_大分類.大分類CD=M_集計分類関連.大分類CD"
		xSql = xSql & "       LEFT JOIN M_集計分類 WITH(NOLOCK)"
		xSql = xSql & "         ON  M_集計分類関連.企業CD=M_集計分類.企業CD"
		xSql = xSql & "         AND M_集計分類関連.集計分類CD=M_集計分類.集計分類CD "
		xSql = xSql & "  ) AS M_大分類"
	End If
	xSql = xSql & "    ON M_店舗.企業CD = M_大分類.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_科目 WITH(NOLOCK)"
	xSql = xSql & "    ON M_大分類.企業CD = M_科目.企業CD"
	xSql = xSql & "   AND M_大分類.科目CD = M_科目.科目CD"
	If vType <= 1 Then	'必要な場合、M_部門をJOIN
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_部門 WITH(NOLOCK)"
		xSql = xSql & "	   ON M_店舗.企業CD = M_部門.企業CD"
		xSql = xSql & "	  AND M_店舗.店舗CD = M_部門.店舗CD"
	End If
	If vType <= 3 AND apintShutsuryokuTani = P_CON_SORT_CHIKU Then	'必要な場合、M_地区 or M_業態をJOIN
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_地区 WITH(NOLOCK)"
		xSql = xSql & "    ON M_店舗.企業CD = M_地区.企業CD "
		xSql = xSql & "   AND M_店舗.地区CD = M_地区.地区CD "
	ElseIf vType <= 3 AND apintShutsuryokuTani = P_CON_SORT_GYOTAI Then
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_業態 WITH(NOLOCK)"
		xSql = xSql & "    ON M_店舗.企業CD = M_業態.企業CD "
		xSql = xSql & "   AND M_店舗.業態CD = M_業態.業態CD "
	End If
	xSql = xSql & "  LEFT JOIN"	'***** 大分類別の実績データを集計したｻﾌﾞｸｴﾘをJOIN *****
	xSql = xSql & "       (SELECT S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "             , M_店舗.地区CD"
		    Else
			    xSql = xSql & "             , M_店舗.業態CD"
			End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_企業食材.大分類CD"
	If apstrwkComType <> CON_TENPO Then
    	xSql = xSql & "             , SUM(S_仕入日次実績F.仕入実績金額) AS 仕入実績金額"
	Else
	    xSql = xSql & "             , SUM(S_仕入日次実績F.店舗仕入実績金額) AS 仕入実績金額"
	End If
	xSql = xSql & "          FROM S_仕入日次実績F" 
	If apintShukeiTani = P_CON_SHUKEI_DAIBUNRUI Then	'集計単位=大分類
		xSql = xSql & "          LEFT JOIN"
		xSql = xSql & "               M_企業食材 WITH(NOLOCK)"
	Else							'集計単位=集計分類
		xSql = xSql & "          LEFT JOIN ("
		xSql = xSql & "              SELECT DISTINCT "
 		xSql = xSql & "               M_企業食材.企業CD"
		xSql = xSql & "              ,ISNULL(M_集計分類関連.集計分類CD,0) as 大分類CD"
		xSql = xSql & "              ,M_企業食材.企業食材CD"
		xSql = xSql & "              FROM M_企業食材"
		xSql = xSql & "              LEFT JOIN M_集計分類関連"
		xSql = xSql & "                ON  M_企業食材.企業CD=M_集計分類関連.企業CD"
		xSql = xSql & "                AND  M_企業食材.大分類CD=M_集計分類関連.大分類CD"	
		xSql = xSql & "         ) AS M_企業食材"	
	End If
	xSql = xSql & "             ON S_仕入日次実績F.企業CD = M_企業食材.企業CD"
	xSql = xSql & "             AND S_仕入日次実績F.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "             M_店舗 WITH(NOLOCK)"
	xSql = xSql & "             ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "             AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"
	
    xSql = xSql & " INNER JOIN("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrShiteiDateFrom, apstrSelKigyoCd, apstrSelTenpoCd, xParameterList)

    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    
	if apintKikan = P_CON_KIKAN_RANGE Then	
    	xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 BETWEEN ? AND ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	    '仕入日From, varchar(10)
	    Call xParameterList.AddVarchar(apstrShiteiDateTo, 10)	    '仕入日To, varchar(10)
	Else
	    xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 = ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	    '仕入日FROM, varchar(10)
    End If
	xSql = xSql & "                OR S_仕入日次実績F.仕入日 IS NULL"
	xSql = xSql & "               )"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "             , M_店舗.地区CD"
		    Else
			    xSql = xSql & "             , M_店舗.業態CD"
			End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_企業食材.大分類CD"
	xSql = xSql & "       ) WK_大分類別実績"
	xSql = xSql & "    ON M_店舗.企業CD = WK_大分類別実績.企業CD"
	xSql = xSql & "   AND M_大分類.大分類CD = WK_大分類別実績.大分類CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_大分類別実績.店舗CD"
			xSql = xSql & "   AND IsNull(M_部門.部門CD, 0) = WK_大分類別実績.部門CD"
		Case 2	'店舗別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_大分類別実績.店舗CD"
		Case 3	'地区/業態計
            If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
    			xSql = xSql & "   AND M_店舗.地区CD = WK_大分類別実績.地区CD"
            Else
                xSql = xSql & "   AND M_店舗.業態CD = WK_大分類別実績.業態CD"
            End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "  LEFT JOIN"	'***** 店舗別の実績データを集計したｻﾌﾞｸｴﾘをJOIN *****
	xSql = xSql & "       (SELECT S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "             , M_店舗.地区CD"
		    Else
			    xSql = xSql & "             , M_店舗.業態CD"
			End If
		Case 4	'企業合計
	End Select
	If apstrwkComType <> CON_TENPO Then
    	xSql = xSql & "             , SUM(S_仕入日次実績F.仕入実績金額) AS 仕入実績金額"
	Else
	    xSql = xSql & "             , SUM(S_仕入日次実績F.店舗仕入実績金額) AS 仕入実績金額"
	End If
	xSql = xSql & "          FROM S_仕入日次実績F"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "             M_店舗 WITH(NOLOCK)"

	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"
	
    xSql = xSql & " INNER JOIN("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrShiteiDateFrom, apstrSelKigyoCd, apstrSelTenpoCd, xParameterList)

    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    
	if apintKikan = P_CON_KIKAN_RANGE Then	
    	xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 BETWEEN ? AND ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	    '仕入日From, varchar(10)
	    Call xParameterList.AddVarchar(apstrShiteiDateTo, 10)	    '仕入日To, varchar(10)
	Else
	    xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 = ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	    '仕入日FROM, varchar(10)
    End If
	xSql = xSql & "                OR S_仕入日次実績F.仕入日 IS NULL"
	xSql = xSql & "               )"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "             , M_店舗.地区CD"
		    Else
			    xSql = xSql & "             , M_店舗.業態CD"
			End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "       ) WK_店舗別実績"
	xSql = xSql & "    ON M_店舗.企業CD = WK_店舗別実績.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_店舗別実績.店舗CD"
			xSql = xSql & "   AND IsNull(M_部門.部門CD, 0) = WK_店舗別実績.部門CD"
		Case 2	'店舗別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_店舗別実績.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "   AND M_店舗.地区CD = WK_店舗別実績.地区CD"
		    Else
			    xSql = xSql & "   AND M_店舗.業態CD = WK_店舗別実績.業態CD"
			End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "  LEFT JOIN"	'***** 科目別の実績データを集計したｻﾌﾞｸｴﾘをJOIN *****
	xSql = xSql & "       (SELECT S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "             , M_店舗.地区CD"
		    Else
			    xSql = xSql & "             , M_店舗.業態CD"
			End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_大分類.科目CD"
	If apstrwkComType <> CON_TENPO Then
    	xSql = xSql & "             , SUM(S_仕入日次実績F.仕入実績金額) AS 仕入実績金額"
	Else
	    xSql = xSql & "             , SUM(S_仕入日次実績F.店舗仕入実績金額) AS 仕入実績金額"
	End If
	xSql = xSql & "          FROM S_仕入日次実績F"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_企業食材 WITH(NOLOCK)"
	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_企業食材.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "             M_店舗 WITH(NOLOCK)"

	xSql = xSql & "            ON S_仕入日次実績F.企業CD = M_店舗.企業CD"
	xSql = xSql & "           AND S_仕入日次実績F.店舗CD = M_店舗.店舗CD"
	xSql = xSql & "          LEFT JOIN"
	xSql = xSql & "               M_大分類 WITH(NOLOCK)"
	xSql = xSql & "            ON M_企業食材.企業CD = M_大分類.企業CD"
	xSql = xSql & "           AND M_企業食材.大分類CD = M_大分類.大分類CD"

    xSql = xSql & " INNER JOIN("
    xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrShiteiDateFrom, apstrSelKigyoCd, apstrSelTenpoCd, xParameterList)

    xSql = xSql & " ) WK_選択店舗 "
    xSql = xSql & "ON "
    xSql = xSql & " M_店舗.企業CD = WK_選択店舗.企業CD AND M_店舗.店舗CD = WK_選択店舗.店舗CD "
    
	if apintKikan = P_CON_KIKAN_RANGE Then	
    	xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 BETWEEN ? AND ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	    '仕入日From, varchar(10)
	    Call xParameterList.AddVarchar(apstrShiteiDateTo, 10)	    '仕入日To, varchar(10)
	Else
	    xSql = xSql & "         WHERE (   S_仕入日次実績F.仕入日 = ?"
	    Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	    '仕入日FROM, varchar(10)
    End If
	    
	xSql = xSql & "                OR S_仕入日次実績F.仕入日 IS NULL"
	xSql = xSql & "               )"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               S_仕入日次実績F.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
			xSql = xSql & "             , S_仕入日次実績F.部門CD"
		Case 2	'店舗別
			xSql = xSql & "             , S_仕入日次実績F.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
			    xSql = xSql & "             , M_店舗.地区CD"
		    Else
			    xSql = xSql & "             , M_店舗.業態CD"
			End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "             , M_大分類.科目CD"
	xSql = xSql & "       ) WK_科目別実績"
	xSql = xSql & "    ON M_店舗.企業CD = WK_科目別実績.企業CD"
	Select Case vType
		Case 1	'部門別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_科目別実績.店舗CD"
			xSql = xSql & "   AND IsNull(M_部門.部門CD, 0) = WK_科目別実績.部門CD"
		Case 2	'店舗別
			xSql = xSql & "   AND M_店舗.店舗CD = WK_科目別実績.店舗CD"
		Case 3	'地区/業態計
		    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
		        xSql = xSql & "   AND M_店舗.地区CD = WK_科目別実績.地区CD"
		    Else
		        xSql = xSql & "   AND M_店舗.業態CD = WK_科目別実績.業態CD"
		    End If
		Case 4	'企業合計
	End Select
	xSql = xSql & "   AND M_大分類.科目CD = WK_科目別実績.科目CD"
	xSql = xSql & xstrJoinSql	'← 帳票表示企業名称取得用のJOIN

	xSql = xSql & " WHERE M_大分類.大分類CD Is Not Null"	'← 大分類マスタに存在しない分類は表示しない
	xSql = xSql & "   AND (   IsNull(WK_店舗別実績.仕入実績金額, 0) <> 0"	'←実績のない閉店店舗は表示しない
	xSql = xSql & "        OR CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & "                THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & "                ELSE '9999/99/99'"
	xSql = xSql & "            END >= ?"
	Call xParameterList.AddVarchar(apstrShiteiDateFrom, 10)	    '基点日 varchar(10)
	xSql = xSql & "       )"
	'ORDER BY句
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_店舗.企業CD"
	If vType <= 3 then
	    If apintShutsuryokuTani = P_CON_SORT_CHIKU Then
		    xSql = xSql & "             , M_店舗.地区CD"
	    Else
		    xSql = xSql & "             , M_店舗.業態CD"
		End If
	End If
	If vType <= 2 then
		xSql = xSql & "     , M_店舗.店舗CD"
	End If
	If vType <= 1 then
		xSql = xSql & "     , M_部門.部門CD"
	End If
	If apintKamoku <> P_CON_KAMOKU_OFF then
		xSql = xSql & "     , M_大分類.科目CD"
	End If
	'xSql = xSql & "     , M_大分類.大分類CD"
	xSql = xSql & "     , ｿｰﾄ用分類CD "
	'----------------------------------------------
	'　大分類別の実績金額取得処理を実行
	'----------------------------------------------
	Select Case cfMkArraySearchData_Param(xSql,xParameterList,xintTempCnt,xarrTempTbl,"afInsertWorkData(preview_ajax.asp)",apstrLogName,apblnConst_DebugMode)
		Case SQL_NG
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			afInsertWorkData = True
			Set xParameterList = Nothing
			Exit Function
	End Select

	'----------------------------------------------
	'　取得した実績金額を元にINSERT文を作成し実行
	'    ⇒ 帳票は1行につき8つの大分類まで表示可能
	'       大分類8つごとにレコード1行を登録するSQLを発行する
	'----------------------------------------------
    xParameterList.Clear
	xSql = ""
	xSql = xSql & "INSERT INTO SVS_分類別仕入実績"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業CDL"
	xSql = xSql & "     , 企業名称L"
	xSql = xSql & "     , 企業名称R"
	xSql = xSql & "     , 地区CD"
	xSql = xSql & "     , 地区名"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名"
	xSql = xSql & "     , 部門CD"
	xSql = xSql & "     , 部門名"
	xSql = xSql & "     , 科目CD"
	xSql = xSql & "     , 科目名"
	xSql = xSql & "     , 店舗合計金額"
	xSql = xSql & "     , 科目合計金額"
	xSql = xSql & "     , 大分類CD1"
	xSql = xSql & "     , 大分類名1"
	xSql = xSql & "     , 仕入額1"
	xSql = xSql & "     , 大分類CD2"
	xSql = xSql & "     , 大分類名2"
	xSql = xSql & "     , 仕入額2"
	xSql = xSql & "     , 大分類CD3"
	xSql = xSql & "     , 大分類名3"
	xSql = xSql & "     , 仕入額3"
	xSql = xSql & "     , 大分類CD4"
	xSql = xSql & "     , 大分類名4"
	xSql = xSql & "     , 仕入額4"
	xSql = xSql & "     , 大分類CD5"
	xSql = xSql & "     , 大分類名5"
	xSql = xSql & "     , 仕入額5"
	xSql = xSql & "     , 大分類CD6"
	xSql = xSql & "     , 大分類名6"
	xSql = xSql & "     , 仕入額6"
	xSql = xSql & "     , 大分類CD7"
	xSql = xSql & "     , 大分類名7"
	xSql = xSql & "     , 仕入額7"
	xSql = xSql & "     , 大分類CD8"
	xSql = xSql & "     , 大分類名8"
	xSql = xSql & "     , 仕入額8"
	If apstrSourceId = "imgSelectDataPreview" Then
	    
	End If
	xSql = xSql & " ) VALUES ( "

	xSql = xSql & "     ? "				    'SESSIONID
	xSql = xSql & "     , ? "				'作成日時

	Do While xIdx < xintTempCnt
    	Call xParameterList.AddVarchar(apstrSessionId, 20)	    'SESSIONID, varchar(20)
	    Call xParameterList.AddVarchar(apstrSysDateTime, 19)	'作成日時, varchar(19)
		ySql = ""
		ySql = ySql & "     , ?"	'企業CD
		ySql = ySql & "     , ?"    '企業CDL
		ySql = ySql & "     , ?"    '企業名称L
		ySql = ySql & "     , ?"    '企業名称R
		ySql = ySql & "     , ?"    '地区CD
		ySql = ySql & "     , ?"    '地区名
		ySql = ySql & "     , ?"    '店舗CD
		ySql = ySql & "     , ?"    '店舗名
		ySql = ySql & "     , ?"    '部門CD
		ySql = ySql & "     , ?"    '部門名
		ySql = ySql & "     , ?"    '科目CD
		ySql = ySql & "     , ?"    '科目名
		ySql = ySql & "     , ?"    '店舗合計金額
		ySql = ySql & "     , ?"    '科目合計金額
		Call xParameterList.AddNumeric(xarrTempTbl(0, xIdx), 8, 0)	'企業CD,        numeric(8, 0)
		Call xParameterList.AddNumeric(xarrTempTbl(1, xIdx), 8, 0)	'企業CDL,       numeric(8, 0)
		Call xParameterList.AddVarchar(xarrTempTbl(2, xIdx), 50)	'企業名称L,     varchar(50)
		Call xParameterList.AddVarchar(xarrTempTbl(3, xIdx), 100)	'企業名称R,     varchar(100)
		Call xParameterList.AddNumeric(xarrTempTbl(4, xIdx), 5, 0)	'地区CD,        numeric(5, 0)
		Call xParameterList.AddVarchar(xarrTempTbl(5, xIdx), 30)	'地区名,        varchar(30)
		Call xParameterList.AddNumeric(xarrTempTbl(6, xIdx), 5, 0)	'店舗CD,        numeric(5, 0)
		Call xParameterList.AddVarchar(xarrTempTbl(7, xIdx), 100)	'店舗名,        varchar(100)
		Call xParameterList.AddNumeric(xarrTempTbl(8, xIdx), 5, 0)	'部門CD,        numeric(5, 0)
		Call xParameterList.AddVarchar(xarrTempTbl(9, xIdx), 30)	'部門名,        varchar(30)
		Call xParameterList.AddNumeric(xarrTempTbl(10, xIdx), 4, 0)	'科目CD,        numeric(4, 0)
		Call xParameterList.AddVarchar(xarrTempTbl(11, xIdx), 30)	'科目名,        varchar(30)
		Call xParameterList.AddNumeric(xarrTempTbl(12, xIdx), 9, 0)	'店舗合計金額,  numeric(9, 0)
		Call xParameterList.AddNumeric(xarrTempTbl(13, xIdx), 9, 0)	'科目合計金額,  numeric(9, 0)
		'大分類別項目の設定
		For xJdx = 0 To 7
			If xJdx = 0 Then
				'最初の大分類の場合、データ出力
				ySql = ySql & ", ?"
				ySql = ySql & ", ?"
				ySql = ySql & ", ?"
				Call xParameterList.AddNumeric(xarrTempTbl(14, xIdx), 4, 0)	'大分類CD,  numeric(4, 0)
				Call xParameterList.AddVarchar(xarrTempTbl(15, xIdx), 30)	'大分類名称,  varchar(30)
				Call xParameterList.AddNumeric(xarrTempTbl(16, xIdx), 9, 0)	'仕入額,  numeric(9, 0)
				xIdx = xIdx + 1 '配列のインデックスを進める
			Else
				'2つ目以降の大分類の場合
				If xIdx >= xintTempCnt Then
					'全データ終了時、空データを出力する
					ySql = ySql & ", 0, '', 0"
				Else
					'データがまだ有る場合、キーブレイクしていなければデータを出力する
					If (CStr(xarrTempTbl(0, xIdx-1)) = CStr(xarrTempTbl(0, xIdx))) _
							And (CStr(xarrTempTbl(4, xIdx-1)) = CStr(xarrTempTbl(4, xIdx))) _
							And (CStr(xarrTempTbl(6, xIdx-1)) = CStr(xarrTempTbl(6, xIdx))) _
							And (CStr(xarrTempTbl(8, xIdx-1)) = CStr(xarrTempTbl(8, xIdx))) _
							And (CStr(xarrTempTbl(10, xIdx-1)) = CStr(xarrTempTbl(10, xIdx))) Then
				        ySql = ySql & ", ?"
				        ySql = ySql & ", ?"
				        ySql = ySql & ", ?"
				        Call xParameterList.AddNumeric(xarrTempTbl(14, xIdx), 4, 0)	'大分類CD,  numeric(4, 0)
				        Call xParameterList.AddVarchar(xarrTempTbl(15, xIdx), 30)	'大分類名称,  varchar(30)
				        Call xParameterList.AddNumeric(xarrTempTbl(16, xIdx), 9, 0)	'仕入額,  numeric(9, 0)						
						xIdx = xIdx + 1 '配列のインデックスを進める
					Else
						ySql = ySql & ", 0, '', 0"
					End If
				End If
			End If
		Next
		ySql = ySql & ")"
		'SQL実行

	    If Not cfExecSql_Param(xSql & ySql, xParameterList, xRcdCount, "afInsertWorkData(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
		    Set xParameterList = Nothing
		    Exit Function
	    End If

	    xParameterList.Clear
	Loop
    Set xParameterList = Nothing
	'正常終了
	afInsertWorkData = True
	
End Function


Function afUpdData()
'************************************************************************
'*  関数名　　: Function afUpdData() 
'*  版数　　　: 001
'*  機能概要　: 期間、比率、構成比更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.7.15 新規作成 by 末永
'************************************************************************
	Dim xSql
	Dim xIdx
    Dim xParameterList
    Dim xRcdCount

	Set xParameterList = New ParameterList	
	    
    afUpdData = False
	
	xSql = ""
    xSql = xSql & "UPDATE SVS_分類別仕入実績"
    For xIdx = 1 To 8
		If xIdx = 1 Then
			xSql = xSql & " SET "
		Else
			xSql = xSql & " , "
		End If
		If apintKamoku = P_CON_KAMOKUANDRATE_ON Then
			xSql = xSql & " 比率" & xIdx & " = CASE WHEN 科目合計金額 = 0 THEN 0"
			xSql = xSql & "                         ELSE ROUND(仕入額" & xIdx & "/科目合計金額*100,1) END "
		Else
			xSql = xSql & " 比率" & xIdx & " = CASE WHEN 店舗合計金額 = 0 THEN 0"
			xSql = xSql & "                         ELSE ROUND(仕入額" & xIdx & "/店舗合計金額*100,1) END "
		End If

    Next
    xSql = xSql & ",構成比 ="
    xSql = xSql & "     CASE 店舗合計金額"
    xSql = xSql & "     WHEN 0 THEN 0"
    xSql = xSql & "     ELSE ROUND(科目合計金額/店舗合計金額*100,1)"
    xSql = xSql & "     END"
	xSql = xSql & " WHERE SESSIONID = ?"
	xSql = xSql & "   AND 作成日時 = ?"
	Call xParameterList.AddVarchar(apstrSessionId, 20)	'SSESIONID,  varchar(20)
	Call xParameterList.AddVarchar(apstrSysDateTime, 19)	'作成日時,  varchar(19)
    'SQL実行
    
    If Not cfExecSql_Param(xSql, xParameterList, xRcdCount, "afUpdData(preview_ajax.asp)", apstrLogName, apblnConst_DebugMode) Then
	    apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
	Set xParameterList = Nothing
	
	'正常終了
    afUpdData = True

End Function

%>
