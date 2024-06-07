<!-- pattern_Control.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pattern_Control.asp
'*  機能概要    : 会計連携ダウンロード：会計連携パターン設定のコントロール
'*  備考        : 
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 12.4.6   [DL前実行ｽﾄｱﾄﾞ名]追加 by 田坂
'*              : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]、[ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.9.18  No.18_015 軽減税率対応(s-57) パターン名拡張 by 岩武
'*              : Rev 19.11.28 No.26 会計連携ダウンロードタイムアウトエラーの改善（s-1011） by 松尾
'*              : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************


Function afGetPatternList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名      : Function afGetPatternList
'*  機能概要    : パターンリストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'************************************************************************
	
	afGetPatternList = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " M_会計連携DLﾊﾟﾀｰﾝ.企業CD"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.会計ｿﾌﾄCD"
	xStr = xStr & ",M_会計ｿﾌﾄ.会計ｿﾌﾄ名称"
	xStr = xStr & ",CASE M_会計連携DLﾊﾟﾀｰﾝ.[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
	xStr = xStr & " WHEN 0 THEN '明細のみ'"
	xStr = xStr & " WHEN 1 THEN '伝票ヘッダ＋明細'"
	xStr = xStr & " WHEN 3 THEN 'ファイルヘッダ＋伝票ヘッダ＋明細＋ファイルフッタ'"
	xStr = xStr & " WHEN 4 THEN '全銀固有形式(ファイルエンドあり)'"
	xStr = xStr & " END"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.説明"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.ﾕｰｻﾞID"
	xStr = xStr & " FROM"
	xStr = xStr & " M_会計連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " LEFT JOIN M_会計ｿﾌﾄ"
	xStr = xStr & " ON  M_会計ｿﾌﾄ.会計ｿﾌﾄCD = M_会計連携DLﾊﾟﾀｰﾝ.会計ｿﾌﾄCD"
	xStr = xStr & " AND M_会計連携DLﾊﾟﾀｰﾝ.企業CD = 0"
	xStr = xStr & " WHERE M_会計連携DLﾊﾟﾀｰﾝ.企業CD IN (0, " & Session("WK_ComCd") & ")"
	If SESSION("PROCID") = "TSF231" Then
		xStr = xStr & " AND 区分 IN (" & P_CON_DL_PATTERN_KBN_SEE & ")"
	Else
		xStr = xStr & " AND 区分 IN (" & P_CON_DL_PATTERN_KBN_HONBU & ")"
	End If
	xStr = xStr & " AND M_会計連携DLﾊﾟﾀｰﾝ.店舗CD IN (0, " & Session("wk_BrcCd") & ")"
	xStr = xStr & " AND M_会計連携DLﾊﾟﾀｰﾝ.特定ﾕｰｻﾞID IN ('', '" & Session("LogonID") & "')"
	xStr = xStr & " AND M_会計連携DLﾊﾟﾀｰﾝ.機能区分 IN (9, " & Right(Session("PROCID"),1) & ")"
	xStr = xStr & " AND M_会計連携DLﾊﾟﾀｰﾝ.伝票ヘッダ出力位置区分 = 1"
	xStr = xStr & " ORDER BY"
	xStr = xStr & " M_会計連携DLﾊﾟﾀｰﾝ.企業CD DESC"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.会計ｿﾌﾄCD"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.表示順"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝ名称"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD"
	Call asOutputDebugModeSqlLogTxt("afGetPatternList(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetPatternList = True
	
End Function

Function afGetPatternInfoData(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetPatternInfoData
'*	機能概要		: パターン情報の取得処理
'*	引数			: ByRef rListTbl：パターン情報データ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 12.4.6   [DL前実行ｽﾄｱﾄﾞ名]追加 by 田坂
'*					: Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]追加 by 吉村
'************************************************************************
	
	afGetPatternInfoData = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " [区分]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
	xStr = xStr & ",[出力形式]"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
	xStr = xStr & ",[会計ｿﾌﾄCD]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
	xStr = xStr & ",[伝票集計]"
	xStr = xStr & ",[計上日集計]"
	xStr = xStr & ",[DL前実行ｽﾄｱﾄﾞ名]"
	xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
	xStr = xStr & ",[圧縮形式]"
	xStr = xStr & ",[DL対象]"
	xStr = xStr & ",[説明]"
	xStr = xStr & ",[経費区分表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[仕入先表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[FC企業表示ﾌﾗｸﾞ]"
	xStr = xStr & ",[店舗表示ﾌﾗｸﾞ]"
	xStr = xStr & " FROM"
	xStr = xStr & " M_会計連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE M_会計連携DLﾊﾟﾀｰﾝ.企業CD = " & Request("hidKigyoCd")
	xStr = xStr & "   AND M_会計連携DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝCD = " & Request("hidPatternCd")
	Call asOutputDebugModeSqlLogTxt("afGetPatternInfoData(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternInfoData(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetPatternInfoData = True
	
End Function

Function afGetColumnMotoList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName, ByVal vExistHeaderData)
'************************************************************************
'*  関数名      : Function afGetColumnMotoList
'*  機能概要    : 選択元項目リストの取得処理
'*  引数        : ByRef rListTbl：リストデータ(OUT)
'*              : ByRef rListCnt：検索結果レコード数(OUT)
'*              : ByVal vViewName：ビュー名(IN)
'*              : ByVal vExistHeaderData：ﾍｯﾀﾞﾃﾞｰﾀ有無区分(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 17.6.6   No.17_003 会計連携ダウンロードの項目追加 by 力久
'*              : Rev 19.11.28 No.26 会計連携ダウンロードタイムアウトエラーの改善（s-1011） by 松尾
'*              : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*              : Rev 22.5.26  V2A9-300 ファームバンキング対応（s-1133） by 吉村
'************************************************************************

	afGetColumnMotoList = False
	
	'SQL文
	xStr = ""
	If CInt(vExistHeaderData) = 3 Or CInt(vExistHeaderData) = 4 Then
		xStr = xStr & "SELECT"
		xStr = xStr & " 0 AS 固定値区分"
		xStr = xStr & ",'ファイルヘッダ' AS 項目名"
		xStr = xStr & ",1 AS 項目型"
		xStr = xStr & ",0 AS column_id"
		xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
		xStr = xStr & ",4 AS 項目区分"
		xStr = xStr & ",1 AS ソート用区分"
		xStr = xStr & ",0 AS 出力桁数"
		xStr = xStr & ",0 AS 出力小数点桁数"
		xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
		xStr = xStr & " UNION"
		xStr = xStr & " "
	End If
	xStr = xStr & "SELECT"
	xStr = xStr & " 0 AS 固定値区分"
	xStr = xStr & ",'ダミー項目' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 項目区分"
	xStr = xStr & ",2 AS ソート用区分"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " UNION"
	xStr = xStr & " "
	xStr = xStr & " SELECT"
	xStr = xStr & " 10 AS 固定値区分"
	xStr = xStr & ",'計算式' AS 項目名"
	xStr = xStr & ",0 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 項目区分"
	xStr = xStr & ",3 AS ソート用区分"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " UNION"
	xStr = xStr & " "
	xStr = xStr & " SELECT"
	xStr = xStr & " 11 AS 固定値区分"
	xStr = xStr & ",'文字列結合' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 項目区分"
	xStr = xStr & ",4 AS ソート用区分"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " UNION"
	xStr = xStr & " "
	xStr = xStr & " SELECT"
	xStr = xStr & " 6 AS 固定値区分"
	xStr = xStr & ",'改行' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 項目区分"
	xStr = xStr & ",5 AS ソート用区分"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " UNION"
	xStr = xStr & " "
	xStr = xStr & " SELECT"
	xStr = xStr & " 5 AS 固定値区分"
	xStr = xStr & ",'連番' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",2 AS 項目区分"
	xStr = xStr & ",6 AS ソート用区分"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " UNION"
	xStr = xStr & " "
	xStr = xStr & " SELECT"
	xStr = xStr & " 12 AS 固定値区分"
	xStr = xStr & ",'連番(前回出力時の番号を保持)' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",2 AS 項目区分"
	xStr = xStr & ",7 AS ソート用区分"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " UNION"
	xStr = xStr & " "
	If InStr(P_CON_USE_KBN_TARGET_PERIOD_LAST_DAY_VIEW_NAME, "[" & vViewName & "]") <> 0 Then
        xStr = xStr & " SELECT"
        xStr = xStr & " "& P_CON_DL_FIX_TYPE_KBN_TARGET_PERIOD_LAST_DAY & "  AS 固定値区分"
        xStr = xStr & ",'対象期間の最終日' AS 項目名"
        xStr = xStr & ",1 AS 項目型"
        xStr = xStr & ",0 AS column_id"
        xStr = xStr & ",1 AS ﾌｫｰﾏｯﾄ対象"
        xStr = xStr & ",0 AS 項目区分"
        xStr = xStr & ",8 AS ソート用区分"
        xStr = xStr & ",0 AS 出力桁数"
        xStr = xStr & ",0 AS 出力小数点桁数"
        xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
        xStr = xStr & " UNION"
        xStr = xStr & " "
	End If
	xStr = xStr & "SELECT"
	xStr = xStr & " NULL AS 固定値区分"
	xStr = xStr & ",sys.columns.name AS 項目名"
	xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
	xStr = xStr & ",sys.columns.column_id"
	xStr = xStr & ",CASE WHEN M_DL項目設定.項目型 = 2 THEN 1 ELSE 0 END AS ﾌｫｰﾏｯﾄ対象"
	If CInt(vExistHeaderData) = 4 Then
		xStr = xStr & ",2 AS 項目区分"
	Else
		xStr = xStr & ",0 AS 項目区分"
	End If
	xStr = xStr & ",9 AS ソート用区分"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ詳細.出力桁数"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ詳細.出力小数点桁数"
	xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ詳細.端数処理表示ﾌﾗｸﾞ"
	xStr = xStr & " FROM sys.columns"
	xStr = xStr & " LEFT JOIN sys.objects"
	xStr = xStr & " ON sys.objects.object_id = sys.columns.object_id"
	xStr = xStr & " LEFT JOIN M_DL項目設定"
	xStr = xStr & " ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
	xStr = xStr & " AND M_DL項目設定.項目名 = sys.columns.name"
	xStr = xStr & " LEFT JOIN M_会計連携DLﾊﾟﾀｰﾝ詳細"
	xStr = xStr & " ON M_会計連携DLﾊﾟﾀｰﾝ詳細.対象View項目名 = sys.columns.name"	
	xStr = xStr & " AND M_会計連携DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD IN "
	xStr = xStr & " ( SELECT ﾊﾟﾀｰﾝCD FROM M_会計連携DLﾊﾟﾀｰﾝ "
	xStr = xStr & "		WHERE M_会計連携DLﾊﾟﾀｰﾝ.対象Viewﾃｰﾌﾞﾙ名 = '" & vViewName & "'" 
	xStr = xStr & "		AND M_会計連携DLﾊﾟﾀｰﾝ.機能区分 = 9) "
	xStr = xStr & "	AND M_会計連携DLﾊﾟﾀｰﾝ詳細.企業CD = " & Session("wk_ComCd")
	xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "'"
	xStr = xStr & "   AND sys.columns.name <> '作成日時'"
	xStr = xStr & "   AND sys.columns.name <> 'SESSIONID'"
	xStr = xStr & "   AND sys.columns.name <> 'サーバー名'"
    If vViewName = "VS_会計連携売上データ" Then
        If afGetHihyojiFlg(Session("WK_ComCd")) = 0 Then
            xStr = xStr & "   AND sys.columns.name  NOT IN (SELECT 項目名 FROM MNT_売上基本_支払明細2非表示項目 WITH (NOLOCK) "
            xStr = xStr & "                                   WHERE ﾃｰﾌﾞﾙ名='VS_会計連携売上データ') "
        End If
    End If
	xStr = xStr & " UNION"
	xStr = xStr & " "
	xStr = xStr & "SELECT"
	xStr = xStr & " 0 AS 固定値区分"
	xStr = xStr & ",'ダミー項目' AS 項目名"
	xStr = xStr & ",1 AS 項目型"
	xStr = xStr & ",0 AS column_id"
	xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xStr = xStr & ",0 AS 項目区分"
	xStr = xStr & ",10 AS ソート用区分"
	xStr = xStr & ",0 AS 出力桁数"
	xStr = xStr & ",0 AS 出力小数点桁数"
	xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	If CInt(vExistHeaderData) = 3 Or CInt(vExistHeaderData) = 4 Then
		xStr = xStr & " UNION"
		xStr = xStr & " "
		xStr = xStr & "SELECT"
		xStr = xStr & " 0 AS 固定値区分"
		xStr = xStr & ",'ファイルフッタ' AS 項目名"
		xStr = xStr & ",1 AS 項目型"
		xStr = xStr & ",0 AS column_id"
		xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
		xStr = xStr & ",-4 AS 項目区分"
		xStr = xStr & ",11 AS ソート用区分"
		xStr = xStr & ",0 AS 出力桁数"
		xStr = xStr & ",0 AS 出力小数点桁数"
		xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
	End If
	If CInt(vExistHeaderData) = 4 Then
		xStr = xStr & " UNION"
		xStr = xStr & " "
		xStr = xStr & "SELECT"
		xStr = xStr & " 0 AS 固定値区分"
		xStr = xStr & ",'ファイルエンド' AS 項目名"
		xStr = xStr & ",1 AS 項目型"
		xStr = xStr & ",0 AS column_id"
		xStr = xStr & ",0 AS ﾌｫｰﾏｯﾄ対象"
		xStr = xStr & ",-5 AS 項目区分"
		xStr = xStr & ",19 AS ソート用区分"
		xStr = xStr & ",0 AS 出力桁数"
		xStr = xStr & ",0 AS 出力小数点桁数"
		xStr = xStr & ",0 AS 端数処理表示ﾌﾗｸﾞ"
		xStr = xStr & " UNION"
		xStr = xStr & " "
		xStr = xStr & "SELECT"
		xStr = xStr & " NULL AS 固定値区分"
		xStr = xStr & ",sys.columns.name AS 項目名"
		xStr = xStr & ",(CASE sys.columns.system_type_id WHEN 60 THEN 0 WHEN 108 THEN 0 ELSE 1 END) AS 項目型" '型情報詳細はsys.types参照
		xStr = xStr & ",sys.columns.column_id"
		xStr = xStr & ",CASE WHEN M_DL項目設定.項目型 = 2 THEN 1 ELSE 0 END AS ﾌｫｰﾏｯﾄ対象"
		xStr = xStr & ",1 AS 項目区分"
		xStr = xStr & ",9 AS ソート用区分"
		xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ詳細.出力桁数"
		xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ詳細.出力小数点桁数"
		xStr = xStr & ",M_会計連携DLﾊﾟﾀｰﾝ詳細.端数処理表示ﾌﾗｸﾞ"
		xStr = xStr & " FROM sys.columns"
		xStr = xStr & " LEFT JOIN sys.objects"
		xStr = xStr & " ON sys.objects.object_id = sys.columns.object_id"
		xStr = xStr & " LEFT JOIN M_DL項目設定"
		xStr = xStr & " ON M_DL項目設定.ﾃｰﾌﾞﾙ名 = sys.objects.name"
		xStr = xStr & " AND M_DL項目設定.項目名 = sys.columns.name"
		xStr = xStr & " LEFT JOIN M_会計連携DLﾊﾟﾀｰﾝ詳細"
		xStr = xStr & " ON M_会計連携DLﾊﾟﾀｰﾝ詳細.対象View項目名 = sys.columns.name"	
		xStr = xStr & " AND M_会計連携DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝCD IN "
		xStr = xStr & " ( SELECT ﾊﾟﾀｰﾝCD FROM M_会計連携DLﾊﾟﾀｰﾝ "
		xStr = xStr & "		WHERE M_会計連携DLﾊﾟﾀｰﾝ.対象Viewﾃｰﾌﾞﾙ名 = '" & vViewName & "'" 
		xStr = xStr & "		AND M_会計連携DLﾊﾟﾀｰﾝ.機能区分 = 9) "
		xStr = xStr & "	AND M_会計連携DLﾊﾟﾀｰﾝ詳細.企業CD = " & Session("wk_ComCd")
		xStr = xStr & " WHERE sys.objects.name = '" & vViewName & "ﾍｯﾀﾞ'"
		xStr = xStr & "   AND sys.columns.name <> '作成日時'"
		xStr = xStr & "   AND sys.columns.name <> 'SESSIONID'"
		xStr = xStr & "   AND sys.columns.name <> 'サーバー名'"
	End If
	xStr = xStr & ""
	xStr = xStr & " ORDER BY ソート用区分, column_id"
	Call asOutputDebugModeSqlLogTxt("afGetColumnMotoList(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetColumnMotoList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetColumnMotoList = True
	
End Function

Function afGetHihyojiFlg(ByVal xKigyoCD)
'************************************************************************
'*	関数名			: Function afGetHihyojiFlg
'*	機能概要		: 支払明細2表示ﾌﾗｸﾞ取得処理
'*	引数			: ByRef KigyoCD：対象企業CD
'*	戻り値			: MAX(支払明細2表示ﾌﾗｸﾞ) 
'*	備考			:
'*	更新履歴		: Rev 21.6.28  新規作成 by 倉元
'************************************************************************
    Dim xSql
    Dim rValue
        	
	'SQL文
	xSql = "SELECT"
	xSql = xSql & " ISNULL([支払明細2表示ﾌﾗｸﾞ],0) "
	xSql = xSql & " FROM [M_売上基本] WITH (NOLOCK) "
	xSql = xSql & " WHERE [企業CD] = " & xKigyoCD 
    	
	Select Case cfGetSearchData(xSql, rValue, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetHihyojiFlg(pattern_Control.asp):" & err.Description & "【SQL】" & xSql
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		afGetHihyojiFlg = 0
	Case Else
		'SQL_SUCCESS
	    afGetHihyojiFlg = rValue
	End Select

End Function

Function afGetWorkPatternDetailList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*  関数名          : Function afGetWorkPatternDetailList
'*  機能概要        : パターン詳細リストワークの取得処理
'*  引数            : ByRef rListTbl：リストデータ(OUT)
'*                  : ByRef rListCnt：検索結果レコード数(OUT)
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 11.11.4  新規作成 by 吉村
'*                  : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*                  : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
    
    afGetWorkPatternDetailList = False
    
    'SQL文
    xStr = "SELECT"
    xStr = xStr & " [項目CD]"
    xStr = xStr & ",[wk項目順]"
    xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
    xStr = xStr & ",[対象View項目名]"
    xStr = xStr & ",[項目型]"
    xStr = xStr & ",[固定出力内容]"
    xStr = xStr & ",[出力桁数]"
    xStr = xStr & ",[出力小数点桁数]"
    xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
    xStr = xStr & ",[変換区分]"
    xStr = xStr & ",[集計対象]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xStr = xStr & ",[固定出力区分]"
    xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
    xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[端数処理桁数]"
    xStr = xStr & ",[端数処理区分]"
    xStr = xStr & ",[ｿｰﾄ優先順]"
    xStr = xStr & ",[ｿｰﾄ方法]"
    xStr = xStr & ",[計算View項目名1]"
    xStr = xStr & ",[計算View項目名2]"
    xStr = xStr & ",[計算View項目名3]"
    xStr = xStr & ",[計算View項目名4]"
    xStr = xStr & ",[計算View項目名5]"
    xStr = xStr & ",[計算演算子1]"
    xStr = xStr & ",[計算演算子2]"
    xStr = xStr & ",[計算演算子3]"
    xStr = xStr & ",[計算演算子4]"
    xStr = xStr & ",[左括弧1]"
    xStr = xStr & ",[左括弧2]"
    xStr = xStr & ",[左括弧3]"
    xStr = xStr & ",[左括弧4]"
    xStr = xStr & ",[右括弧2]"
    xStr = xStr & ",[右括弧3]"
    xStr = xStr & ",[右括弧4]"
    xStr = xStr & ",[右括弧5]"
    xStr = xStr & ",[計算入力値1]"
    xStr = xStr & ",[計算入力値2]"
    xStr = xStr & ",[計算入力値3]"
    xStr = xStr & ",[計算入力値4]"
    xStr = xStr & ",[計算入力値5]"
    xStr = xStr & ",[計算式]"
    xStr = xStr & ",[文字列View項目名1]"
    xStr = xStr & ",[文字列View項目名2]"
    xStr = xStr & ",[文字列View項目名3]"
    xStr = xStr & ",[文字列View項目名4]"
    xStr = xStr & ",[文字列View項目名5]"
    xStr = xStr & ",[文字列入力値1]"
    xStr = xStr & ",[文字列入力値2]"
    xStr = xStr & ",[文字列入力値3]"
    xStr = xStr & ",[文字列入力値4]"
    xStr = xStr & ",[文字列入力値5]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ1]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ2]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ3]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ4]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ5]"
    xStr = xStr & ",[行番号開始番号]"
    xStr = xStr & ",[行番号加算ステップ]"
    xStr = xStr & ",[振込指定区分]"
    xStr = xStr & " FROM"
    xStr = xStr & " [WM_会計連携DLﾊﾟﾀｰﾝ詳細]"
    xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
    xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
    xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"
    xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
    xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
    Call asOutputDebugModeSqlLogTxt("afGetWorkPatternDetailList(pattern_Control.asp)", xStr)
    
    Select Case cfMkArraySearchData(xStr, rListCnt, rListTbl, False)
    Case SQL_NG
        apstrMessage = MSG_ERR001
        apstrDetail = "afGetWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
        Call asErrorLogTxt(apstrDetail)
        Exit Function
    Case SQL_DATA_NONE
        Erase rListTbl
        rListCnt = 0
    Case Else
        'SQL_SUCCESS
    End Select
    
    afGetWorkPatternDetailList = True
    
End Function


Function afGetPatternCd(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetPatternCd
'*	機能概要		: パターンCDの取得処理
'*	引数			: ByRef rValue：：ﾊﾟﾀｰﾝCD(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
Dim xListTbl()
Dim xListCnt
Dim xIdx
Dim xFlg
	
	afGetPatternCd = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " ISNULL(MAX([ﾊﾟﾀｰﾝCD]),0)"
	xStr = xStr & " FROM"
	xStr = xStr & " M_会計連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCd")
	Call asOutputDebugModeSqlLogTxt("afGetPatternCd(pattern_Control.asp)", xStr)
	
	Select Case cfMkArraySearchData(xStr, xListCnt, xListTbl, False)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetPatternCd(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
		Call asErrorLogTxt(apstrDetail)
		Exit Function
	Case SQL_DATA_NONE
		rValue = 1
	Case Else
		'SQL_SUCCESS
		rValue = CLng(xListTbl(0,0)) + 1
	End Select
	
	afGetPatternCd = True
	
End Function



Function afMakeWorkPatternDetailList()
'************************************************************************
'*  関数名          : Function afMakeWorkPatternDetailList
'*  機能概要        : パターン詳細リストワークの作成処理
'*  引数            : 無し
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 11.11.4  新規作成 by 吉村
'*                  : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*                  : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
Dim xValue
Dim xRecCnt
Dim xIdx
    
    afMakeWorkPatternDetailList = False
    
'エラー時も次のステップへ進む
On Error Resume Next
    
    'SQL文
    xStr = "INSERT INTO [WM_会計連携DLﾊﾟﾀｰﾝ詳細]"
    xStr = xStr & "([SESSIONID]"
    xStr = xStr & ",[作成日時]"
    xStr = xStr & ",[サーバー名]"
    xStr = xStr & ",[企業CD]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[項目CD]"
    xStr = xStr & ",[wk項目順]"
    xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
    xStr = xStr & ",[対象View項目名]"
    xStr = xStr & ",[項目型]"
    xStr = xStr & ",[固定出力内容]"
    xStr = xStr & ",[出力桁数]"
    xStr = xStr & ",[出力小数点桁数]"
    xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
    xStr = xStr & ",[変換区分]"
    xStr = xStr & ",[集計対象]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xStr = xStr & ",[固定出力区分]"
    xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
    xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[端数処理桁数]"
    xStr = xStr & ",[端数処理区分]"
    xStr = xStr & ",[ｿｰﾄ優先順]"
    xStr = xStr & ",[ｿｰﾄ方法]"
    xStr = xStr & ",[計算View項目名1]"
    xStr = xStr & ",[計算View項目名2]"
    xStr = xStr & ",[計算View項目名3]"
    xStr = xStr & ",[計算View項目名4]"
    xStr = xStr & ",[計算View項目名5]"
    xStr = xStr & ",[計算演算子1]"
    xStr = xStr & ",[計算演算子2]"
    xStr = xStr & ",[計算演算子3]"
    xStr = xStr & ",[計算演算子4]"
    xStr = xStr & ",[左括弧1]"
    xStr = xStr & ",[左括弧2]"
    xStr = xStr & ",[左括弧3]"
    xStr = xStr & ",[左括弧4]"
    xStr = xStr & ",[右括弧2]"
    xStr = xStr & ",[右括弧3]"
    xStr = xStr & ",[右括弧4]"
    xStr = xStr & ",[右括弧5]"
    xStr = xStr & ",[計算入力値1]"
    xStr = xStr & ",[計算入力値2]"
    xStr = xStr & ",[計算入力値3]"
    xStr = xStr & ",[計算入力値4]"
    xStr = xStr & ",[計算入力値5]"
    xStr = xStr & ",[計算式]"
    xStr = xStr & ",[文字列View項目名1]"
    xStr = xStr & ",[文字列View項目名2]"
    xStr = xStr & ",[文字列View項目名3]"
    xStr = xStr & ",[文字列View項目名4]"
    xStr = xStr & ",[文字列View項目名5]"
    xStr = xStr & ",[文字列入力値1]"
    xStr = xStr & ",[文字列入力値2]"
    xStr = xStr & ",[文字列入力値3]"
    xStr = xStr & ",[文字列入力値4]"
    xStr = xStr & ",[文字列入力値5]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ1]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ2]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ3]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ4]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ5]"
    xStr = xStr & ",[行番号開始番号]"
    xStr = xStr & ",[行番号加算ステップ]"
    xStr = xStr & ",[振込指定区分]"
    xStr = xStr & ")"
    xStr = xStr & "SELECT"
    xStr = xStr & " '" & apstrSessionId & "'"
    xStr = xStr & ",'" & apstrCreateDate & "'"
    xStr = xStr & ",'" & apstrServerName & "'"
    xStr = xStr & ",[M_会計連携DLﾊﾟﾀｰﾝ詳細].[企業CD]"
    xStr = xStr & ",[M_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[項目CD]"
    xStr = xStr & ",RANK() OVER (PARTITION BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] ORDER BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] DESC,[項目CD]) 項目順"
    xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
    xStr = xStr & ",[対象View項目名]"
    xStr = xStr & ",[M_会計連携DLﾊﾟﾀｰﾝ詳細].[項目型]"
    xStr = xStr & ",[固定出力内容]"
    xStr = xStr & ",[出力桁数]"
    xStr = xStr & ",[出力小数点桁数]"
    xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
    xStr = xStr & ",[変換区分]"
    xStr = xStr & ",[集計対象]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xStr = xStr & ",[固定出力区分]"
    xStr = xStr & ",CASE WHEN [M_DL項目設定].[項目型] = 2 THEN 1 ELSE 0 END AS [ﾌｫｰﾏｯﾄ対象]"
    xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[端数処理桁数]"
    xStr = xStr & ",[端数処理区分]"
    xStr = xStr & ",[ｿｰﾄ優先順]"
    xStr = xStr & ",[ｿｰﾄ方法]"
    xStr = xStr & ",[計算View項目名1]"
    xStr = xStr & ",[計算View項目名2]"
    xStr = xStr & ",[計算View項目名3]"
    xStr = xStr & ",[計算View項目名4]"
    xStr = xStr & ",[計算View項目名5]"
    xStr = xStr & ",[計算演算子1]"
    xStr = xStr & ",[計算演算子2]"
    xStr = xStr & ",[計算演算子3]"
    xStr = xStr & ",[計算演算子4]"
    xStr = xStr & ",[左括弧1]"
    xStr = xStr & ",[左括弧2]"
    xStr = xStr & ",[左括弧3]"
    xStr = xStr & ",[左括弧4]"
    xStr = xStr & ",[右括弧2]"
    xStr = xStr & ",[右括弧3]"
    xStr = xStr & ",[右括弧4]"
    xStr = xStr & ",[右括弧5]"
    xStr = xStr & ",[計算入力値1]"
    xStr = xStr & ",[計算入力値2]"
    xStr = xStr & ",[計算入力値3]"
    xStr = xStr & ",[計算入力値4]"
    xStr = xStr & ",[計算入力値5]"
    xStr = xStr & ",[計算式]"
    xStr = xStr & ",[文字列View項目名1]"
    xStr = xStr & ",[文字列View項目名2]"
    xStr = xStr & ",[文字列View項目名3]"
    xStr = xStr & ",[文字列View項目名4]"
    xStr = xStr & ",[文字列View項目名5]"
    xStr = xStr & ",[文字列入力値1]"
    xStr = xStr & ",[文字列入力値2]"
    xStr = xStr & ",[文字列入力値3]"
    xStr = xStr & ",[文字列入力値4]"
    xStr = xStr & ",[文字列入力値5]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ1]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ2]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ3]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ4]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ5]"
    xStr = xStr & ",[行番号開始番号]"
    xStr = xStr & ",[行番号加算ステップ]"
    xStr = xStr & ",[振込指定区分]"
    xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ詳細]"
    xStr = xStr & " LEFT JOIN [M_会計連携DLﾊﾟﾀｰﾝ]"
    xStr = xStr & " ON [M_会計連携DLﾊﾟﾀｰﾝ].[企業CD] = [M_会計連携DLﾊﾟﾀｰﾝ詳細].[企業CD]"
    xStr = xStr & " AND [M_会計連携DLﾊﾟﾀｰﾝ].[ﾊﾟﾀｰﾝCD] = [M_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & " LEFT JOIN [M_DL項目設定]"
    xStr = xStr & " ON [M_DL項目設定].[ﾃｰﾌﾞﾙ名] = [M_会計連携DLﾊﾟﾀｰﾝ].[対象Viewﾃｰﾌﾞﾙ名]"
    xStr = xStr & " AND [M_DL項目設定].[項目名] = [M_会計連携DLﾊﾟﾀｰﾝ詳細].[対象View項目名]"
    xStr = xStr & " WHERE [M_会計連携DLﾊﾟﾀｰﾝ詳細].[企業CD] = " & Request("hidKigyoCd")
    xStr = xStr & " AND [M_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
    Call asOutputDebugModeSqlLogTxt("afMakeWorkPatternDetailList(pattern_Control.asp)", xStr)
    
    'INSERT実行
    objConn.execute xStr, xRecCnt
    
    If err<>0 Then
        'DBエラー発生時
        apstrMessage = MSG_ERR001
        apstrDetail = "afUpdatePatternData(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
        Call asErrorLogTxt(apstrDetail)
        Exit Function
    End If
    afMakeWorkPatternDetailList = True
    
End Function

Function afUpdateWorkPatternDetailList()
'************************************************************************
'*	関数名			: Function afUpdateWorkPatternDetailList
'*	機能概要		: パターン詳細リストワークの更新処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ区分]、[固定出力区分]追加 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
Dim xSortOrder
Dim xHeadColName
Dim xViewColName
Dim xColType
Dim xColFixValue
Dim xConvertKbn
Dim xIsHeaderData
Dim xColFixType
Dim xRecCnt
Dim xColFormatTarget
Dim xHasuFlg
Dim xHasuKeta
Dim xHasuKbn
Dim xSortJun
Dim xSortKbn
Dim xGyoStartNum
Dim xGyoStep
Dim xIdx

	afUpdateWorkPatternDetailList = False
	
'エラー時も次のステップへ進む
On Error Resume Next
    
    If CLng(Request("hidPatternDetailListCnt")) > 0 Then
        For xIdx = 0 To CLng(Request("hidPatternDetailListCnt")) - 1
            
            If Request("hidMeisaiDeleted_" & xIdx) = "1" Then
                '削除する
                
                'SQL文
                xStr = "DELETE FROM [WM_会計連携DLﾊﾟﾀｰﾝ詳細]"
                xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
                xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
                xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"
                xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
                xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
                xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
                Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
                
                'DELETE実行
                objConn.execute xStr, xRecCnt
                
                If err<>0 Then
                    'DBエラー発生時
                    apstrMessage = MSG_ERR001
                    apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
                    Call asErrorLogTxt(apstrDetail)
                    Exit Function
                End If
            Else
                '更新する
                If IsNumeric(Request("txtOrder_" & xIdx)) Then
                    xSortOrder = Request("txtOrder_" & xIdx)
                Else
                    xSortOrder = 9999.99
                End If
                xHeadColName = cfCheckNullToDefault(Request("txtHeadColName_" & xIdx), "'" & Request("txtHeadColName_" & xIdx) & "'", "NULL")
                xColType = cfNullToZero(Request("selColType_" & xIdx))

                xConvertKbn = cfCheckNullToDefault(Request("selConvertKbn_" & xIdx), "'" & Request("selConvertKbn_" & xIdx) & "'", "NULL")
                xIsHeaderData = cfNullToDefault(Request("hidIsHeaderData_" & xIdx), 0)
                xColFixType = cfNullToDefault(Request("selColFixType_" & xIdx), cfNullToDefault(Request("hidColFixType_" & xIdx),"NULL"))
                xColFixValue = cfIIf(xColFixType = "NULL", "''", "'" & Request("txtColFixValue_" & xIdx) & "'")
                xHasuFlg = cfNullToDefault(Request("hidHasuDispKbn_" & xIdx),0)
                xHasuKeta = cfNullToDefault(Request("selHasuKetasu_" & xIdx),0)
                xHasuKbn = cfNullToDefault(Request("selHasuShoriKbn_" & xIdx),0)
                xSortJun = cfNullToZero(Request("txtSortJun_" & xIdx))
                xSortKbn = cfNullToZero(Request("selSortKbn_" & xIdx))
                xGyoStartNum = cfNullToDefault(Request("txtGyoStartNum_" & xIdx),"NULL")
                xGyoStep = cfNullToDefault(Request("txtGyoAddStep_" & xIdx),"NULL")
                'SQL文
                xStr = "UPDATE [WM_会計連携DLﾊﾟﾀｰﾝ詳細] SET"
                xStr = xStr & " [wk項目順] = " & xSortOrder
                xStr = xStr & ",[ﾍｯﾀﾞ項目名] = " & xHeadColName
                xStr = xStr & ",[項目型] = " & xColType
                xStr = xStr & ",[固定出力内容] = " & xColFixValue
                xStr = xStr & ",[出力桁数] = " & cfNullToZero(Request("txtColLength_" & xIdx))
                xStr = xStr & ",[出力小数点桁数] = " & cfNullToZero(Request("txtColScale_" & xIdx))
                xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ] = " & cfNullToZero(Request("selColFormat_" & xIdx))
                xStr = xStr & ",[変換区分] = " & xConvertKbn
                xStr = xStr & ",[集計対象] = " & cfNullToDefault(Request("chkIsSummary_" & xIdx), 0)
                xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分] = " & xIsHeaderData
                xStr = xStr & ",[固定出力区分] = " & xColFixType
                xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ] = " & xHasuFlg
                xStr = xStr & ",[端数処理桁数] = " & xHasuKeta
                xStr = xStr & ",[端数処理区分] = " & xHasuKbn
                xStr = xStr & ",[ｿｰﾄ優先順] = " & xSortJun
                xStr = xStr & ",[ｿｰﾄ方法] = " & xSortKbn
                xStr = xStr & ",[行番号開始番号] = " & xGyoStartNum
                xStr = xStr & ",[行番号加算ステップ] = " & xGyoStep
                xStr = xStr & ",[計算View項目名1] = '" & Request("hidCalcName1_" & xIdx) & "'"
                xStr = xStr & ",[計算View項目名2] = '" & Request("hidCalcName2_" & xIdx) & "'"
                xStr = xStr & ",[計算View項目名3] = '" & Request("hidCalcName3_" & xIdx) & "'"
                xStr = xStr & ",[計算View項目名4] = '" & Request("hidCalcName4_" & xIdx) & "'"
                xStr = xStr & ",[計算View項目名5] = '" & Request("hidCalcName5_" & xIdx) & "'"
                xStr = xStr & ",[計算演算子1] = " & cfNullToDefault(Request("hidOperater1_" & xIdx),NULL)
                xStr = xStr & ",[計算演算子2] = " & cfNullToDefault(Request("hidOperater2_" & xIdx),NULL)
                xStr = xStr & ",[計算演算子3] = " & cfNullToDefault(Request("hidOperater3_" & xIdx),NULL)
                xStr = xStr & ",[計算演算子4] = " & cfNullToDefault(Request("hidOperater4_" & xIdx),NULL)
                xStr = xStr & ",[左括弧1] = " & cfNullToDefault(Request("hidLeftKakko1_" & xIdx),NULL)
                xStr = xStr & ",[左括弧2] = " & cfNullToDefault(Request("hidLeftKakko2_" & xIdx),NULL)
                xStr = xStr & ",[左括弧3] = " & cfNullToDefault(Request("hidLeftKakko3_" & xIdx),NULL)
                xStr = xStr & ",[左括弧4] = " & cfNullToDefault(Request("hidLeftKakko4_" & xIdx),NULL)
                xStr = xStr & ",[右括弧2] = " & cfNullToDefault(Request("hidRightKakko2_" & xIdx),NULL)
                xStr = xStr & ",[右括弧3] = " & cfNullToDefault(Request("hidRightKakko3_" & xIdx),NULL)
                xStr = xStr & ",[右括弧4] = " & cfNullToDefault(Request("hidRightKakko4_" & xIdx),NULL)
                xStr = xStr & ",[右括弧5] = " & cfNullToDefault(Request("hidRightKakko5_" & xIdx),NULL)
                xStr = xStr & ",[計算入力値1] = " & cfNullToDefault(Request("hidCalcInput1_" & xIdx),NULL)
                xStr = xStr & ",[計算入力値2] = " & cfNullToDefault(Request("hidCalcInput2_" & xIdx),NULL)
                xStr = xStr & ",[計算入力値3] = " & cfNullToDefault(Request("hidCalcInput3_" & xIdx),NULL)
                xStr = xStr & ",[計算入力値4] = " & cfNullToDefault(Request("hidCalcInput4_" & xIdx),NULL)
                xStr = xStr & ",[計算入力値5] = " & cfNullToDefault(Request("hidCalcInput5_" & xIdx),NULL)
                xStr = xStr & ",[計算式] = '" & Request("hidFormula_" & xIdx) & "'"
                xStr = xStr & ",[文字列View項目名1] = '" & Request("hidStrName1_" & xIdx) & "'"
                xStr = xStr & ",[文字列View項目名2] = '" & Request("hidStrName2_" & xIdx) & "'"
                xStr = xStr & ",[文字列View項目名3] = '" & Request("hidStrName3_" & xIdx) & "'"
                xStr = xStr & ",[文字列View項目名4] = '" & Request("hidStrName4_" & xIdx) & "'"
                xStr = xStr & ",[文字列View項目名5] = '" & Request("hidStrName5_" & xIdx) & "'"
                xStr = xStr & ",[文字列入力値1] = '" & Request("hidStrInput1_" & xIdx) & "'"
                xStr = xStr & ",[文字列入力値2] = '" & Request("hidStrInput2_" & xIdx) & "'"
                xStr = xStr & ",[文字列入力値3] = '" & Request("hidStrInput3_" & xIdx) & "'"
                xStr = xStr & ",[文字列入力値4] = '" & Request("hidStrInput4_" & xIdx) & "'"
                xStr = xStr & ",[文字列入力値5] = '" & Request("hidStrInput5_" & xIdx) & "'"
                xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ1] = " & cfNullToDefault(Request("hidStrFormat1_" & xIdx),NULL)
                xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ2] = " & cfNullToDefault(Request("hidStrFormat2_" & xIdx),NULL)
                xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ3] = " & cfNullToDefault(Request("hidStrFormat3_" & xIdx),NULL)
                xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ4] = " & cfNullToDefault(Request("hidStrFormat4_" & xIdx),NULL)
                xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ5] = " & cfNullToDefault(Request("hidStrFormat5_" & xIdx),NULL)
                xStr = xStr & ",[振込指定区分] = " & cfNullToZero(Request("selFurikomiShiteiKbn_" & xIdx))
                xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
                xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
                xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"
                xStr = xStr & "   AND [企業CD] = " & Request("hidKigyoCd")
                xStr = xStr & "   AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
                xStr = xStr & "   AND [項目CD] = " & Request("hidColCd_" & xIdx)
                Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
                
                'UPDATE実行
                objConn.execute xStr, xRecCnt
                
                If err<>0 Then
                    'DBエラー発生時
                    apstrMessage = MSG_ERR001
                    apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
                    Call asErrorLogTxt(apstrDetail)
                    Exit Function
                End If
            End If
        Next
    End If
    
    If CLng(Request("hidAddCount")) > 0 Then
        For xIdx = 0 To CLng(Request("hidAddCount")) - 1
            xViewColName = Request("hidAddViewColName_" & xIdx)
            If Not(IsEmpty(xViewColName)) And Not(IsNull(xViewColName)) Then
                xColType = cfNullToZero(Request("hidAddColType_" & xIdx))

                xColFormatTarget = cfNullToZero(Request("hidAddFormatTarget_" & xIdx))
                xIsHeaderData = cfNullToDefault(Request("hidAddIsHeaderData_" & xIdx), 0)
                xColFixType = cfNullToDefault(Request("hidAddColFixType_" & xIdx),"NULL")
                xColFixValue = cfIIf(xColFixType="NULL", "''", "''")
                If IsNumeric(Request("txtAddOrder_" & xIdx)) Then
                    xSortOrder = Request("txtAddOrder_" & xIdx)
                Else
                    xSortOrder = 999
                End If
                
                'ステップ2での追加をINSERT(※大半の項目はステップ3で設定なので、大半の項目はデフォルト値でINSERT)
                'SQL文
                xStr = "INSERT INTO [WM_会計連携DLﾊﾟﾀｰﾝ詳細]"
                xStr = xStr & "([SESSIONID]"
                xStr = xStr & ",[作成日時]"
                xStr = xStr & ",[サーバー名]"
                xStr = xStr & ",[企業CD]"
                xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
                xStr = xStr & ",[項目CD]"
                xStr = xStr & ",[wk項目順]"
                xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
                xStr = xStr & ",[対象View項目名]"
                xStr = xStr & ",[項目型]"
                xStr = xStr & ",[固定出力内容]"
                xStr = xStr & ",[出力桁数]"
                xStr = xStr & ",[出力小数点桁数]"
                xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
                xStr = xStr & ",[変換区分]"
                xStr = xStr & ",[集計対象]"
                xStr = xStr & ",[ﾌｫｰﾏｯﾄ対象]"
                xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
                xStr = xStr & ",[固定出力区分]"
                xStr = xStr & ",[ｿｰﾄ優先順]"
                xStr = xStr & ",[ｿｰﾄ方法]"
                xStr = xStr & ")"
                xStr = xStr & "VALUES"
                xStr = xStr & "('" & apstrSessionId & "'"   '<SESSIONID, varchar(20),>
                xStr = xStr & ",'" & apstrCreateDate & "'"  '<作成日時, varchar(19),>
                xStr = xStr & ",'" & apstrServerName & "'"  '<サーバー名, varchar(20)>
                xStr = xStr & "," & Request("hidKigyoCd")   '<企業CD, numeric(8,0),>
                xStr = xStr & "," & Request("hidPatternCd") '<ﾊﾟﾀｰﾝCD, numeric(4,0),>
                xStr = xStr & "," & (-1 - xIdx)             '<項目CD, numeric(3,0),>
                xStr = xStr & "," & xSortOrder              '<wk項目順, numeric(6,2),>
                xStr = xStr & ",NULL"                       '<ﾍｯﾀﾞ項目名, varchar(30),>
                xStr = xStr & ",'" & xViewColName & "'"     '<対象View項目名, varchar(30),>
                xStr = xStr & "," & xColType                '<項目型, numeric(1,0),>
                xStr = xStr & "," & xColFixValue            '<固定出力内容, varchar(30),>
                xStr = xStr & ",0"                          '<出力桁数, numeric(4,0),>
                xStr = xStr & ",0"                          '<出力小数点桁数, numeric(1,0),>
                xStr = xStr & ",0"                          '<出力ﾌｫｰﾏｯﾄ, numeric(2,0),>
                xStr = xStr & ",NULL"                       '<変換区分, varchar(4),>
                xStr = xStr & ",0"                          '<集計対象, numeric(1,0),>
                xStr = xStr & "," & xColFormatTarget        '<ﾌｫｰﾏｯﾄ対象, numeric(1,0),>
                xStr = xStr & "," & xIsHeaderData           '<ﾍｯﾀﾞﾃﾞｰﾀ区分, numeric(1,0),>
                xStr = xStr & "," & xColFixType             '<固定出力区分, numeric(2,0),>
                xStr = xStr & ",0"                          '<ｿｰﾄ優先順, numeric(3,0),>
                xStr = xStr & ",0"                          '<ｿｰﾄ方法, numeric(1,0),>
                xStr = xStr & ")"
                Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
                
                'INSERT実行
                objConn.execute xStr, xRecCnt
                
                If err<>0 Then
                    'DBエラー発生時
                    apstrMessage = MSG_ERR001
                    apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
                    Call asErrorLogTxt(apstrDetail)
                    Exit Function
                End If
            End If
        Next
    End If
    
    'ソートする
    'SQL文
    xStr = "UPDATE [WM_会計連携DLﾊﾟﾀｰﾝ詳細] SET"
    xStr = xStr & " [項目CD] = TMP.項目順"
    xStr = xStr & ",[wk項目順] = TMP.ﾍｯﾀﾞ項目順"
    xStr = xStr & " FROM"
    xStr = xStr & " ("
    xStr = xStr & "SELECT"
    xStr = xStr & " RANK() OVER (PARTITION BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] ORDER BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] DESC,[wk項目順],[対象View項目名],[項目CD]) ﾍｯﾀﾞ項目順"
    xStr = xStr & ",RANK() OVER (ORDER BY [ﾍｯﾀﾞﾃﾞｰﾀ区分] DESC,[wk項目順],[対象View項目名],[項目CD]) 項目順"
    xStr = xStr & ",[SESSIONID]"
    xStr = xStr & ",[作成日時]"
    xStr = xStr & ",[企業CD]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[項目CD]"
    xStr = xStr & ",[wk項目順]"
    xStr = xStr & ",[サーバー名]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xStr = xStr & " FROM [WM_会計連携DLﾊﾟﾀｰﾝ詳細]"
    xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
    xStr = xStr & " AND [作成日時] = '" & apstrCreateDate & "'"
    xStr = xStr & " AND [サーバー名] = '" & apstrServerName & "'"
    xStr = xStr & " AND [企業CD] = " & Request("hidKigyoCd")
    xStr = xStr & " AND [ﾊﾟﾀｰﾝCD] = " & Request("hidPatternCd")
    xStr = xStr & ") AS TMP"
    xStr = xStr & " WHERE [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[SESSIONID] = TMP.[SESSIONID]"
    xStr = xStr & " AND [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[作成日時] = TMP.[作成日時]"
    xStr = xStr & " AND [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[企業CD] = TMP.[企業CD]"
    xStr = xStr & " AND [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾊﾟﾀｰﾝCD] = TMP.[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & " AND [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[項目CD] = TMP.[項目CD]"
    xStr = xStr & " AND [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[wk項目順] = TMP.[wk項目順]"
    xStr = xStr & " AND [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[サーバー名] = TMP.[サーバー名]"
    xStr = xStr & " AND [WM_会計連携DLﾊﾟﾀｰﾝ詳細].[ﾍｯﾀﾞﾃﾞｰﾀ区分] = TMP.[ﾍｯﾀﾞﾃﾞｰﾀ区分] "
    Call asOutputDebugModeSqlLogTxt("afUpdateWorkPatternDetailList(pattern_Control.asp)", xStr)
    
    'UPDATE実行
    objConn.execute xStr, xRecCnt
    
    If err<>0 Then
        'DBエラー発生時
        apstrMessage = MSG_ERR001
        apstrDetail = "afUpdateWorkPatternDetailList(pattern_Control.asp):" & err.Description & "【SQL】" & xStr
        Call asErrorLogTxt(apstrDetail)
        Exit Function
    End If
    
    afUpdateWorkPatternDetailList = True
    
End Function


Function afGetCaluculateItemNameList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*	関数名			: Function afGetCaluculateItemNameList
'*	機能概要		: 計算View項目リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vViewName：対象Viewﾃｰﾌﾞﾙ名(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetCaluculateItemNameList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " sys.columns.name AS 項目名"
	xSql = xSql & ",sys.columns.column_id AS ソート順"
	xSql = xSql & " FROM sys.columns"
	xSql = xSql & " LEFT JOIN sys.objects"
	xSql = xSql & " ON sys.objects.object_id = sys.columns.object_id"
	xSql = xSql & " WHERE sys.objects.name = ?"
	xSql = xSql & " AND sys.columns.system_type_id IN (56, 60, 106, 108)"
	xSql = xSql & " AND sys.columns.name IN ("
	xSql = xSql & "     SELECT MNT_DLﾊﾟﾀｰﾝ計算項目.View項目名"
	xSql = xSql & "     FROM MNT_DLﾊﾟﾀｰﾝ計算項目"
    If vViewName = "VS_会計連携売上データ" Then
        If afGetHihyojiFlg(Session("WK_ComCd")) = 0 Then
            xSql = xSql & "   WHERE MNT_DLﾊﾟﾀｰﾝ計算項目.View項目名  NOT IN (SELECT 項目名 FROM MNT_売上基本_支払明細2非表示項目 WITH (NOLOCK) "
            xSql = xSql & "                                                 WHERE ﾃｰﾌﾞﾙ名='VS_会計連携売上データ') )"
        ELSE
            xSql = xSql & " ) "
        End If
    ELSE
        xSql = xSql & " ) "
    End If
	Call xParameterList.AddVarchar(vViewName, 50)	'対象Viewﾃｰﾌﾞﾙ名:Varchar(50)
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT '" & P_CON_LABEL_INPUT & "' AS 項目名"
	xSql = xSql & ",99999 AS ソート順"
	xSql = xSql & " ORDER BY ソート順"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetCaluculateItemNameList(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetCaluculateItemNameList = True
	
End Function

Function afGetStringItemNameList(ByRef rListTbl(), ByRef rListCnt, ByVal vViewName)
'************************************************************************
'*	関数名			: Function afGetStringItemNameList
'*	機能概要		: 文字列View項目リストの取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*					: ByVal vViewName：対象Viewﾃｰﾌﾞﾙ名(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 21.6.25  No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'************************************************************************
	Dim xSql
	Dim xParameterList
	
	afGetStringItemNameList = False
	
	Set xParameterList = New ParameterList
	'SQL文
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " sys.columns.name AS 項目名"
	xSql = xSql & ",CASE WHEN M_DL項目設定.項目型 = 2 THEN 1 ELSE 0 END AS ﾌｫｰﾏｯﾄ対象"
	xSql = xSql & ",sys.columns.column_id AS ソート順"
	xSql = xSql & " FROM sys.columns"
	xSql = xSql & " LEFT JOIN sys.objects"
	xSql = xSql & " ON sys.objects.object_id = sys.columns.object_id"
	xSql = xSql & " LEFT JOIN M_DL項目設定"
	xSql = xSql & " ON sys.objects.name = M_DL項目設定.ﾃｰﾌﾞﾙ名"
	xSql = xSql & " AND sys.columns.name = M_DL項目設定.項目名"
	xSql = xSql & " WHERE sys.objects.name = ?"
	Call xParameterList.AddVarchar(vViewName, 50)	'対象Viewﾃｰﾌﾞﾙ名:Varchar(50)
	xSql = xSql & " AND NOT EXISTS ("
	xSql = xSql & "     SELECT *"
	xSql = xSql & "     FROM MNT_DLﾊﾟﾀｰﾝ文字列結合外項目"
	xSql = xSql & "		WHERE sys.columns.name = MNT_DLﾊﾟﾀｰﾝ文字列結合外項目.View項目名)"
    If vViewName = "VS_会計連携売上データ" Then
        If afGetHihyojiFlg(Session("WK_ComCd")) = 0 Then
            xSql = xSql & "   AND sys.columns.name  NOT IN (SELECT 項目名 FROM MNT_売上基本_支払明細2非表示項目 WITH (NOLOCK) "
            xSql = xSql & "                                               WHERE ﾃｰﾌﾞﾙ名='VS_会計連携売上データ') "
        End If
    End If
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT '" & P_CON_LABEL_SPACE & "' AS 項目名"
	xSql = xSql & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xSql = xSql & ",99998 AS ソート順"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT '" & P_CON_LABEL_INPUT & "' AS 項目名"
	xSql = xSql & ",0 AS ﾌｫｰﾏｯﾄ対象"
	xSql = xSql & ",99999 AS ソート順"
	xSql = xSql & " ORDER BY ソート順"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, rListCnt, rListTbl, "afGetStringItemNameList(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select
	Set xParameterList = Nothing
	
	afGetStringItemNameList = True
	
End Function


Function afUpdatePatternList()
'************************************************************************
'*	関数名			: Function afUpdatePatternList
'*	機能概要		: パターンワークリストの更新処理(ステップ3)
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 19.9.18  No.18_015 軽減税率対応(s-57) パターン名拡張 by 岩武
'************************************************************************
	Dim xIsSummary
	Dim xOutputTani
	Dim xRcdCount
	Dim xParameterList
	afUpdatePatternList = False

	xIsSummary = cfIIf(cfNullToZero(Request("rdoOutSummaryType")) >= 2, 1, 0)
	xOutputTani = cfIIf(cfNullToZero(Request("rdoOutSummaryType")) = 3, 1, 0)
		
	Set xParameterList = New ParameterList
	xStr = " UPDATE [WM_会計連携DLﾊﾟﾀｰﾝ] SET "
	xStr = xStr & " [ﾊﾟﾀｰﾝ名称] = ?"
	Call xParameterList.AddVarchar(Request("txtDLPatternName"),50)		'ﾊﾟﾀｰﾝ名称

	Select Case Request("rdoTargetUser")
	Case "0"
		xStr = xStr & ",[店舗CD] = 0"
		xStr = xStr & ",[特定ﾕｰｻﾞID] = ''"
	Case "1"
		xStr = xStr & ",[店舗CD] = ?"
		Call xParameterList.AddNumeric(Session("wk_BrcCD"),4,0)		'店舗CD
		xStr = xStr & ",[特定ﾕｰｻﾞID] = ''"
	Case Else
		xStr = xStr & ",[店舗CD] = ?"
		Call xParameterList.AddNumeric(Session("wk_BrcCD"),4,0)			'店舗CD
		xStr = xStr & ",[特定ﾕｰｻﾞID] = ?"
		Call xParameterList.AddVarchar(Session("LogonID"),8)				'特定ﾕｰｻﾞID
	End Select
	xStr = xStr & ",[伝票集計] = ?"
	xStr = xStr & ",[計上日集計] = ?"
	xStr = xStr & ",[出力形式] = ?"
	xStr = xStr & ",[圧縮形式] = ?"
	xStr = xStr & ",[ﾍｯﾀﾞ出力有無] = ?"
	xStr = xStr & ",[DL対象] = ?"
	xStr = xStr & ",[DLﾌｧｲﾙ名] = ?" 
	xStr = xStr & ",[説明] = ?"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & "   AND [作成日時] = ?"
	xStr = xStr & "   AND [サーバー名] = ?"
	Call xParameterList.AddNumeric(xIsSummary,1,0)	'伝票集計
	Call xParameterList.AddNumeric(xOutputTani,1,0)	'計上日集計
	Call xParameterList.AddNumeric(Request("rdoOutputType"),1,0)	'出力形式
	Call xParameterList.AddNumeric(cfNullToDefault(Request("rdoArchiveType"),3),1,0)		'圧縮形式
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkOutputHeader")),1,0)'ﾍｯﾀﾞ出力有無
	Call xParameterList.AddNumeric(Request("rdoTargetUser"),1,0)		'DL対象
	Call xParameterList.AddVarchar(Request("txtDLFileName"),100)		'DLﾌｧｲﾙ名
	Call xParameterList.AddVarchar(Request("txtManual"),100)		'説明
	Call xParameterList.AddVarchar(Session.SessionID,20)			'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)		'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)			'サーバー名	
	
    'UPDATE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afUpdatePatternList(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  

	afUpdatePatternList = True
End Function

Function afGetWorkOutputConfigList(ByRef rListTbl(), ByRef rListCnt)
'************************************************************************
'*	関数名			: Function afGetWorkOutputConfigList
'*	機能概要		: 定期出力設定の取得処理
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListCnt：検索結果レコード数(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************    

    Dim xParameterList
    
    afGetWorkOutputConfigList = False
    
    Set xParameterlist = New ParameterList
    
	xStr = " SELECT "
	xStr = xStr & " [出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象区分]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[出力対象終了日]"
	xStr = xStr & ",[抽出区分]"
	xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
	xStr = xStr & ",[ファイル作成区分]"
	xStr = xStr & " FROM WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定"
	xStr = xStr & " WHERE [SESSIONID] = ?"
	xStr = xStr & "   AND [作成日時] = ?"
	xStr = xStr & "   AND [サーバー名] = ?"
	Call xParameterList.AddVarchar(Session.SessionID,20)		'SESSIONID
	Call xParameterList.AddVarchar(Request("hidCreateDate"),19)	'作成日時	
	Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名	
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListCnt, rListTbl, "afGetWorkOutputConfigList(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListCnt = 0
	Case Else
		'SQL_SUCCESS
	End Select	    
	Set xParameterList = Nothing
    afGetWorkOutputConfigList = True
End Function

Function afDeletePatternInfoWorkData()
'************************************************************************
'*	関数名			: Function afDeletePatternInfoWorkData
'*	機能概要		: パターン詳細＆検索条件ワークテーブル事前削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
    Dim xIdx
    Dim xStrTbl(6)
    Dim xParameterList
    Dim xRcdCount

    afDeletePatternInfoWorkData = False
    
	Set xParameterList = New ParameterList

	xStrTbl(0) = " DELETE FROM WM_会計連携DLﾊﾟﾀｰﾝ				WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(1) = " DELETE FROM WM_会計連携DLﾊﾟﾀｰﾝ詳細			WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(2) = " DELETE FROM WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定	WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(3) = " DELETE FROM WS_会計連携DL抽出条件			WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(4) = " DELETE FROM WS_会計連携DL対象仕入先			WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(5) = " DELETE FROM WS_会計連携DL対象FC企業			WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	xStrTbl(6) = " DELETE FROM WS_会計連携DL対象店舗			WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名  
    
	For xIdx = 0 To UBound(xStrTbl,1)
		'DELETE実行
		If Not cfExecSql_Param(xStrTbl(xIdx), xParameterList, xRcdCount, "afDeletePatternInfoWorkData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If    
    Next

	Set xParameterList = Nothing
	
	afDeletePatternInfoWorkData = True

End Function

Function afInsertPatternInfoWorkData()
'************************************************************************
'*  関数名          : Function afInsertPatternInfoWorkData
'*  機能概要        : パターン情報のワークテーブル登録処理(マスタから)
'*  引数            : なし
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*                  : Rev 24.4.19 V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 阿部
'************************************************************************
    Dim xParameterList
    Dim xRcdCount

    afInsertPatternInfoWorkData = False
    
    Set xParameterList = New ParameterList
    
    apintPatternCd = Request("hidPatternCd")

    'WM_会計連携DLﾊﾟﾀｰﾝ登録
    xStr = "INSERT INTO [WM_会計連携DLﾊﾟﾀｰﾝ]"
    xStr = xStr & "([SESSIONID]"
    xStr = xStr & ",[作成日時]"
    xStr = xStr & ",[サーバー名]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[区分]"
    xStr = xStr & ",[機能区分]"
    xStr = xStr & ",[企業CD]"
    xStr = xStr & ",[店舗CD]"
    xStr = xStr & ",[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[出力形式]"
    xStr = xStr & ",[圧縮形式]"
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[DL対象]"
    xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
    xStr = xStr & ",[DLﾌｧｲﾙ名]"
    xStr = xStr & ",[説明]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
    xStr = xStr & ",[経費区分表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[仕入先表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[FC企業表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[店舗表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[会計ｿﾌﾄCD]"
    xStr = xStr & ",[DL前実行ｽﾄｱﾄﾞ名]"
    xStr = xStr & ",[対象期間制御区分]"
    xStr = xStr & ",[請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ]"
    xStr = xStr & ")"
    xStr = xStr & " SELECT "
    xStr = xStr & " ?"
    xStr = xStr & ",?"
    xStr = xStr & ",?"
    Call xParameterList.AddVarchar(apstrSessionId,20)   'SESSIONID
    Call xParameterList.AddVarchar(apstrCreateDate,19)  '作成日時
    Call xParameterList.AddVarchar(apstrServerName,20)  'サーバー名  
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[区分]"
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(Right(Session("PROCID"),1),1,0)  '機能区分
    xStr = xStr & ",?"
    Call xParameterList.AddNumeric(Session("wk_ComCD"),8,0)     '企業CD
    xStr = xStr & ",[店舗CD]"
    xStr = xStr & ",[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[出力形式]"
    xStr = xStr & ",[圧縮形式]"
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[DL対象]"
    xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
    xStr = xStr & ",[DLﾌｧｲﾙ名]"
    xStr = xStr & ",[説明]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
    xStr = xStr & ",[経費区分表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[仕入先表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[FC企業表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[店舗表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[会計ｿﾌﾄCD]"
    xStr = xStr & ",[DL前実行ｽﾄｱﾄﾞ名]"
    xStr = xStr & ",[対象期間制御区分]"
    xStr = xStr & ",[請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ]"
    xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ] WITH(NOLOCK)"
    xStr = xStr & " WHERE 企業CD = ?"
    xStr = xStr & " AND ﾊﾟﾀｰﾝCD = ?"

    Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)           'ﾛｸﾞｲﾝ企業CD
    Call xParameterList.AddNumeric(apintPatternCd,5,0)                  'ﾊﾟﾀｰﾝCD

    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
        apstrMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End If
    xParameterList.Clear()
  
    
	'WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定登録
	xStr = " INSERT INTO [WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[出力間隔区分]"
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象区分]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[出力対象終了日]"
	xStr = xStr & ",[ファイル出力先フォルダパス]"
	xStr = xStr & ",[ﾒｰﾙｱﾄﾞﾚｽ]"
	xStr = xStr & ",[抽出区分]"
	xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"		
	xStr = xStr & ",[ファイル作成区分]"
	xStr = xStr & ")"
	xStr = xStr & " SELECT "
 	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
	xStr = xStr & ",[出力間隔区分]"	
	xStr = xStr & ",[毎月出力日]"
	xStr = xStr & ",[出力時間]"
	xStr = xStr & ",[出力対象区分]"
	xStr = xStr & ",[出力対象開始日]"
	xStr = xStr & ",[出力対象終了日]"
	xStr = xStr & ",[ファイル出力先フォルダパス]"
	xStr = xStr & ",[ﾒｰﾙｱﾄﾞﾚｽ]"
	xStr = xStr & ",[抽出区分]"
	xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
	xStr = xStr & ",[ファイル作成区分]"
	xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ定期出力設定] WITH(NOLOCK)"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = ?"

	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)			'ﾛｸﾞｲﾝ企業CD
	Call xParameterList.AddNumeric(apintPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
	'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If

	xParameterList.Clear()
		
	'パターン検索条件設定
	'WS_DL_会計連携DL抽出条件登録
	xStr = " INSERT INTO [WS_会計連携DL抽出条件]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[対象企業CD]"
	xStr = xStr & ",[対象店舗CD]"
	xStr = xStr & ",[対象期間From]"
	xStr = xStr & ",[対象期間To]"
	xStr = xStr & ",[DLﾊﾟﾀｰﾝ企業CD]"
	xStr = xStr & ",[DLﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[経費区分]"
	xStr = xStr & ",[対象仕入先選択区分]"
	xStr = xStr & ",[対象FC企業選択区分]"
	xStr = xStr & ",[対象店舗選択区分]"
	xStr = xStr & ",[事業者区分]"
	xStr = xStr & ",[事業者登録番号有]"
	xStr = xStr & ",[事業者登録番号無]"
	xStr = xStr & ",[請求書システム承認済データ抽出]"
	xStr = xStr & ",[機能区分])"
	xStr = xStr & " SELECT "
 	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
	xStr = xStr & ",0"
	xStr = xStr & ",0"
	xStr = xStr & ",''"
	xStr = xStr & ",''"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(Session("wk_ComCd"),8,0)	'DLﾊﾟﾀｰﾝ企業CD
	Call xParameterList.AddNumeric(apintPatternCd,8,0)	'DLﾊﾟﾀｰﾝCD
	xStr = xStr & ",''"
	xStr = xStr & ",[経費区分]"
	xStr = xStr & ",[対象仕入先選択区分]"
	xStr = xStr & ",[対象FC企業選択区分]"
	xStr = xStr & ",[対象店舗選択区分]"
	xStr = xStr & ",[事業者区分]"
	xStr = xStr & ",[事業者登録番号有]"
	xStr = xStr & ",[事業者登録番号無]"
	xStr = xStr & ",[請求書システム承認済データ抽出]"
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(Right(Session("PROCID"),1),1,0)	'機能区分
	xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ抽出条件] WITH(NOLOCK)"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = ?"

	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)			'ﾛｸﾞｲﾝ企業CD
	Call xParameterList.AddNumeric(apintPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
	'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If

	xParameterList.Clear()		


	'WS_会計連携DL対象仕入先登録
	xStr = " INSERT INTO [WS_会計連携DL対象仕入先]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択仕入先CD])"
	xStr = xStr & " SELECT "
 	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ対象仕入先]"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = ?"

	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)			'ﾛｸﾞｲﾝ企業CD
	Call xParameterList.AddNumeric(apintPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
	'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If		

	xParameterList.Clear()
		
	'WS_会計連携DL対象FC企業
	xStr = " INSERT INTO [WS_会計連携DL対象FC企業]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択企業CD])"
	xStr = xStr & " SELECT "
 	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ対象FC企業]"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = ?"

	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)			'ﾛｸﾞｲﾝ企業CD
	Call xParameterList.AddNumeric(apintPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
	'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If		

	xParameterList.Clear()

	'WS_会計連携DL対象店舗登録
	xStr = " INSERT INTO [WS_会計連携DL対象店舗]"
	xStr = xStr & "([SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD])"
	xStr = xStr & " SELECT "
 	xStr = xStr & " ?"
	xStr = xStr & ",?"
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & " FROM [M_会計連携DLﾊﾟﾀｰﾝ対象店舗]"
	xStr = xStr & " WHERE 企業CD = ?"
	xStr = xStr & " AND ﾊﾟﾀｰﾝCD = ?"

	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)			'ﾛｸﾞｲﾝ企業CD
	Call xParameterList.AddNumeric(apintPatternCd,5,0)					'ﾊﾟﾀｰﾝCD
	'INSERT実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertPatternInfoWorkData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001		
		Set xParameterList = Nothing
		Exit Function
	End If		

	Set xParameterList = Nothing

	afInsertPatternInfoWorkData = True
End Function

Function afDeleteSearchConfig()
'************************************************************************
'*	関数名			: Function afDeleteSearchConfig
'*	機能概要		: パターン検索条件ワークテーブル事前削除
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	Dim xParameterList
	Dim xRcdCount
	Dim xIdx
	afDeleteSearchConfig = False

	Set xParameterList = New ParameterList    	
    xStr =" DELETE FROM WS_会計連携DL対象FC企業 WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeleteSearchConfig(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If	    
	
    xStr =" DELETE FROM WS_会計連携DL対象仕入先   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?" 
    
	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeleteSearchConfig(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If
    
    xStr =" DELETE FROM WS_会計連携DL対象店舗   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeleteSearchConfig(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If 

    xStr =" DELETE FROM WS_会計連携DL抽出条件   WHERE SESSIONID = ? AND 作成日時 = ? AND サーバー名 = ?"

	'DELETE実行
	If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afDeleteSearchConfig(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	End If 

	Set xParameterList = Nothing
	    
    afDeleteSearchConfig = True
    
End Function

Function afInsertWorkPatternSearchData()
'************************************************************************
'*	関数名			: Function afInsertWorkPatternSearchData
'*	機能概要		: 入力された検索条件のワークテーブル登録処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
    Dim xParameterList
    Dim xRcdCount
    Dim xIdx
    Dim xSelChiku
	Dim xTemp
	Dim xKigyoCdTbl()

	afInsertWorkPatternSearchData = False

	If Request("hidCreateDate") = Empty Then
		apstrCreateDate = cfSetDateTime()
	Else
		apstrCreateDate = Request("hidCreateDate")
	End If
	'ワークテーブル事前削除(検索条件)
	If Not(afDeleteSearchConfig) Then
		Exit Function
	End If

	'WS_会計連携DL抽出条件登録処理
	Set xParameterList = New ParameterList
	xStr = ""
	xStr = xStr & " INSERT INTO [WS_会計連携DL抽出条件] ("	
	xStr = xStr & " [SESSIONID]"
	xStr = xStr & ",[作成日時]"
	xStr = xStr & ",[サーバー名]"
	xStr = xStr & ",[DLﾊﾟﾀｰﾝ企業CD]"
	xStr = xStr & ",[DLﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[機能区分]"
	xStr = xStr & ",[DLﾌｧｲﾙ名]"
	xStr = xStr & ",[圧縮形式]"
	xStr = xStr & ",[経費区分]"
	xStr = xStr & ",[対象仕入先選択区分]"
	xStr = xStr & ",[対象FC企業選択区分]"
	xStr = xStr & ",[対象店舗選択区分]"
    xStr = xStr & ",[事業者区分]"
    xStr = xStr & ",[事業者登録番号有]"
    xStr = xStr & ",[事業者登録番号無]"
    xStr = xStr & ",[請求書システム承認済データ抽出]"
	xStr = xStr & ") VALUES ("
	xStr = xStr & " ?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)	'DLﾊﾟﾀｰﾝ企業CD
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(Request("hidPatternCd"),4,0)	'DLﾊﾟﾀｰﾝCD
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(Right(SESSION("PROCID"),1),1,0)	'機能区分
	xStr = xStr & ",?"
	Call xParameterList.AddVarchar(Request("txtDLFileName"),100)	'DLﾌｧｲﾙ名
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(Request("rdoArchiveType"),1,0)	'圧縮形式
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(cfNullToDefault(Request("rdoKeihiKbn"),9),1,0)	'経費区分
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkSelectShiiresaki_Reverse")),1,0)	'対象仕入先選択区分
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkSelectFcOwner_Reverse")),1,0)	'対象FC企業選択区分
	xStr = xStr & ",?"
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkSelectTenpo_Reverse")),1,0)	'対象店舗選択区分
    xStr = xStr & ",?"
	Call xParameterList.AddVarchar(Replace(Request("chkZigyosyaKbn")," ",""),5)	'事業者区分
    xStr = xStr & ",?"
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkZigyosyaTorokuNbAri")),1,0)	'事業者登録番号有
    xStr = xStr & ",?"
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkZigyosyaTorokuNbNashi")),1,0)	'事業者登録番号無
    xStr = xStr & ",?"
	Call xParameterList.AddNumeric(cfNullToZero(Request("chkSeikyusyoTyusyutsu")),1,0)	'請求書システム承認データ抽出
	xStr = xStr & ")"
	
    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkPatternSearchData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    Set xParameterList = Nothing  
	'WS_会計連携DL対象仕入先登録処理
	If Not(afInsertWorkShiiresakiSelect(Request("selShiireList"))) Then
		Exit Function
	End If 
	'WS_会計連携DL対象FC企業登録処理
	If Not(afInsertWorkFcOwnerSelect(Request("selFCList"))) Then
		Exit Function
	End If 
	'WS_会計連携DL対象店舗登録処理
	If Not(afInsertWorkTenpoSelect(Request("selTenpoList"))) Then
		Exit Function
	End If 			


	
	afInsertWorkPatternSearchData = True
	
End Function

Function afInsertWorkShiiresakiSelect(ByVal vList) 
'************************************************************************
'*	関数名			: Function afInsertWorkShiiresakiSelect
'*	機能概要		: WS_会計連携DL対象仕入先登録処理
'*	引数			: ByVal vList：リストデータ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	afInsertWorkShiiresakiSelect = False
	xTemp = Split(vList,",",-1,1)
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xTemp,1)
		If xTemp(0) <> "0" Then

			xStr = "INSERT INTO [WS_会計連携DL対象仕入先]("
			xStr = xStr & " [SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択仕入先CD]"
			xStr = xStr & ") VALUES ("
			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ")"
			Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
			Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
			Call xParameterList.AddNumeric(xTemp(xIdx),8,0)		'選択仕入先CD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiDaiBunruiSelect(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
			End If
			xParameterList.Clear()
		End If			
	Next	
	
	Set xParameterList = Nothing  	
	
	afInsertWorkShiiresakiSelect = True

End Function


Function afInsertWorkFcOwnerSelect(ByVal vList)
'************************************************************************
'*	関数名			: Function afInsertWorkShiiresakiSelect
'*	機能概要		: WS_会計連携DL対象FC企業登録処理
'*	引数			: ByVal vList：リストデータ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	Dim xRcdCount
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	afInsertWorkFcOwnerSelect = False
	xTemp = Split(vList,",",-1,1)
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xTemp,1)
		If xTemp(0) <> "0" Then

			xStr = "INSERT INTO [WS_会計連携DL対象FC企業]("
			xStr = xStr & " [SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ") VALUES ("
			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ")"
			Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
			Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
			Call xParameterList.AddNumeric(Right(xTemp(xIdx),8),8,0)		'選択企業CD
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiDaiBunruiSelect(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
			End If
			xParameterList.Clear()
		End If			
	Next	
	
	Set xParameterList = Nothing  	

	afInsertWorkFcOwnerSelect = True
End Function

Function afInsertWorkTenpoSelect(ByVal vList)
'************************************************************************
'*	関数名			: Function afInsertWorkShiiresakiSelect
'*	機能概要		: WS_会計連携DL対象店舗登録処理
'*	引数			: ByVal vList：リストデータ(IN)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************	
	Dim xRcdCount
	Dim xParameterList
	Dim xTemp
	Dim xIdx
	afInsertWorkTenpoSelect = False
	xTemp = Split(vList,",",-1,1)
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(xTemp,1)
		If xTemp(0) <> "0" Then

			xStr = "INSERT INTO [WS_会計連携DL対象店舗]("
			xStr = xStr & " [SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[選択企業CD]"
			xStr = xStr & ",[選択店舗CD]"
			xStr = xStr & ") SELECT"
			xStr = xStr & " ?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
			Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
			xStr = xStr & ",企業CD"
			xStr = xStr & ",店舗CD"
			xStr = xStr & " FROM ("
			xStr = xStr & cfGetSelectedTenpoSubQuery_Param(Cint(Right(Session("PROCID"),1)), Session("wk_ComCd"), Session("LogonID"), 9, apstrDefault_KitenDay, "0", vList, xParameterList)
			xStr = xStr & " ) AS WK_店舗"
			xStr = xStr & " WHERE 表示順 = ?"
			Call xParameterList.AddNumeric(xTemp(xIdx),8,0)		'店舗Index
			'INSERT実行
			If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afInsertWorkShokuzaiDaiBunruiSelect(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
				apstrMessage = MSG_ERR001
				Set xParameterList = Nothing
				Exit Function
			End If
			xParameterList.Clear()
		End If			
	Next	
	
	Set xParameterList = Nothing  	

	afInsertWorkTenpoSelect = True
End Function

Function afGetWorkSearchConfigList(ByRef rListTbl, ByRef rListFlg)
'************************************************************************
'*	関数名			: Function afGetWorkSearchConfigList
'*	機能概要		: 検索条件設定のワークリスト取得
'*	引数			: ByRef rListTbl：リストデータ(OUT)
'*					: ByRef rListFlg：検索結果存在フラグ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*					: Rev 24.4.19 V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 阿部
'************************************************************************

	Dim xParameterList

	afGetWorkSearchConfigList = False
	
	Set xParameterList = New ParameterList
	xStr = " SELECT "
	xStr = xStr & " [WS_会計連携DL抽出条件].[経費区分]"
	xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR(選択仕入先CD)),8) + ' '"
	xStr = xStr & "		FROM WS_会計連携DL対象仕入先"
	xStr = xStr & "		WHERE WS_会計連携DL対象仕入先.SESSIONID = WM_会計連携DLﾊﾟﾀｰﾝ.SESSIONID"
	xStr = xStr & "		AND WS_会計連携DL対象仕入先.作成日時 = WM_会計連携DLﾊﾟﾀｰﾝ.作成日時"
	xStr = xStr & "		AND WS_会計連携DL対象仕入先.サーバー名 = WM_会計連携DLﾊﾟﾀｰﾝ.サーバー名 FOR XML PATH(''))),' ', ',') AS 選択仕入先CD_CSV"
	'--- ｼﾞｰﾛｸﾞｵﾝ時、FCｻﾞｰ企業ﾘｽﾄ
	If Right(Session("PROCID"), 1) = "1" Then
		xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR(選択企業CD)) + ' '"
	Else
		xStr = xStr & ",REPLACE(RTRIM((SELECT RIGHT('00000000' + LTRIM(STR(企業CD)),8) + RIGHT('00000000' + LTRIM(STR(選択企業CD)),8) + ' '"
	End If
	xStr = xStr & "		FROM WS_会計連携DL対象FC企業"
	xStr = xStr & "		WHERE WS_会計連携DL対象FC企業.SESSIONID = WM_会計連携DLﾊﾟﾀｰﾝ.SESSIONID"
	xStr = xStr & "		AND WS_会計連携DL対象FC企業.作成日時 = WM_会計連携DLﾊﾟﾀｰﾝ.作成日時"
	xStr = xStr & "		AND WS_会計連携DL対象FC企業.サーバー名 = WM_会計連携DLﾊﾟﾀｰﾝ.サーバー名 FOR XML PATH(''))),' ', ',') AS 選択仕入先CD_CSV"
	xStr = xStr & ",REPLACE(RTRIM((SELECT LTRIM(STR(表示順)) + ' '"
	xStr = xStr & "		FROM WS_会計連携DL対象店舗"
	xStr = xStr & "		INNER JOIN"
	xStr = xStr & "		("
	xStr = xStr & cfGetTenpoSelectSqlSubQuery_Param(Right(Session("PROCID"),1), Session("wk_ComCd"), Session("LogonID"),xParameterList)
	xStr = xStr & "		) WK_店舗"
	xStr = xStr & "		ON WS_会計連携DL対象店舗.選択店舗CD = WK_店舗.店舗CD"
	xStr = xStr & "		WHERE WS_会計連携DL対象店舗.SESSIONID = WM_会計連携DLﾊﾟﾀｰﾝ.SESSIONID"
	xStr = xStr & "		AND WS_会計連携DL対象店舗.作成日時 = WM_会計連携DLﾊﾟﾀｰﾝ.作成日時"
	xStr = xStr & "		AND WS_会計連携DL対象店舗.サーバー名 = WM_会計連携DLﾊﾟﾀｰﾝ.サーバー名 FOR XML PATH(''))),' ', ',') AS 選択仕入先CD_CSV"
	xStr = xStr & ",[WS_会計連携DL抽出条件].[対象仕入先選択区分]"
	xStr = xStr & ",[WS_会計連携DL抽出条件].[対象FC企業選択区分]"
	xStr = xStr & ",[WS_会計連携DL抽出条件].[対象店舗選択区分]"
	xStr = xStr & ",[WS_会計連携DL抽出条件].[事業者区分]"
	xStr = xStr & ",[WS_会計連携DL抽出条件].[事業者登録番号有]"
	xStr = xStr & ",[WS_会計連携DL抽出条件].[事業者登録番号無]"
	xStr = xStr & ",[WS_会計連携DL抽出条件].[請求書システム承認済データ抽出]"
	xStr = xStr & " FROM WM_会計連携DLﾊﾟﾀｰﾝ"
	xStr = xStr & " LEFT JOIN WS_会計連携DL抽出条件"
	xStr = xStr & " ON [WS_会計連携DL抽出条件].[SESSIONID] = [WM_会計連携DLﾊﾟﾀｰﾝ].[SESSIONID]"
	xStr = xStr & " AND [WS_会計連携DL抽出条件].[作成日時] = [WM_会計連携DLﾊﾟﾀｰﾝ].[作成日時]"
	xStr = xStr & " AND [WS_会計連携DL抽出条件].[サーバー名] = [WM_会計連携DLﾊﾟﾀｰﾝ].[サーバー名]"
	
	xStr = xStr & " WHERE [WS_会計連携DL抽出条件].[SESSIONID] = ?"
	xStr = xStr & " AND [WS_会計連携DL抽出条件].[作成日時] = ?"
	xStr = xStr & " AND [WS_会計連携DL抽出条件].[サーバー名] = ?"
	Call xParameterList.AddVarchar(apstrSessionId,20)	'SESSIONID
	Call xParameterList.AddVarchar(apstrCreateDate,19)	'作成日時
	Call xParameterList.AddVarchar(apstrServerName,20)	'サーバー名 
	Select Case cfMkArraySearchData_Param(xStr, xParameterList, rListFlg, rListTbl, "afGetWorkSearchConfigList(pattern_Control.asp)",P_CON_LOG_NAME, apblnDegugMode)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		Erase rListTbl
		rListFlg = 0
	Case Else
		'SQL_SUCCESS
	End Select	 
	Set xParameterList = Nothing
	
	afGetWorkSearchConfigList = True	   	
End Function

Function afUpdateWorkOutputConfigList()
'************************************************************************
'*	関数名			: Function afUpdateWorkOutputConfigList
'*	機能概要		: 定期出力設定の更新処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************  
	Dim xRcdCount
	Dim xParameterList
	Dim xFilePath
	Dim xOutputTime

    afUpdateWorkOutputConfigList = False

	Set xParameterList = New ParameterList
	If Request("rdoDLOutput") = 1 Then
		If Request("rdoOutputSpan") = "4" Then
			xOutputTime = ""
		Else
			xOutputTime = Request("selOutputTime_H") & ":" & Request("selOutputTime_M")
		End If
		If apOutputConfigListFlg = 0 Then				
			'定期出力設定ワークデータが存在しない場合
			xStr = " INSERT INTO [WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定]"
			xStr = xStr & "([SESSIONID]"
			xStr = xStr & ",[作成日時]"
			xStr = xStr & ",[サーバー名]"
			xStr = xStr & ",[出力間隔区分]"
			xStr = xStr & ",[毎月出力日]"
			xStr = xStr & ",[出力時間]"
			xStr = xStr & ",[抽出区分]"
			xStr = xStr & ",[出力対象区分]"
			xStr = xStr & ",[出力対象開始日]"
			xStr = xStr & ",[出力対象終了日]"
			xStr = xStr & ",[ファイル出力先フォルダパス]"
			xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
			xStr = xStr & ",[ファイル作成区分]"
			xStr = xStr & ")VALUES "
			xStr = xStr & "(?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			Call xParameterList.AddVarchar(apstrSessionId,20)			'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時	
			Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
			Call xParameterList.AddNumeric(Request("rdoOutputSpan"),1,0)'出力間隔区分
			If cfNullToDefault(Request("selOutputSpan_Date"),"") = "" Or Request("rdoOutputSpan") <> "1" Then
				xStr = xStr & ",NULL"
			Else
				xStr = xStr & ",?"
				Call xParameterList.AddNumeric(Request("selOutputSpan_Date"),2,0)'毎月出力日			
			End If
			xStr = xStr & ",?"
			xStr = xStr & ",?" 
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ",?"
			xStr = xStr & ")"
			Call xParameterList.AddVarchar(xOutputTime,5)	'出力時間
			Call xParameterList.AddNumeric(Request("rdoChushutsuKbn"),1,0)'抽出区分
			Call xParameterList.AddNumeric(cfNullToDefault(Request("selMonth_From"),1),1,0)		'出力対象区分
			Call xParameterList.AddNumeric(cfNullToDefault(Request("selDay_From"),NULL),2,0)			'出力対象開始日
			Call xParameterList.AddNumeric(cfNullToDefault(Request("selDay_To"),NULL),2,0)			'出力対象終了日
			Call xParameterList.AddVarchar(Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\tsf230\" & Right("00000000" & Session("wk_ComCd"),8),100)			'ファイル出力先フォルダパス
			Call xParameterList.AddNumeric(Request("rdoEmptyFileKbn"),1,0)'空ファイル作成ﾌﾗｸﾞ
			Call xParameterList.AddNumeric(Request("rdoFileKbn"),1,0)'ファイル作成区分
			
		Else
			'定期出力設定ワークデータが存在する場合
			xStr = " UPDATE [WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定] SET"
			xStr = xStr & " [出力間隔区分] = ?"
			Call xParameterList.AddNumeric(Request("rdoOutputSpan"),1,0)'出力間隔区分
			If cfNullToDefault(Request("selOutputSpan_Date"),"") = "" Or Request("rdoOutputSpan") <> "1" Then
				xStr = xStr & ",[毎月出力日] = NULL"
			Else
				xStr = xStr & ",[毎月出力日] = ?"
				Call xParameterList.AddNumeric(Request("selOutputSpan_Date"),2,0)'毎月出力日			
			End If
			xStr = xStr & ",[出力時間] = ?"
			xStr = xStr & ",[出力対象区分] = ?"
			xStr = xStr & ",[出力対象開始日] = ?"
			xStr = xStr & ",[出力対象終了日] = ?"
			xStr = xStr & ",[抽出区分] = ?"
			xStr = xStr & ",[ファイル出力先フォルダパス] = ?"
			xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ] = ?"
			xStr = xStr & ",[ファイル作成区分] = ?"
			Call xParameterList.AddVarchar(xOutputTime,5)	'出力時間
			Call xParameterList.AddNumeric(cfNullToDefault(Request("selMonth_From"),1),1,0)		'出力対象区分
			Call xParameterList.AddNumeric(cfNullToDefault(Request("selDay_From"),NULL),2,0)			'出力対象開始日
			Call xParameterList.AddNumeric(cfNullToDefault(Request("selDay_To"),NULL),2,0)			'出力対象終了日
			Call xParameterList.AddNumeric(Request("rdoChushutsuKbn"),1,0)'抽出区分
			Call xParameterList.AddVarchar(Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\tsf230\" & Right("00000000" & Session("wk_ComCd"),8),100)			'ファイル出力先フォルダパス
			Call xParameterList.AddNumeric(Request("rdoEmptyFileKbn"),1,0)'空ファイル作成ﾌﾗｸﾞ
			Call xParameterList.AddNumeric(Request("rdoFileKbn"),1,0)'ファイル作成区分	

			xStr = xStr & " WHERE "
			xStr = xStr & " [SESSIONID] = ?"
			xStr = xStr & " AND [作成日時] = ?"
			xStr = xStr & " AND [サーバー名] = ?"
			Call xParameterList.AddVarchar(apstrSessionId,20)			'SESSIONID
			Call xParameterList.AddVarchar(apstrCreateDate,19)			'作成日時	
			Call xParameterList.AddVarchar(cfGetServerName(),20)		'サーバー名
		End If
		
		If Not cfExecSql_Param(xStr, xParameterList, xRcdCount, "afUpdateWorkOutputConfigList(pattern_vbs.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
			apstrMessage = MSG_ERR001		
			Set xParameterList = Nothing
			Exit Function
		End If			
	End If    

	
	afUpdateWorkOutputConfigList = True
End Function




Function afInsertPatternData(ByVal vPatternCd)
'************************************************************************
'*  関数名          : Function afInsertPatternData
'*  機能概要        : 各会計連携DLﾊﾟﾀｰﾝデータの追加処理
'*  引数            : ByVal vPatternCd：ﾊﾟﾀｰﾝCD(IN)
'*  戻り値          : True:正常時、False:異常時
'*  備考            :
'*  更新履歴        : Rev 11.11.4  新規作成 by 吉村
'*                  : Rev 12.4.6   [DL前実行ｽﾄｱﾄﾞ名]追加 by 田坂
'*                  : Rev 12.4.27  [ﾍｯﾀﾞﾃﾞｰﾀ有無区分]追加 by 吉村
'*                  : Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*                  : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'************************************************************************
Dim xIsSummary
Dim xOutputTani
Dim xRecCnt
Dim xIdx
Dim xCreateDate
Dim xParameterList

'エラー時も次のステップへ進む
On Error Resume Next
        
    afInsertPatternData = False
    
    xCreateDate = cfSetDateTime()


    Set xParameterList = New ParameterList
    'M_会計連携DLﾊﾟﾀｰﾝ
    xStr = "INSERT INTO [M_会計連携DLﾊﾟﾀｰﾝ]"
    xStr = xStr & "([企業CD]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[区分]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
    xStr = xStr & ",[出力形式]"
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[会計ｿﾌﾄCD]"
    xStr = xStr & ",[DLﾌｧｲﾙ名]"
    xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
    xStr = xStr & ",[伝票集計]"
    xStr = xStr & ",[計上日集計]"
    xStr = xStr & ",[DL前実行ｽﾄｱﾄﾞ名]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
    xStr = xStr & ",[圧縮形式]"
    xStr = xStr & ",[DL対象]"
    xStr = xStr & ",[店舗CD]"
    xStr = xStr & ",[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[説明]"
    xStr = xStr & ",[経費区分表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[仕入先表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[FC企業表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[店舗表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[機能区分]"
    xStr = xStr & ",[表示順]"
    xStr = xStr & ",[伝票ヘッダ出力位置区分]"
    xStr = xStr & ",[対象期間制御区分]"
    xStr = xStr & ",[請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[ﾕｰｻﾞID]"
    xStr = xStr & ",[更新日付])"
    xStr = xStr & "SELECT"
    xStr = xStr & " " & Session("WK_ComCd")
    xStr = xStr & "," & vPatternCd
    xStr = xStr & ",[区分]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝ名称]"
    xStr = xStr & ",[出力形式]"
    xStr = xStr & ",[ﾍｯﾀﾞ出力有無]"
    xStr = xStr & ",[会計ｿﾌﾄCD]"
    xStr = xStr & ",[DLﾌｧｲﾙ名]"
    xStr = xStr & ",[対象Viewﾃｰﾌﾞﾙ名]"
    xStr = xStr & ",[伝票集計]"
    xStr = xStr & ",[計上日集計]"
    xStr = xStr & ",[DL前実行ｽﾄｱﾄﾞ名]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ有無区分]"
    xStr = xStr & ",[圧縮形式]"
    xStr = xStr & ",[DL対象]"
    xStr = xStr & ",[店舗CD]"
    xStr = xStr & ",[特定ﾕｰｻﾞID]"
    xStr = xStr & ",[説明]"
    xStr = xStr & ",[経費区分表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[仕入先表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[FC企業表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[店舗表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[機能区分]"
    xStr = xStr & ",0"
    xStr = xStr & ",1"
    xStr = xStr & ",[対象期間制御区分]"
    xStr = xStr & ",[請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ]"
    xStr = xStr & ",'" & SESSION("LogonID") & "'"
    xStr = xStr & ",'" & xCreateDate & "'"
    xStr = xStr & " FROM"
    xStr = xStr & " [WM_会計連携DLﾊﾟﾀｰﾝ]"
    xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
    xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
    xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"
    
    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternSearchData(download_save_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
        apstrMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End If

    xParameterList.Clear()


    'M_会計連携DLﾊﾟﾀｰﾝ詳細
    xStr = "INSERT INTO [M_会計連携DLﾊﾟﾀｰﾝ詳細]"
    xStr = xStr & "("
    xStr = xStr & "[企業CD]"
    xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
    xStr = xStr & ",[項目CD]"
    xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
    xStr = xStr & ",[対象View項目名]"
    xStr = xStr & ",[項目型]"
    xStr = xStr & ",[固定出力内容]"
    xStr = xStr & ",[出力桁数]"
    xStr = xStr & ",[出力小数点桁数]"
    xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
    xStr = xStr & ",[変換区分]"
    xStr = xStr & ",[集計対象]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xStr = xStr & ",[固定出力区分]"
    xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[端数処理桁数]"
    xStr = xStr & ",[端数処理区分]"
    xStr = xStr & ",[ｿｰﾄ優先順]"
    xStr = xStr & ",[ｿｰﾄ方法]"
    xStr = xStr & ",[計算View項目名1]"
    xStr = xStr & ",[計算View項目名2]"
    xStr = xStr & ",[計算View項目名3]"
    xStr = xStr & ",[計算View項目名4]"
    xStr = xStr & ",[計算View項目名5]"
    xStr = xStr & ",[計算演算子1]"
    xStr = xStr & ",[計算演算子2]"
    xStr = xStr & ",[計算演算子3]"
    xStr = xStr & ",[計算演算子4]"
    xStr = xStr & ",[左括弧1]"
    xStr = xStr & ",[左括弧2]"
    xStr = xStr & ",[左括弧3]"
    xStr = xStr & ",[左括弧4]"
    xStr = xStr & ",[右括弧2]"
    xStr = xStr & ",[右括弧3]"
    xStr = xStr & ",[右括弧4]"
    xStr = xStr & ",[右括弧5]"
    xStr = xStr & ",[計算入力値1]"
    xStr = xStr & ",[計算入力値2]"
    xStr = xStr & ",[計算入力値3]"
    xStr = xStr & ",[計算入力値4]"
    xStr = xStr & ",[計算入力値5]"
    xStr = xStr & ",[計算式]"
    xStr = xStr & ",[文字列View項目名1]"
    xStr = xStr & ",[文字列View項目名2]"
    xStr = xStr & ",[文字列View項目名3]"
    xStr = xStr & ",[文字列View項目名4]"
    xStr = xStr & ",[文字列View項目名5]"
    xStr = xStr & ",[文字列入力値1]"
    xStr = xStr & ",[文字列入力値2]"
    xStr = xStr & ",[文字列入力値3]"
    xStr = xStr & ",[文字列入力値4]"
    xStr = xStr & ",[文字列入力値5]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ1]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ2]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ3]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ4]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ5]"
    xStr = xStr & ",[行番号開始番号]"
    xStr = xStr & ",[行番号加算ステップ]"
    xStr = xStr & ",[振込指定区分]"
    xStr = xStr & ",[ﾕｰｻﾞID]"
    xStr = xStr & ",[更新日付]"
    xStr = xStr & ")"
    xStr = xStr & "SELECT"
    xStr = xStr & " " & Session("WK_ComCd")
    xStr = xStr & "," & vPatternCd
    xStr = xStr & ",[項目CD]"
    xStr = xStr & ",[ﾍｯﾀﾞ項目名]"
    xStr = xStr & ",[対象View項目名]"
    xStr = xStr & ",[項目型]"
    xStr = xStr & ",[固定出力内容]"
    xStr = xStr & ",[出力桁数]"
    xStr = xStr & ",[出力小数点桁数]"
    xStr = xStr & ",[出力ﾌｫｰﾏｯﾄ]"
    xStr = xStr & ",[変換区分]"
    xStr = xStr & ",[集計対象]"
    xStr = xStr & ",[ﾍｯﾀﾞﾃﾞｰﾀ区分]"
    xStr = xStr & ",[固定出力区分]"
    xStr = xStr & ",[端数処理表示ﾌﾗｸﾞ]"
    xStr = xStr & ",[端数処理桁数]"
    xStr = xStr & ",[端数処理区分]"
    xStr = xStr & ",[ｿｰﾄ優先順]"
    xStr = xStr & ",[ｿｰﾄ方法]"
    xStr = xStr & ",[計算View項目名1]"
    xStr = xStr & ",[計算View項目名2]"
    xStr = xStr & ",[計算View項目名3]"
    xStr = xStr & ",[計算View項目名4]"
    xStr = xStr & ",[計算View項目名5]"
    xStr = xStr & ",[計算演算子1]"
    xStr = xStr & ",[計算演算子2]"
    xStr = xStr & ",[計算演算子3]"
    xStr = xStr & ",[計算演算子4]"
    xStr = xStr & ",[左括弧1]"
    xStr = xStr & ",[左括弧2]"
    xStr = xStr & ",[左括弧3]"
    xStr = xStr & ",[左括弧4]"
    xStr = xStr & ",[右括弧2]"
    xStr = xStr & ",[右括弧3]"
    xStr = xStr & ",[右括弧4]"
    xStr = xStr & ",[右括弧5]"
    xStr = xStr & ",[計算入力値1]"
    xStr = xStr & ",[計算入力値2]"
    xStr = xStr & ",[計算入力値3]"
    xStr = xStr & ",[計算入力値4]"
    xStr = xStr & ",[計算入力値5]"
    xStr = xStr & ",[計算式]"
    xStr = xStr & ",[文字列View項目名1]"
    xStr = xStr & ",[文字列View項目名2]"
    xStr = xStr & ",[文字列View項目名3]"
    xStr = xStr & ",[文字列View項目名4]"
    xStr = xStr & ",[文字列View項目名5]"
    xStr = xStr & ",[文字列入力値1]"
    xStr = xStr & ",[文字列入力値2]"
    xStr = xStr & ",[文字列入力値3]"
    xStr = xStr & ",[文字列入力値4]"
    xStr = xStr & ",[文字列入力値5]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ1]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ2]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ3]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ4]"
    xStr = xStr & ",[文字列ﾌｫｰﾏｯﾄ5]"
    xStr = xStr & ",[行番号開始番号]"
    xStr = xStr & ",[行番号加算ステップ]"
    xStr = xStr & ",[振込指定区分]"
    xStr = xStr & ",'" & SESSION("LogonID") & "'"
    xStr = xStr & ",'" & xCreateDate & "'"
    xStr = xStr & " FROM"
    xStr = xStr & " [WM_会計連携DLﾊﾟﾀｰﾝ詳細]"
    xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
    xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
    xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"

    'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternSearchData(download_save_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
        apstrMessage = MSG_ERR001
        Set xParameterList = Nothing
        Exit Function
    End If

	xParameterList.Clear()


	'M_会計連携DLﾊﾟﾀｰﾝ抽出条件
	xStr = "INSERT INTO [M_会計連携DLﾊﾟﾀｰﾝ抽出条件]"
	xStr = xStr & "("
	xStr = xStr & "[企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[経費区分]"
	xStr = xStr & ",[対象仕入先選択区分]"
	xStr = xStr & ",[対象FC企業選択区分]"
	xStr = xStr & ",[対象店舗選択区分]"
    xStr = xStr & ",[事業者区分]"
    xStr = xStr & ",[事業者登録番号有]"
    xStr = xStr & ",[事業者登録番号無]"
    xStr = xStr & ",[請求書システム承認済データ抽出]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & "SELECT "
	xStr = xStr & " " & Session("WK_ComCd")
	xStr = xStr & "," & vPatternCd
	xStr = xStr & ",[経費区分]"
	xStr = xStr & ",[対象仕入先選択区分]"
	xStr = xStr & ",[対象FC企業選択区分]"
	xStr = xStr & ",[対象店舗選択区分]"
    xStr = xStr & ",[事業者区分]"
    xStr = xStr & ",[事業者登録番号有]"
    xStr = xStr & ",[事業者登録番号無]"
    xStr = xStr & ",[請求書システム承認済データ抽出]"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & xCreateDate & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WS_会計連携DL抽出条件]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"

		'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternSearchData(download_save_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

	xParameterList.Clear()	

	If Request("rdoDLOutput") = "1" Then
		''M_会計連携DLﾊﾟﾀｰﾝ定期出力設定
		xStr = "INSERT INTO [M_会計連携DLﾊﾟﾀｰﾝ定期出力設定]"
		xStr = xStr & "("
		xStr = xStr & "[企業CD]"
		xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
		xStr = xStr & ",[出力間隔区分]"
		xStr = xStr & ",[毎月出力日]"
		xStr = xStr & ",[出力時間]"
		xStr = xStr & ",[抽出区分]"
		xStr = xStr & ",[出力対象区分]"
		xStr = xStr & ",[出力対象開始日]"
		xStr = xStr & ",[出力対象終了日]"
		xStr = xStr & ",[ファイル出力先フォルダパス]"
		xStr = xStr & ",[ﾒｰﾙｱﾄﾞﾚｽ]"
		xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
		xStr = xStr & ",[ファイル作成区分]"
		xStr = xStr & ",[ﾕｰｻﾞID]"
		xStr = xStr & ",[更新日付]"
		xStr = xStr & ")"
		xStr = xStr & "SELECT "
		xStr = xStr & " " & Session("WK_ComCd")
		xStr = xStr & "," & vPatternCd
		xStr = xStr & ",[出力間隔区分]"
		xStr = xStr & ",[毎月出力日]"
		xStr = xStr & ",[出力時間]"
		xStr = xStr & ",[抽出区分]"
		xStr = xStr & ",[出力対象区分]"
		xStr = xStr & ",[出力対象開始日]"
		xStr = xStr & ",[出力対象終了日]"
		xStr = xStr & ",[ファイル出力先フォルダパス]"
		xStr = xStr & ",[ﾒｰﾙｱﾄﾞﾚｽ]"
		xStr = xStr & ",[空ファイル作成ﾌﾗｸﾞ]"
		xStr = xStr & ",[ファイル作成区分]"
		xStr = xStr & ",'" & SESSION("LogonID") & "'"
		xStr = xStr & ",'" & xCreateDate & "'"
		xStr = xStr & " FROM"
		xStr = xStr & " [WM_会計連携DLﾊﾟﾀｰﾝ定期出力設定]"
		xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
		xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
		xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"

		'INSERT実行
		If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternSearchData(download_save_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
			apstrMessage = MSG_ERR001
			Set xParameterList = Nothing
			Exit Function
		End If

		xParameterList.Clear()	
	End If

	'M_会計連携DLﾊﾟﾀｰﾝ対象仕入先
	xStr = "INSERT INTO [M_会計連携DLﾊﾟﾀｰﾝ対象仕入先]"
	xStr = xStr & "("
	xStr = xStr & "[企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & "SELECT "
	xStr = xStr & " " & Session("WK_ComCd")
	xStr = xStr & "," & vPatternCd
	xStr = xStr & ",[選択仕入先CD]"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & xCreateDate & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WS_会計連携DL対象仕入先]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"	

	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternSearchData(download_save_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

	xParameterList.Clear()	

	'M_会計連携DLﾊﾟﾀｰﾝ対象FC企業
	xStr = "INSERT INTO [M_会計連携DLﾊﾟﾀｰﾝ対象FC企業]"
	xStr = xStr & "("
	xStr = xStr & "[企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & "SELECT "
	xStr = xStr & " " & Session("WK_ComCd")
	xStr = xStr & "," & vPatternCd
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & xCreateDate & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WS_会計連携DL対象FC企業]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"	

	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternSearchData(download_save_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

	xParameterList.Clear()	

	'M_会計連携DLﾊﾟﾀｰﾝ対象店舗
	xStr = "INSERT INTO [M_会計連携DLﾊﾟﾀｰﾝ対象店舗]"
	xStr = xStr & "("
	xStr = xStr & "[企業CD]"
	xStr = xStr & ",[ﾊﾟﾀｰﾝCD]"
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",[ﾕｰｻﾞID]"
	xStr = xStr & ",[更新日付]"
	xStr = xStr & ")"
	xStr = xStr & "SELECT "
	xStr = xStr & " " & Session("WK_ComCd")
	xStr = xStr & "," & vPatternCd
	xStr = xStr & ",[選択企業CD]"
	xStr = xStr & ",[選択店舗CD]"
	xStr = xStr & ",'" & SESSION("LogonID") & "'"
	xStr = xStr & ",'" & xCreateDate & "'"
	xStr = xStr & " FROM"
	xStr = xStr & " [WS_会計連携DL対象店舗]"
	xStr = xStr & " WHERE [SESSIONID] = '" & apstrSessionId & "'"
	xStr = xStr & "   AND [作成日時] = '" & apstrCreateDate & "'"
	xStr = xStr & "   AND [サーバー名] = '" & apstrServerName & "'"	

	'INSERT実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternSearchData(download_save_Ajax.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

	Set xParameterList = Nothing

	afInsertPatternData = True
		
End Function


Function afDeletePatternData()
'************************************************************************
'*	関数名			: Function afDeletePatternData
'*	機能概要		: 会計連携DLﾊﾟﾀｰﾝデータの削除処理
'*	引数			: 無し
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.11.4  新規作成 by 吉村
'*					: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
Dim xRecCnt
Dim xParameterList
		
	afDeletePatternData = False
	
'エラー時も次のステップへ進む
On Error Resume Next

    Set xParameterList = New ParameterList	
	'SQL文
	xStr = "DELETE FROM [M_会計連携DLﾊﾟﾀｰﾝ] WHERE [ﾊﾟﾀｰﾝCD] = ? AND [企業CD] = ?"
    Call xParameterList.AddNumeric(Request("hidPatternCd"),5,0)       'パターンCD
	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)       '企業CD	
	'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

	'SQL文
	xStr = "DELETE FROM [M_会計連携DLﾊﾟﾀｰﾝ詳細] WHERE [ﾊﾟﾀｰﾝCD] = ? AND [企業CD] = ?"
	
	'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If


    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ抽出条件 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"

    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If

	xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ定期出力設定 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
     
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    
    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ対象仕入先 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
 
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ対象FC企業 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
   
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If
    
    xStr = " DELETE FROM M_会計連携DLﾊﾟﾀｰﾝ対象店舗 WHERE ﾊﾟﾀｰﾝCD = ? AND 企業CD = ?"
     
    'DELETE実行
    If Not cfExecSql_Param(xStr, xParameterList, xRecCnt, "afDeletePatternData(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode) Then
		apstrMessage = MSG_ERR001
	    Set xParameterList = Nothing
	    Exit Function
    End If


    Set xParameterList = Nothing  
	
	afDeletePatternData = True
	
End Function

Function afGetControlFlg()
'************************************************************************
'*  関数名      : Sub afGetControlFlg()
'*  機能概要    : 選択DLパターンの画面制御ﾌﾗｸﾞを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.6.18 新規作成 by 末永
'*              : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************
	Dim xSql 
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()

	afGetControlFlg = False
	
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 経費区分表示ﾌﾗｸﾞ"
	xSql = xSql & ",仕入先表示ﾌﾗｸﾞ"
	xSql = xSql & ",FC企業表示ﾌﾗｸﾞ"
	xSql = xSql & ",店舗表示ﾌﾗｸﾞ"
    xSql = xSql & ",請求書ｼｽﾃﾑ承認済ﾃﾞｰﾀ抽出表示ﾌﾗｸﾞ"
	xSql = xSql & " FROM M_会計連携DLﾊﾟﾀｰﾝ"
	xSql = xSql & " WHERE 企業CD = ?"
	xSql = xSql & " AND ﾊﾟﾀｰﾝCD = ?"
	Call xParameterList.AddNumeric(Request("hidKigyoCd"),8,0)   '企業CD
	Call xParameterList.AddNumeric(Request("hidPatternCd"),4,0)	'ﾊﾟﾀｰﾝCD
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetControlFlg(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
	Case SQL_NG
		Set xParameterList = Nothing
		Exit Function
	Case SQL_DATA_NONE
		apintKeihiKbnFlg = 0
		apintShiiresakiFlg = 0 
		apintFcOwnerFlg = 0
		apintTenpoFlg = 0
        apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg = 0
	Case Else
		'SQL_SUCCESS
		apintKeihiKbnFlg = xTempTbl(0,0)
		apintShiiresakiFlg = xTempTbl(1,0)
		apintFcOwnerFlg = xTempTbl(2,0)
		apintTenpoFlg = xTempTbl(3,0)
        apintSeikyusyoSystemSyoninzumiDataTyusyutsuHyoziFlg = xTempTbl(4,0)
	End Select
	
	Set xParameterList = Nothing
	

	afGetControlFlg = True

End Function

Function afGetModuleUserKigyo()
'************************************************************************
'*  関数名      : Function afGetModuleUserKigyo
'*  機能概要    : M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ、M_ﾒﾆｭｰ管理、M_ユーザより必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xLogonKigyoCd
    'パラメータ取得
    xLogonKigyoCd		= Session("wk_ComCd")
    
    afGetModuleUserKigyo = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) FROM [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ] WITH(NOLOCK) " 
    xSql = xSql & "   LEFT JOIN [M_ﾒﾆｭｰ管理] WITH(NOLOCK) "
    xSql = xSql & "     ON [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ﾒﾆｭｰ番号] = [M_ﾒﾆｭｰ管理].[ﾒﾆｭｰ番号] "
    xSql = xSql & "   LEFT JOIN [M_ユーザ] WITH(NOLOCK) "
    xSql = xSql & "     ON [M_ﾒﾆｭｰ管理].[企業CD] = [M_ユーザ].[企業CD] "
    xSql = xSql & "     AND [M_ﾒﾆｭｰ管理].[ﾕｰｻﾞID] = [M_ユーザ].[ﾕｰｻﾞID] "           
    xSql = xSql & "   WHERE [M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ].[ｼｽﾃﾑID] = " & P_CON_SEIKYUSYSTEMMODULE 
    xSql = xSql & "     AND [M_ﾒﾆｭｰ管理].[企業CD] = ? "
    xSql = xSql & "     AND [M_ユーザ].[利用者区分] IN (3,4) "
    Call xParameterList.AddNumeric(xLogonKigyoCd,8,0)   '企業CD
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apModuleUserKigyo_Setting, "afGetModuleUserKigyo(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
		Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetModuleUserKigyo = True
    
End Function

Function afGetShoninRoute()
'************************************************************************
'*  関数名      : Function afGetShoninRoute
'*  機能概要    : M_承認ﾙｰﾄ データ存在チェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.4.19  V2A9-981 会計連携ダウンロード 承認済み請求データの抽出（s-1287） by 鶴丸
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetShoninRoute = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) FROM " & LINK_SERVER_SEIKYU & "[M_承認ﾙｰﾄ] WITH(NOLOCK)"             
    xSql = xSql & " WHERE [M_承認ﾙｰﾄ].[階層1CD] = ? "
    xSql = xSql & "   AND [M_承認ﾙｰﾄ].[利用者区分] = 3 "
    Call xParameterList.AddNumeric(Session("wk_ComCd"),8,0)   '企業CD  
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, apSyoninRoute_Setting, "afGetShoninRoute(pattern_Control.asp)", P_CON_LOG_NAME, apblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case Else
        'SQL_NG
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShoninRoute = True
    
End Function  

Function afCompareToDisabled(vValue1, vValue2)
'************************************************************************
'*  関数名      : Function cfCompareToChecked
'*  機能概要    : 二つの値を比較して"disabled"または""を返却する
'*              : ラジオボタン、チェックボックス用です
'*  引数        : vValue1:値1
'*              : vValue2:値2
'*  戻り値      : "checked"または""
'*  備考        :
'*	更新履歴	: Rev 15.6.18 定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'************************************************************************
	afCompareToDisabled = cfIIf(CStr(vValue1) = CStr(vValue2), "disabled", "")
End Function

Function afZenginDisabled(vViewName)
'************************************************************************
'*  関数名      : Function cfCompareToChecked
'*  機能概要    : 二つの値を比較して"disabled"または""を返却する
'*              : ラジオボタン、チェックボックス用です
'*  引数        : vViewName:対象Viewﾃｰﾌﾞﾙ名
'*  戻り値      : "disabled"または""
'*  備考        :
'*	更新履歴	: Rev 22.5.26  V2A9-300 新規作成 by 川上
'************************************************************************
	afZenginDisabled = cfIIf( InStr(CStr(vViewName),"全銀") > 0, "disabled", "")
End Function
%>
