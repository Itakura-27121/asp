<!-- Rev 20.7.31 sql_controler.asp -->
<%
'************************************************************************
'*  ファイル名  : sql_controler.asp
'*  機能概要    : SQL構築用クラス
'*  備考        :
'*  更新履歴    : Rev 13.9.26  パラメータ化クエリ導入用に新規作成 by 吉村
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 17.6.8   【保守対応】アクセスランキング順でのDL時に発生するエラーを修正 by 末永
'*              : Rev 17.8.31  【保守対応】ランキングの表示順を修正 by 鈴木
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
Response.Charset = "Shift_JIS"

Class SqlControler
'************************************************************************
'*  クラス名    : Class SqlControler
'*  機能概要    : ＳＱＬ構築用クラス
'*  備考        : 
'*  更新履歴    : Rev 13.9.26  パラメータ化クエリ導入用に新規作成 by 吉村
'************************************************************************
	'SqlControlInfo
	Private m_SqlControlInfo
	
	'************************************************************************
	'*  関数名      : Sub Class_Initialize
	'*  機能概要    : 初期化用に必須
	'************************************************************************
	Sub Class_Initialize()
		Set m_SqlControlInfo = New SqlControlInfo
	End Sub
	'************************************************************************
	'*  関数名      : Sub Class_Terminate
	'*  機能概要    : 後処理用に必須
	'************************************************************************
	Sub Class_Terminate()
		Set m_SqlControlInfo = Nothing
	End Sub
	
	
	'************************************************************************
	'*  関数名      : Public Sub MakeSql
	'*  機能概要    : SQLの構築処理
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrOrderTarget  : 表示順(IN)
	'*              : ByVal vstrOrderKubun   : 表示順(IN)
	'*              : ByVal vstrSearchTarget : 検索対象(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*              : ByVal vIdx             : Insert回数Index値(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Public Sub MakeSql( _
				  ByVal vintMeisaiKubun _
				, ByVal vstrOrderTarget _
				, ByVal vstrOrderKubun _
				, ByVal vstrSearchTarget _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				, ByVal vIdx _
				)
		Dim xAscDesc
		If vstrOrderKubun = "1" Then
			xAscDesc = "ASC"
		Else
			xAscDesc = "DESC"
		End If
		If m_SqlControlInfo.Enable_ForDisplay() Then
			Call MakeSql_Insert_ForDisplay(vintMeisaiKubun, vstrSearchTarget, vstrSessionId, vstrWorkDateTime, vlngShiiresakiCd, vstrKaikeiTanni, vstrGroupCd, vIdx)
			Call MakeSql_SelectCount_ForDisplay(vintMeisaiKubun, vstrSearchTarget, vstrSessionId, vstrWorkDateTime, vlngShiiresakiCd, vstrKaikeiTanni, vstrGroupCd)
			Call MakeSql_Common_ForDisplay1(vintMeisaiKubun, vstrSearchTarget, vstrSessionId, vstrWorkDateTime, vlngShiiresakiCd, vstrKaikeiTanni, vstrGroupCd)
		End If
		
		If m_SqlControlInfo.Enable_ForDownload() Then
			Call MakeSql_Insert_ForDownload(vintMeisaiKubun, vstrSearchTarget, vstrSessionId, vstrWorkDateTime, vlngShiiresakiCd, vstrKaikeiTanni, vstrGroupCd, vIdx)
		End If
		
		'（共通部）画面入力された検索条件を元にWHERE句を作成する
		Call asCreateSQL_Where_AllJyoken(vIdx, vstrSessionId, vstrWorkDateTime, m_SqlControlInfo)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql(sql_controler.asp):5(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
		
		If m_SqlControlInfo.Enable_ForDisplay() Then
			Call MakeSql_Common_ForDisplay2(vintMeisaiKubun, vstrSearchTarget, vstrSessionId, vstrWorkDateTime, vlngShiiresakiCd, vstrKaikeiTanni, vstrGroupCd)
			Call MakeSql_UpdateOrder_ForDisplay(vintMeisaiKubun, vstrOrderTarget, xAscDesc, vstrSessionId, vstrWorkDateTime, vlngShiiresakiCd, vstrKaikeiTanni, vstrGroupCd)
		End If
		
		If m_SqlControlInfo.Enable_ForDownload() Then
			Call MakeSql_UpdateOrder_ForDownload(vintMeisaiKubun, vstrOrderTarget, xAscDesc, vstrSessionId, vstrWorkDateTime, vlngShiiresakiCd, vstrKaikeiTanni, vstrGroupCd)
		End If
	End Sub
	
	'************************************************************************
	'*  関数名      : Private Sub MakeSql_Insert_ForDisplay
	'*  機能概要    : SQLの構築処理（画面表示向けワークデータ登録用）
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrSearchTarget : 検索対象(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*              : ByVal vIdx             : Insert回数Index値(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Private Sub MakeSql_Insert_ForDisplay( _
				  ByVal vintMeisaiKubun _
				, ByVal vstrSearchTarget _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				, ByVal vIdx _
				)
		Dim xSql
		On Error Resume Next
		
		'INSERT(ForDisplay)のSQL作成
		xSql = ""
		xSql = xSql & "INSERT INTO WM_DFS検索結果 "
		xSql = xSql & "( SESSIONID"
		xSql = xSql & ", 作成日時"
		xSql = xSql & ", JIコード"
		xSql = xSql & ", 自社商品コード"
		xSql = xSql & ", JANコード"
		xSql = xSql & ", メーカー商品コード"
		xSql = xSql & ", JANメーカーコード"
		xSql = xSql & ", メーカーコード"
		xSql = xSql & ", カテゴリーコード_大"
		xSql = xSql & ", カテゴリーコード_中"
		xSql = xSql & ", カテゴリーコード_小"
		xSql = xSql & ", 会計単位"
		xSql = xSql & ", グループコード"
		xSql = xSql & ", 件数"
		xSql = xSql & ", 検索条件_コード指定"
		xSql = xSql & ") "
		xSql = xSql & "SELECT TOP " & (P_CON_MAX_MEISAI_COUNT + 1) '← 表示可能最大件数+1のみ登録処理を行う(件数が多い場合の高速化のため)
		Select Case vintMeisaiKubun
			Case P_CON_MEISAI_KUBUN_SHOHIN
				xSql = xSql & "  ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", TBL_検索対象.JIコード"
				xSql = xSql & ", IsNull(UM_K商品マスタ基本属性部.国分商品コード, '') AS 自社商品コード"
				xSql = xSql & ", IsNull(UM_K商品マスタ基本属性部.JANコード, M_DFS商品情報_基本.共通商品コード) AS 共通商品コード"
				xSql = xSql & ", TBL_検索対象.メーカープライベートコード"
				xSql = xSql & ", TBL_検索対象.JANメーカーコード"
				xSql = xSql & ", TBL_検索対象.メーカーコード"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_大]"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_中]"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_小]"
				xSql = xSql & ", ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", 0"
				xSql = xSql & ", ?"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrGroupCd, 3)			'グループコード:Varchar(3)
				Call m_SqlControlInfo.AddNumeric(True, False, False, False, False, vIdx, 1, 0)				'検索条件_コード指定:Numeric(1,0)
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & "  ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", TBL_検索対象.JANメーカーコード"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", COUNT(JIコード)"
				xSql = xSql & ", 0"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrGroupCd, 3)			'グループコード:Varchar(3)
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & "  ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", TBL_検索対象.メーカーコード"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", COUNT(JIコード)"
				xSql = xSql & ", 0"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrGroupCd, 3)			'グループコード:Varchar(3)
			Case P_CON_MEISAI_KUBUN_CATEGORY
				xSql = xSql & "  ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", ''"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_大]"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_中]"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_小]"
				xSql = xSql & ", ?"
				xSql = xSql & ", ?"
				xSql = xSql & ", COUNT(JIコード)"
				xSql = xSql & ", 0"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrGroupCd, 3)			'グループコード:Varchar(3)
		End Select
		
		If SESSION("PROCID") = P_CON_PGID Then
			xSql = xSql & " FROM M_DFS商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
		Else
			xSql = xSql & " FROM M_DFS_U商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
		End If
		If vintMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
			'国分情報のJOIN(優先度-高)
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK)"
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = ?"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = ?"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = TBL_検索対象.JIコード"
			Call m_SqlControlInfo.AddNumeric(True, False, False, False, False, Session("wk_ComCd"), 8, 0)	'仕入先CD:Numeric(8, 0)
			Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrGroupCd, 3)				'グループコード:Varchar(3)
			'JII情報のJOIN(優先度-低)
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_DFS商品情報_基本 WITH(NOLOCK)"
			xSql = xSql & "    ON TBL_検索対象.JIコード = M_DFS商品情報_基本.JIコード"
		End If
		
		If SESSION("PROCID") = P_CON_PGID Then
			xSql = xSql & " WHERE "
		Else
			xSql = xSql & " WHERE TBL_検索対象.グループコード = ?"
			Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrGroupCd, 3)		'グループコード:Varchar(3)
			xSql = xSql & "   AND "
		End If
		Select Case vintMeisaiKubun
			Case P_CON_MEISAI_KUBUN_SHOHIN
				xSql = xSql & " NOT EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM WM_DFS検索結果"
				xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  <> ''"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  = TBL_検索対象.JIコード"
                xSql = xSql & "    AND WM_DFS検索結果.検索条件_コード指定 = ?"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
                Call m_SqlControlInfo.AddNumeric(True, False, False, False, False, vIdx, 1, 0)				'検索条件_コード指定:Numeric(1, 0)
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & " NOT EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM WM_DFS検索結果"
				xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "    AND WM_DFS検索結果.JANメーカーコード <> ''"
				xSql = xSql & "    AND WM_DFS検索結果.JANメーカーコード = TBL_検索対象.JANメーカーコード"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & " NOT EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM WM_DFS検索結果"
				xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "    AND WM_DFS検索結果.メーカーコード <> ''"
				xSql = xSql & "    AND WM_DFS検索結果.メーカーコード = TBL_検索対象.メーカーコード"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
			Case P_CON_MEISAI_KUBUN_CATEGORY
				xSql = xSql & " NOT EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM WM_DFS検索結果"
				xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_大 = TBL_検索対象.カテゴリーコード_大"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_中 = TBL_検索対象.カテゴリーコード_中"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_小 = TBL_検索対象.カテゴリーコード_小"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(True, False, False, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
		End Select
		Call m_SqlControlInfo.AddSql(True, False, False, False, False, xSql)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql_Insert_ForDisplay(sql_controler.asp):(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
		
	End Sub
	
	'************************************************************************
	'*  関数名      : Private Sub MakeSql_SelectCount_ForDisplay
	'*  機能概要    : SQLの構築処理（画面表示向け表示可能明細数オーバーチェック用）
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrSearchTarget : 検索対象(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Private Sub MakeSql_SelectCount_ForDisplay( _
				  ByVal vintMeisaiKubun _
				, ByVal vstrSearchTarget _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				)
		Dim xSql
		On Error Resume Next
		
		'SELECT COUNT(*)のSQL作成
		xSql = ""
		If vintMeisaiKubun = P_CON_MEISAI_KUBUN_SHOHIN Then
			xSql = xSql & "SELECT COUNT(*) "
		Else
			xSql = xSql & "SELECT COUNT(*) FROM (SELECT COUNT(*) AS 件数 "
		End If
		If SESSION("PROCID") = P_CON_PGID Then
			xSql = xSql & " FROM M_DFS商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
			xSql = xSql & " WHERE 1 = 1"
		Else
			xSql = xSql & " FROM M_DFS_U商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
			xSql = xSql & " WHERE TBL_検索対象.グループコード = ?"
			Call m_SqlControlInfo.AddVarchar(False, True, False, False, False, vstrGroupCd, 3)		'グループコード:Varchar(3)
		End If
		Call m_SqlControlInfo.AddSql(False, True, False, False, False, xSql)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql_SelectCount_ForDisplay(sql_controler.asp):2(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
		
	End Sub
	
	'************************************************************************
	'*  関数名      : Private Sub MakeSql_Common_ForDisplay1
	'*  機能概要    : SQLの構築処理（画面表示向け）
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrSearchTarget : 検索対象(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Private Sub MakeSql_Common_ForDisplay1( _
				  ByVal vintMeisaiKubun _
				, ByVal vstrSearchTarget _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				)
		Dim xSql
		On Error Resume Next
		'条件句共通部分のSQL作成
		xSql = ""
		Select Case vintMeisaiKubun
			Case P_CON_MEISAI_KUBUN_SHOHIN
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & " AND IsNull(TBL_検索対象.JANメーカーコード, '') <> ''"
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & " AND IsNull(TBL_検索対象.メーカーコード, '') <> ''"
			Case P_CON_MEISAI_KUBUN_CATEGORY
		End Select
		'必須情報を保持しているデータのみ
		xSql = xSql & " AND TBL_検索対象.JANメーカーコード Is Not Null"
		'検索対象別にWHERE句を生成
		Select Case vstrSearchTarget
			Case "1" '検索対象 - 自会計
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM UM_K商品マスタ会計単位別属性部 WK_TBL WITH(NOLOCK)"
				xSql = xSql & "  WHERE WK_TBL.仕入先CD = ?"
				xSql = xSql & "    AND WK_TBL.会計単位 = ?"
				xSql = xSql & "    AND TBL_検索対象.JIコード = WK_TBL.JIコード"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddNumeric(True, True, False, False, False, vlngShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
				Call m_SqlControlInfo.AddVarchar(True, True, False, False, False, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
			Case "2" '検索対象 - 国分
				xSql = xSql & " AND TBL_検索対象.自社商品コード <> ''"
			Case "3" '検索対象 - 全て
		End Select
		Call m_SqlControlInfo.AddSql(True, True, False, False, False, xSql)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql_Common_ForDisplay1(sql_controler.asp):(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
		
	End Sub
	
	'************************************************************************
	'*  関数名      : Private Sub MakeSql_Insert_ForDownload
	'*  機能概要    : SQLの構築処理（ダウンロード向けワークデータ登録用）
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrSearchTarget : 検索対象(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*              : ByVal vIdx             : Insert回数Index値(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Private Sub MakeSql_Insert_ForDownload( _
				  ByVal vintMeisaiKubun _
				, ByVal vstrSearchTarget _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				, ByVal vIdx _
				)
		Dim xSql
		On Error Resume Next
		
		'INSERT(ForDownload)のSQL作成
		xSql = ""
		xSql = xSql & "INSERT INTO WM_DFS検索結果 "
		xSql = xSql & "( SESSIONID"
		xSql = xSql & ", 作成日時"
		xSql = xSql & ", JIコード"
		xSql = xSql & ", 自社商品コード"
		xSql = xSql & ", JANコード"
		xSql = xSql & ", メーカー商品コード"
		xSql = xSql & ", JANメーカーコード"
		xSql = xSql & ", メーカーコード"
		xSql = xSql & ", カテゴリーコード_大"
		xSql = xSql & ", カテゴリーコード_中"
		xSql = xSql & ", カテゴリーコード_小"
		xSql = xSql & ", 会計単位"
		xSql = xSql & ", グループコード"
		xSql = xSql & ", 件数"
		xSql = xSql & ", 選択ﾌﾗｸﾞ"
		xSql = xSql & ", 検索条件_コード指定"
		xSql = xSql & ") "
		xSql = xSql & "SELECT TOP " & (P_CON_MAX_DOWNLOAD_COUNT + 1) & ""
		xSql = xSql & "  ?"
		xSql = xSql & ", ?"
		xSql = xSql & ", TBL_検索対象.JIコード"
		xSql = xSql & ", ISNULL(TBL_検索対象.自社商品コード,'')"
		xSql = xSql & ", ISNULL(TBL_検索対象.共通商品コード,'')"
		xSql = xSql & ", ISNULL(TBL_検索対象.メーカープライベートコード,'')"
		xSql = xSql & ", TBL_検索対象.JANメーカーコード"
		xSql = xSql & ", TBL_検索対象.メーカーコード"
		xSql = xSql & ", TBL_検索対象.[カテゴリーコード_大]"
		xSql = xSql & ", TBL_検索対象.[カテゴリーコード_中]"
		xSql = xSql & ", TBL_検索対象.[カテゴリーコード_小]"
		xSql = xSql & ", ?"
		xSql = xSql & ", ?"
		xSql = xSql & ", 0"
		xSql = xSql & ", 1"
		xSql = xSql & ", ?"
		Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
		Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
		Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
		Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrGroupCd, 3)			'グループコード:Varchar(3)
		Call m_SqlControlInfo.AddNumeric(False, False, False, True, False, vIdx, 1, 0)				'検索条件_コード指定:Numeric(1,0)
		If SESSION("PROCID") = P_CON_PGID Then
			xSql = xSql & " FROM M_DFS商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
			xSql = xSql & " WHERE "
		Else
			xSql = xSql & " FROM M_DFS_U商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
			xSql = xSql & " WHERE TBL_検索対象.グループコード = ?"
			Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrGroupCd, 3)		'グループコード:Varchar(3)
			xSql = xSql & " AND "
		End If
		xSql = xSql & " NOT EXISTS "
		xSql = xSql & "(SELECT *"	'← ワークテーブルに存在しないデータのみ登録
		xSql = xSql & "   FROM WM_DFS検索結果"
		xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
		xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
		xSql = xSql & "    AND WM_DFS検索結果.JIコード <> ''"
		xSql = xSql & "    AND WM_DFS検索結果.JIコード  = TBL_検索対象.JIコード"
        xSql = xSql & "    AND WM_DFS検索結果.検索条件_コード指定 = ?"
		xSql = xSql & ")"
		xSql = xSql & " AND TBL_検索対象.JANメーカーコード Is Not Null"
		Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
		Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
        Call m_SqlControlInfo.AddNumeric(False, False, False, True, False, vIdx, 1, 0)	'検索条件_コード指定:Numeric(1, 0)
		Select Case vintMeisaiKubun	'← 選択ﾌﾗｸﾞが立っている商品分のみ登録
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM WM_DFS検索結果"
				xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "    AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
				xSql = xSql & "    AND WM_DFS検索結果.JANメーカーコード <> ''"
				xSql = xSql & "    AND WM_DFS検索結果.JANメーカーコード = TBL_検索対象.JANメーカーコード"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM WM_DFS検索結果"
				xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "    AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
				xSql = xSql & "    AND WM_DFS検索結果.メーカーコード <> ''"
				xSql = xSql & "    AND WM_DFS検索結果.メーカーコード = TBL_検索対象.メーカーコード"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
			Case P_CON_MEISAI_KUBUN_CATEGORY
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM WM_DFS検索結果"
				xSql = xSql & "  WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "    AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "    AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "    AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_大 = TBL_検索対象.カテゴリーコード_大"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_中 = TBL_検索対象.カテゴリーコード_中"
				xSql = xSql & "    AND WM_DFS検索結果.カテゴリーコード_小 = TBL_検索対象.カテゴリーコード_小"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
		End Select
		'検索対象別にWHERE句を生成
		Select Case vstrSearchTarget
			Case "1" '検索対象 - 自会計
				xSql = xSql & " AND EXISTS "
				xSql = xSql & "(SELECT *"
				xSql = xSql & "   FROM UM_K商品マスタ会計単位別属性部 WK_TBL"
				xSql = xSql & "  WHERE WK_TBL.仕入先CD = ?"
				xSql = xSql & "    AND WK_TBL.会計単位 = ?"
				xSql = xSql & "    AND TBL_検索対象.JIコード = WK_TBL.JIコード"
				xSql = xSql & ")"
				Call m_SqlControlInfo.AddNumeric(False, False, False, True, False, vlngShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
				Call m_SqlControlInfo.AddVarchar(False, False, False, True, False, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
			Case "2" '検索対象 - 国分
				xSql = xSql & " AND TBL_検索対象.自社商品コード <> ''"
			Case "3" '検索対象 - 全て
		End Select
		Call m_SqlControlInfo.AddSql(False, False, False, True, False, xSql)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql_Insert_ForDownload(sql_controler.asp):(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
	End Sub
	
	'************************************************************************
	'*  関数名      : Private Sub MakeSql_Common_ForDisplay2
	'*  機能概要    : SQLの構築処理（画面表示向け）
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrSearchTarget : 検索対象(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Private Sub MakeSql_Common_ForDisplay2( _
				  ByVal vintMeisaiKubun _
				, ByVal vstrSearchTarget _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				)
		Dim xSql
		On Error Resume Next
		
		'一時絞込み条件を検索条件に含める
		Call asCreateSQL_Where_Temp(True, True, False, True, False, "TBL_検索対象", m_SqlControlInfo)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql(sql_controler.asp):6(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
		
		
		
		'GROUP BY 句のSQL作成
		xSql = ""
		Select Case vintMeisaiKubun
			Case P_CON_MEISAI_KUBUN_SHOHIN
				'GROUP BY 無し
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & " GROUP BY"
				xSql = xSql & "  TBL_検索対象.JANメーカーコード"
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & " GROUP BY"
				xSql = xSql & "  TBL_検索対象.メーカーコード"
			Case P_CON_MEISAI_KUBUN_CATEGORY
				xSql = xSql & " GROUP BY"
				xSql = xSql & "  TBL_検索対象.[カテゴリーコード_大]"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_中]"
				xSql = xSql & ", TBL_検索対象.[カテゴリーコード_小]"
		End Select
		Call m_SqlControlInfo.AddSql(True, True, False, False, False, xSql)
		If vintMeisaiKubun <> P_CON_MEISAI_KUBUN_SHOHIN Then
			Call m_SqlControlInfo.AddSql(False, True, False, False, False, ") WK_TBL")
		End If
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql_Common_ForDisplay2(sql_controler.asp):(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
		
	End Sub
	
	'************************************************************************
	'*  関数名      : Private Sub MakeSql_UpdateOrder_ForDisplay
	'*  機能概要    : SQLの構築処理（画面表示向け表示順更新用）
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrOrderTarget  : 表示順(IN)
	'*              : ByVal vAscDesc         : 表示順種別(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Private Sub MakeSql_UpdateOrder_ForDisplay( _
				ByVal vintMeisaiKubun _
				, ByVal vstrOrderTarget _
				, ByVal vAscDesc _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				)
		Dim xSql
		
		'UPDATE(ForDisplay)のSQL作成
		xSql = ""
		xSql = xSql & "UPDATE WM_DFS検索結果"
		xSql = xSql & "   SET WM_DFS検索結果.表示順 = WK_TBL.表示順"
		xSql = xSql & "  FROM WM_DFS検索結果"
		Select Case vintMeisaiKubun
			Case P_CON_MEISAI_KUBUN_SHOHIN
				xSql = xSql & " INNER JOIN "
				xSql = xSql & "(SELECT"
				xSql = xSql & "  WM_DFS検索結果.SESSIONID"
				xSql = xSql & ", WM_DFS検索結果.作成日時"
				xSql = xSql & ", WM_DFS検索結果.JIコード"
    			xSql = xSql & ", WM_DFS検索結果.JANコード"
    			xSql = xSql & ", WM_DFS検索結果.自社商品コード"
    			xSql = xSql & ", WM_DFS検索結果.メーカー商品コード"
				xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY "
				Select Case vstrOrderTarget
					Case "1" '商品ｺｰﾄﾞ
						xSql = xSql & "  CASE WHEN IsNull(TBL_検索対象.自社商品コード, '') = '' THEN 1 ELSE 0 END"
						xSql = xSql & ", TBL_検索対象.自社商品コード " & vAscDesc
						xSql = xSql & ", TBL_検索対象.共通商品コード " & vAscDesc
						xSql = xSql & ", IsNull(UM_Kメーカーマスタ.メーカー名カナ, MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式ｶﾅ名称) " & vAscDesc
						xSql = xSql & ", TBL_検索対象.ブランド名_カナ " & vAscDesc
					Case "2" 'ﾒｰｶｰ名
						xSql = xSql & "  IsNull(UM_Kメーカーマスタ.メーカー名カナ, MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式ｶﾅ名称) " & vAscDesc
						xSql = xSql & ", TBL_検索対象.ブランド名_カナ " & vAscDesc
						xSql = xSql & ", TBL_検索対象.自社商品コード " & vAscDesc
						xSql = xSql & ", TBL_検索対象.共通商品コード " & vAscDesc
					Case "3" 'アクセスランキング
						xSql = xSql & "  WK_ｱｸｾｽ件数.件数 DESC"
						xSql = xSql & ", WM_DFS検索結果.JIコード"
					Case "4" '更新順
						xSql = xSql & "  TBL_検索対象.最新更新日付 " & vAscDesc
					Case "5" 'JANコード
						xSql = xSql & "  TBL_検索対象.共通商品コード " & vAscDesc
						xSql = xSql & ", TBL_検索対象.自社商品コード " & vAscDesc
						xSql = xSql & ", IsNull(UM_Kメーカーマスタ.メーカー名カナ, MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式ｶﾅ名称) " & vAscDesc
						xSql = xSql & ", TBL_検索対象.ブランド名_カナ " & vAscDesc
					Case "6" '指定コード順
						xSql = xSql & "  WM_DFS検索結果.検索条件_コード指定"
						xSql = xSql & ", ISNULL(WM_DFS検索条件_JANコード.指定順,0)"
						xSql = xSql & ", ISNULL(WM_DFS検索条件_自社商品コード.指定順,0)"
						xSql = xSql & ", ISNULL(WM_DFS検索条件_JIコード.指定順,0)"
						xSql = xSql & ", ISNULL(WM_DFS検索条件_メーカープライベートコード.指定順,0)"
						xSql = xSql & ", WM_DFS検索結果.JANコード"
						xSql = xSql & ", WM_DFS検索条件.統計部門"
						xSql = xSql & ", WM_DFS検索結果.カテゴリーコード_大"
						xSql = xSql & ", WM_DFS検索結果.カテゴリーコード_中"
						xSql = xSql & ", UM_Kメーカーマスタ.メーカー名カナ"
						xSql = xSql & ", UM_K商品マスタ基本属性部.正式商品名カナ"
						xSql = xSql & ", WM_DFS検索結果.自社商品コード"
				End Select
				xSql = xSql & ") AS 表示順"
				
				xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
				
				xSql = xSql & "  LEFT JOIN"
				If SESSION("PROCID") = P_CON_PGID Then
					xSql = xSql & "       M_DFS商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
					xSql = xSql & "    ON TBL_検索対象.JIコード = WM_DFS検索結果.JIコード"
				Else
					xSql = xSql & "       M_DFS_U商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
					xSql = xSql & "    ON TBL_検索対象.グループコード = ?"
					xSql = xSql & "   AND TBL_検索対象.JIコード = WM_DFS検索結果.JIコード"
					Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrGroupCd, 3)		'グループコード:Varchar(3)
				End If

				'並べ替えに必要な情報をJOINする
				Select Case vstrOrderTarget
					Case "1", "2", "5", "6"
						'カナメーカー名を取得する
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK)"
						xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = ?"
						xSql = xSql & "    ON UM_K商品マスタ基本属性部.グループコード = ?"
						xSql = xSql & "   AND WM_DFS検索結果.JIコード = UM_K商品マスタ基本属性部.JIコード"
						Call m_SqlControlInfo.AddNumeric(False, False, True, False, False, vlngShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
						Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrGroupCd, 3)			'グループコード:Varchar(3)
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       UM_Kメーカーマスタ WITH(NOLOCK)"
						xSql = xSql & "    ON UM_Kメーカーマスタ.仕入先CD = UM_K商品マスタ基本属性部.仕入先CD"
						xSql = xSql & "   AND UM_Kメーカーマスタ.メーカーコード = UM_K商品マスタ基本属性部.メーカーコード"
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       M_DFS商品情報_基本 WITH(NOLOCK)"
						xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_基本.JIコード"
						xSql = xSql & "  LEFT JOIN"
						xSql = xSql & "       MNT_DFSﾒｰｶｰ WITH(NOLOCK)"
						xSql = xSql & "    ON M_DFS商品情報_基本.メーカーコード = MNT_DFSﾒｰｶｰ.JANメーカーコード"
						
						If vstrOrderTarget = "6" Then
							xSql = xSql & "  LEFT JOIN "
							xSql = xSql & "       WM_DFS検索条件_JANコード WITH(NOLOCK)"
							xSql = xSql & "    ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_JANコード.SESSIONID"
							xSql = xSql & "   AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_JANコード.作成日時"
							xSql = xSql & "   AND WM_DFS検索結果.JANコード = WM_DFS検索条件_JANコード.JANコード"
							xSql = xSql & "  LEFT JOIN "
							xSql = xSql & "       WM_DFS検索条件_自社商品コード WITH(NOLOCK)"
							xSql = xSql & "    ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_自社商品コード.SESSIONID"
							xSql = xSql & "   AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_自社商品コード.作成日時"
							xSql = xSql & "   AND WM_DFS検索結果.自社商品コード = WM_DFS検索条件_自社商品コード.自社商品コード"
							xSql = xSql & "  LEFT JOIN "
							xSql = xSql & "       WM_DFS検索条件_JIコード WITH(NOLOCK)"
							xSql = xSql & "    ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_JIコード.SESSIONID"
							xSql = xSql & "   AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_JIコード.作成日時"
							xSql = xSql & "   AND WM_DFS検索結果.JIコード = WM_DFS検索条件_JIコード.JIコード"
							xSql = xSql & "  LEFT JOIN "
							xSql = xSql & "       WM_DFS検索条件_メーカープライベートコード WITH(NOLOCK)"
							xSql = xSql & "    ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_メーカープライベートコード.SESSIONID"
							xSql = xSql & "   AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_メーカープライベートコード.作成日時"
							xSql = xSql & "   AND WM_DFS検索結果.メーカー商品コード = WM_DFS検索条件_メーカープライベートコード.メーカープライベートコード"
							xSql = xSql & "  LEFT JOIN "
							xSql = xSql & "       WM_DFS検索条件 WITH(NOLOCK)"
							xSql = xSql & "    ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件.SESSIONID"
							xSql = xSql & "   AND WM_DFS検索結果.作成日時 = WM_DFS検索条件.作成日時"
							xSql = xSql & "   AND WM_DFS検索条件.検索ID = ?"
							Call m_SqlControlInfo.AddNumeric(False, False, True, False, False, xintJyokenId, 3, 0)	'仕入先CD:Numeric(8, 0)
						End If
					Case "3"
						'アクセス件数を取得する
						xSql = xSql & " LEFT JOIN "
						xSql = xSql & "(SELECT"
						xSql = xSql & "  JICD"
						xSql = xSql & ", COUNT(*) AS 件数"
						xSql = xSql & " FROM "
						xSql = xSql & "(SELECT"
						xSql = xSql & "  検索日付"
						xSql = xSql & ", 利用者区分"
						xSql = xSql & ", 企業CD"
						xSql = xSql & ", JICD"
						xSql = xSql & ", ﾕｰｻﾞID"
						xSql = xSql & ", POSTﾕｰｻﾞID"
						xSql = xSql & "  FROM L_検索履歴_商品ｱｸｾｽ WITH(NOLOCK)"
						xSql = xSql & " WHERE グループコード = ?"
						xSql = xSql & " AND 検索日付 >= ?"
						xSql = xSql & " GROUP BY"
						xSql = xSql & "  検索日付"
						xSql = xSql & ", 利用者区分"
						xSql = xSql & ", 企業CD"
						xSql = xSql & ", JICD"
						xSql = xSql & ", ﾕｰｻﾞID"
						xSql = xSql & ", POSTﾕｰｻﾞID"
						xSql = xSql & ") WK_TBL"
						xSql = xSql & " GROUP BY"
						xSql = xSql & "  JICD"
						xSql = xSql & ") WK_ｱｸｾｽ件数"
						xSql = xSql & "    ON WM_DFS検索結果.JIコード = WK_ｱｸｾｽ件数.JICD"
						Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrGroupCd, 3)			'グループコード:Varchar(3)
						Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, FormatDateTime(DateAdd("d", -1 * P_CON_ACCESS_RANKING_SPAN, Now()), 2), 10)	'検索日付:Varchar(10)

				End Select
				xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "   AND WM_DFS検索結果.作成日時 = ?"
                If vstrOrderTarget <> "6" Then
    				xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
                Else
                    xSql = xSql & "   AND WM_DFS検索結果.検索条件_コード指定 <> 0"
                End If
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddSql(False, False, True, False, False, xSql)
				
				'一時絞込み条件を検索条件に含める
				Call asCreateSQL_Where_Temp(False, False, True, False, False, "WM_DFS検索結果", m_SqlControlInfo)
				xSql = ""
				xSql = xSql & ") WK_TBL"
				xSql = xSql & "    ON WM_DFS検索結果.SESSIONID = WK_TBL.SESSIONID"
				xSql = xSql & "   AND WM_DFS検索結果.作成日時  = WK_TBL.作成日時"
				xSql = xSql & "   AND WM_DFS検索結果.JIコード  = WK_TBL.JIコード"
                If vstrOrderTarget = "6" Then
                    xSql = xSql & "   AND WM_DFS検索結果.JANコード  = WK_TBL.JANコード"
                    xSql = xSql & "   AND WM_DFS検索結果.自社商品コード  = WK_TBL.自社商品コード"
                    xSql = xSql & "   AND WM_DFS検索結果.メーカー商品コード  = WK_TBL.メーカー商品コード"
                Else
				    xSql = xSql & " WHERE WM_DFS検索結果.JIコード <> ''"
                End If
				Call m_SqlControlInfo.AddSql(False, False, True, False, False, xSql)
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & " INNER JOIN "
				xSql = xSql & "(SELECT"
				xSql = xSql & "  SESSIONID"
				xSql = xSql & ", 作成日時"
				xSql = xSql & ", JANメーカーコード"
				'xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY JANメーカーコード) AS 表示順"
				xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY 件数 DESC, JANメーカーコード) AS 表示順"
				xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
				xSql = xSql & " WHERE SESSIONID = ?"
				xSql = xSql & "   AND 作成日時 = ?"
				xSql = xSql & "   AND JIコード = ''"
				xSql = xSql & "   AND JANメーカーコード <> ''"
				xSql = xSql & " GROUP BY"
				xSql = xSql & "  SESSIONID"
				xSql = xSql & ", 作成日時"
				xSql = xSql & ", 件数"
				xSql = xSql & ", JANメーカーコード"
				xSql = xSql & ") WK_TBL"
				xSql = xSql & "    ON WM_DFS検索結果.SESSIONID         = WK_TBL.SESSIONID"
				xSql = xSql & "   AND WM_DFS検索結果.作成日時          = WK_TBL.作成日時"
				xSql = xSql & "   AND WM_DFS検索結果.JANメーカーコード = WK_TBL.JANメーカーコード"
				xSql = xSql & " WHERE WM_DFS検索結果.JIコード = ''"
				xSql = xSql & "   AND WM_DFS検索結果.JANメーカーコード <> ''"
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddSql(False, False, True, False, False, xSql)
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & " INNER JOIN "
				xSql = xSql & "(SELECT"
				xSql = xSql & "  SESSIONID"
				xSql = xSql & ", 作成日時"
				xSql = xSql & ", メーカーコード"
				'xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY メーカーコード) AS 表示順"
				xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY 件数 DESC, メーカーコード) AS 表示順"
				xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
				xSql = xSql & " WHERE SESSIONID = ?"
				xSql = xSql & "   AND 作成日時 = ?"
				xSql = xSql & "   AND JIコード = ''"
				xSql = xSql & "   AND メーカーコード <> ''"
				xSql = xSql & " GROUP BY"
				xSql = xSql & "  SESSIONID"
				xSql = xSql & ", 作成日時"
				xSql = xSql & ", 件数"
				xSql = xSql & ", メーカーコード"
				xSql = xSql & ") WK_TBL"
				xSql = xSql & "    ON WM_DFS検索結果.SESSIONID      = WK_TBL.SESSIONID"
				xSql = xSql & "   AND WM_DFS検索結果.作成日時       = WK_TBL.作成日時"
				xSql = xSql & "   AND WM_DFS検索結果.メーカーコード = WK_TBL.メーカーコード"
				xSql = xSql & " WHERE WM_DFS検索結果.JIコード = ''"
				xSql = xSql & "   AND WM_DFS検索結果.メーカーコード <> ''"
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddSql(False, False, True, False, False, xSql)
			Case P_CON_MEISAI_KUBUN_CATEGORY
				xSql = xSql & " INNER JOIN "
				xSql = xSql & "(SELECT"
				xSql = xSql & "  SESSIONID"
				xSql = xSql & ", 作成日時"
				xSql = xSql & ", カテゴリーコード_大"
				xSql = xSql & ", カテゴリーコード_中"
				xSql = xSql & ", カテゴリーコード_小"
				xSql = xSql & ", ROW_NUMBER() OVER(ORDER BY カテゴリーコード_大, カテゴリーコード_中, カテゴリーコード_小) AS 表示順"
				xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
				xSql = xSql & " WHERE SESSIONID = ?"
				xSql = xSql & "   AND 作成日時 = ?"
				xSql = xSql & "   AND JIコード = ''"
				xSql = xSql & "   AND カテゴリーコード_大 <> ''"
				xSql = xSql & " GROUP BY"
				xSql = xSql & "  SESSIONID"
				xSql = xSql & ", 作成日時"
				xSql = xSql & ", カテゴリーコード_大"
				xSql = xSql & ", カテゴリーコード_中"
				xSql = xSql & ", カテゴリーコード_小"
				xSql = xSql & "       ) WK_TBL"
				xSql = xSql & "    ON WM_DFS検索結果.SESSIONID           = WK_TBL.SESSIONID"
				xSql = xSql & "   AND WM_DFS検索結果.作成日時            = WK_TBL.作成日時"
				xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_大 = WK_TBL.カテゴリーコード_大"
				xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_TBL.カテゴリーコード_中"
				xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_小 = WK_TBL.カテゴリーコード_小"
				xSql = xSql & " WHERE WM_DFS検索結果.JIコード = ''"
				xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, True, False, False, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
				Call m_SqlControlInfo.AddSql(False, False, True, False, False, xSql)
		End Select
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql_UpdateOrder_ForDisplay(sql_controler.asp):(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
	End Sub
	
	'************************************************************************
	'*  関数名      : Private Sub MakeSql_UpdateOrder_ForDownload
	'*  機能概要    : SQLの構築処理（ダウンロード向け表示順更新用）
	'*  引数        : ByVal vintMeisaiKubun  : 出力内容(IN)
	'*              : ByVal vstrOrderTarget  : 表示順(IN)
	'*              : ByVal vAscDesc         : 表示順種別(IN)
	'*              : ByVal vstrSessionId    : SESSIONID(IN)
	'*              : ByVal vstrWorkDateTime : 作成日時(IN)
	'*              : ByVal vlngShiiresakiCd : 仕入先CD(IN)
	'*              : ByVal vstrKaikeiTanni  : 会計単位(IN)
	'*              : ByVal vstrGroupCd      : グループコード(IN)
	'*  備考        : ajax_execute_search_display.aspのSQLを組み換え移植
	'************************************************************************
	Private Sub MakeSql_UpdateOrder_ForDownload( _
				  ByVal vintMeisaiKubun _
				, ByVal vstrOrderTarget _
				, ByVal vAscDesc _
				, ByVal vstrSessionId _
				, ByVal vstrWorkDateTime _
				, ByVal vlngShiiresakiCd _
				, ByVal vstrKaikeiTanni _
				, ByVal vstrGroupCd _
				)
		Dim xSql
		On Error Resume Next
		
		'UPDATE(ForDownload)のSQL作成
		xSql = ""
		xSql = xSql & "UPDATE WM_DFS検索結果"
		xSql = xSql & "   SET WM_DFS検索結果.出力順 = WK_TBL.出力順"
		xSql = xSql & "     , WM_DFS検索結果.会計単位 = UM_K商品マスタ会計単位別属性部.会計単位"
		xSql = xSql & "  FROM WM_DFS検索結果"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       UM_K商品マスタ会計単位別属性部 WITH(NOLOCK)"
		xSql = xSql & "    ON WM_DFS検索結果.JIコード = UM_K商品マスタ会計単位別属性部.JIコード"
		xSql = xSql & "   AND UM_K商品マスタ会計単位別属性部.仕入先CD = ?"
		xSql = xSql & "   AND UM_K商品マスタ会計単位別属性部.会計単位 = ?"
		Call m_SqlControlInfo.AddNumeric(False, False, False, False, True, vlngShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
		Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrKaikeiTanni, 2)		'会計単位:Varchar(2)
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT WM_DFS検索結果.SESSIONID"
		xSql = xSql & "             , WM_DFS検索結果.作成日時"
		xSql = xSql & "             , WM_DFS検索結果.JIコード"
        xSql = xSql & "             , WM_DFS検索結果.検索条件_コード指定"
		xSql = xSql & "             , ROW_NUMBER() OVER(ORDER BY "
		Select Case vstrOrderTarget
			Case "1" '商品ｺｰﾄﾞ
				xSql = xSql & "  CASE WHEN IsNull(TBL_検索対象.自社商品コード, '') = '' THEN 1 ELSE 0 END"
				xSql = xSql & ", TBL_検索対象.自社商品コード " & vAscDesc
				xSql = xSql & ", TBL_検索対象.共通商品コード " & vAscDesc
				xSql = xSql & ", IsNull(UM_Kメーカーマスタ.メーカー名カナ, MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式ｶﾅ名称) " & vAscDesc
				xSql = xSql & ", TBL_検索対象.ブランド名_カナ " & vAscDesc
			Case "2" 'ﾒｰｶｰ名
				xSql = xSql & "  IsNull(UM_Kメーカーマスタ.メーカー名カナ, MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式ｶﾅ名称) " & vAscDesc
				xSql = xSql & ", TBL_検索対象.ブランド名_カナ " & vAscDesc
				xSql = xSql & ", TBL_検索対象.自社商品コード " & vAscDesc
				xSql = xSql & ", TBL_検索対象.共通商品コード " & vAscDesc
			Case "3" 'アクセスランキング
				xSql = xSql & "  WK_ｱｸｾｽ件数.件数 DESC"
				xSql = xSql & ", WM_DFS検索結果.JIコード"
			Case "4" '更新順
				xSql = xSql & "  TBL_検索対象.最新更新日付 " & vAscDesc
			Case "5" 'JANコード
				xSql = xSql & "  TBL_検索対象.共通商品コード " & vAscDesc
				xSql = xSql & ", TBL_検索対象.自社商品コード " & vAscDesc
				xSql = xSql & ", IsNull(UM_Kメーカーマスタ.メーカー名カナ, MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式ｶﾅ名称) " & vAscDesc
				xSql = xSql & ", TBL_検索対象.ブランド名_カナ " & vAscDesc
			Case "6" '指定コード順
				xSql = xSql & "  WM_DFS検索結果.検索条件_コード指定"
				xSql = xSql & ", ISNULL(WM_DFS検索条件_JANコード.指定順,0)"
				xSql = xSql & ", ISNULL(WM_DFS検索条件_自社商品コード.指定順,0)"
				xSql = xSql & ", ISNULL(WM_DFS検索条件_JIコード.指定順,0)"
				xSql = xSql & ", ISNULL(WM_DFS検索条件_メーカープライベートコード.指定順,0)"
				xSql = xSql & ", WM_DFS検索結果.JANコード"
				xSql = xSql & ", WM_DFS検索条件.統計部門"
				xSql = xSql & ", WM_DFS検索結果.カテゴリーコード_大"
				xSql = xSql & ", WM_DFS検索結果.カテゴリーコード_中"
				xSql = xSql & ", UM_Kメーカーマスタ.メーカー名カナ"
				xSql = xSql & ", UM_K商品マスタ基本属性部.正式商品名カナ"
				xSql = xSql & ", WM_DFS検索結果.自社商品コード"
		End Select
		xSql = xSql & "               ) AS 出力順"
		xSql = xSql & "          FROM WM_DFS検索結果 WITH(NOLOCK)"
		xSql = xSql & "          LEFT JOIN"
		If SESSION("PROCID") = P_CON_PGID Then
			xSql = xSql & "               M_DFS商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
			xSql = xSql & "            ON WM_DFS検索結果.JIコード = TBL_検索対象.JIコード"
		Else
			xSql = xSql & "               M_DFS_U商品情報_検索 TBL_検索対象 WITH(NOLOCK)"
			xSql = xSql & "            ON TBL_検索対象.グループコード = ?"
			xSql = xSql & "           AND TBL_検索対象.JIコード = WM_DFS検索結果.JIコード"
			Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrGroupCd, 3)		'グループコード:Varchar(3)
		End If
		
		'並べ替えに必要な情報をJOINする
		Select Case vstrOrderTarget
			Case "1", "2", "5", "6"
				'カナメーカー名を取得する
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK)"
				xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = ?"
				xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = ?"
				xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIコード"
				Call m_SqlControlInfo.AddNumeric(False, False, False, False, True, vlngShiiresakiCd, 8, 0)	'仕入先CD:Numeric(8, 0)
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrGroupCd, 3)			'グループコード:Varchar(3)
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       UM_Kメーカーマスタ WITH(NOLOCK)"
				xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = UM_Kメーカーマスタ.仕入先CD"
				xSql = xSql & "   AND UM_K商品マスタ基本属性部.メーカーコード = UM_Kメーカーマスタ.メーカーコード"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       M_DFS商品情報_基本 WITH(NOLOCK)"
				xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_基本.JIコード"
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       MNT_DFSﾒｰｶｰ WITH(NOLOCK)"
				xSql = xSql & "    ON M_DFS商品情報_基本.メーカーコード = MNT_DFSﾒｰｶｰ.JANメーカーコード"
				
				If vstrOrderTarget = "6" Then
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & "     WM_DFS検索条件_JANコード WITH(NOLOCK)"
					xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_JANコード.SESSIONID"
					xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_JANコード.作成日時"
					xSql = xSql & " AND WM_DFS検索結果.JANコード = WM_DFS検索条件_JANコード.JANコード"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & "     WM_DFS検索条件_自社商品コード WITH(NOLOCK)"
					xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_自社商品コード.SESSIONID"
					xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_自社商品コード.作成日時"
					xSql = xSql & " AND WM_DFS検索結果.自社商品コード = WM_DFS検索条件_自社商品コード.自社商品コード"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & "     WM_DFS検索条件_JIコード WITH(NOLOCK)"
					xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_JIコード.SESSIONID"
					xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_JIコード.作成日時"
					xSql = xSql & " AND WM_DFS検索結果.JIコード = WM_DFS検索条件_JIコード.JIコード"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & "     WM_DFS検索条件_メーカープライベートコード WITH(NOLOCK)"
					xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件_メーカープライベートコード.SESSIONID"
					xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件_メーカープライベートコード.作成日時"
					xSql = xSql & " AND WM_DFS検索結果.メーカー商品コード = WM_DFS検索条件_メーカープライベートコード.メーカープライベートコード"
					xSql = xSql & " LEFT JOIN "
					xSql = xSql & "     WM_DFS検索条件 WITH(NOLOCK)"
					xSql = xSql & " ON WM_DFS検索結果.SESSIONID = WM_DFS検索条件.SESSIONID"
					xSql = xSql & " AND WM_DFS検索結果.作成日時 = WM_DFS検索条件.作成日時"
				End If
			Case "3"
				'アクセス件数を取得する
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "       (SELECT JIコード"
				xSql = xSql & "             , COUNT(*) AS 件数"
				xSql = xSql & "          FROM (SELECT 検索日付"
				xSql = xSql & "                     , 利用者区分"
				xSql = xSql & "                     , 企業CD"
				xSql = xSql & "                     , JICD AS JIコード"
				xSql = xSql & "                     , ﾕｰｻﾞID"
				xSql = xSql & "                     , POSTﾕｰｻﾞID"
				xSql = xSql & "                  FROM L_検索履歴_商品ｱｸｾｽ WITH(NOLOCK)"
				xSql = xSql & "                 WHERE グループコード = ?"
				xSql = xSql & "                   AND 検索日付 >= ?"
				xSql = xSql & "                 GROUP BY"
				xSql = xSql & "                       検索日付"
				xSql = xSql & "                     , 利用者区分"
				xSql = xSql & "                     , 企業CD"
				xSql = xSql & "                     , JICD"
				xSql = xSql & "                     , ﾕｰｻﾞID"
				xSql = xSql & "                     , POSTﾕｰｻﾞID"
				xSql = xSql & "               ) WK_TBL"
				xSql = xSql & "         GROUP BY"
				xSql = xSql & "               JIｺｰﾄﾞ"
				xSql = xSql & "       ) WK_ｱｸｾｽ件数"
				xSql = xSql & "    ON WM_DFS検索結果.JIコード = WK_ｱｸｾｽ件数.JIコード"
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrGroupCd, 3)			'グループコード:Varchar(3)
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, FormatDateTime(DateAdd("d", -1 * P_CON_ACCESS_RANKING_SPAN, Now()), 2), 10)	'検索日付:Varchar(10)
		End Select
		xSql = xSql & "         WHERE WM_DFS検索結果.SESSIONID = ?"
		xSql = xSql & "           AND WM_DFS検索結果.作成日時 = ?"
        If vstrOrderTarget <> "6" Then
			xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
        Else
            xSql = xSql & "   AND WM_DFS検索結果.検索条件_コード指定 <> 0"
        End If
		Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrSessionId, 20)		'SESSIONID:Varchar(20)
		Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
		
		Select Case vintMeisaiKubun	'← 選択ﾌﾗｸﾞが立っている商品分のみ登録
			Case P_CON_MEISAI_KUBUN_SHOHIN
				xSql = xSql & "           AND WM_DFS検索結果.選択ﾌﾗｸﾞ = 1"
			Case P_CON_MEISAI_KUBUN_MAKER
				xSql = xSql & "   AND EXISTS (SELECT *"
				xSql = xSql & "                 FROM WM_DFS検索結果 WITH(NOLOCK)"
				xSql = xSql & "                WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "                  AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "                  AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "                  AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
				xSql = xSql & "                  AND WM_DFS検索結果.JANメーカーコード <> ''"
				xSql = xSql & "                  AND WM_DFS検索結果.JANメーカーコード = TBL_検索対象.JANメーカーコード"
				xSql = xSql & "                  )"
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
			Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
				xSql = xSql & "   AND EXISTS (SELECT *"
				xSql = xSql & "                 FROM WM_DFS検索結果 WITH(NOLOCK)"
				xSql = xSql & "                WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "                  AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "                  AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "                  AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
				xSql = xSql & "                  AND WM_DFS検索結果.メーカーコード <> ''"
				xSql = xSql & "                  AND WM_DFS検索結果.メーカーコード = TBL_検索対象.メーカーコード"
				xSql = xSql & "                  )"
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
			Case P_CON_MEISAI_KUBUN_CATEGORY
				xSql = xSql & "   AND EXISTS (SELECT *"
				xSql = xSql & "                 FROM WM_DFS検索結果 WITH(NOLOCK)"
				xSql = xSql & "                WHERE WM_DFS検索結果.SESSIONID = ?"
				xSql = xSql & "                  AND WM_DFS検索結果.作成日時  = ?"
				xSql = xSql & "                  AND WM_DFS検索結果.JIコード  = ''"
				xSql = xSql & "                  AND WM_DFS検索結果.選択ﾌﾗｸﾞ  = 1"
				xSql = xSql & "                  AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
				xSql = xSql & "                  AND WM_DFS検索結果.カテゴリーコード_大 = TBL_検索対象.カテゴリーコード_大"
				xSql = xSql & "                  AND WM_DFS検索結果.カテゴリーコード_中 = TBL_検索対象.カテゴリーコード_中"
				xSql = xSql & "                  AND WM_DFS検索結果.カテゴリーコード_小 = TBL_検索対象.カテゴリーコード_小"
				xSql = xSql & "              )"
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrSessionId, 20)		'SESSIONID:Varchar(20)
				Call m_SqlControlInfo.AddVarchar(False, False, False, False, True, vstrWorkDateTime, 19)	'作成日時:Varchar(19)
		End Select
		xSql = xSql & "       ) WK_TBL"
		xSql = xSql & "    ON WM_DFS検索結果.SESSIONID = WK_TBL.SESSIONID"
		xSql = xSql & "   AND WM_DFS検索結果.作成日時  = WK_TBL.作成日時"
    	xSql = xSql & "   AND WM_DFS検索結果.検索条件_コード指定 = WK_TBL.検索条件_コード指定"
		xSql = xSql & "   AND WM_DFS検索結果.JIコード  = WK_TBL.JIコード"
		Call m_SqlControlInfo.AddSql(False, False, False, False, True, xSql)
		If err <> 0 Then
			Call csOutputLogTxt(err.number, "MakeSql_UpdateOrder_ForDownload(sql_controler.asp):(" & err.Description & ")", "Error", SESSION("PROCID"))
			Call asReturn(-99)
		End If
	End Sub
	
	
	'************************************************************************
	'*  関数名      : Public Sub SetEnable_ForDisplay
	'*  機能概要    : ajax_execute_search_display.asp用
	'*  引数        : 無し
	'************************************************************************
	Public Sub SetEnable_ForDisplay()
		Call m_SqlControlInfo.SetEnable_ForDisplay()
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub SetEnable_ForDownload
	'*  機能概要    : ajax_execute_search_download.asp用
	'*  引数        : 無し
	'************************************************************************
	Public Sub SetEnable_ForDownload()
		Call m_SqlControlInfo.SetEnable_ForDownload()
	End Sub
	
	'************************************************************************
	'*  関数名      : Public Property Get Sql_InsertWork_ForDisplay
	'*  機能概要    : SQLの取得（画面表示向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_InsertWork_ForDisplay()
		Sql_InsertWork_ForDisplay = m_SqlControlInfo.Sql_InsertWork_ForDisplay()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get SelectCount_ForDisplay
	'*  機能概要    : SQLの取得（画面表示向け表示可能明細数オーバーチェック用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_SelectCount_ForDisplay()
		Sql_SelectCount_ForDisplay = m_SqlControlInfo.Sql_SelectCount_ForDisplay()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get Sql_UpdateOrder_ForDisplay
	'*  機能概要    : SQLの取得（画面表示向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_UpdateOrder_ForDisplay()
		Sql_UpdateOrder_ForDisplay = m_SqlControlInfo.Sql_UpdateOrder_ForDisplay()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get Sql_InsertWork_ForDownload
	'*  機能概要    : SQLの取得（ダウンロード向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_InsertWork_ForDownload()
		Sql_InsertWork_ForDownload = m_SqlControlInfo.Sql_InsertWork_ForDownload()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get Sql_UpdateOrder_ForDownload
	'*  機能概要    : SQLの取得（ダウンロード向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_UpdateOrder_ForDownload()
		Sql_UpdateOrder_ForDownload = m_SqlControlInfo.Sql_UpdateOrder_ForDownload()
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_InsertWork_ForDisplay
	'*  機能概要    : ParameterListの取得（画面表示向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_InsertWork_ForDisplay()
		Set ParameterList_InsertWork_ForDisplay = m_SqlControlInfo.ParameterList_InsertWork_ForDisplay()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get SelectCount_ForDisplay
	'*  機能概要    : ParameterListの取得（画面表示向け表示可能明細数オーバーチェック用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_SelectCount_ForDisplay()
		Set ParameterList_SelectCount_ForDisplay = m_SqlControlInfo.ParameterList_SelectCount_ForDisplay()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_UpdateOrder_ForDisplay
	'*  機能概要    : ParameterListの取得（画面表示向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_UpdateOrder_ForDisplay()
		Set ParameterList_UpdateOrder_ForDisplay = m_SqlControlInfo.ParameterList_UpdateOrder_ForDisplay()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_InsertWork_ForDownload
	'*  機能概要    : ParameterListの取得（ダウンロード向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_InsertWork_ForDownload()
		Set ParameterList_InsertWork_ForDownload = m_SqlControlInfo.ParameterList_InsertWork_ForDownload()
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_UpdateOrder_ForDownload
	'*  機能概要    : ParameterListの取得（ダウンロード向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_UpdateOrder_ForDownload()
		Set ParameterList_UpdateOrder_ForDownload = m_SqlControlInfo.ParameterList_UpdateOrder_ForDownload()
	End Property
	
End Class

Class SqlControlInfo
'************************************************************************
'*  クラス名    : Class SqlControlInfo
'*  機能概要    : ＳＱＬ構築用情報クラス
'*  備考        : 
'*  更新履歴    : Rev 13.9.26  パラメータ化クエリ導入用に新規作成 by 吉村
'************************************************************************
	'フラグ
	Private m_Flg_ForDisplay
	Private m_Flg_ForDownload
	'SQL
	Private m_Sql_InsertWork_ForDisplay
	Private m_Sql_SelectCount_ForDisplay
	Private m_Sql_UpdateOrder_ForDisplay
	Private m_Sql_InsertWork_ForDownload
	Private m_Sql_UpdateOrder_ForDownload
	'ParameterList
	Private m_ParameterList_InsertWork_ForDisplay
	Private m_ParameterList_SelectCount_ForDisplay
	Private m_ParameterList_UpdateOrder_ForDisplay
	Private m_ParameterList_InsertWork_ForDownload
	Private m_ParameterList_UpdateOrder_ForDownload
	
	'************************************************************************
	'*  関数名      : Sub Class_Initialize
	'*  機能概要    : 初期化用に必須
	'************************************************************************
	Sub Class_Initialize()
		m_Flg_ForDisplay = False
		m_Flg_ForDownload = False
	End Sub
	'************************************************************************
	'*  関数名      : Sub Class_Terminate
	'*  機能概要    : 後処理用に必須
	'************************************************************************
	Sub Class_Terminate()
		If m_Flg_ForDisplay Then
			Set m_ParameterList_InsertWork_ForDisplay = Nothing
			Set m_ParameterList_SelectCount_ForDisplay = Nothing
			Set m_ParameterList_UpdateOrder_ForDisplay = Nothing
		End If
		If m_Flg_ForDownload Then
			Set m_ParameterList_InsertWork_ForDownload = Nothing
			Set m_ParameterList_UpdateOrder_ForDownload = Nothing
		End If
	End Sub
	
	'************************************************************************
	'*  関数名      : Public Sub SetEnable_ForDisplay
	'*  機能概要    : ajax_execute_search_display.asp用
	'*  引数        : 無し
	'************************************************************************
	Public Sub SetEnable_ForDisplay()
		m_Flg_ForDisplay = True
		m_Sql_InsertWork_ForDisplay = ""
		m_Sql_SelectCount_ForDisplay = ""
		m_Sql_UpdateOrder_ForDisplay = ""
		Set m_ParameterList_InsertWork_ForDisplay = New ParameterList
		Set m_ParameterList_SelectCount_ForDisplay = New ParameterList
		Set m_ParameterList_UpdateOrder_ForDisplay = New ParameterList
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub SetEnable_ForDownload
	'*  機能概要    : ajax_execute_search_download.asp用
	'*  引数        : 無し
	'************************************************************************
	Public Sub SetEnable_ForDownload()
		m_Flg_ForDownload = True
		m_Sql_InsertWork_ForDownload = ""
		m_Sql_UpdateOrder_ForDownload = ""
		Set m_ParameterList_InsertWork_ForDownload = New ParameterList
		Set m_ParameterList_UpdateOrder_ForDownload = New ParameterList
	End Sub
	
	'************************************************************************
	'*  関数名      : Public Property Get Enable_ForDisplay
	'*  機能概要    : ForDisplayフラグの取得（画面表示向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : ForDisplayフラグ
	'************************************************************************
	Public Property Get Enable_ForDisplay()
		Enable_ForDisplay = m_Flg_ForDisplay
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get Enable_ForDownload
	'*  機能概要    : ForDownloadフラグの取得（ダウンロード向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : ForDownloadフラグ
	'************************************************************************
	Public Property Get Enable_ForDownload()
		Enable_ForDownload = m_Flg_ForDownload
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get Sql_InsertWork_ForDisplay
	'*  機能概要    : SQLの取得（画面表示向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_InsertWork_ForDisplay()
		Sql_InsertWork_ForDisplay = m_Sql_InsertWork_ForDisplay
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get SelectCount_ForDisplay
	'*  機能概要    : SQLの取得（画面表示向け表示可能明細数オーバーチェック用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_SelectCount_ForDisplay()
		Sql_SelectCount_ForDisplay = m_Sql_SelectCount_ForDisplay
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get Sql_UpdateOrder_ForDisplay
	'*  機能概要    : SQLの取得（画面表示向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_UpdateOrder_ForDisplay()
		Sql_UpdateOrder_ForDisplay = m_Sql_UpdateOrder_ForDisplay
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get Sql_InsertWork_ForDownload
	'*  機能概要    : SQLの取得（ダウンロード向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_InsertWork_ForDownload()
		Sql_InsertWork_ForDownload = m_Sql_InsertWork_ForDownload
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get Sql_UpdateOrder_ForDownload
	'*  機能概要    : SQLの取得（ダウンロード向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : SQL（パラメータ化クエリ対応用）
	'************************************************************************
	Public Property Get Sql_UpdateOrder_ForDownload()
		Sql_UpdateOrder_ForDownload = m_Sql_UpdateOrder_ForDownload
	End Property
	
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_InsertWork_ForDisplay
	'*  機能概要    : ParameterListの取得（画面表示向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_InsertWork_ForDisplay()
		Set ParameterList_InsertWork_ForDisplay = m_ParameterList_InsertWork_ForDisplay
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get SelectCount_ForDisplay
	'*  機能概要    : ParameterListの取得（画面表示向け表示可能明細数オーバーチェック用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_SelectCount_ForDisplay()
		Set ParameterList_SelectCount_ForDisplay = m_ParameterList_SelectCount_ForDisplay
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_UpdateOrder_ForDisplay
	'*  機能概要    : ParameterListの取得（画面表示向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_UpdateOrder_ForDisplay()
		Set ParameterList_UpdateOrder_ForDisplay = m_ParameterList_UpdateOrder_ForDisplay
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_InsertWork_ForDownload
	'*  機能概要    : ParameterListの取得（ダウンロード向けワークデータ登録用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_InsertWork_ForDownload()
		Set ParameterList_InsertWork_ForDownload = m_ParameterList_InsertWork_ForDownload
	End Property
	'************************************************************************
	'*  関数名      : Public Property Get ParameterList_UpdateOrder_ForDownload
	'*  機能概要    : ParameterListの取得（ダウンロード向け表示順更新用）
	'*  引数        : 無し
	'*  戻り値      : ParameterList
	'************************************************************************
	Public Property Get ParameterList_UpdateOrder_ForDownload()
		Set ParameterList_UpdateOrder_ForDownload = m_ParameterList_UpdateOrder_ForDownload
	End Property
	
	
	'************************************************************************
	'*  関数名      : Public Sub AddSql
	'*  機能概要    : SQLに追加
	'*  引数        : ByVal vIsInsertWork_ForDisplay   : INSERT用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsSelectCount_ForDisplay  : 件数取得用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDisplay  : UPDATE用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsInsertWork_ForDownload  : INSERT用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDownload : UPDATE用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vSql        : SQL(IN)
	'************************************************************************
	Public Sub AddSql(ByVal vIsInsertWork_ForDisplay, ByVal vIsSelectCount_ForDisplay, ByVal vIsUpdateOrder_ForDisplay, _
					  ByVal vIsInsertWork_ForDownload, ByVal vIsUpdateOrder_ForDownload, ByVal vSql)
		If vIsInsertWork_ForDisplay Then
			If m_Flg_ForDisplay Then
				m_Sql_InsertWork_ForDisplay = m_Sql_InsertWork_ForDisplay & vSql
			End If
		End If
		If vIsSelectCount_ForDisplay Then
			If m_Flg_ForDisplay Then
				m_Sql_SelectCount_ForDisplay = m_Sql_SelectCount_ForDisplay & vSql
			End If
		End If
		If vIsUpdateOrder_ForDisplay Then
			If m_Flg_ForDisplay Then
				m_Sql_UpdateOrder_ForDisplay = m_Sql_UpdateOrder_ForDisplay & vSql
			End If
		End If
		If vIsInsertWork_ForDownload Then
			If m_Flg_ForDownload Then
				m_Sql_InsertWork_ForDownload = m_Sql_InsertWork_ForDownload & vSql
			End If
		End If
		If vIsUpdateOrder_ForDownload Then
			If m_Flg_ForDownload Then
				m_Sql_UpdateOrder_ForDownload = m_Sql_UpdateOrder_ForDownload & vSql
			End If
		End If
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub AddVarchar
	'*  機能概要    : 文字列型として情報追加
	'*  引数        : ByVal vIsInsertWork_ForDisplay   : INSERT用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsSelectCount_ForDisplay  : 件数取得用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDisplay  : UPDATE用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsInsertWork_ForDownload  : INSERT用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDownload : UPDATE用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vValue      : 値(IN)
	'*              : ByVal vLength     : 長さ（バイト数）(IN)
	'************************************************************************
	Public Sub AddVarchar(ByVal vIsInsertWork_ForDisplay, ByVal vIsSelectCount_ForDisplay, ByVal vIsUpdateOrder_ForDisplay, _
						  ByVal vIsInsertWork_ForDownload, ByVal vIsUpdateOrder_ForDownload, ByVal vValue, ByVal vLength)
		If vIsInsertWork_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_InsertWork_ForDisplay.AddVarchar(vValue, vLength)
			End If
		End If
		If vIsSelectCount_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_SelectCount_ForDisplay.AddVarchar(vValue, vLength)
			End If
		End If
		If vIsUpdateOrder_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_UpdateOrder_ForDisplay.AddVarchar(vValue, vLength)
			End If
		End If
		If vIsInsertWork_ForDownload Then
			If m_Flg_ForDownload Then
				Call m_ParameterList_InsertWork_ForDownload.AddVarchar(vValue, vLength)
			End If
		End If
		If vIsUpdateOrder_ForDownload Then
			If m_Flg_ForDownload Then
				Call m_ParameterList_UpdateOrder_ForDownload.AddVarchar(vValue, vLength)
			End If
		End If
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub AddNumeric
	'*  機能概要    : 数値型として情報追加
	'*  引数        : ByVal vIsInsertWork_ForDisplay   : INSERT用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsSelectCount_ForDisplay  : 件数取得用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDisplay  : UPDATE用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsInsertWork_ForDownload  : INSERT用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDownload : UPDATE用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vValue      : 値(IN)
	'*              : ByVal vTotalDigit : 桁数（整数+小数）(IN)
	'*              : ByVal vDecDigit   : 小数部桁数(IN)
	'************************************************************************
	Public Sub AddNumeric(ByVal vIsInsertWork_ForDisplay, ByVal vIsSelectCount_ForDisplay, ByVal vIsUpdateOrder_ForDisplay, _
						  ByVal vIsInsertWork_ForDownload, ByVal vIsUpdateOrder_ForDownload, ByVal vValue, ByVal vTotalDigit, ByVal vDecDigit)
		If vIsInsertWork_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_InsertWork_ForDisplay.AddNumeric(vValue, vTotalDigit, vDecDigit)
			End If
		End If
		If vIsSelectCount_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_SelectCount_ForDisplay.AddNumeric(vValue, vTotalDigit, vDecDigit)
			End If
		End If
		If vIsUpdateOrder_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_UpdateOrder_ForDisplay.AddNumeric(vValue, vTotalDigit, vDecDigit)
			End If
		End If
		If vIsInsertWork_ForDownload Then
			If m_Flg_ForDownload Then
				Call m_ParameterList_InsertWork_ForDownload.AddNumeric(vValue, vTotalDigit, vDecDigit)
			End If
		End If
		If vIsUpdateOrder_ForDownload Then
			If m_Flg_ForDownload Then
				Call m_ParameterList_UpdateOrder_ForDownload.AddNumeric(vValue, vTotalDigit, vDecDigit)
			End If
		End If
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub AddMoney
	'*  機能概要    : Money型として情報追加
	'*  引数        : ByVal vIsInsertWork_ForDisplay   : INSERT用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsSelectCount_ForDisplay  : 件数取得用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDisplay  : UPDATE用(ForDisplay)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsInsertWork_ForDownload  : INSERT用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vIsUpdateOrder_ForDownload : UPDATE用(ForDownload)ＳＱＬで有効な場合True(IN)
	'*              : ByVal vValue      : 値(IN)
	'************************************************************************
	Public Sub AddMoney(ByVal vIsInsertWork_ForDisplay, ByVal vIsSelectCount_ForDisplay, ByVal vIsUpdateOrder_ForDisplay, _
						ByVal vIsInsertWork_ForDownload, ByVal vIsUpdateOrder_ForDownload, ByVal vValue)
		If vIsInsertWork_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_InsertWork_ForDisplay.AddMoney(vValue)
			End If
		End If
		If vIsSelectCount_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_SelectCount_ForDisplay.AddMoney(vValue)
			End If
		End If
		If vIsUpdateOrder_ForDisplay Then
			If m_Flg_ForDisplay Then
				Call m_ParameterList_UpdateOrder_ForDisplay.AddMoney(vValue)
			End If
		End If
		If vIsInsertWork_ForDownload Then
			If m_Flg_ForDownload Then
				Call m_ParameterList_InsertWork_ForDownload.AddMoney(vValue)
			End If
		End If
		If vIsUpdateOrder_ForDownload Then
			If m_Flg_ForDownload Then
				Call m_ParameterList_UpdateOrder_ForDownload.AddMoney(vValue)
			End If
		End If
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub AddCommonSql
	'*  機能概要    : SQLに追加（asCreateSQL_Where_AllJyoken用）
	'*  引数        : ByVal vSql        : SQL(IN)
	'************************************************************************
	Public Sub AddCommonSql(ByVal vSql)
		Call AddSql(True, True, False, True, False, vSql)
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub AddCommonVarchar
	'*  機能概要    : 文字列型として情報追加（asCreateSQL_Where_AllJyoken用）
	'*  引数        : ByVal vValue      : 値(IN)
	'*              : ByVal vLength     : 長さ（バイト数）(IN)
	'************************************************************************
	Public Sub AddCommonVarchar(ByVal vValue, ByVal vLength)
		Call AddVarchar(True, True, False, True, False, vValue, vLength)
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub AddCommonNumeric
	'*  機能概要    : 数値型として情報追加（asCreateSQL_Where_AllJyoken用）
	'*  引数        : ByVal vValue      : 値(IN)
	'*              : ByVal vTotalDigit : 桁数（整数+小数）(IN)
	'*              : ByVal vDecDigit   : 小数部桁数(IN)
	'************************************************************************
	Public Sub AddCommonNumeric(ByVal vValue, ByVal vTotalDigit, ByVal vDecDigit)
		Call AddNumeric(True, True, False, True, False, vValue, vTotalDigit, vDecDigit)
	End Sub
	'************************************************************************
	'*  関数名      : Public Sub AddCommonMoney
	'*  機能概要    : Money型として情報追加（asCreateSQL_Where_AllJyoken用）
	'*  引数        : ByVal vValue      : 値(IN)
	'************************************************************************
	Public Sub AddCommonMoney(ByVal vValue)
		Call AddMoney(True, True, False, True, False, vValue)
	End Sub
	
End Class
%>
