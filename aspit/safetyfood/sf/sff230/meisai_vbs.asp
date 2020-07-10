<!-- Rev20.7.10 meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
	
	'■変数宣言
	'明細件数
	Dim apMeisai_MeisaiCount
	'表示対象ページ数
	Dim apMeisai_CurrentPage
	'表示明細数
	Dim apMeisai_DispCount
	
	'明細表示用情報の保持配列
	Dim apMeisai_InfoCnt
	Dim apMeisai_InfoTbl()
	
	'ページ情報表示用配列
	' 列0 : ID
	' 列1 : 表示文字列
	Dim apMeisai_PageCnt
	Dim apMeisai_PageTbl()
	
	
	'■定数宣言
	'見積一覧の配列インデックス
	Const P_CON_MEISAI_MITUMORI_ORDER            = 0	'表示番号
	Const P_CON_MEISAI_MITUMORI_MITUMORI_NUM     = 1	'見積書番号
	Const P_CON_MEISAI_MITUMORI_TANTOU           = 2	'担当者
	Const P_CON_MEISAI_MITUMORI_MITUMORI_SAKI    = 3	'見積先[得意先/量販店]
	Const P_CON_MEISAI_MITUMORI_TOKUISAKI_NAME   = 4	'得意先名
	Const P_CON_MEISAI_MITUMORI_GYOTAI_NAME      = 5	'業態名
	Const P_CON_MEISAI_MITUMORI_SHOHIN_NAME      = 6	'商品名
	Const P_CON_MEISAI_MITUMORI_SHOHIN_COUNT     = 7	'商品数
	Const P_CON_MEISAI_MITUMORI_SAIYO_COUNT      = 8	'採用数
	Const P_CON_MEISAI_MITUMORI_MITUMORI_DATE    = 9	'提出日
	Const P_CON_MEISAI_MITUMORI_SELECTED_FLAG    = 10	'選択フラグ
	Const P_CON_MEISAI_MITUMORI_HEADER_KEY_TITLE = 11	'ヘッダー名称
	Const P_CON_MEISAI_MITUMORI_HEADER_KEY_CODE  = 12	'ヘッダーブレイクするキーCD
	Const P_CON_MEISAI_MITUMORI_HEADER_KEY_NAME  = 13	'ヘッダーブレイクするキー名称

	'商品一覧の配列インデックス
	Const P_CON_MEISAI_SHOHIN_DISPLAY_NUM      = 0	'表示番号
	Const P_CON_MEISAI_SHOHIN_ORDER            = 1	'表示順
	Const P_CON_MEISAI_SHOHIN_IMAGE_FILE_NAME  = 2	'画像ファイル名
	Const P_CON_MEISAI_SHOHIN_NAME             = 3	'商品名
	Const P_CON_MEISAI_SHOHIN_JAN_CODE         = 4	'JANコード
	Const P_CON_MEISAI_SHOHIN_KK_CODE          = 5	'国分商品コード
	Const P_CON_MEISAI_SHOHIN_MAKER_NAME       = 6	'メーカー名
	Const P_CON_MEISAI_SHOHIN_KIKAKU           = 7	'規格
	Const P_CON_MEISAI_SHOHIN_IRISU            = 8	'入数
	Const P_CON_MEISAI_SHOHIN_MITUMORI_NUM     = 9	'見積書番号
	Const P_CON_MEISAI_SHOHIN_TANTOU           = 10	'担当者
	Const P_CON_MEISAI_SHOHIN_MITUMORI_SAKI    = 11	'見積先
	Const P_CON_MEISAI_SHOHIN_TOKUISAKI_NAME   = 12	'得意先名
	Const P_CON_MEISAI_SHOHIN_GYOTAI_NAME      = 13	'業態名
	Const P_CON_MEISAI_SHOHIN_MITUMORI_DATE    = 14	'提出日
	Const P_CON_MEISAI_SHOHIN_TANKA            = 15	'生販単価
	Const P_CON_MEISAI_SHOHIN_NOUKA            = 16	'納価
	Const P_CON_MEISAI_SHOHIN_GENKAIRIEKI      = 17	'限界利益
	Const P_CON_MEISAI_SHOHIN_MITUMORI_COUNT   = 18	'見積書件数
	Const P_CON_MEISAI_SHOHIN_SELECTED_FLAG    = 19	'選択フラグ
	Const P_CON_MEISAI_SHOHIN_SAIYOU_FLAG      = 20	'採用情報
	Const P_CON_MEISAI_SHOHIN_HEADER_KEY_TITLE = 21	'ヘッダー名称
	Const P_CON_MEISAI_SHOHIN_HEADER_KEY_CODE  = 22	'ヘッダーブレイクするキーCD
	Const P_CON_MEISAI_SHOHIN_HEADER_KEY_NAME  = 23	'ヘッダーブレイクするキー名称
	Const P_CON_MEISAI_SHOHIN_JI_CODE          = 24	'JIコード
%>

<%
Function afInitialize_Meisai()
'************************************************************************
'*  関数名　　: Function afInitialize_Meisai() 
'*  機能概要　: 明細画面の初期処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev12.11.6 新規作成 by 神田
'*            : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	Dim xSql
	Dim xKeySql
	Dim xCount
	Dim xTempCnt
	Dim xTempTbl()
	
	afInitialize_Meisai = False

On Error Resume Next

	'--------------------------------------------------
	' 表示ページ情報を取得
	'--------------------------------------------------
	apMeisai_CurrentPage = CInt(Trim(CStr(Request("hidCurrentPage"))))
	apMeisai_DispCount   = CInt(Trim(CStr(Request("hidDispCnt"))))


	If CInt(Trim(CStr(Request("hidMeisaiKubun")))) = P_CON_MEISAI_KUBUN_SHOHIN Then
	'--------------------------------------------------
	' 商品明細画面表示用のため、WM_DFS検索結果を登録
	' ※KK商品コードが存在するもの AND ワークに存在しないもの のみ
	'--------------------------------------------------
		xSql = ""
		xSql = xSql & "INSERT INTO WM_DFS検索結果"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , JIコード"
		xSql = xSql & "     , JANメーカーコード"
		xSql = xSql & "     , メーカーコード"
		xSql = xSql & "     , カテゴリーコード_大"
		xSql = xSql & "     , カテゴリーコード_中"
		xSql = xSql & "     , カテゴリーコード_小"
		xSql = xSql & "     , 選択フラグ"
		xSql = xSql & "     , 表示順"
		xSql = xSql & "     ) "
		xSql = xSql & "SELECT DISTINCT"
		xSql = xSql & "       WUR_K_見積検索結果.SESSIONID"
		xSql = xSql & "     , WUR_K_見積検索結果.作成日時"
		xSql = xSql & "     , M_DFS_U商品情報_検索.JIコード"
		xSql = xSql & "     , M_DFS_U商品情報_検索.JANメーカーコード"	'↓↓↓↓↓
		xSql = xSql & "     , M_DFS_U商品情報_検索.メーカーコード"		'
		xSql = xSql & "     , M_DFS_U商品情報_検索.カテゴリーコード_大"	'使用しないがPK違反防止のため
		xSql = xSql & "     , M_DFS_U商品情報_検索.カテゴリーコード_中"	'
		xSql = xSql & "     , M_DFS_U商品情報_検索.カテゴリーコード_小"	'↑↑↑↑↑
		xSql = xSql & "     , 0 AS 選択フラグ"
		xSql = xSql & "     , MIN(WUR_K_見積検索結果.表示順) AS 表示順"
		xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
		
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       UR_K見積書HF WITH(NOLOCK) "
		xSql = xSql & "    ON UR_K見積書HF.仕入先CD   = " & Session("wk_ComCD")
		xSql = xSql & "   AND UR_K見積書HF.見積書番号 = WUR_K_見積検索結果.見積書番号"
		
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       UR_K見積書MF WITH(NOLOCK) "
		xSql = xSql & "    ON UR_K見積書MF.仕入先CD   = " & Session("wk_ComCd")
		xSql = xSql & "   AND UR_K見積書MF.見積書番号 = WUR_K_見積検索結果.見積書番号"
		xSql = xSql & "   AND UR_K見積書MF.行番号     = WUR_K_見積検索結果.行番号"
		
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       UM_K会計単位マスタ WITH(NOLOCK) "
		xSql = xSql & "    ON UM_K会計単位マスタ.仕入先CD = " & Session("wk_ComCD")
		xSql = xSql & "   AND UM_K会計単位マスタ.会計単位 = UR_K見積書HF.会計単位"
		
		xSql = xSql & " INNER JOIN "
		xSql = xSql & "       M_DFS_U商品情報_検索 WITH(NOLOCK) "
		xSql = xSql & "    ON M_DFS_U商品情報_検索.グループコード = UM_K会計単位マスタ.グループコード"
		xSql = xSql & "   AND M_DFS_U商品情報_検索.自社商品コード = UR_K見積書MF.国分商品コード"
		xSql = xSql & "   AND ISNULL(UR_K見積書MF.国分商品コード,'') <> ''"
		
		xSql = xSql & " WHERE WUR_K_見積検索結果.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & agstrDefault_WorkDateTime & "'"
		xSql = xSql & "   AND WUR_K_見積検索結果.行番号    <> 0"
		xSql = xSql & "   AND NOT EXISTS (SELECT 'X'"
		xSql = xSql & "                     FROM WM_DFS検索結果"
		xSql = xSql & "                    WHERE WM_DFS検索結果.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "                      AND WM_DFS検索結果.作成日時  = '" & agstrDefault_WorkDateTime & "'"
		xSql = xSql & "                      AND WM_DFS検索結果.JIコード  = M_DFS_U商品情報_検索.JIコード"
		xSql = xSql & "                  )"
		xSql = xSql & " GROUP BY "
		xSql = xSql & "       WUR_K_見積検索結果.SESSIONID"
		xSql = xSql & "     , WUR_K_見積検索結果.作成日時"
		xSql = xSql & "     , M_DFS_U商品情報_検索.JIコード"
		xSql = xSql & "     , M_DFS_U商品情報_検索.JANメーカーコード"	'↓↓↓↓↓
		xSql = xSql & "     , M_DFS_U商品情報_検索.メーカーコード"		'
		xSql = xSql & "     , M_DFS_U商品情報_検索.カテゴリーコード_大"	'使用しないがPK違反防止のため
		xSql = xSql & "     , M_DFS_U商品情報_検索.カテゴリーコード_中"	'
		xSql = xSql & "     , M_DFS_U商品情報_検索.カテゴリーコード_小"	'↑↑↑↑↑

		objConn.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
		objConn.execute xSql, xCount
		If err <> 0 Then
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		End If

	'--------------------------------------------------
	' WM_DFS検索結果の選択フラグをリセット
	'--------------------------------------------------
		xSql = ""
		xSql = xSql & "UPDATE WM_DFS検索結果"
		xSql = xSql & "   SET WM_DFS検索結果.選択フラグ = 0"
		xSql = xSql & "  FROM WM_DFS検索結果"
		xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND WM_DFS検索結果.作成日時  = '" & agstrDefault_WorkDateTime & "'"
		objConn.CommandTimeout = P_CON_DB_COMMAND_TIMEOUT
		objConn.execute xSql, xCount
		If err <> 0 Then
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		End If
	End If


	'--------------------------------------------------
	' 明細件数を取得
	'--------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT MAX(表示番号)"
	xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_MITUMORI
			'見積一覧
			xSql = xSql & "   AND WUR_K_見積検索結果.行番号    = 0"
		Case P_CON_MEISAI_KUBUN_SHOHIN
			'商品一覧
			xSql = xSql & "   AND WUR_K_見積検索結果.行番号    <> 0"
	End Select
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, xTempCnt, xTempTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
	End Select
	apMeisai_MeisaiCount = CLng(xTempTbl(0, 0))
	
	
	'--------------------------------------------------
	' 明細表示用情報を取得(表示区分によってSQLを変更)
	'--------------------------------------------------
	xKeySql = ""
	Select Case CInt(Trim(CStr(Request("hidOutputTanni"))))
		Case P_CON_OUTPUT_TANNI_NOTHING
		'なし
			xKeySql = xKeySql & " , '' AS キータイトル"
			xKeySql = xKeySql & " , 0 AS キーコード"
			xKeySql = xKeySql & " , '' AS キー名称"
		Case P_CON_OUTPUT_TANNI_TANTOU
		'担当者別
			xKeySql = xKeySql & " , '担当者' AS キータイトル"
			xKeySql = xKeySql & " , CASE WHEN UM_Kユーザーマスタ.ユーザーID IS NULL THEN 'マスタ無し' ELSE UM_Kユーザーマスタ.ユーザーID END AS キーコード"
			xKeySql = xKeySql & " , ISNULL(UM_Kユーザーマスタ.[社員氏名漢字（姓）],'') + ISNULL(UM_Kユーザーマスタ.[社員氏名漢字（名）],'') AS キー名称"
		Case P_CON_OUTPUT_TANNI_TOKUISAKI
		'得意先別
			xKeySql = xKeySql & " , CASE WHEN UR_K見積書HF.見積先 = 1"
			xKeySql = xKeySql & "        THEN '得意先'"
			xKeySql = xKeySql & "        ELSE '量販店'"
			xKeySql = xKeySql & "   END  AS キータイトル"
			xKeySql = xKeySql & " , CASE WHEN UR_K見積書HF.見積先 = 1"
			xKeySql = xKeySql & "        THEN CASE WHEN UM_K得意先マスタ.得意先コード IS NULL THEN 'マスタ無し' ELSE UM_K得意先マスタ.得意先コード END"
			xKeySql = xKeySql & "        ELSE CASE WHEN UM_K量販店マスタ.量販店コード IS NULL THEN 'マスタ無し' ELSE UM_K量販店マスタ.量販店コード END"
			xKeySql = xKeySql & "   END  AS キーコード"
			xKeySql = xKeySql & " , CASE WHEN UR_K見積書HF.見積先 = 1"
			xKeySql = xKeySql & "        THEN ISNULL(UM_K得意先マスタ.検索用得意先名漢字名,'')"
			xKeySql = xKeySql & "        ELSE ISNULL(UM_K量販店マスタ.量販店名称漢字,'')"
			xKeySql = xKeySql & "   END  AS キー名称"
		Case P_CON_OUTPUT_TANNI_GYOTAI
		'業態別
			xKeySql = xKeySql & " , '業態' AS キータイトル"
			xKeySql = xKeySql & " , CASE WHEN UM_K業態マスタ.業態コード IS NULL THEN '無し' ELSE UM_K業態マスタ.業態コード END AS キーコード"
			xKeySql = xKeySql & " , ISNULL(UM_K業態マスタ.業態名,'') AS キー名称"
	End Select
	xSql = ""
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_MITUMORI
			'見積一覧
			xSql = xSql & "SELECT WUR_K_見積検索結果.表示番号"
			xSql = xSql & "     , WUR_K_見積検索結果.見積書番号"
			xSql = xSql & "     , CASE WHEN UM_Kユーザーマスタ.ユーザーID IS NULL"
			xSql = xSql & "            THEN ISNULL(UR_K見積書HF.見積ユーザID,'')"
			xSql = xSql & "            ELSE ISNULL(UM_Kユーザーマスタ.[社員氏名漢字（姓）],'') + ISNULL(UM_Kユーザーマスタ.[社員氏名漢字（名）],'')"
			xSql = xSql & "       END AS 担当者"
			xSql = xSql & "     , CASE WHEN UR_K見積書HF.見積先 = 1 THEN '得意先' ELSE '量販店' END AS 見積先"
			xSql = xSql & "     , UR_K見積書HF.得意先表示名"
			xSql = xSql & "     , ISNULL(UM_K業態マスタ.業態名,'') AS 業態名"
			xSql = xSql & "     , WK_商品名.商品名称"
			xSql = xSql & "     , WK_商品数.商品数"
			xSql = xSql & "     , ISNULL(WK_採用数.採用数,0) AS 採用数"
			xSql = xSql & "     , UR_K見積書HF.提出日 AS 見積日"
			xSql = xSql & "     , WUR_K_見積検索結果.選択フラグ"
			xSql = xSql &         xKeySql
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UR_K見積書HF WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD         = " & Session("wk_ComCd")
			xSql = xSql & "   AND WUR_K_見積検索結果.見積書番号 = UR_K見積書HF.見積書番号"
			xSql = xSql & "   LEFT JOIN"
			xSql = xSql & "        UM_Kユーザーマスタ WITH(NOLOCK) "
			xSql = xSql & "     ON UR_K見積書HF.仕入先CD     = UM_Kユーザーマスタ.仕入先CD"
			xSql = xSql & "    AND UR_K見積書HF.見積ユーザID = UM_Kユーザーマスタ.ユーザーID"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K得意先マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD     = UM_K得意先マスタ.仕入先CD"
			xSql = xSql & "   AND UR_K見積書HF.会計単位     = UM_K得意先マスタ.会計単位"
			xSql = xSql & "   AND UR_K見積書HF.得意先コード = UM_K得意先マスタ.得意先コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K量販店マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD     = UM_K量販店マスタ.仕入先CD"
			xSql = xSql & "   AND UR_K見積書HF.会計単位     = UM_K量販店マスタ.会計単位"
			xSql = xSql & "   AND UR_K見積書HF.得意先コード = UM_K量販店マスタ.量販店コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K業態マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K得意先マスタ.仕入先CD        = UM_K業態マスタ.仕入先CD"
			xSql = xSql & "   AND CASE WHEN UM_K得意先マスタ.[新 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','') THEN UM_K得意先マスタ.[新 業態コード]"
			xSql = xSql & "            WHEN UM_K得意先マスタ.[旧 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','')"
			xSql = xSql & "                 AND"
			xSql = xSql & "                 REPLACE(UR_K見積書HF.単価基準日,'/','') < UM_K得意先マスタ.[新 適用開始日] THEN UM_K得意先マスタ.[旧 業態コード]"
			xSql = xSql & "       END = UM_K業態マスタ.業態コード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       ( SELECT 仕入先CD"
			xSql = xSql & "              , 見積書番号"
			xSql = xSql & "              , 商品名称"
			xSql = xSql & "           FROM UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "          WHERE 行番号 = 1"
			xSql = xSql & "       ) AS WK_商品名"
			xSql = xSql & "    ON WK_商品名.仕入先CD            = " & Session("wk_ComCd")
			xSql = xSql & "   AND WUR_K_見積検索結果.見積書番号 = WK_商品名.見積書番号"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       ( SELECT 仕入先CD"
			xSql = xSql & "              , 見積書番号"
			xSql = xSql & "              , COUNT(行番号) AS 商品数"
			xSql = xSql & "           FROM UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "          GROUP BY 仕入先CD"
			xSql = xSql & "                 , 見積書番号"
			xSql = xSql & "       ) AS WK_商品数"
			xSql = xSql & "    ON WK_商品数.仕入先CD            = " & Session("wk_ComCd")
			xSql = xSql & "   AND WUR_K_見積検索結果.見積書番号 = WK_商品数.見積書番号"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       ( SELECT 仕入先CD"
			xSql = xSql & "              , 見積書番号"
			xSql = xSql & "              , COUNT(行番号) AS 採用数"
			xSql = xSql & "           FROM UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "          WHERE 採用情報 = 1"
			xSql = xSql & "          GROUP BY 仕入先CD"
			xSql = xSql & "                 , 見積書番号"
			xSql = xSql & "       ) AS WK_採用数"
			xSql = xSql & "    ON WK_採用数.仕入先CD            = " & Session("wk_ComCd")
			xSql = xSql & "   AND WUR_K_見積検索結果.見積書番号 = WK_採用数.見積書番号"
			xSql = xSql & " WHERE WUR_K_見積検索結果.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & agstrDefault_WorkDateTime & "'"
			xSql = xSql & "   AND WUR_K_見積検索結果.行番号    = 0 "

		Case P_CON_MEISAI_KUBUN_SHOHIN
			'商品一覧
			xSql = xSql & "SELECT WUR_K_見積検索結果.表示番号"
			xSql = xSql & "     , WUR_K_見積検索結果.表示順"
			xSql = xSql & "     , IsNull(MNT_DFS画像PATH.画像保存path, '') AS ファイル名"
			xSql = xSql & "     , CASE WHEN UM_K商品マスタ基本属性部.仕入先CD IS NULL"
			xSql = xSql & "            THEN UR_K見積書MF.商品名称"
			xSql = xSql & "            ELSE ISNULL(UM_K商品マスタ基本属性部.商品名漢字,'')"
			xSql = xSql & "       END AS 商品名称"
			xSql = xSql & "     , CASE WHEN UM_K商品マスタ基本属性部.仕入先CD IS NULL"
			xSql = xSql & "            THEN UR_K見積書MF.JANコード"
			xSql = xSql & "            ELSE ISNULL(UM_K商品マスタ基本属性部.ＪＡＮコード,'')"
			xSql = xSql & "       END AS JANコード"
			xSql = xSql & "     , UR_K見積書MF.国分商品コード"
			xSql = xSql & "     , CASE WHEN UM_Kメーカーマスタ.仕入先CD IS NULL"
			xSql = xSql & "            THEN ISNULL(UM_K商品マスタ基本属性部.メーカーコード,'')"
			xSql = xSql & "            ELSE ISNULL(UM_Kメーカーマスタ.メーカー漢字名称,'')"
			xSql = xSql & "       END AS メーカー表示名称"
			xSql = xSql & "     , CASE WHEN UM_K商品マスタ基本属性部.仕入先CD IS NULL"
			xSql = xSql & "            THEN UR_K見積書MF.規格"
			xSql = xSql & "            ELSE ISNULL(UM_K商品マスタ基本属性部.規格漢字,'')"
			xSql = xSql & "       END AS 規格"
			xSql = xSql & "     , CASE WHEN UM_K商品マスタ基本属性部.仕入先CD IS NULL"
			xSql = xSql & "            THEN UR_K見積書MF.入数"
			xSql = xSql & "            ELSE ISNULL(UM_K商品マスタ基本属性部.入数,'')"
			xSql = xSql & "       END AS 入数"
			xSql = xSql & "     , WUR_K_見積検索結果.見積書番号"
			xSql = xSql & "     , CASE WHEN UM_Kユーザーマスタ.ユーザーID IS NULL"
			xSql = xSql & "            THEN ISNULL(UR_K見積書HF.見積ユーザID,'')"
			xSql = xSql & "            ELSE ISNULL(UM_Kユーザーマスタ.[社員氏名漢字（姓）],'') + ISNULL(UM_Kユーザーマスタ.[社員氏名漢字（名）],'')"
			xSql = xSql & "       END AS 担当者"
			xSql = xSql & "     , CASE WHEN UR_K見積書HF.見積先 = 1 THEN '得意先' ELSE '量販店' END AS 見積先"
			xSql = xSql & "     , UR_K見積書HF.得意先表示名"
			xSql = xSql & "     , ISNULL(UM_K業態マスタ.業態名,'') AS 業態名"
			xSql = xSql & "     , UR_K見積書HF.提出日 AS 見積日"
			xSql = xSql & "     , UR_K見積書MF.生販単価"
			xSql = xSql & "     , UR_K見積書MF.納価"
			xSql = xSql & "     , UR_K見積書MF.限界利益"
			xSql = xSql & "     , WK_件数.見積書件数"
			xSql = xSql & "     , WUR_K_見積検索結果.選択フラグ"
			xSql = xSql & "     , ISNULL(UR_K見積書MF.採用情報,0) AS 採用情報"
			xSql = xSql &         xKeySql
			xSql = xSql & "     , ISNULL(M_DFS_U商品情報_検索.JIコード, '') AS JIコード"
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UR_K見積書HF WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD         = " & Session("wk_ComCd")
			xSql = xSql & "   AND WUR_K_見積検索結果.見積書番号 = UR_K見積書HF.見積書番号"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD   = UR_K見積書MF.仕入先CD"
			xSql = xSql & "   AND UR_K見積書HF.見積書番号 = UR_K見積書MF.見積書番号"
			xSql = xSql & "   AND WUR_K_見積検索結果.行番号 = UR_K見積書MF.行番号"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_Kユーザーマスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD     = UM_Kユーザーマスタ.仕入先CD"
			xSql = xSql & "   AND UR_K見積書HF.見積ユーザID = UM_Kユーザーマスタ.ユーザーID"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K会計単位マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K会計単位マスタ.仕入先CD = " & Session("wk_ComCD")
			xSql = xSql & "   AND UM_K会計単位マスタ.会計単位 = UR_K見積書HF.会計単位"
			
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       M_DFS_U商品情報_検索 WITH(NOLOCK) "
			xSql = xSql & "    ON M_DFS_U商品情報_検索.グループコード = UM_K会計単位マスタ.グループコード"
			xSql = xSql & "   AND M_DFS_U商品情報_検索.自社商品コード = UR_K見積書MF.国分商品コード"
			xSql = xSql & "   AND ISNULL(UR_K見積書MF.国分商品コード,'') <> ''"
			
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD       = UR_K見積書MF.仕入先CD"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = UM_K会計単位マスタ.グループコード"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.国分商品コード = UR_K見積書MF.国分商品コード"
			xSql = xSql & "   AND ISNULL(UR_K見積書MF.国分商品コード,'') <> ''"
			
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       UM_Kメーカーマスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD       = UM_Kメーカーマスタ.仕入先CD"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.メーカーコード = UM_Kメーカーマスタ.メーカーコード"
			xSql = xSql & "   AND ISNULL(UR_K見積書MF.国分商品コード,'') <> ''"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K得意先マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD     = UM_K得意先マスタ.仕入先CD"
			xSql = xSql & "   AND UR_K見積書HF.会計単位     = UM_K得意先マスタ.会計単位"
			xSql = xSql & "   AND UR_K見積書HF.得意先コード = UM_K得意先マスタ.得意先コード"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K量販店マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD     = UM_K量販店マスタ.仕入先CD"
			xSql = xSql & "   AND UR_K見積書HF.会計単位     = UM_K量販店マスタ.会計単位"
			xSql = xSql & "   AND UR_K見積書HF.得意先コード = UM_K量販店マスタ.量販店コード"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K業態マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K得意先マスタ.仕入先CD        = UM_K業態マスタ.仕入先CD"
			xSql = xSql & "   AND CASE WHEN UM_K得意先マスタ.[新 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','') THEN UM_K得意先マスタ.[新 業態コード]"
			xSql = xSql & "            WHEN UM_K得意先マスタ.[旧 適用開始日] <= REPLACE(UR_K見積書HF.単価基準日,'/','')"
			xSql = xSql & "            AND"
			xSql = xSql & "            REPLACE(UR_K見積書HF.単価基準日,'/','') < UM_K得意先マスタ.[新 適用開始日] THEN UM_K得意先マスタ.[旧 業態コード]"
			xSql = xSql & "       END = UM_K業態マスタ.業態コード"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS画像PATH WITH(NOLOCK) "
			xSql = xSql & "    ON MNT_DFS画像PATH.仕入先CD = " & Session("wk_ComCd")
			xSql = xSql & "   AND CASE WHEN UM_K商品マスタ基本属性部.仕入先CD IS NULL THEN ISNULL(M_DFS_U商品情報_検索.JIコード, '')"
			xSql = xSql & "            ELSE ISNULL(UM_K商品マスタ基本属性部.JIコード,'') "
			xSql = xSql & "        END = MNT_DFS画像PATH.JIコード "
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       ( SELECT SESSIONID"
			xSql = xSql & "              , 作成日時"
			xSql = xSql & "              , 表示番号"
			xSql = xSql & "              , COUNT(表示番号) AS 見積書件数"
			xSql = xSql & "           FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "          WHERE 行番号 <> 0 "
			xSql = xSql & "          GROUP BY SESSIONID"
			xSql = xSql & "                 , 作成日時"
			xSql = xSql & "                 , 表示番号"
			xSql = xSql & "       ) WK_件数"
			xSql = xSql & "    ON WUR_K_見積検索結果.SESSIONID = WK_件数.SESSIONID"
			xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = WK_件数.作成日時"
			xSql = xSql & "   AND WUR_K_見積検索結果.表示番号  = WK_件数.表示番号"
			
			xSql = xSql & " WHERE WUR_K_見積検索結果.SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & agstrDefault_WorkDateTime & "'"
			xSql = xSql & "   AND WUR_K_見積検索結果.行番号    <> 0 "
	End Select
	xSql = xSql & "   AND WUR_K_見積検索結果.表示番号 BETWEEN " & (apMeisai_DispCount*(apMeisai_CurrentPage-1))+1 & " AND " & apMeisai_DispCount*apMeisai_CurrentPage
	xSql = xSql & " ORDER BY WUR_K_見積検索結果.表示順"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apMeisai_InfoCnt, apMeisai_InfoTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			agintDefault_ErrCd = 10
			Exit Function
	End Select
	
	
	'--------------------------------------------------
	' ページ表示配列を取得(表示区分によってSQLを変更)
	'--------------------------------------------------
	xSql = ""
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_MITUMORI
			'見積一覧
			xSql = xSql & "SELECT WUR_K_見積検索結果.見積書番号"
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & " WHERE WUR_K_見積検索結果.行番号 = 0 "
		Case P_CON_MEISAI_KUBUN_SHOHIN
			'商品一覧
			xSql = xSql & "SELECT CASE WHEN UM_K商品マスタ基本属性部.仕入先CD IS NULL"
			xSql = xSql & "            THEN UR_K見積書MF.商品名称"
			xSql = xSql & "            ELSE ISNULL(UM_K商品マスタ基本属性部.商品名漢字,'')"
			xSql = xSql & "       END AS 商品名称"
			xSql = xSql & "  FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			
			xSql = xSql & " INNER JOIN"
			xSql = xSql & "       (SELECT SESSIONID"
			xSql = xSql & "             , 作成日時"
			xSql = xSql & "             , 表示番号"
			xSql = xSql & "             , MIN(表示順) AS 表示順"
			xSql = xSql & "          FROM WUR_K_見積検索結果 WITH(NOLOCK) "
			xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
			xSql = xSql & "           AND 作成日時  = '" & agstrDefault_WorkDateTime & "'"
			xSql = xSql & "           AND 行番号 <> 0"
			xSql = xSql & "         GROUP BY SESSIONID,作成日時,表示番号"
			xSql = xSql & "       ) WK_検索結果"
			xSql = xSql & "    ON WUR_K_見積検索結果.SESSIONID = WK_検索結果.SESSIONID"
			xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = WK_検索結果.作成日時"
			xSql = xSql & "   AND WUR_K_見積検索結果.表示順    = WK_検索結果.表示順"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UR_K見積書HF WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書HF.仕入先CD   = " & Session("wk_ComCD")
			xSql = xSql & "   AND UR_K見積書HF.見積書番号 = WUR_K_見積検索結果.見積書番号"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UR_K見積書MF WITH(NOLOCK) "
			xSql = xSql & "    ON UR_K見積書MF.仕入先CD   = " & Session("wk_ComCD")
			xSql = xSql & "   AND UR_K見積書MF.見積書番号 = WUR_K_見積検索結果.見積書番号"
			xSql = xSql & "   AND UR_K見積書MF.行番号     = WUR_K_見積検索結果.行番号"
			
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K会計単位マスタ WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K会計単位マスタ.仕入先CD = " & Session("wk_ComCD")
			xSql = xSql & "   AND UM_K会計単位マスタ.会計単位 = UR_K見積書HF.会計単位"
			
			xSql = xSql & "  LEFT JOIN "
			xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK) "
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD       = UR_K見積書MF.仕入先CD"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = UM_K会計単位マスタ.グループコード"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.国分商品コード = UR_K見積書MF.国分商品コード"
			xSql = xSql & "   AND ISNULL(UR_K見積書MF.国分商品コード,'') <> ''"
			
			xSql = xSql & " WHERE WUR_K_見積検索結果.行番号 <> 0"
	End Select
	xSql = xSql & "   AND WUR_K_見積検索結果.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.作成日時  = '" & agstrDefault_WorkDateTime & "'"
	xSql = xSql & "   AND WUR_K_見積検索結果.表示番号 % " & apMeisai_DispCount & " = 1"
	xSql = xSql & " ORDER BY WUR_K_見積検索結果.表示順"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apMeisai_PageCnt, apMeisai_PageTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Exit Function
		Case SQL_DATA_NONE
			agintDefault_ErrCd = 10
			Exit Function
	End Select
	
	
	'正常終了
	afInitialize_Meisai = True
	
End Function
%>
