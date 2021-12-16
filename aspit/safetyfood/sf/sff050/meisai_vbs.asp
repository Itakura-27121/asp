<!-- Rev 21.12.1 meisai_vbs.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : meisai_vbs.asp
'*  機能概要    : 
'*  備考        : 更新履歴コメント部追記（Rev 20.7.31）
'*  更新履歴    : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*              : Rev 20.12.14 No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064）PB区分名称変更暫定対応 by 鈴木
'*              : Rev 21.12.1 No.210 商品情報検索機能のPBサイン仕様改修（s-1088） by 川上
'*              : Rev 21.12.1 No.275 商品情報検索 要注意仕入先仕様の改修（s-1127） by 川上
'************************************************************************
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
	'商品一覧の配列インデックス
	Const P_CON_MEISAI_SHOHIN_ORDER             = 0		'表示順
	Const P_CON_MEISAI_SHOHIN_JI_CODE           = 1		'JIコード
	Const P_CON_MEISAI_SHOHIN_SELECTED_FLAG     = 2		'選択フラグ
	Const P_CON_MEISAI_SHOHIN_IMG_CAUTION_PASS  = 3		'要注意仕入先画像パス
	Const P_CON_MEISAI_SHOHIN_NAME              = 4		'商品名
	Const P_CON_MEISAI_SHOHIN_KIKAKU            = 5		'規格
	Const P_CON_MEISAI_SHOHIN_IRISU             = 6		'入数
	Const P_CON_MEISAI_SHOHIN_MAKER_FLAG        = 7		'メーカーフラグ(0:JAN 1:国分)
	Const P_CON_MEISAI_SHOHIN_JAN_MAKER_CODE    = 8		'JANメーカーコード
	Const P_CON_MEISAI_SHOHIN_JAN_MAKER_NAME    = 9		'JANメーカー名
	Const P_CON_MEISAI_SHOHIN_MAKER_CODE        = 10	'メーカーコード
	Const P_CON_MEISAI_SHOHIN_MAKER_NAME        = 11	'メーカー名
	Const P_CON_MEISAI_SHOHIN_JAN_CODE          = 12	'JANコード
	Const P_CON_MEISAI_SHOHIN_KK_CODE           = 13	'KKコード
	Const P_CON_MEISAI_SHOHIN_KAIKEI_FLAG       = 14	'会計単位フラグ(0:無 1:未 2:有)
	Const P_CON_MEISAI_SHOHIN_KAIKEI_TANNI      = 15	'会計単位
	Const P_CON_MEISAI_SHOHIN_KAIKEI_TANNI_NAME = 16	'会計単位名
	Const P_CON_MEISAI_SHOHIN_CATEGORY          = 17	'カテゴリ
	Const P_CON_MEISAI_SHOHIN_CATEGORY_CODE_DAI = 18	'カテゴリーコード大
	Const P_CON_MEISAI_SHOHIN_CATEGORY_CODE_CHU = 19	'カテゴリーコード中
	Const P_CON_MEISAI_SHOHIN_CATEGORY_CODE_SHO = 20	'カテゴリーコード小
	Const P_CON_MEISAI_SHOHIN_IMAGE_FILE_NAME   = 21	'画像ファイル名
	Const P_CON_MEISAI_SHOHIN_END_SALE_FLAG     = 22	'終売フラグ
	Const P_CON_MEISAI_SHOHIN_PBSHN_FLAG        = 23	'PBサイン
	Const P_CON_MEISAI_SHOHIN_SHIIRETANKA       = 24	'仕入単価
	Const P_CON_MEISAI_SHOHIN_KOURITANKA        = 25	'小売単価
    Const P_CON_MEISAI_SHOHIN_MAKER_PRODUCT_CODE= 26    'メーカー商品コード
    Const P_CON_MEISAI_SHOHIN_NOTHINGDATA_FLAG  = 27    '空行ﾌﾗｸﾞ
    Const P_CON_MEISAI_SHOHIN_TOUROKU_DATE      = 28    '登録日
    Const P_CON_MEISAI_SHOHIN_HATSUBAI_DATE     = 29    '発売日
    Const P_CON_MEISAI_SHOHIN_RENEWAL_DATE      = 30    'ﾘﾆｭｰｱﾙ日
    Const P_CON_MEISAI_SHOHIN_SYUBAI_DATE       = 31    '終売日
    Const P_CON_MEISAI_SHOHIN_KAKAKU_KAITEI_DATE = 32   '価格改定日
    Const P_CON_MEISAI_SHOHIN_KOSHIN_DATE_LAST  = 33    '更新日
    Const P_CON_MEISAI_SHOHIN_DELETE_FLAG       = 34    '削除フラグ

	'メーカー一覧の配列インデックス
	Const P_CON_MEISAI_MAKER_ORDER              = 0		'表示順
	Const P_CON_MEISAI_MAKER_CODE               = 1		'メーカーコード/JANメーカーコード
	Const P_CON_MEISAI_MAKER_NAME               = 2		'表示名称
	Const P_CON_MEISAI_MAKER_SELECTED_FLAG      = 3		'選択フラグ
	Const P_CON_MEISAI_MAKER_SHN_COUNT          = 4		'商品数
	'カテゴリ一覧の配列インデックス
	Const P_CON_MEISAI_CATEGORY_ORDER           = 0		'表示順
	Const P_CON_MEISAI_CATEGORY_CODE_DAI        = 1		'カテゴリーコード大
	Const P_CON_MEISAI_CATEGORY_CODE_CHU        = 2		'カテゴリーコード中
	Const P_CON_MEISAI_CATEGORY_CODE_SHO        = 3		'カテゴリーコード小
	Const P_CON_MEISAI_CATEGORY_NAME            = 4		'表示名称
	Const P_CON_MEISAI_CATEGORY_SELECTED_FLAG   = 5		'選択フラグ
	Const P_CON_MEISAI_CATEGORY_SHN_COUNT       = 6		'商品数
	
%>

<%
Function afInitialize_Meisai()
'************************************************************************
'*  関数名      : Function afInitialize_Meisai() 
'*  機能概要    : 明細画面の初期処理
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴    : Rev 11.7.24  新規作成 by 鈴木
'*              : Rev 13.9.26  パラメータ化クエリ導入 by 吉村
'*              : Rev 13.10.31 画像ファイル名 取得方法変更 by tamura
'*              : Rev 16.9.26  No.16_037 国分商品検索画面改修 表示順に「指定コード順(該当無し表示)」追加 by 末永
'*              : Rev 16.11.16 No.16_037 国分商品検索画面改修(登録日・発売日・ﾘﾆｭｰｱﾙ日・終売日・価格改定日の追加) by 藤本
'*              : Rev 17.10.5 No.17_050 ｵｰﾌﾟﾝ価格表示対応 by 松尾
'*              : Rev 17.11.13 No.17_065 商品情報検索システム改修_2次 by 矢俣
'*              : Rev 20.7.31  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'*              : Rev 21.12.1 No.210 商品情報検索機能のPBサイン仕様改修（s-1088） by 川上
'*              : Rev 21.12.1 No.275 商品情報検索 要注意仕入先仕様の改修（s-1127） by 川上
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	
	afInitialize_Meisai = False
	
	'--------------------------------------------------
	' 表示ページ情報を取得
	'--------------------------------------------------
	apMeisai_CurrentPage = CInt(Trim(CStr(Request("hidCurrentPage"))))
	apMeisai_DispCount   = CInt(Trim(CStr(Request("hidDispCnt"))))
	
	'--------------------------------------------------
	' 明細件数を取得
	'--------------------------------------------------
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT COUNT(*)"
	xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = ?"
	xSql = xSql & "   AND 作成日時  = ?"
	xSql = xSql & "   AND 表示順 <> 0"
	Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
	Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_SHOHIN
            If CLng(Trim(CStr(Request("hidOrderTarget")))) <> P_CON_HYOJIJUN_SHITEI_CODE Then
    			xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
            Else
                xSql = xSql & "   AND WM_DFS検索結果.検索条件_コード指定 <> 0"
            End If
		Case P_CON_MEISAI_KUBUN_MAKER
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.JANメーカーコード <> ''"
		Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.メーカーコード <> ''"
		Case P_CON_MEISAI_KUBUN_CATEGORY
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
	End Select
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afInitialize_Meisai(meisai_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Set xParameterList = Nothing
			Exit Function
	End Select
	apMeisai_MeisaiCount = CLng(xTempTbl(0, 0))
	
	
	'--------------------------------------------------
	' 明細表示用情報を取得(表示区分によってSQLを変更)
	'--------------------------------------------------
    'UM_K会計単位マスタ.予備エリア1を取得
    Dim apstrMKaikeiTanniYobiEria
    xParameterList.Clear
	xSql = ""
    xSql = xSql & "   SELECT UM_K会計単位マスタ.予備エリア1"
	xSql = xSql & "   FROM UM_Kユーザーマスタ LEFT JOIN UM_K会計単位マスタ WITH(NOLOCK)"
    xSql = xSql & "   ON UM_Kユーザーマスタ.会計単位 = UM_K会計単位マスタ.会計単位"
    xSql = xSql & "   WHERE UM_Kユーザーマスタ.仕入先CD = " & CLng(Session("Wk_ComCd"))
    xSql = xSql & "   AND ユーザーID = '"& CStr(Session("SSOLogonID")) & "'"
    'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afInitialize_Meisai(meisai_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Set xParameterList = Nothing
			Exit Function
		Case SQL_SUCCESS
			apstrMKaikeiTanniYobiEria = xTempTbl(0, 0)
	End Select

	xParameterList.Clear
	xSql = ""
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & "SELECT WM_DFS検索結果.表示順"
			xSql = xSql & "     , WM_DFS検索結果.JIコード"
			xSql = xSql & "     , WM_DFS検索結果.選択ﾌﾗｸﾞ"
			xSql = xSql & "     , CASE WHEN UM_K要注意仕入先商品.予備フラグ1 <> '1' THEN '' ELSE ISNULL(MNT_注意アイコン管理.画像パス,'') END AS 要注意仕入先画像パス"
			xSql = xSql & "     , IsNull(UM_K商品マスタ基本属性部.商品名漢字, M_DFS商品情報_基本.商品名_長) AS メーカー正式商品名"
			xSql = xSql & "     , IsNull(UM_K商品マスタ基本属性部.規格漢字, M_DFS商品情報_基本.規格_漢字) AS 規格"
			xSql = xSql & "     , IsNull(UM_K商品マスタ基本属性部.入数, M_DFS商品情報_ITF.ケース_外装_単品入数) AS 規格"
			xSql = xSql & "     , CASE WHEN UM_Kメーカーマスタ.メーカーコード Is Null"
			xSql = xSql & "            THEN 0"
			xSql = xSql & "            ELSE 1"
			xSql = xSql & "        END AS メーカーフラグ"
			xSql = xSql & "     , WM_DFS検索結果.JANメーカーコード"
			xSql = xSql & "     , CASE WHEN IsNull(MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式名称, '') = '' THEN WM_DFS検索結果.JANメーカーコード ELSE MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式名称 END AS JANメーカー名称"
			xSql = xSql & "     , WM_DFS検索結果.メーカーコード"
			xSql = xSql & "     , WM_DFS検索結果.メーカーコード + IsNull(UM_Kメーカーマスタ.メーカー漢字名称, '') AS メーカー名称"
			xSql = xSql & "     , CASE WHEN 空行ﾌﾗｸﾞ = 1 THEN WM_DFS検索結果.JANコード ELSE IsNull(UM_K商品マスタ基本属性部.JANコード, M_DFS商品情報_基本.共通商品コード) END AS JANコード"
			xSql = xSql & "     , CASE WHEN 空行ﾌﾗｸﾞ = 1 THEN WM_DFS検索結果.自社商品コード ELSE IsNull(UM_K商品マスタ基本属性部.国分商品コード, '') END AS KK商品コード"
			xSql = xSql & "     , CASE WHEN UM_K商品マスタ基本属性部.JIコード Is Null"
			xSql = xSql & "            THEN 0"
			xSql = xSql & "            ELSE CASE WHEN UM_K商品マスタ会計単位別属性部.JIコード Is Null"
			xSql = xSql & "                      THEN 1"
			xSql = xSql & "                      ELSE 2"
			xSql = xSql & "                  END "
			xSql = xSql & "        END AS 会計単位フラグ"
			xSql = xSql & "     , UM_K会計単位マスタ.会計単位"
			xSql = xSql & "     , UM_K会計単位マスタ.会計単位名"
			xSql = xSql & "     , WK_カテゴリ大.分類名称 + ' > ' + WK_カテゴリ中.分類名称 + ' > ' + WK_カテゴリ小.分類名称 AS カテゴリ"
			xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_大"
			xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_中"
			xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_小"
			xSql = xSql & "     , IsNull(MNT_DFS画像PATH.画像保存path, '') AS ファイル名"
			xSql = xSql & "     , CASE WHEN IsNull(IsNull(UM_K商品マスタ基本属性部.終売年月日, Replace(M_DFS商品情報_基本.メーカー終売日, '/', '')), '') = ''"
			xSql = xSql & "            THEN 0"
			xSql = xSql & "            ELSE CASE WHEN IsNull(UM_K商品マスタ基本属性部.終売年月日, Replace(M_DFS商品情報_基本.メーカー終売日, '/', '')) <= ?"
			xSql = xSql & "                      THEN 1"
			xSql = xSql & "                      ELSE 0"
			xSql = xSql & "                  END "
			xSql = xSql & "        END AS 終売フラグ"
			Call xParameterList.AddVarchar(Replace(Trim(CStr(Request("hidKijyunDate"))), "/", ""), 8)	'メーカー終売日:Varchar(8)
			xSql = xSql & "     , CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL"
			xSql = xSql & "       THEN (CASE [M_DFS商品情報_基本].[PB／NB分類コード] WHEN 2 THEN '国分オリジナル商品' WHEN 3 THEN '留型' WHEN 4 THEN '手印' WHEN 8 THEN '物流受託用' WHEN 9 THEN 'PB（企業PB）' ELSE '' END)"
			xSql = xSql & "       ELSE (CASE [UM_K商品マスタ基本属性部].[ＰＢサイン] WHEN 2 THEN '国分オリジナル商品' WHEN 3 THEN '留型' WHEN 4 THEN '手印' WHEN 8 THEN '物流受託用' WHEN 9 THEN 'PB（企業PB）' ELSE '' END)"
			xSql = xSql & "       END AS ＰＢサイン"
			xSql = xSql & "     , [dbo].[fn_FormatMoney2](CASE WHEN UM_K商品マスタ仕入先別属性部.新_適用開始日 <= ?"
			xSql = xSql & "       THEN CASE WHEN UM_K商品マスタ仕入先別属性部.新_ケース単価優先サイン = '1' THEN UM_K商品マスタ仕入先別属性部.新_ケース仕入単価 ELSE UM_K商品マスタ仕入先別属性部.新_バラ仕入単価 END"
			xSql = xSql & "       ELSE CASE WHEN UM_K商品マスタ仕入先別属性部.旧_ケース単価優先サイン = '1' THEN UM_K商品マスタ仕入先別属性部.旧_ケース仕入単価 ELSE UM_K商品マスタ仕入先別属性部.旧_バラ仕入単価 END"
			xSql = xSql & "       END) AS 仕入単価"
			Call xParameterList.AddVarchar(Replace(Trim(CStr(Request("hidKijyunDate"))), "/", ""), 8)	'新_適用開始日:Varchar(8)
            xSql = xSql & "     , CASE WHEN NOT [UM_K商品マスタ基本属性部].[JIコード] IS NULL "
		    xSql = xSql & "       THEN CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日], '') <= ?) AND ISNULL([UM_K商品マスタ仕入先別属性部].[新_バラ小売単価], 0) <> 0 "
    		Call xParameterList.AddVarchar(Replace(Trim(CStr(Request("hidKijyunDate"))), "/", ""), 8)	'新_適用開始日:Varchar(8)
		    xSql = xSql & "	           THEN [dbo].[fn_FormatMoney2]([UM_K商品マスタ仕入先別属性部].[新_バラ小売単価]) "
		    xSql = xSql & "	           ELSE CASE WHEN (ISNULL([UM_K商品マスタ仕入先別属性部].[新_適用開始日], '') > ?) AND ISNULL([UM_K商品マスタ仕入先別属性部].[旧_バラ小売単価], 0) <> 0 "
            Call xParameterList.AddVarchar(Replace(Trim(CStr(Request("hidKijyunDate"))), "/", ""), 8)	'新_適用開始日:Varchar(8)
		    xSql = xSql & "		            THEN [dbo].[fn_FormatMoney2]([UM_K商品マスタ仕入先別属性部].[旧_バラ小売単価]) "
		    xSql = xSql & "		            ELSE CASE WHEN (ISNULL([UM_K商品マスタ基本属性部].[新メーカー希望小売価格適用開始日], '') <= ?) "
            Call xParameterList.AddVarchar(Replace(Trim(CStr(Request("hidKijyunDate"))), "/", ""), 8)	'新_適用開始日:Varchar(8)
		    xSql = xSql & "	                     THEN CASE WHEN [UM_K商品マスタ基本属性部].[新オープン価格フラグ] = '1' "
		    xSql = xSql & "                           THEN 'ｵｰﾌﾟﾝ価格' "
            xSql = xSql & "                           ELSE [dbo].[fn_FormatMoney2]([UM_K商品マスタ基本属性部].[新メーカー希望小売バラ価格]) "
		    xSql = xSql & "	                          END "
		    xSql = xSql & "	                     ELSE CASE WHEN [UM_K商品マスタ基本属性部].[旧オープン価格フラグ] = '1' "
		    xSql = xSql & "	                          THEN 'ｵｰﾌﾟﾝ価格' "
            xSql = xSql & "                           ELSE [dbo].[fn_FormatMoney2]([UM_K商品マスタ基本属性部].[旧メーカー希望小売バラ価格]) "
		    xSql = xSql & "	                          END "
		    xSql = xSql & "		                 END "
		    xSql = xSql & "	                END "
		    xSql = xSql & "            END "
		    xSql = xSql & "       ELSE CASE WHEN [M_DFS商品情報_酒類_調理_価格].[JIコード] IS NULL "
		    xSql = xSql & "	           THEN '' "
		    xSql = xSql & "	           ELSE CASE WHEN [M_DFS商品情報_酒類_調理_価格].[オープン価格サイン] = '1' "
		    xSql = xSql & "	                THEN 'ｵｰﾌﾟﾝ価格' "
		    xSql = xSql & "	                ELSE CASE WHEN (ISNULL([M_DFS商品情報_酒類_調理_価格].[新価格適用日], '') <= ?) "
            Call xParameterList.AddVarchar(Replace(Trim(CStr(Request("hidKijyunDate"))), "/", ""), 8)	'新_適用開始日:Varchar(8)
		    xSql = xSql & "	                     THEN [dbo].[fn_FormatMoney2]([M_DFS商品情報_酒類_調理_価格].[メーカー希望小売価格]) "
		    xSql = xSql & "	                     ELSE [dbo].[fn_FormatMoney2]([M_DFS商品情報_酒類_調理_価格].[旧小売価格]) "
		    xSql = xSql & "	                     END "
		    xSql = xSql & "	                END "
		    xSql = xSql & "            END "
		    xSql = xSql & "       END AS 小売単価 "
            xSql = xSql & "     , WM_DFS検索結果.メーカー商品コード"
            xSql = xSql & "     , WM_DFS検索結果.空行ﾌﾗｸﾞ"
			xSql = xSql & "     , CASE WHEN [UM_K商品マスタ基本属性部].[登録年月日]<>''"
			xSql = xSql & "            THEN SUBSTRING([UM_K商品マスタ基本属性部].[登録年月日],1,4) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[登録年月日],5,2) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[登録年月日],7,2) "
			xSql = xSql & "            ELSE '' "
			xSql = xSql & "            END	AS [登録日] "
			xSql = xSql & "     , CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL "
			xSql = xSql & "            THEN (CASE WHEN [M_DFS商品情報_基本].[メーカー発売日]<>'' "
			xSql = xSql & "                       THEN SUBSTRING([M_DFS商品情報_基本].[メーカー発売日],1,4) + '/' + SUBSTRING([M_DFS商品情報_基本].[メーカー発売日],5,2) + '/' + SUBSTRING([M_DFS商品情報_基本].[メーカー発売日],7,2) "
			xSql = xSql & "                       ELSE '' "
			xSql = xSql & "                  END) "
			xSql = xSql & "            ELSE (CASE WHEN [UM_K商品マスタ基本属性部].[発売年月日]<>'' "
			xSql = xSql & "                  THEN + SUBSTRING([UM_K商品マスタ基本属性部].[発売年月日],1,4) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[発売年月日],5,2) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[発売年月日],7,2) "
			xSql = xSql & "                  ELSE '' "
			xSql = xSql & "                  END) "
			xSql = xSql & "            END	AS [発売日] "
			xSql = xSql & "     , CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL "
			xSql = xSql & "            THEN (CASE WHEN [M_DFS商品情報_その他].[リニューアル日]<>'' "
			xSql = xSql & "                       THEN SUBSTRING([M_DFS商品情報_その他].[リニューアル日],1,4) + '/' + SUBSTRING([M_DFS商品情報_その他].[リニューアル日],5,2) + '/' + SUBSTRING([M_DFS商品情報_その他].[リニューアル日],7,2) "
			xSql = xSql & "                       ELSE '' "
			xSql = xSql & "                  END ) "
			xSql = xSql & "            ELSE (CASE WHEN [UM_K商品マスタ基本属性部].[リニューアル日]<>'' "
			xSql = xSql & "                       THEN SUBSTRING([UM_K商品マスタ基本属性部].[リニューアル日],1,4) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[リニューアル日],5,2) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[リニューアル日],7,2) "
			xSql = xSql & "                       ELSE '' "
			xSql = xSql & "                  END) "
			xSql = xSql & "            END AS [リニューアル日] "
			xSql = xSql & "     , CASE WHEN ([UM_K商品マスタ基本属性部].[JIコード] IS NULL) AND ([M_DFS商品情報_基本].[メーカー終売日]<>'') "
			xSql = xSql & "            THEN SUBSTRING([M_DFS商品情報_基本].[メーカー終売日],1,4) + '/' + SUBSTRING([M_DFS商品情報_基本].[メーカー終売日],5,2) + '/' + SUBSTRING([M_DFS商品情報_基本].[メーカー終売日],7,2) "
			xSql = xSql & "            ELSE (CASE WHEN [UM_K商品マスタ基本属性部].[終売年月日]<>'' "
			xSql = xSql & "                       THEN SUBSTRING([UM_K商品マスタ基本属性部].[終売年月日],1,4) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[終売年月日],5,2) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[終売年月日],7,2) "
			xSql = xSql & "                       ELSE '' "
			xSql = xSql & "                  END) "
			xSql = xSql & "            END AS [終売日] "
			xSql = xSql & "     , CASE WHEN [UM_K商品マスタ仕入先別属性部].[新_適用開始日] <> '' "
			xSql = xSql & "            THEN SUBSTRING([UM_K商品マスタ仕入先別属性部].[新_適用開始日],1,4) + '/' +  SUBSTRING([UM_K商品マスタ仕入先別属性部].[新_適用開始日],5,2) + '/' + SUBSTRING([UM_K商品マスタ仕入先別属性部].[新_適用開始日],7,2) "
			xSql = xSql & "            ELSE '' "
			xSql = xSql & "            END AS 価格改定日 "
            xSql = xSql & "     , CASE WHEN [UM_K商品マスタ基本属性部].[JIコード] IS NULL "
            xSql = xSql & "            THEN (CASE WHEN [M_DFS商品情報_基本].[基本情報更新日] >= [M_DFS商品情報_基本].[最新変更日付] AND [M_DFS商品情報_基本].[基本情報更新日] >= [M_DFS商品情報_その他].[JI更新日] "
            xSql = xSql & "                       THEN SUBSTRING([M_DFS商品情報_基本].[基本情報更新日],1,4) + '/' + SUBSTRING([M_DFS商品情報_基本].[基本情報更新日],5,2) + '/' + SUBSTRING([M_DFS商品情報_基本].[基本情報更新日],7,2) "
            xSql = xSql & "                       ELSE CASE WHEN [M_DFS商品情報_基本].[最新変更日付] >= [M_DFS商品情報_基本].[基本情報更新日] AND [M_DFS商品情報_基本].[最新変更日付] >= [M_DFS商品情報_その他].[JI更新日] "
            xSql = xSql & "                                 THEN SUBSTRING([M_DFS商品情報_基本].[最新変更日付],1,4) + '/' + SUBSTRING([M_DFS商品情報_基本].[最新変更日付],5,2) + '/' + SUBSTRING([M_DFS商品情報_基本].[最新変更日付],7,2) "
            xSql = xSql & "                                 ELSE SUBSTRING([M_DFS商品情報_その他].[JI更新日],1,4) + '/' + SUBSTRING([M_DFS商品情報_その他].[JI更新日],5,2) + '/' + SUBSTRING([M_DFS商品情報_その他].[JI更新日],7,2) "
            xSql = xSql & "                                 END "
            xSql = xSql & "                       END) "
            xSql = xSql & "            ELSE (CASE WHEN [UM_K商品マスタ基本属性部].[更新日]<>'' "
            xSql = xSql & "                       THEN SUBSTRING([UM_K商品マスタ基本属性部].[更新日],1,4) + '/' +  SUBSTRING([UM_K商品マスタ基本属性部].[更新日],5,2) + '/' + SUBSTRING([UM_K商品マスタ基本属性部].[更新日],7,2) "
            xSql = xSql & "                       ELSE '' "
            xSql = xSql & "                       END ) "
            xSql = xSql & "            END	AS [最終更新日] "
            xSql = xSql & "     , IsNull(UM_K商品マスタ会計単位別属性部.削除フラグ,'') AS 削除フラグ"
			xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
			'国分情報のJOIN(優先度-高)
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K会計単位マスタ WITH(NOLOCK)"
			xSql = xSql & "    ON UM_K会計単位マスタ.仕入先CD = ?"
			xSql = xSql & "   AND UM_K会計単位マスタ.会計単位 = WM_DFS検索結果.会計単位"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)		'仕入先CD:Numeric(8, 0)
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK)"
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = UM_K会計単位マスタ.仕入先CD"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = UM_K会計単位マスタ.グループコード"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIコード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_Kメーカーマスタ WITH(NOLOCK)"
			xSql = xSql & "    ON UM_Kメーカーマスタ.仕入先CD = UM_K商品マスタ基本属性部.仕入先CD"
			xSql = xSql & "   AND UM_Kメーカーマスタ.メーカーコード = UM_K商品マスタ基本属性部.メーカーコード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K商品マスタ会計単位別属性部 WITH(NOLOCK)"
			xSql = xSql & "    ON UM_K商品マスタ会計単位別属性部.仕入先CD = UM_K商品マスタ基本属性部.仕入先CD"
			xSql = xSql & "   AND UM_K商品マスタ会計単位別属性部.JIコード = WM_DFS検索結果.JIコード"
			xSql = xSql & "   AND UM_K商品マスタ会計単位別属性部.会計単位 = UM_K会計単位マスタ.会計単位"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
			xSql = xSql & "    ON UM_K商品マスタ仕入先別属性部.仕入先CD = UM_K商品マスタ基本属性部.仕入先CD"
			xSql = xSql & "   AND UM_K商品マスタ仕入先別属性部.JIコード = WM_DFS検索結果.JIコード"
			xSql = xSql & "   AND UM_K商品マスタ仕入先別属性部.会計単位 = UM_K会計単位マスタ.会計単位"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K要注意仕入先商品 WITH(NOLOCK)"
            xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = UM_K要注意仕入先商品.仕入先CD"
            If apstrMKaikeiTanniYobiEria = "" Then 
				xSql = xSql & "   AND UM_K要注意仕入先商品.会計単位 = ''"
			Else
				xSql = xSql & "   AND UM_K要注意仕入先商品.会計単位 = UM_K会計単位マスタ.会計単位"
			End If
            xSql = xSql & "   AND UM_K商品マスタ基本属性部.国分商品コード = UM_K要注意仕入先商品.商品コード"
            xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_注意アイコン管理 WITH(NOLOCK)"
			xSql = xSql & "    ON MNT_注意アイコン管理.管理コード = UM_K要注意仕入先商品.予備フラグ1"
			'JII情報のJOIN(優先度-低)
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_DFS商品情報_基本 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_基本.JIコード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFSﾒｰｶｰ WITH(NOLOCK)"
			xSql = xSql & "    ON M_DFS商品情報_基本.メーカーコード = MNT_DFSﾒｰｶｰ.JANメーカーコード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_DFS商品情報_ITF WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_ITF.JIコード"
            xSql = xSql & "  LEFT JOIN"
            xSql = xSql & "       M_DFS商品情報_酒類_調理_価格 WITH(NOLOCK)"
            xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_酒類_調理_価格.JIコード"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_DFS商品情報_その他 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_その他.JIコード"
			
			'カテゴリ名称のJOIN
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ大 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ大.カテゴリコード_大" 
			xSql = xSql & "   AND WK_カテゴリ大.レコード種別 = '1'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ中 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ中.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ中.カテゴリコード_中" 
			xSql = xSql & "   AND WK_カテゴリ中.レコード種別 = '2'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ小 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ小.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ小.カテゴリコード_中" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_小 = WK_カテゴリ小.カテゴリコード_小"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS画像PATH WITH(NOLOCK)"
			xSql = xSql & "    ON MNT_DFS画像PATH.仕入先CD = ?"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)		'仕入先CD:Numeric(8, 0)
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = MNT_DFS画像PATH.JIコード" 
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			If CLng(Request("hidOrderTarget")) <> P_CON_HYOJIJUN_SHITEI_CODE Then 
				xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
			Else
				xSql = xSql & "   AND WM_DFS検索結果.検索条件_コード指定 <> 0"
			End If
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
		Case P_CON_MEISAI_KUBUN_MAKER
			xSql = xSql & "SELECT WM_DFS検索結果.表示順"
			xSql = xSql & "     , WM_DFS検索結果.JANメーカーコード"
			xSql = xSql & "     , MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式名称"
			xSql = xSql & "     , WM_DFS検索結果.選択ﾌﾗｸﾞ"
			xSql = xSql & "     , WM_DFS検索結果.件数"
			xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
			'メーカー名称のJOIN
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFSﾒｰｶｰ WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.JANメーカーコード = MNT_DFSﾒｰｶｰ.JANメーカーコード"
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.JANメーカーコード <> ''"
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
		Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
			xSql = xSql & "SELECT WM_DFS検索結果.表示順"
			xSql = xSql & "     , WM_DFS検索結果.メーカーコード"
			xSql = xSql & "     , UM_Kメーカーマスタ.メーカー漢字名称"
			xSql = xSql & "     , WM_DFS検索結果.選択ﾌﾗｸﾞ"
			xSql = xSql & "     , WM_DFS検索結果.件数"
			xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
			'メーカー名称のJOIN
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_Kメーカーマスタ WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.メーカーコード = UM_Kメーカーマスタ.メーカーコード"
			xSql = xSql & "   AND UM_Kメーカーマスタ.仕入先CD = ?"
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.メーカーコード <> ''"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)		'仕入先CD:Numeric(8, 0)
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
		Case P_CON_MEISAI_KUBUN_CATEGORY
			xSql = xSql & "SELECT WM_DFS検索結果.表示順"
			xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_大"
			xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_中"
			xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_小"
			xSql = xSql & "     , WM_DFS検索結果.カテゴリーコード_大 + ' ' + WK_カテゴリ大.分類名称"
			xSql = xSql & "       + ' > ' + WM_DFS検索結果.カテゴリーコード_中 + ' ' + WK_カテゴリ中.分類名称"
			xSql = xSql & "       + ' > ' + WM_DFS検索結果.カテゴリーコード_小 + ' ' + WK_カテゴリ小.分類名称 AS カテゴリ名称"
			xSql = xSql & "     , WM_DFS検索結果.選択ﾌﾗｸﾞ"
			xSql = xSql & "     , WM_DFS検索結果.件数"
			xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
			'カテゴリ名称のJOIN
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ大 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ大.カテゴリコード_大" 
			xSql = xSql & "   AND WK_カテゴリ大.レコード種別 = '1'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ中 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ中.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ中.カテゴリコード_中" 
			xSql = xSql & "   AND WK_カテゴリ中.レコード種別 = '2'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ小 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ小.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ小.カテゴリコード_中" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_小 = WK_カテゴリ小.カテゴリコード_小" 
			xSql = xSql & "   AND WK_カテゴリ小.レコード種別 = '3'"
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
	End Select
	xSql = xSql & "   AND WM_DFS検索結果.表示順 BETWEEN " & (apMeisai_DispCount*(apMeisai_CurrentPage-1))+1 & " AND " & apMeisai_DispCount*apMeisai_CurrentPage
	xSql = xSql & " ORDER BY WM_DFS検索結果.表示順"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apMeisai_InfoCnt, apMeisai_InfoTbl, "afInitialize_Meisai(meisai_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			agintDefault_ErrCd = 10
			Set xParameterList = Nothing
			Exit Function
	End Select
	
	
	'--------------------------------------------------
	' ページ表示配列を取得(表示区分によってSQLを変更)
	'--------------------------------------------------
	xParameterList.Clear
	xSql = ""
	Select Case CInt(Trim(CStr(Request("hidMeisaiKubun"))))
		Case P_CON_MEISAI_KUBUN_SHOHIN
			xSql = xSql & "SELECT WM_DFS検索結果.JIコード"
			xSql = xSql & "     , CASE WHEN 空行ﾌﾗｸﾞ = 1 "
			xSql = xSql & "            THEN '該当無し'"
			xSql = xSql & "       ELSE "
			xSql = xSql & "            CASE WHEN IsNull(UM_K商品マスタ基本属性部.国分商品コード, '') = ''"
			xSql = xSql & "            THEN IsNull(UM_K商品マスタ基本属性部.JANコード, M_DFS商品情報_基本.共通商品コード)"
			xSql = xSql & "            ELSE IsNull(UM_K商品マスタ基本属性部.国分商品コード, '')"
			xSql = xSql & "        END + ' ' + IsNull(UM_K商品マスタ基本属性部.商品名漢字, M_DFS商品情報_基本.商品名_長) END AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_K商品マスタ基本属性部 WITH(NOLOCK)"
			xSql = xSql & "    ON UM_K商品マスタ基本属性部.仕入先CD = ?"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.グループコード = WM_DFS検索結果.グループコード"
			xSql = xSql & "   AND UM_K商品マスタ基本属性部.JIコード = WM_DFS検索結果.JIコード"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)		'仕入先CD:Numeric(8, 0)
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       M_DFS商品情報_基本 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.JIコード = M_DFS商品情報_基本.JIコード"
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			If CLng(Request("hidOrderTarget")) <> P_CON_HYOJIJUN_SHITEI_CODE Then 
				xSql = xSql & "   AND WM_DFS検索結果.JIコード <> ''"
			Else
				xSql = xSql & "   AND WM_DFS検索結果.検索条件_コード指定 <> 0"
			End If
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
		Case P_CON_MEISAI_KUBUN_MAKER
			xSql = xSql & "SELECT WM_DFS検索結果.JANメーカーコード"
			xSql = xSql & "     , WM_DFS検索結果.JANメーカーコード + ' ' + IsNull(MNT_DFSﾒｰｶｰ.ﾒｰｶｰ正式名称, '') AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFSﾒｰｶｰ WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.JANメーカーコード = MNT_DFSﾒｰｶｰ.JANメーカーコード"
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.JANメーカーコード <> ''"
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
		Case P_CON_MEISAI_KUBUN_MAKER_KOKUBU
			xSql = xSql & "SELECT WM_DFS検索結果.メーカーコード"
			xSql = xSql & "     , WM_DFS検索結果.メーカーコード + ' ' + IsNull(UM_Kメーカーマスタ.メーカー漢字名称, '') AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       UM_Kメーカーマスタ WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.メーカーコード = UM_Kメーカーマスタ.メーカーコード"
			xSql = xSql & "   AND UM_Kメーカーマスタ.仕入先CD = ?"
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.メーカーコード <> ''"
			Call xParameterList.AddNumeric(Session("wk_ComCd"), 8, 0)		'仕入先CD:Numeric(8, 0)
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
		Case P_CON_MEISAI_KUBUN_CATEGORY
			xSql = xSql & "SELECT WM_DFS検索結果.JIコード"
			xSql = xSql & "     ,   WM_DFS検索結果.カテゴリーコード_大 + ' ' + WK_カテゴリ大.分類名称 + ' > '"
			xSql = xSql & "       + WM_DFS検索結果.カテゴリーコード_小 + ' ' + WK_カテゴリ中.分類名称 + ' > '"
			xSql = xSql & "       + WM_DFS検索結果.カテゴリーコード_小 + ' ' + WK_カテゴリ小.分類名称 AS 表示名称"
			xSql = xSql & "  FROM WM_DFS検索結果 WITH(NOLOCK)"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ大 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ大.カテゴリコード_大" 
			xSql = xSql & "   AND WK_カテゴリ大.レコード種別 = '1'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ中 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ中.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ中.カテゴリコード_中" 
			xSql = xSql & "   AND WK_カテゴリ中.レコード種別 = '2'"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       MNT_DFS商品カテゴリ WK_カテゴリ小 WITH(NOLOCK)"
			xSql = xSql & "    ON WM_DFS検索結果.カテゴリーコード_大 = WK_カテゴリ小.カテゴリコード_大" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_中 = WK_カテゴリ小.カテゴリコード_中" 
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_小 = WK_カテゴリ小.カテゴリコード_小" 
			xSql = xSql & "   AND WK_カテゴリ小.レコード種別 = '3'"
			xSql = xSql & " WHERE WM_DFS検索結果.SESSIONID = ?"
			xSql = xSql & "   AND WM_DFS検索結果.作成日時  = ?"
			xSql = xSql & "   AND WM_DFS検索結果.JIコード = ''"
			xSql = xSql & "   AND WM_DFS検索結果.カテゴリーコード_大 <> ''"
			Call xParameterList.AddVarchar(Session.SessionID, 20)			'SESSIONID:Varchar(20)
			Call xParameterList.AddVarchar(agstrDefault_WorkDateTime, 19)	'作成日時:Varchar(19)
	End Select
	xSql = xSql & "   AND WM_DFS検索結果.表示順 % " & apMeisai_DispCount & " = 1"
	xSql = xSql & " ORDER BY WM_DFS検索結果.表示順"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apMeisai_PageCnt, apMeisai_PageTbl, "afInitialize_Meisai(meisai_vbs.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Meisai(meisai_vbs.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))	
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			agintDefault_ErrCd = 10
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	
	
	'正常終了
	afInitialize_Meisai = True
	
End Function
%>
