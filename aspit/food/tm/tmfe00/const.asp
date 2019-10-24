<!-- const.asp -->
<%
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数宣言
'*  備考        :
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
Response.Charset = "Shift_JIS"

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ORDER


'【タイトル】
Const P_CON_TITLE_BROWSER = "オーダーブック作成支援"	'ブラウザのタイトルバーに表示されるタイトル


'【処理モード】
Const P_CON_SHORI_MODE_SEARCH					= 1	'初期表示画面、入力ガイダンス画面表示
Const P_CON_SHORI_MODE_MENU_MEISAI				= 2	'メニュー別明細画面
Const P_CON_SHORI_MODE_HACCHU_BUNRUI_MEISAI		= 3	'発注分類明細画面
Const P_CON_SHORI_MODE_OB_PATTERN				= 4	'ＯＢ登録パターン明細画面

'【ガイダンス識別ID】
Const P_CON_GUIDANCE_FIRST								=    0	'初期表示（未選択）
Const P_CON_GUIDANCE_HACCHU_BUNRUI_TANI					=    1	'発注分類設定単位
Const P_CON_GUIDANCE_SUPPORT_TANI						=    2	'支援単位
Const P_CON_GUIDANCE_SUPPORT_TANI_GYOTAI				=  201	'支援単位(業態)
Const P_CON_GUIDANCE_SUPPORT_TANI_TENPO					=  202	'支援単位(店舗)
Const P_CON_GUIDANCE_GYOTAI								=    3	'業態
Const P_CON_GUIDANCE_GYOTAI_INDIVIDUAL					=  301	'業態(業態個別)
Const P_CON_GUIDANCE_GYOTAI_COMMON						=  302	'業態(業態共通)
Const P_CON_GUIDANCE_TENPO								=    4	'店舗
Const P_CON_GUIDANCE_TENPO_INDIVIDUAL					=  401	'店舗(店舗個別)
Const P_CON_GUIDANCE_TENPO_COMMON						=  402	'店舗(店舗共通)
Const P_CON_GUIDANCE_HACCHU_BUNRUI						=    5	'発注分類
Const P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_INDIVIDUAL	=  501	'発注分類(業態個別)
Const P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_INDIVIDUAL		=  502	'発注分類(店舗個別)
Const P_CON_GUIDANCE_HACCHU_BUNRUI_GYOTAI_COMMON		=  503	'発注分類(業態共通)
Const P_CON_GUIDANCE_HACCHU_BUNRUI_TENPO_COMMON			=  504	'発注分類(店舗共通)
Const P_CON_GUIDANCE_SUPPORT_PATTERN					=    6	'支援パターン
Const P_CON_GUIDANCE_REGIST_METHOD						=    7	'登録方法
Const P_CON_GUIDANCE_DELETE_JYOKEN						=    8	'削除条件
Const P_CON_GUIDANCE_MEISAI_DISPLAY_TANI				=    9	'明細表示単位
Const P_CON_GUIDANCE_DISPLAY_COUNT						=   10	'表示件数
Const P_CON_GUIDANCE_DISPLAY_COUNT_FOR_NYUSHUKKO		= 1001	'表示件数
Const P_CON_GUIDANCE_DISPLAY_COUNT_FOR_RECIPE			= 1002	'表示件数
Const P_CON_GUIDANCE_MENU_GROUP							=   11	'メニューグループ
Const P_CON_GUIDANCE_MENU_BUMON							=   12	'メニュー部門
Const P_CON_GUIDANCE_MENU_BUNRUI_1						=   13	'メニュー分類１
Const P_CON_GUIDANCE_MENU_BUNRUI_2						=   14	'メニュー分類２
Const P_CON_GUIDANCE_MENU_CODE							=   15	'メニューコード
Const P_CON_GUIDANCE_MENU_NAME							=   16	'メニュー名称
Const P_CON_GUIDANCE_RECIPE_UPDATE_DATE					=   17	'レシピ更新日
Const P_CON_GUIDANCE_MENU_KIKAN							=   18	'利用可能メニュー
Const P_CON_GUIDANCE_TAISHO_KIKAN						=   19	'実績データ対象期間
Const P_CON_GUIDANCE_BUMON								=   20	'部門
Const P_CON_GUIDANCE_SHIIRESAKI							=   21	'仕入先
Const P_CON_GUIDANCE_SHIIRESAKI_FOR_NYUSHUKKO			= 2101	'仕入先(入出庫棚卸実績用)
Const P_CON_GUIDANCE_SHIIRESAKI_FOR_RECIPE				= 2102	'仕入先(レシピ登録食材用)
Const P_CON_GUIDANCE_DAI_BUNRUI							=   22	'食材大分類
Const P_CON_GUIDANCE_CHU_BUNRUI							=   23	'食材中分類
Const P_CON_GUIDANCE_FINISH								=   99	'最終表示
Const P_CON_GUIDANCE_FINISH_JYOKEN_REGIST				= 9901	'最終表示(条件指定登録)
Const P_CON_GUIDANCE_FINISH_PATTERN_REGIST				= 9902	'最終表示(パターン利用登録)
Const P_CON_GUIDANCE_FINISH_OB_PATTERN					= 9903	'最終表示(OB登録パターン設定)
Const P_CON_GUIDANCE_FINISH_HISTORY						= 9904	'最終表示(作成支援実行履歴)


'【区分値】
'表示パターン
Const P_CON_DISPLAY_PATTERN_CMD_JYOKEN_REGIST	= 1	'条件指定登録（コマンド）
Const P_CON_DISPLAY_PATTERN_CMD_PATTERN_REGIST	= 2	'ﾊﾟﾀｰﾝ利用登録（コマンド）
Const P_CON_DISPLAY_PATTERN_LINK_HISTORY		= 3	'作成支援実行日時（リンク）

'発注分類設定単位
Const P_CON_HACCHU_BUNRUI_TANI_GYOTAI			= 1	'業態
Const P_CON_HACCHU_BUNRUI_TANI_TENPO			= 2	'店舗

'支援単位
Const P_CON_SUPPORT_TANI_INDIVIDUAL				= 1	'○○個別
Const P_CON_SUPPORT_TANI_COMMON					= 2	'○○共通

'支援パターン
Const P_CON_SUPPORT_PATTERN_NYUSHUKKO			= 1	'入出庫棚卸実績
Const P_CON_SUPPORT_PATTERN_NYUSHUKKO_PLUS		= 2	'入出庫棚卸実績（理論在庫＞０）
Const P_CON_SUPPORT_PATTERN_RECIPE_SHOKUZAI		= 3	'レシピ登録食材

'登録方法
Const P_CON_REGIST_METHOD_ADD					= 1	'追加
Const P_CON_REGIST_METHOD_DELETE				= 2	'削除
Const P_CON_REGIST_METHOD_ADD_DEL				= 3	'追加＋削除

'削除条件
Const P_CON_DELETE_JYOKEN_NONE					= 0	'指定なし
Const P_CON_DELETE_JYOKEN_AFTER					= 1	'オーダーブック登録から99ヶ月以上経過したものを対象とする

'明細表示単位
Const P_CON_MEISAI_DISPLAY_TANI_HACCHU_BUNRUI	= 1	'発注分類
Const P_CON_MEISAI_DISPLAY_TANI_MENU			= 2	'メニュー

'レシピ更新日
Const P_CON_RECIPE_UPDDATE_SHITEI_NONE			= 0	'指定無し
Const P_CON_RECIPE_UPDDATE_SHITEI_UPDATED		= 1	'前回オーダーブック作成支援実行日以降にレシピが登録・更新されたメニュー

'利用可能メニュー
Const P_CON_AVAILABLE_MENU_NONE					= 0	'指定無し
Const P_CON_AVAILABLE_MENU_AVAILABLE			= 1	'オーダーブック作成支援実行日以降に有効なメニューを対象とする

'指定条件
Const P_CON_SHITEI_METHOD_VALUE					= 1	'値指定
Const P_CON_SHITEI_METHOD_MULTIPLE				= 2	'複数指定
Const P_CON_SHITEI_METHOD_PREFIX_SEARCH 		= 3	'前方一致
Const P_CON_SHITEI_METHOD_RANGE					= 4	'範囲指定


'作成支援状態
Const P_CON_EXECUTE_SUPPORT_NONE				= 0	'無し（作成支援の実行前状態）
Const P_CON_EXECUTE_SUPPORT_EXECUTE				= 1	'作成支援の実行
Const P_CON_EXECUTE_SUPPORT_WAIT				= 2	'作成支援の完了待ち状態
Const P_CON_EXECUTE_SUPPORT_SUCCESSFUL			= 3	'作成支援の正常終了状態
Const P_CON_EXECUTE_SUPPORT_ERROR				= 9	'作成支援の異常終了状態

'ＯＢ反映状態
Const P_CON_OB_REGIST_STATUS_NONE				= 0	'無し（ＯＢ反映の実行前状態）
Const P_CON_OB_REGIST_STATUS_EXECUTE			= 1	'ＯＢ反映の実行
Const P_CON_OB_REGIST_STATUS_SUCCESSFUL			= 3	'作成支援の正常終了状態

'ダウンロード種別
Const P_CON_DOWNLOAD_TYPE_CURRENT				= 0	'発注分類明細（作成支援実行後画面）
Const P_CON_DOWNLOAD_TYPE_SUPPORT_RESULT		= 1	'作成支援結果（オーダーブック作成支援実行履歴レイヤ）
Const P_CON_DOWNLOAD_TYPE_OBREGIST_RESULT		= 2	'ＯＢ反映結果（オーダーブック作成支援実行履歴レイヤ）


'【数値設定】
'メニューコード検索複数指定可能件数
Const P_CON_MAX_MENU_CODE_MULTIPLE = 500
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'処理率0許容回数(1回目までは処理率0でもエラーにしない)
Const P_CON_ALLOW_ZERO_COUNT = 1
'処理率取得1間隔(msec)
Const P_CON_CHECK_1_INTERVAL = 5000
'処理率取得1回数(最初は5000msecで6回待つ)
Const P_CON_CHECK_1_COUNT = 6
'処理率取得間隔(msec)
Const P_CON_CHECK_INTERVAL = 10000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 20
'削除条件期間月数
Const P_CON_DELETE_JYOKEN_KIKAN_MIN = 1
Const P_CON_DELETE_JYOKEN_KIKAN_MAX = 12
Const P_CON_DELETE_JYOKEN_KIKAN_DIGIT = 2
Const P_CON_DELETE_JYOKEN_KIKAN_DEFAULT = "02"
'実績データ対象期間月数
Const P_CON_TAISHO_KIKAN_MIN = 1
Const P_CON_TAISHO_KIKAN_MAX = 24
Const P_CON_TAISHO_KIKAN_DIGIT = 2
Const P_CON_TAISHO_KIKAN_DEFAULT = "02"

'【CSVファイル名】
Const P_CON_CSV_FILENAME = "orderbook_support.csv"


'【画像パス】
'コマンドボタン
Const P_CON_IMG_CMD_JYOKEN_REGIST	= "../tmfe00/images/cmd_jyoken_regist.gif"	'条件指定登録
Const P_CON_IMG_CMD_PATTERN_REGIST	= "../tmfe00/images/cmd_pattern_regist.gif"	'ﾊﾟﾀｰﾝ利用登録
Const P_CON_IMG_CMD_OB_PATTERN		= "../tmfe00/images/cmd_ob_pattern.gif"		'OB登録ﾊﾟﾀｰﾝ設定
Const P_CON_IMG_CMD_HISTORY			= "../tmfe00/images/cmd_history.gif"		'作成支援実行履歴
Const P_CON_IMG_CMD_SUPPORT			= "../tmfe00/images/cmd_support.gif"		'作成支援実行
'Const G_CON_IMG_CMD_BACK_TO_PREURL	= "../../../food/common_t/images/command/BackToPreURL.gif"	'コマンドの『戻る』ボタン
'Const G_CON_IMG_CMD_DOWNLOAD		= "../../../food/common_t/images/command/Download.gif"		'コマンドの『ダウンロード』ボタン
Const P_CON_IMG_CMD_OB_REGIST		= "../tmfe00/images/cmd_ob_regist.gif"		'OB反映

'Const G_CON_IMG_BTN_PAGE_PREV2		= "../../../food/common_t/images/button/PagePrev2.gif"	'『先頭ページに戻る』ボタン
'Const G_CON_IMG_BTN_PAGE_PREV		= "../../../food/common_t/images/button/PagePrev.gif"	'『前ページに戻る』ボタン
'Const G_CON_IMG_BTN_PAGE_NEXT		= "../../../food/common_t/images/button/PageNext.gif"	'『次ページに進む』ボタン
'Const G_CON_IMG_BTN_PAGE_NEXT2		= "../../../food/common_t/images/button/PageNext2.gif"	'『最終ページに進む』ボタン
'Const G_CON_IMG_BTN_FILE			= "../../../food/common_t/images/button/File.gif"		'『ファイル』ボタン

'ガイダンスボタン
Const P_CON_IMG_GUIDANCE_JYOKEN_REGIST	= "../tmfe00/images/guidance_jyoken_regist.gif"		'条件指定登録
Const P_CON_IMG_GUIDANCE_PATTERN_REGIST	= "../tmfe00/images/guidance_pattern_regist.gif"	'ﾊﾟﾀｰﾝ利用登録
Const P_CON_IMG_GUIDANCE_OB_PATTERN		= "../tmfe00/images/guidance_ob_pattern.gif"		'OB登録ﾊﾟﾀｰﾝ設定
Const P_CON_IMG_GUIDANCE_HISTORY		= "../tmfe00/images/guidance_history.gif"			'作成支援実行履歴

'【SQL】
'ビュー [VM_店舗使用ﾒﾆｭｰ]の圧縮版
Const P_CON_VM_TENPO_USE_MENU = "SELECT WK_業態ﾒﾆｭｰ.[企業CD] ,WK_業態ﾒﾆｭｰ.[業態CD] ,WK_業態ﾒﾆｭｰ.[地区CD] ,WK_業態ﾒﾆｭｰ.[店舗CD] ,WK_業態ﾒﾆｭｰ.[店舗名称] ,[M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] ,WK_業態ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD] ,WK_業態ﾒﾆｭｰ.[ﾒﾆｭｰCD] ,WK_業態ﾒﾆｭｰ.[ﾒﾆｭｰ名称] ,WK_業態ﾒﾆｭｰ.ﾒﾆｭｰ開始日 ,WK_業態ﾒﾆｭｰ.ﾒﾆｭｰ終了日 ,WK_業態ﾒﾆｭｰ.新旧区分 ,0 AS 業店区分 FROM ( SELECT メニュー.[企業CD] ,メニュー.[業態CD] ,TMP_業態ﾒﾆｭｰ使用店舗.[地区CD] ,TMP_業態ﾒﾆｭｰ使用店舗.[店舗CD] ,TMP_業態ﾒﾆｭｰ使用店舗.[店舗名称] ,メニュー.[ﾒﾆｭｰCD] ,メニュー.[ﾒﾆｭｰ名称] ,メニュー.[ﾒﾆｭｰ部門CD] ,メニュー.[予約日] AS ﾒﾆｭｰ開始日 ,CASE WHEN メニュー.[新予約日]<>'9999/99/99' THEN CONVERT(VARCHAR,DATEADD(d,-1,メニュー.[新予約日]),111) ELSE メニュー.[終了日] END ﾒﾆｭｰ終了日 ,1 新旧区分 FROM [M_ﾒﾆｭｰ] AS メニュー WITH(NOLOCK) INNER JOIN (SELECT [M_店舗].[企業CD] ,[M_店舗].[店舗CD] ,[M_店舗].[店舗名称] ,[M_店舗].[業態CD] ,[M_店舗].[地区CD] FROM [M_店舗] WITH(NOLOCK) WHERE NOT EXISTS (SELECT * FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK) WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD] AND [M_店舗ﾒﾆｭｰ].[店舗CD] = [M_店舗].[店舗CD] ) AND [M_店舗].[店舗区分] = 0 ) AS TMP_業態ﾒﾆｭｰ使用店舗 ON メニュー.[企業CD]=TMP_業態ﾒﾆｭｰ使用店舗.[企業CD] AND メニュー.[業態CD]=TMP_業態ﾒﾆｭｰ使用店舗.[業態CD] UNION SELECT メニュー.[企業CD] ,メニュー.[業態CD] ,TMP_業態ﾒﾆｭｰ使用店舗.[地区CD] ,TMP_業態ﾒﾆｭｰ使用店舗.[店舗CD] ,TMP_業態ﾒﾆｭｰ使用店舗.[店舗名称] ,メニュー.[ﾒﾆｭｰCD] ,メニュー.[ﾒﾆｭｰ名称] ,メニュー.[ﾒﾆｭｰ部門CD] ,メニュー.[新予約日] AS ﾒﾆｭｰ開始日 ,メニュー.[終了日] AS ﾒﾆｭｰ終了日 ,2 新旧区分 FROM [M_ﾒﾆｭｰ] AS メニュー WITH(NOLOCK) INNER JOIN (SELECT [M_店舗].[企業CD] ,[M_店舗].[店舗CD] ,[M_店舗].[店舗名称] ,[M_店舗].[業態CD] ,[M_店舗].[地区CD] FROM [M_店舗] WITH(NOLOCK) WHERE NOT EXISTS (SELECT * FROM [M_店舗ﾒﾆｭｰ] WITH(NOLOCK) WHERE [M_店舗ﾒﾆｭｰ].[企業CD] = [M_店舗].[企業CD] AND [M_店舗ﾒﾆｭｰ].[店舗CD] = [M_店舗].[店舗CD] ) AND [M_店舗].[店舗区分] = 0 ) AS TMP_業態ﾒﾆｭｰ使用店舗 ON メニュー.[企業CD]=TMP_業態ﾒﾆｭｰ使用店舗.[企業CD] AND メニュー.[業態CD]=TMP_業態ﾒﾆｭｰ使用店舗.[業態CD] WHERE メニュー.[新予約日]<>'9999/99/99' ) WK_業態ﾒﾆｭｰ LEFT JOIN [M_ﾒﾆｭｰ部門] WITH(NOLOCK) ON [M_ﾒﾆｭｰ部門].[企業CD] = WK_業態ﾒﾆｭｰ.[企業CD] AND [M_ﾒﾆｭｰ部門].[業態CD] = WK_業態ﾒﾆｭｰ.[業態CD] AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = WK_業態ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD] UNION SELECT WK_店舗ﾒﾆｭｰ.[企業CD] ,WK_店舗ﾒﾆｭｰ.[業態CD] ,WK_店舗ﾒﾆｭｰ.[地区CD] ,WK_店舗ﾒﾆｭｰ.[店舗CD] ,WK_店舗ﾒﾆｭｰ.[店舗名称] ,[M_ﾒﾆｭｰ部門].[ﾒﾆｭｰｸﾞﾙｰﾌﾟCD] ,WK_店舗ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD] ,WK_店舗ﾒﾆｭｰ.[ﾒﾆｭｰCD] ,WK_店舗ﾒﾆｭｰ.[ﾒﾆｭｰ名称] ,WK_店舗ﾒﾆｭｰ.ﾒﾆｭｰ開始日 ,WK_店舗ﾒﾆｭｰ.ﾒﾆｭｰ終了日 ,WK_店舗ﾒﾆｭｰ.新旧区分 ,1 AS 業店区分 FROM ( SELECT メニュー.[企業CD] ,TMP_店舗ﾒﾆｭｰ使用店舗.[業態CD] ,TMP_店舗ﾒﾆｭｰ使用店舗.[地区CD] ,メニュー.[店舗CD] ,TMP_店舗ﾒﾆｭｰ使用店舗.[店舗名称] ,メニュー.[ﾒﾆｭｰCD] ,メニュー.[ﾒﾆｭｰ名称] ,メニュー.[ﾒﾆｭｰ部門CD] ,メニュー.[予約日] ﾒﾆｭｰ開始日 ,CASE WHEN (メニュー.[新予約日]<>'9999/99/99' AND メニュー.[新予約日]<>'0000/00/00') THEN CONVERT(VARCHAR,DATEADD(d,-1,メニュー.[新予約日]),111) ELSE メニュー.[終了日] END ﾒﾆｭｰ終了日 ,1 新旧区分 FROM [M_店舗ﾒﾆｭｰ] AS メニュー WITH(NOLOCK) LEFT JOIN (SELECT [M_店舗].[企業CD] ,[M_店舗].[店舗CD] ,[M_店舗].[店舗名称] ,[M_店舗].[業態CD] ,[M_店舗].[地区CD] FROM [M_店舗] WITH(NOLOCK) WHERE [M_店舗].[店舗区分] = 0 ) TMP_店舗ﾒﾆｭｰ使用店舗 ON メニュー.[企業CD]=TMP_店舗ﾒﾆｭｰ使用店舗.[企業CD] AND メニュー.[店舗CD]=TMP_店舗ﾒﾆｭｰ使用店舗.[店舗CD] UNION SELECT メニュー.[企業CD] ,TMP_店舗ﾒﾆｭｰ使用店舗.[業態CD] ,TMP_店舗ﾒﾆｭｰ使用店舗.[地区CD] ,メニュー.[店舗CD] ,TMP_店舗ﾒﾆｭｰ使用店舗.[店舗名称] ,メニュー.[ﾒﾆｭｰCD] ,メニュー.[ﾒﾆｭｰ名称] ,メニュー.[ﾒﾆｭｰ部門CD] ,メニュー.[新予約日] AS ﾒﾆｭｰ開始日 ,メニュー.[終了日] AS ﾒﾆｭｰ終了日 ,2 新旧区分 FROM [M_店舗ﾒﾆｭｰ] AS メニュー WITH(NOLOCK) LEFT JOIN (SELECT [M_店舗].[企業CD] ,[M_店舗].[店舗CD] ,[M_店舗].[店舗名称] ,[M_店舗].[業態CD] ,[M_店舗].[地区CD] FROM [M_店舗] WITH(NOLOCK) WHERE [M_店舗].[店舗区分] = 0 ) AS TMP_店舗ﾒﾆｭｰ使用店舗 ON メニュー.[企業CD]=TMP_店舗ﾒﾆｭｰ使用店舗.[企業CD] AND メニュー.[店舗CD]=TMP_店舗ﾒﾆｭｰ使用店舗.[店舗CD] WHERE メニュー.[新予約日]<>'9999/99/99' ) WK_店舗ﾒﾆｭｰ LEFT JOIN [M_ﾒﾆｭｰ部門] WITH(NOLOCK) ON [M_ﾒﾆｭｰ部門].[企業CD] = WK_店舗ﾒﾆｭｰ.[企業CD] AND [M_ﾒﾆｭｰ部門].[業態CD] = WK_店舗ﾒﾆｭｰ.[業態CD] AND [M_ﾒﾆｭｰ部門].[ﾒﾆｭｰ部門CD] = WK_店舗ﾒﾆｭｰ.[ﾒﾆｭｰ部門CD]"

%>
