<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.10.15 新規作成 by 原田
'************************************************************************
	
'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = True

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【項目管理説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("OBKijunbi_Hacchu", 1)
Call apDescriptionIdList.Add("OBhouhou", 1)        '登録方法
Call apDescriptionIdList.Add("OBEndDay", 1)        '取扱終了日

'【タイトル】
Const P_CON_TITLE_BROWSER = "オーダーブックマスタ(食材指定)"
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13031
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrComType_sub
apstrComType		 = Trim(Session("wk_ComType"))
 apstrComType_sub     = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTempoCd
aplngLogonTempoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【店舗区分】
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU =  1	'明細検索・表示画面表示

Const P_CON_WK_SEARCH =    1	'検索処理
Const P_CON_WK_UPDATE =    2	'更新処理


'【処理結果】
Const P_CON_MEISAI_RESULT_SUCCESS		= 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE		= 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR			= 3	'処理エラー
Const P_CON_MEISAI_RESULT_SHIME_ALREADY	= 4	'在庫締済み
Const P_CON_MEISAI_RESULT_SHIME_NONE	= 5	'在庫締未処理
Const P_CON_MEISAI_MENTE_NG         	= 9	'メンテナンス不可

'【区分値】
'登録方法
Const P_CON_METHOD_SINGLE          = 1  '単一食材
Const P_CON_METHOD_MULTI_INSERT    = 2	'複数食材追加
Const P_CON_METHOD_MULTI_DELETE    = 3	'複数食材削除

'表示順
Const P_CON_ORDER_GYOTAI   = 1  '業態
Const P_CON_ORDER_CHIKU    = 2	'地区
Const P_CON_ORDER_TENPO    = 3	'店舗

'検索条件（チェックボックス）
Const P_CON_CHECK_GYOTAI   = 1 '業態
Const P_CON_CHECK_TENPO    = 2 '店舗

'食材コード（検索範囲）
Const P_CON_FOODRANGE_VALUE =       1    '値指定
Const P_CON_FOODRANGE_MULTI =       2    '複数指定
Const P_CON_FOODRANGE_FRONTMATCH =  3    '前方一致
Const P_CON_FOODRANGE_FANGE =       4    '範囲指定

'発注分類コード（検索範囲）
Const P_CON_HACCHURANGE_VALUE =       1    '値指定
Const P_CON_HACCHURANGE_MULTI =       2    '複数指定
Const P_CON_HACCHURANGE_FRONTMATCH =  3    '前方一致
Const P_CON_HACCHURANGE_FANGE =       4    '範囲指定

'食材名称(検索方法）
Const P_CON_FOODNAME_AND    = 1     'AND
Const P_CON_FOODNAME_OR     = 2     'OR
Const P_CON_FOODNAME_NOT    = 3     '含まない

'取引食材
Const P_CON_FOOD_ALL  = 1 '全て
Const P_CON_FOOD_NOW  = 2 '取引中
Const P_CON_FOOD_FIN  = 3 '取引終了

'企業未承認
Const P_CON_UNAPPROVED_INCLUDE_NOT =    1   '含まない
Const P_CON_UNAPPROVED_INCLUDE =        2   '含む

'登録状況
Const P_CON_STATUS_ALL          = 1  '全て
Const P_CON_STATUS_CONFIGURED   = 2  '設定済
Const P_CON_STATUS_ORDER_NO     = 3  '発注未設定
Const P_CON_STATUS_STOCK_NO     = 4  '在庫未設定
Const P_CON_STATUS_NONE         = 5  '未設定

'ページ方向
Const P_CON_PAGE_FIRST  = 0 '初回
Const P_CON_PAGE_NEXT   = 1 '次ページ
Const P_CON_PAGE_PREV   = 2 '前ページ
Const P_CON_PAGE_DIRECT = 3 '直接ページ指定

'検索ボタン押下フラグ
Const P_CON_PROCESS_SEARCH   = 1 '検索
Const P_CON_PROCESS_PAGE     = 2 'ページ送りボタン
Const P_CON_PROCESS_KENSU    = 3 '表示件数切替
Const P_CON_PROCESS_UPDATE   = 4 '更新

'選択フラグ
Const P_CON_SELECT_ALL      = 1 '全件
Const P_CON_SELECT_CHECK    = 2 '選択分
Const P_CON_SELECT_NONE     = 3 '未選択分

'使用業務区分
Const P_CON_GYOMU_OR =           1   '在庫・発注で使用
Const P_CON_GYOMU_ZAIKO =        2   '在庫でのみ使用
Const P_CON_GYOMU_HACCHU =       3   '発注でのみ使用

'色
CONST P_CON_CHANGE_COLOR_OFF = 1    '設定無し
CONST P_CON_CHANGE_COLOR_ON  = 2    '設定有り

Const P_CON_COLOR_NONE       = 0	'色設定解除

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

'【初期値】
'--食材検索レイヤー用
Const P_CON_MAX_COUNT_DEFAULT_P         = 15   '表示件数
Const P_CON_RAD_FOODCD_DEFAULT_P        = 1    '食材コード
Const P_CON_RAD_FOODNM_DEFAULT_P        = 1    '食材名称
Const P_CON_RAD_FOODUSE_DEFAULT_P       = 1    '取扱食材
Const P_CON_RAD_UNAPPROVED_DEFAULT_P    = 1    '企業未承認
Const P_CON_RAD_STATUS_DEFAULT_P        = 1    '登録状況

'--初期画面検索用
Const P_CON_METHOD_DEFAULT              = 1     '登録方法
Const P_CON_MAX_COUNT_DEFAULT           = 15    '表示件数
Const P_CON_RAD_ORDER_DEFAULT           = 1     '表示順
Const P_CON_CHK_GYOTAI_DEFAULT          = False '発注分類設定単位（業態）
Const P_CON_CHK_TENPO_DEFAULT           = False '発注分類設定単位（店舗）
Const P_CON_RAD_HACCHUCD_DEFAULT        = 1     '発注分類コード
Const P_CON_CHK_GYOMU_DEFAULT           = True  '使用業務区分

'【列INDEX】
'-- 食材結果一覧データ
Const P_CON_COL_FOOD_CD          = 0		'-- 食材コード
Const P_CON_COL_FOOD_NM          = 1		'-- 食材名称
Const P_CON_COL_HANSEIHIN_ENDDAY = 2		'-- 半製品取扱終了日

'-- 明細結果一覧データ
Const P_CON_MEISAI_SESSIONID        = 0		'-- セッションID
Const P_CON_MEISAI_CREATETIME       = 1		'-- 作成日時
Const P_CON_MEISAI_KIGYO_CD		    = 2		'-- 企業CD
Const P_CON_MEISAI_KEYCD            = 3		'-- KEYCD
Const P_CON_MEISAI_HACCHU_CD        = 4		'-- 発注分類CD
Const P_CON_MEISAI_YUUSEN           = 5		'-- 優先順位
Const P_CON_MEISAI_SENTAKU		    = 6 	'-- 選択
Const P_CON_MEISAI_COUNT		    = 7 	'-- 件数
Const P_CON_MEISAI_HACCHU_NM        = 8	    '-- 発注分類名称
Const P_CON_MEISAI_STARTDAY         = 9	    '-- 使用開始日
Const P_CON_MEISAI_ENDDAY           = 10	'-- 使用終了日
Const P_CON_MEISAI_GYOMU_CD         = 11    '-- 使用業務区分CD
Const P_CON_MEISAI_GYOTAICHIKU_NM   = 12    '-- 業態地区名称
Const P_CON_MEISAI_FIN_FLG          = 13    '-- 終了フラグ
Const P_CON_MEISAI_USE_ENDDAY       = 14    '-- 取扱終了日
Const P_CON_MEISAI_TENPO_NM         = 15	'-- 店舗名
Const P_CON_MEISAI_GYOTAITENPO_FLG  = 16    '-- 業態店舗区別フラグ
Const P_CON_MEISAI_FOOD_CD          = 17    '-- 食材CD
Const P_CON_MEISAI_OEDERBOOK        = 18    '-- ｵｰﾀﾞｰﾌﾞｯｸ制御区分
Const P_CON_MEISAI_YUUSENZYUNI      = 19    '-- 優先順位制御

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【画像パス】
'コマンドボタン

' 画像
Const P_CON_IMG_SELECT_PART =           "images/SelectPart.gif"     '選択分
Const P_CON_IMG_NO_SELECT_PART =        "images/NotSelectPart.gif"	'未選択分
Const P_CON_IMG_ALL_PART =              "images/AllPart.gif"	    '全件

'発注分類設定単位
Const P_CON_UNIT_GYOTAI    = 1	'業態
Const P_CON_UNIT_TENPO     = 2	'店舗

Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

%>