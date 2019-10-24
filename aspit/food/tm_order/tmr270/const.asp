<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.4.24 新規作成 by 原田
'*          　  : Rev 18.7.18 タイムアウト秒数延長対応(30s→90s) by 末永
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "ｵｰﾀﾞｰﾌﾞｯｸ印刷"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID    = 13033
Const P_CON_SUB_TITLE_NO_0  = 0
Const P_CON_SUB_TITLE_NO_1  = 1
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

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngTenpoCd
aplngTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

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
Const P_CON_SHORI_MODE_MEISAI = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_TITLE  = 2	'タイトル登録画面

'【L_ログ用】
Const P_CON_INS_UPD_DEL = 1						'登録・更新・削除

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'SQLタイムアウト秒数(sec)
Const P_CON_SQL_TIMEOUT = 90

'【項目管理説明】
Set  apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("OB_Foramt", 1)            'フォーマット
Call apDescriptionIdList.Add("OB_TitleOutPut", 1)       'タイトル出力
Call apDescriptionIdList.Add("OB_TitleOutPut_None", 1)  'タイトル出力(二行目なし）
Call apDescriptionIdList.Add("OB_FoodInfo", 1)          '食材情報
Call apDescriptionIdList.Add("OB_HacchuTanni", 1)       '発注分類設定単位
Call apDescriptionIdList.Add("OBKijunbi_Hacchu", 1)     '基準日

'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー
Const P_CON_ERR_INSERT  = 4
Const P_CON_ERR_UPDATE  = 5

Const P_CON_MEISAI_RESULT_SUCCESS	= 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE	= 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR		= 3	'処理エラー
Const P_CON_MEISAI_RESULT_TIME_OUT	= 4	'タイムアウト

'表示件数リスト
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100
Const P_CON_MAXCOUNT_DEFAULT = 15 'デフォルト値

'フォーマット
Const P_CON_FORMAT_A4       = 1	'A4縦
Const P_CON_FORMAT_B4       = 2	'B4横
Const P_CON_FORMAT_DEFAULT  = 1 'デフォルト値

'出力順
Const P_CON_OUTPUT_SHOKUZAI = 1	'食材別
Const P_CON_OUTPUT_SIIRE    = 2	'仕入先別
Const P_CON_OUTPUT_DEFAULT  = 1 'デフォルト値

'食材情報
Const P_CON_SHOKUZAI_NONE       = 1 '食材コード非表示
Const P_CON_SHOKUZAI_GYOSYA     = 2 '業者食材コードを表示
Const P_CON_SHOKUZAI_KIGYO      = 3 '企業食材コードを表示
Const P_CON_SHOKUZAI_DEFAULT    = 1 'デフォルト値

'発注分類設定単位
Const P_CON_UNIT_GYOTAI     = 1	'業態
Const P_CON_UNIT_TENPO      = 2	'店舗
Const P_CON_UNIT_DEFAULT    = 1 'デフォルト値

'使用業務区分
Const P_CON_GYOMU_OR        = 0   '在庫・発注で使用
Const P_CON_GYOMU_ZAIKO     = 1   '在庫でのみ使用
Const P_CON_GYOMU_HACCHU    = 2   '発注でのみ使用

'タイトル処理ﾓｰﾄﾞ
Const P_CON_TITLE_INSERT    = 0 '登録
Const P_CON_TITLE_DELETE    = 1 '削除
Const P_CON_TITLE_UPDATE    = 2 '更新

'タイトルコード（検索範囲）
Const P_CON_RANGE_VALUE       = 1    '値指定
Const P_CON_RANGE_MULTI       = 2    '複数指定
Const P_CON_RANGE_FRONTMATCH  = 3    '前方一致
Const P_CON_RANGE_FANGE       = 4    '範囲指定
Const P_CON_RANGE_DEFAULT     = 1    'デフォルト値

'【画像パス】


'【明細表示項目】
'仕入先検索
Const P_CON_MEISAI_SIIRECODE    = 0    '仕入先コード
Const P_CON_MEISAI_SIIRENAME    = 1    '仕入先略称
Const P_CON_MEISAI_KAIPAGE      = 2    '改ページ有無
Const P_CON_MEISAI_OUTPUT       = 3    '出力有無

'タイトル検索
Const P_CON_TITLE_TITLECODE     = 0    'タイトルコード
Const P_CON_TITLE_TITLERYAKU    = 1    'タイトル略称
Const P_CON_TITLE_TITLE1        = 2    'タイトル1
Const P_CON_TITLE_TITLE2        = 3    'タイトル2

%>
