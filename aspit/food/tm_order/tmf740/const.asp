<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.2.13  新規作成 by 原田
'*              : Rev 16.7.5   No.16_034 レスポンス改善(仕入訂正等) by 田坂
'*  　　　　    : Rev 16.8.16  No.16_041 オーダーブックダウンロード機能追加（出力順) by 力久
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
agblnDebugMode = apblnConst_DebugMode   'apblnConst_DebugModeを引数に持たないDBアクセス関数用に追加

'  デバッグ情報コレクション
Dim apDebugInformation

'【ログオン店舗CD】
Dim aplngTenpoCd
aplngTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【セッションID】
'Ajax呼出時に設定
Dim apstrSessionID

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "オーダーブックダウンロード"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13023
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目管理説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("OBKijunbi_Hacchu", 1)

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = True

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrComType_Sub
apstrComType	 = Trim(Session("wk_ComType"))
apstrComType_Sub = Trim(Session("ComType"))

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
Dim aplngLogonTenpoCd
aplngLogonTenpoCd	= cfTryCLng(Trim(Session("Wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))
    
'【表示順】
Dim apResultDisplayPattern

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示
'Const P_CON_SHORI_MODE_PATTERN	 = 2	'パターン設定
'Const P_CON_SHORI_MODE_SAMPLE	 = 3	'共通部品使用サンプル画面
'Const P_CON_SHORI_MODE_SAMPLE_2 = 4	'共通部品使用サンプル画面2

'処理結果
Const P_CON_RESULT_SUCCESS = 1	'処理成功
Const P_CON_RESULT_NONE    = 2	'データ無し
Const P_CON_RESULT_ERROR   = 3	'処理エラー

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【区分値】
Const P_CON_ERROR_GYOTAI          = 1
Const P_CON_ERROR_TENPO           = 2
Const P_CON_ERROR_KIGYO           = 3
Const P_CON_ERROR_HACCHU          = 4
Const P_CON_ERROR_DISPLAY_PATTERN = 5

'表示件数
Const P_CON_MAX_COUNT_DEFAULT = 15  'デフォルト値

'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー

'発注分類設定単位
Const P_CON_UNIT_GYOTAI     = 1	'業態
Const P_CON_UNIT_TENPO      = 2	'店舗
Const P_CON_UNIT_DEFAULT    = 1 'デフォルト値

'発注分類コード（検索範囲）
Const P_CON_HACCHURANGE_VALUE       = 1    '値指定
Const P_CON_HACCHURANGE_MULTI       = 2    '複数指定
Const P_CON_HACCHURANGE_FRONTMATCH  = 3    '前方一致
Const P_CON_HACCHURANGE_FANGE       = 4    '範囲指定
Const P_CON_HACCHURANGE_DEFAULT     = 1    'デフォルト値

Const P_CON_MAX_JYOKEN_MULTI = 500  '複数指定最大値

'基準日の扱い方（チェックボックス）
Const P_CON_DATE_FIN    = 1 '基準日時点で使用終了
Const P_CON_DATE_NOW    = 2 '基準日時点で使用中
Const P_CON_DATE_BEFORE = 3 '基準日時点で使用開始前

'使用業務区分
Const P_CON_GYOMU_OR        = 0   '在庫・発注で使用
Const P_CON_GYOMU_ZAIKO     = 1   '在庫でのみ使用
Const P_CON_GYOMU_HACCHU    = 2   '発注でのみ使用

'登録状況
Const P_CON_STATUS_ALL          = 1   '使用可能な全食材
Const P_CON_STATUS_CONFIGURED   = 2   '各発注分類に登録されている食材
Const P_CON_STATUS_DEFAULT      = 1   '全て

'企業未承認
Const P_CON_UNAPPROVED_INCLUDE_NOT      = 1   '含まない
Const P_CON_UNAPPROVED_INCLUDE          = 2   '含む
Const P_CON_UNAPPROVED_INCLUDE_DEFAULT  = 1   '含まない

'ULモード
Const P_CON_ULMODE_UWAGAKI  = 0   '上書き
Const P_CON_ULMODE_TUIKI    = 1   '追記

'未設定食材
Const P_CON_NONE_NOT        = 1   '含まない
Const P_CON_NONE            = 2   '含む
Const P_CON_NONE_DEFAULT    = 1   'デフォルト値（含む）

'圧縮形式
Const P_CON_ASSYUKU_CAB     = 1   'CAB形式
Const P_CON_ASSYUKU_NONE    = 3   '非圧縮
Const P_CON_ASSYUKU_DEFAULT = 1   'デフォルト値（CAB形式）

'【テーブル項目】
Const P_CON_MEISAI_HACCHU_CD = 0
Const P_CON_MEISAI_HACCHU_NM = 1
Const P_CON_MEISAI_STARTDAY  = 2
Const P_CON_MEISAI_ENDDAY    = 3
Const P_CON_MEISAI_KUBUN     = 4
Const P_CON_MEISAI_COUNT     = 5
Const P_CON_MEISAI_NAME      = 6
Const P_CON_MEISAI_TENPO_CD  = 7
Const P_CON_MEISAI_GYOTAI_CD = 8
Const P_CON_MEISAI_KIGYO_CD  = 9

'【発注テーブル項目】
Const P_CON_H_HACCHU_CD = 0
Const P_CON_H_HACCHU_NM = 1
Const P_CON_H_BEFORE    = 2
Const P_CON_H_ADD       = 3
Const P_CON_H_DELETE    = 4
Const P_CON_H_AFTER     = 5
Const P_CON_H_GYOTAI    = 6
Const P_CON_H_TENPO     = 7
Const P_CON_H_NAME      = 8

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

'【画像パス】
Const P_CON_IMG_OBINSATU    = "../tmf740/images/OBInsatu.gif"       'OB印刷
Const P_CON_IMG_DOWNLOAD    = "../tmf740/images/Download.gif"       'ダウンロード
Const P_CON_IMG_GYOTAITENPO = "../tmf740/images/GyotaiTenpo.gif"    '業態・店舗指定

'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材用
Const P_CON_JIKONITIJI      = 0     '実行日時
Const P_CON_USERID          = 1		'ﾕｰｻﾞID
Const P_CON_ULMODE          = 2		'ULモード
Const P_CON_ULTAISHO        = 3		'UL対象
Const P_CON_HACCHUKENSU     = 4		'発注分類件数
Const P_CON_MEISAIKENSU     = 5		'明細件数
Const P_CON_SYORISTATUS     = 6		'処理ｽﾃｰﾀｽ
Const P_CON_FILENM          = 7		'ULﾌｧｲﾙﾊﾟｽ
Const P_CON_BACKUP_FILENM   = 8		'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名
Const P_CON_ERR_FILENM      = 9		'ｴﾗｰﾌｧｲﾙ名
Const P_CON_SHORI_ID        = 10	'処理ID

'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材用
'Const P_CON_JIKONITIJI      = 0		'実行日時
'Const P_CON_KIGYOCD         = 1		'企業CD
'Const P_CON_USERID          = 2		'ﾕｰｻﾞID
'Const P_CON_SYORISTATUS     = 3		'処理ｽﾃｰﾀｽ
'Const P_CON_TAISYO_KENSU    = 4	    '対象件数
'Const P_CON_SYORI_KENSU     = 5	    '処理件数
'Const P_CON_ERR_KENSU       = 6	    'ｴﾗｰ件数
'Const P_CON_FILENM          = 7		'送信ﾌｧｲﾙ名
'Const P_CON_BACKUP_FILENM   = 8		'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名
'Const P_CON_ERR_FILENM      = 9		'ｴﾗｰﾌｧｲﾙ名
'Const P_CON_SYORIID         = 10	'処理ID

'履歴表示件数
Const P_CON_RIREKI_MAX = 10

'-----ｱｯﾌﾟﾛｰﾄﾞ用-------------
'■■■アップロード
Const P_CON_SHORI_MODE_UPLOAD           = 0             'アップロード初期画面
Const P_CON_SHORI_MODE_UPLOAD_HISTORY   = 1             'アップロード履歴画面
'■■■添付資料
Const P_CON_SHORI_MODE_ATTACHE              = "0"       '添付資料初期画面
Const P_CON_SHORI_MODE_ATTACHE_DOWNLOAD     = "1"       '添付資料ダウンロード画面
Const P_CON_SHORI_MODE_SYOHIN_INFO_DOWNLOAD = "2"       '商品情報ダウンロード処理
Const P_CON_SHORI_MODE_ATTACHE_DELETE       = "3"       '添付資料削除処理

Const P_CON_INS_UPD_DEL = 1     'InsLog用処理区分(登録・更新・削除)
%>
