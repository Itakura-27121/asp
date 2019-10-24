<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 18.5.17 No.18_026  理論在庫確認機能開発の件(s-849) 新規作成 by 藤本
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
agblnDebugMode = False
'agblnDebugMode = True

'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ZAIKO

'【タイトル】
Const P_CON_TITLE_BROWSER = "理論在庫確認"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID    = 13054
Const P_CON_SUB_TITLE_NO    = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrComType_sub
apstrComType		 = Trim(Session("wk_ComType"))
apstrComType_sub     = Trim(Session("ComType"))

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【AspitID】
Dim apstrAspitID
apstrAspitID = CStr(SESSION("AspitID"))

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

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

'【L_ログ用】
Const P_CON_INS_UPD_DEL = 1						'登録・更新・削除

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200

'【項目管理説明】
Set  apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("TGR520_KijunDate.txt" , 1) '基準日
Call apDescriptionIdList.Add("TGR520_OutputSort.txt", 1) '出力順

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
Const P_CON_MAXCOUNT_DEFAULT = 10 'デフォルト値

'出力順
Const P_CON_OUTPUT_SORT_SHIIRESAKI_PRIORITY = 1	'仕入先／優先順位順
Const P_CON_OUTPUT_SORT_LOCATION            = 2	'ロケーション順
Const P_CON_OUTPUT_DEFAULT  = 1 'デフォルト値

'発注分類設定単位
Const P_CON_UNIT_DEFAULT    = 2 'デフォルト値(1:業態,2:店舗)

'使用業務区分
Const P_CON_GYOMU_OR        = 0   '在庫・発注で使用
Const P_CON_GYOMU_ZAIKO     = 1   '在庫でのみ使用
Const P_CON_GYOMU_HACCHU    = 2   '発注でのみ使用

'【画像パス】


'【明細表示項目】
'仕入先検索
Const P_CON_MEISAI_SIIRECODE    = 2    '仕入先コード
Const P_CON_MEISAI_SIIRENAME    = 3    '仕入先略称
Const P_CON_MEISAI_KAIPAGE      = 4    '改ページ有無
Const P_CON_MEISAI_OUTPUT       = 5    '出力有無
Const P_CON_MEISAI_ROW_NUMBER   = 6    '行番号

'【結果コード定数】
Const P_CON_RESULT_CODE_BATCH_PROCESSING_NG   = 5   'バッチが処理中である場合(バッチ起動前エラー時)
Const P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT = 6   'バッチが処理中である場合(バッチ起動後)
%>
