<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.7.15 新規作成 by末永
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
Const P_CON_TITLE_BROWSER = "分類別仕入実績表"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18005
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType    '管理者か否か
apstrComType		 = Trim(Session("ComType"))
Dim apstrwkComType	'本部か店舗か
apstrWkComType		 = Trim(Session("wk_ComType"))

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
aplngLogonTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_SHORI_MODE_MEISAI	 = 0	'明細検索・表示画面表示

'【ワーク作成フラグ】
Const P_CON_WK_NOT_CREATE = 0    'ワークテーブルを作成しない
Const P_CON_WK_CREATE     = 1    'ワークテーブルを作成する

'【抽出条件フラグ】
Const P_CON_NOT_JOKEN = 0   '抽出条件なし
Const P_CON_SET_JOKEN = 1   '抽出条件あり

'【変更セレクトボックス】
Const P_CON_SELECT_CHIKU = 1
Const P_CON_SELECT_TENPO = 2
Const P_CON_SELECT_BUMON = 3

'【明細データの指定】
Const P_CON_NEXT_DATA = 0   '次データ
Const P_CON_PREV_DATA = 1   '前データ


'【区分値】
'仕入日検索期間
Const P_CON_KIKAN_SINGLE = 0	'単日指定
Const P_CON_KIKAN_RANGE  = 1    '範囲指定
'集計単位
Const P_CON_SHUKEI_DAIBUNRUI = 0    '大分類
Const P_CON_SHUKEI_SHUKEIBUNRUI = 1 '集計分類
'出力単位
Const P_CON_SORT_CHIKU = 0      '地区別
Const P_CON_SORT_GYOTAI = 1    '業態別
'明細単位
Const P_CON_MEISAI_TENPO = 0     '店舗
Const P_CON_MEISAI_BUMON = 1     '部門
Const P_CON_MEISAI_TENPOANDBUMON = 2     '店舗/部門
Const P_CON_MEISAI_NOTHING = 3     '無
'地区計
Const P_CON_CHIKU_ON = 0        '有
Const P_CON_CHIKU_OFF = 1       '無
'総合計
Const P_CON_SUM_ON = 0       '有
Const P_CON_SUM_OFF = 1      '無
'科目集計
Const P_CON_KAMOKUANDRATE_ON = 0    '有(科目構成比)
Const P_CON_KAMOKU_ON = 1           '有
Const P_CON_KAMOKU_OFF = 2          '無



'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15

'年最小値・最大値
Dim P_CON_MIN_YEAR_FROM
Dim P_CON_MIN_YEAR_TO
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR_FROM = (Year(Now)-2)
P_CON_MIN_YEAR_TO = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+1)

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

%>
