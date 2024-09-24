<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TS_CSS '画面に合わせて'
    apstrProgramCss = "../tsr110/default.css?20141211a"
    apstrProgramJs  = "../tsr110/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "食材別推移表"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18008
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

'【店舗区分】
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim aplngTenpoKbn
aplngTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE      = 103       '仕入先マスタが登録されていません。
Const P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE       = 104       '大分類マスタが登録されていません。
Const P_CON_RESULT_CODE_BUMON_MASTER_NONE           = 105       '部門マスタが登録されていません。


'【区分値】

'''[検索条件]出力単位
Const P_CON_SYUTSURYOKU_CHIKUBETSU  = 1    '地区別
Const P_CON_SYUTSURYOKU_GYOTAIBETSU = 2    '業態別

'''[検索条件]明細単位
Const P_CON_MEISAI_TENPO            = 1    '店舗
Const P_CON_MEISAI_BUMON            = 2    '部門
Const P_CON_MEISAI_TENPOBUMON       = 3    '店舗部門
Const P_CON_MEISAI_NASHI            = 4    '無

'''[検索条件]総合計
Const P_CON_SOUGOUKEI_ARI          = 1    '総合計有り
Const P_CON_SOUGOUKEI_NASHI        = 2    '総合計無し

'''[検索条件]地区計
Const P_CON_CHIKUKEI_ARI            = 1    '地区計有り
Const P_CON_CHIKUKEI_NASHI          = 2    '地区計無し

'''[検索条件]明細単位
Const P_CON_MEISAI_TANNI_TENPO      = 1    '店舗単位
Const P_CON_MEISAI_TANNI_BUMON      = 2    '部門単位
Const P_CON_MEISAI_TANNI_TENPOBUMON = 3    '店舗/部門単位

'''[検索条件]構成比
Const P_CON_KOUSEIHI_TENPO_TANNI    = 1    '店舗単位で算出
Const P_CON_KOUSEIHI_KENSAKU_HANNI  = 2    '検索範囲内で算出

'''[検索条件]表示順
Const P_CON_HYOJIJUN_SHOKUZAI_CODE  = 1    '食材CD順
Const P_CON_HYOJIJUN_KINGAKU        = 2    '金額順
Const P_CON_HYOJIJUN_SURYO          = 3    '数量順

'''[ワーク登録時使用]ワーク登録の集約単位の区分
Const P_CON_REGIST_WORK_SYUYAKU_BUMON        = 1   '部門単位の集約
Const P_CON_REGIST_WORK_SYUYAKU_TENPO        = 2   '店舗単位の集約
Const P_CON_REGIST_WORK_SYUYAKU_CHIKU_GYOTAI = 3   '地区or業態単位の集約
Const P_CON_REGIST_WORK_SYUYAKU_SOUGOKEI     = 4   '総合計での集約

    
'''[画面表示時に使用]明細上部の店舗セレクトのデータセットのカラム定数
Const P_CON_COL_MEISAI_TENPO_CODE = 0
Const P_CON_COL_MEISAI_TENPO_NAME = 1

'''[画面表示時に使用]明細上部の部門セレクトのデータセットのカラム定数
Const P_CON_COL_MEISAI_BUMON_CODE = 0
Const P_CON_COL_MEISAI_BUMON_NAME = 1

'''[画面表示時に使用]部門セレクトが表示されているかどうかのフラグ
Const P_CON_BUMON_SELECT_DISP_ON  = 1
Const P_CON_BUMON_SELECT_DISP_OFF = 0

'''[ﾌﾟﾚﾋﾞｭｰ時に使用]構成比の条件の文(文字列)
Const P_CON_STR_KOUSEIHI_TENPO    = "構成比：店舗単位で算出"
Const P_CON_STR_KOUSEIHI_KENSAKU  = "構成比：検索範囲内で算出"

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-(SHIIRE_YEARRANGE_PREV+1))
P_CON_MAX_YEAR = (Year(Now))
' 店舗CD , 地区CD の値における計を示す値
Const P_CON_SYUKEI_VALUE = 99999
' 企業CD の値における計を示す値
Const P_CON_SYUKEI_VALUE_KIGYO = 99999999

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
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'【明細上部のセレクトに表示される総合計用の★マーク】
Const P_CON_STR_STAR = "★"

'【明細表示用リスト】
Const IDX_KIGYO_CODE                = 0
Const IDX_KIGYO_NAME                = 1
Const IDX_KIGYO_NAMEL               = 3
Const IDX_CHIKU_CODE                = 4
Const IDX_CHIKU_NAME                = 5
Const IDX_TENPO_CODE                = 6
Const IDX_TENPO_NAME                = 7
Const IDX_BUMON_CODE                = 9
Const IDX_BUMON_NAME                = 10
Const IDX_SHOKUZAI_CODE             = 13
Const IDX_SHOKUZAI_NAME             = 14
Const IDX_KEI_KINGAKU_01            = 18
Const IDX_TENPO_KEI_KINGAKU_01      = 31
Const IDX_HONBU_KEI_KINGAKU_01      = 44
Const IDX_KEI_SURYO_01              = 57
Const IDX_HEIKIN_TANKA_01           = 70
Const IDX_TENPO_HEIKIN_TANKA_01     = 83
Const IDX_HONBU_HEIKIN_TANKA_01     = 96
Const IDX_KOUSEI_HI                 = 109
Const IDX_TENPO_KOUSEI_HI           = 110
Const IDX_HONBU_KOUSEI_HI           = 111
Const IDX_TSUKI_01                  = 112
Const IDX_GENZAI_TANKA              = 125
Const IDX_MEISAI_NAME               = 127
Const IDX_GOUKEI_KIN                = 128
Const IDX_TENPO_GOUKEI_KIN          = 129
Const IDX_HONBU_GOUKEI_KIN          = 130
Const IDX_GOUKEI_SURYO              = 131
Const IDX_TANNI                     = 132
Const IDX_KIKAKU                    = 133

 '■帳票設定画面
Const P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM = 2
Const P_CON_FORMAT_DATE_NENGAPPI = 3
Const P_CON_FORMAT_TIME_HH24MM = 1
%>
