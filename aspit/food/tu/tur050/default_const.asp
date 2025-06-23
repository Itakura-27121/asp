<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.8.31 新規作成 by 佐藤
'*              : Rev 19.8.2   No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'*              : Rev 19.10.8  取引していない企業を買掛締状況一覧から除外する対応(help-4424)  by 白水
'*              : Rev 20.2.28  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031）help-4424修正分を元に戻す by 川村
'*              : Rev 24.1.4   V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 吉村
'*              : Rev 25.2.3   V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by 吉田
'*              : Rev 25.6.19  V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303）-テストリリース後対応 by 山下
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TU_CSS '画面に合わせて'

    apstrProgramCss = "../tur050/default.css?Rev=25.6.19"
    apstrProgramJs  = "../tur050/default.js?201909110b"


'【タイトル】
Const P_CON_TITLE_BROWSER = "売掛元帳"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 19002
Const P_CON_SUB_TITLE_NO_URIKAKE = 0
Const P_CON_SUB_TITLE_NO_SEIKYUSHO = 1

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							                （[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							                （[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							                （[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					                （[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	                （[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim aplngMstReferType
aplngMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim aplngLogonEigyoshoCd
aplngLogonEigyoshoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

'【帳合仕入先か否か】
Dim apblnIsChoai
If Trim(CStr(Request("isChoai"))) = "1" Then
    apblnIsChoai = True '帳合仕入先
Else
    apblnIsChoai = False 'メーカー仕入先
End If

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
Const P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE     = 103       '受注基本マスタが登録されていません。

'【処理ｽﾃｰﾀｽ】
Const P_CON_SHORI_STATUS_SUCCESS = 100
Const P_CON_SHORI_STATUS_DATA_NONE = 998

'■帳票設定画面
Const P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM = 2
Const P_CON_FORMAT_DATE_NENGAPPI = 3
Const P_CON_FORMAT_TIME_HH24MM = 1

'【区分値】
Const P_CON_EIGYOSHO_SETTEI_NASHI   = -1     '営業所設定なし


'【ﾒﾆｭｰ区分】
Const P_CON_MENU_URIKAKE        = 1     '売掛元帳
Const P_CON_MENU_SEIKYUSHO      = 2     '請求書

'【対象日指定区分】
Const P_CON_TAISHO_GETSUDO      = 1     '月度指定
Const P_CON_TAISHO_HANI         = 2     '範囲指定

'【改ページ単位】
Const P_CON_PAGE_TANI_KIGYO     = 1     '企業単位
Const P_CON_PAGE_TANI_TENPO     = 2     '店舗単位
Const P_CON_PAGE_TANI_BUMON     = 3     '部門単位
Const P_CON_PAGE_TANI_EIGYOUSYO = 4     '営業所単位    

'【消費税計算区分】
Const P_CON_TAX_RATE_CALCULATE_KUBUN_ALL       = -1    '全て
Const P_CON_TAX_RATE_CALCULATE_KUBUN_KIGYO     = 0     '企業請求単位
Const P_CON_TAX_RATE_CALCULATE_KUBUN_TENPO     = 2     '店舗請求単位
Const P_CON_TAX_RATE_CALCULATE_KUBUN_BUMON     = 3     '部門請求単位
Const P_CON_TAX_RATE_CALCULATE_KUBUN_EIGYOUSYO = 4     '営業所請求単位
Const P_CON_TAX_RATE_CALCULATE_KUBUN_DENPYO    = 1     '伝票単位

'【合計金額欄】
Const P_CON_GOKEI_SUM_KIGYO     = 1     '企業単位
Const P_CON_GOKEI_SUM_TENPO     = 2     '店舗単位
Const P_CON_GOKEI_SUM_BUMON     = 3     '部門単位
Const P_CON_GOKEI_SUM_EIGYOUSYO = 4     '営業所単位

'【明細出力内容】
Const P_CON_MEISAI_DETAIL_TENPOSUM        = 1     '店舗合計
Const P_CON_MEISAI_DETAIL_BUMONSUM        = 2     '部門合計     
Const P_CON_MEISAI_DETAIL_DENPYOSUM       = 3     '伝票合計(店舗部門順)
Const P_CON_MEISAI_DETAIL_DENPYO          = 4     '伝票明細(店舗部門順)
Const P_CON_MEISAI_DETAIL_EIGYOUSYOSUM    = 5     '営業所合計   
Const P_CON_MEISAI_DETAIL_DENPYOSHIIRESUM = 6     '伝票合計(仕入先営業所順)
Const P_CON_MEISAI_DETAIL_DENPYOSHIIRE    = 7     '伝票明細(仕入先営業所順)

'【金額表示区分】
Const P_CON_KINGAKU_DISP_HONBU  = 1     '本部金額
Const P_CON_KINGAKU_DISP_TENPO  = 2     '店舗金額

'【金額表示欄表示区分】
Const P_CON_KINGAKU_NODISP      = 0     '表示しない
Const P_CON_KINGAKU_DISP        = 1     '表示する


'【合計金額区分】
Const P_CON_ZEI_KBN_KIGYO       = 0     '企業単位
Const P_CON_ZEI_KBN_DENPYO      = 1     '伝票単位
Const P_CON_ZEI_KBN_TENPO       = 2     '店舗単位
Const P_CON_ZEI_KBN_BUMON       = 3     '部門単位
Const P_CON_ZEI_KBN_EIGYOUSYO   = 4     '営業所単位

'【チェックボックスの選択値】
Const P_CON_CHECK_OFF   = 0     '選択なし
Const P_CON_CHECK_ON    = 1     '選択あり


'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE   = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT   = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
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

'明細ヘッダー表示行数
Const P_CON_MEISAI_HEADER   = 20 


'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TJ
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TJ


%>
