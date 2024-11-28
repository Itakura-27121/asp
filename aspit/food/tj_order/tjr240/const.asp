<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.9.4 新規作成 by森川
'*              : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*              : Rev 23.4.28 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*              : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*              : Rev 24.11.18  【保守対応】V2A9-1164 受注予定照会のタイムアウトエラー対応(help-12824) by 末永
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
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Const P_CON_TITLE_BROWSER = "受注予定照会"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10007
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示


'【区分値】
'出力単位
Const P_CON_OUTPUT_TANNI_KIGYO  = 1      '企業別受注状況
Const P_CON_OUTPUT_TANNI_TENPO  = 2      '店舗別受注状況
Const P_CON_OUTPUT_TANNI_MEISAI = 3      '受注明細

'受注確定状況
Const P_CON_JUCHU_KAKUTEI_KUBUN_ONLY_MIKAKUTEI              = 1     '発注締前の未確定分のみ
Const P_CON_JUCHU_KAKUTEI_KUBUN_BOTH_KAKUTEI_AND_MIKAKUTEI  = 2     '受注確定分及び発注締前の未確定分

'集計単位
Const P_CON_SHUKEI_TANNI_KIKAN      = 1     '期間集計
Const P_CON_SHUKEI_TANNI_NOUHINBI   = 2     '納品日単位

'出力方法
Const P_CON_OUTPUT_METHOD_SHOKUZAI_EACH_TENPO = 1    '食材別・店舗毎
Const P_CON_OUTPUT_METHOD_TENPO_EACH_SHOKUZAI = 2    '店舗別・食材毎
Const P_CON_OUTPUT_METHOD_EACH_SHOKUZAI       = 3    '食材毎（納品先に関わらず）

'出力順
Const P_CON_OUTPUT_ORDER_NOUHINBI_SHOKUZAI_TENPO = 1    '納品日、食材、店舗
Const P_CON_OUTPUT_ORDER_SHOKUZAI_TENPO_NOUHINBI = 2    '食材、店舗、納品日
Const P_CON_OUTPUT_ORDER_NOUHINBI_TENPO_SHOKUZAI = 3    '納品日、店舗、食材
Const P_CON_OUTPUT_ORDER_TENPO_NOUHINBI_SHOKUZAI = 4    '店舗、納品日、食材
Const P_CON_OUTPUT_ORDER_TENPO_SHOKUZAI_NOUHINBI = 5    '店舗、食材、納品日
Const P_CON_OUTPUT_ORDER_NONE                    = 99   '出力順指定なし

'食材表示単位
Const P_CON_DISPLAY_TANNI_TANKA     = 1     '単価単位
Const P_CON_DISPLAY_TANNI_HACCHU    = 2     '発注単位



'帳票種別
Const P_CON_PDF_TYPE_PREVIEW0					= "tmf730_2"	'縦の帳票(受注条件一覧)
Const P_CON_PDF_TYPE_PREVIEW1					= "tjr080"		'横の帳票(納品明細書)


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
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

'【営業所抽出対象区分】
Const P_CON_OUTPUTTARGET_ALLEIGYOSHO     = 1   '全営業所
Dim apintEigyoshoSelectCd       '営業所抽出対象区分保持用
apintEigyoshoSelectCd       = 0

'【営業所無しユーザ全営業所操作フラグ】
Dim apEigyoshoResultFlg

'【ﾄｰﾎｰ発注グループ利用フラグ = 1 の企業仕入先が存在フラグ】
Dim apExistTohoOrderingGroupUseFlg

'【画像パス】
'コマンドボタン

'【保守対応用】	
'対象の仕入先について、LOOPJOINを利用したクエリを実行する ※保守暫定対応のため、恒久対応後はこの対応を取りやめること
Const P_CON_USE_LOOPJOIN_SHIIRESAKICD = ",8103544,99900000,"

%>
