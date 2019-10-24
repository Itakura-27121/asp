<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.7.22 新規作成  by 佐藤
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
Const P_CON_TITLE_BROWSER = "食材管理設定マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13034
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要な場合は削除してください
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("AnzenNissu", 1)
Call apDescriptionIdList.Add("JitsuShiyoryo", 1)
Call apDescriptionIdList.Add("Keisanchi", 1)
Call apDescriptionIdList.Add("Teiryosu", 1)
Call apDescriptionIdList.Add("GenzaiSetteichi", 1)


'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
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
Const P_CON_SHORI_MODE_MEISAI	        = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_SUPPORT	        = 2	'マスタ作成支援
Const P_CON_SHORI_MODE_FUKUSHA_COMPLETE = 3	'複写更新完了
Const P_CON_SHORI_MODE_JISSEKI_COMPLETE = 4	'実績更新完了

'【更新】
Const P_CON_UPDATE_PHASE_CHECK	 = 1	'チェック
Const P_CON_UPDATE_PHASE_UPDATE	 = 2	'更新

'【区分値】
Const P_CON_SHIEN_MODE_FUKUSHA	 = 1	'複写
Const P_CON_SHIEN_MODE_JISSEKI	 = 2	'実績

'【安全区分】
Const G_CON_ANZEN_DAY = 0               '日
Const G_CON_ANZEN_RATE = 1              '率

'【基準日数】
Const G_CON_KIJUN_DAY_DEFAULT = 7       '基準日数の初期値


'【実績】
Const P_CON_JISSEKI_MODE_SETTEITENPO	    = 1	'設定店舗変更処理(STEP2)
Const P_CON_JISSEKI_MODE_JISSEKITENPO	    = 2	'実績店舗変更処理(STEP3)
Const P_CON_JISSEKI_MODE_JOKENKAKUTEI	    = 3	'絞込み条件確定処理(STEP4)
Const P_CON_JISSEKI_MODE_SAIKEISAN          = 4	'再計算処理(STEP5)
Const P_CON_JISSEKI_MODE_SHIBORIKOMIJIKKO   = 5	'明細絞込み実行(STEP5)
Const P_CON_JISSEKI_MODE_SHIBORIKOMIKAIJO   = 6	'明細絞込み解除(STEP5)
Const P_CON_JISSEKI_MODE_IKKATSUSETTEI      = 7	'一括設定(STEP5)
Const P_CON_JISSEKI_MODE_IKKATSUHANEI       = 8	'一括反映(STEP5)
Const P_CON_JISSEKI_MODE_JISSEKI_KAKUTEI	= 9	'実績元情報確定処理(STEP3)

'【複写】
Const P_CON_FUKUSHA_MODE_FukushaSakiTenpoKakutei = 1    '複写先店舗確定(STEP3)
Const P_CON_FUKUSHA_MODE_FukushaNaiyoHyouji 	 = 2	'複写内容表示(STEP4)
Const P_CON_FUKUSHA_MODE_FukushaJikkou	         = 3	'複写実行(STEP4)
Const P_CON_FUKUSHA_MODE_Koushin	             = 4	'更新(STEP5)


'【発注支援方式】
Const P_CON_SHIEN_KUBUN_TAISHOGAI	= 0 	'対象外
Const P_CON_SHIEN_KUBUN_RENDO	    = 1	    '定量(売上連動)
Const P_CON_SHIEN_KUBUN_YOSOKU	    = 2	    '使用量予測
Const P_CON_SHIEN_KUBUN_KOTEI	    = 5	    '定量(固定)

Const P_CON_SHIEN_KUBUN_SENTAKUNASHI = 9	'選択なし
Const P_CON_SHIEN_KUBUN_MISETTEI	= 10	'未設定
Const P_CON_SHIEN_KUBUN_TEIRYO	    = 11	'定量(固定)+定量(売上連動)


'【ResultCode値】
Const P_CON_RESULT_CODE_UPDATE_CHECK_NEED	            = 4 '更新時チェック必要
Const P_CON_RESULT_CODE_NO_DATA_SHOKUZAIKANRISETTEI	    = 5 '食材管理設定データ無し
Const P_CON_RESULT_CODE_NO_DATA_HATTYUSHIENKIHONSETTEI  = 6 '発注支援基本設定データ無し

Const P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_FROM        = 10    '棚卸日データなし(FROM)
Const P_CON_RESULT_CODE_NO_DATA_TAISHOKIKAN_TO          = 11    '棚卸日データなし(TO)

Const P_CON_RESULT_CODE_NO_DATA_MEISAISHIBORIKOMI       = 12    '明細絞込みデータなし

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
P_CON_MAX_YEAR = (Year(Now))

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

%>
