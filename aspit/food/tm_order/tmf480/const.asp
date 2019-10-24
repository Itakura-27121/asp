<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 14. 8.20 半製品開始日・終了日対応 by 末永
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.3.15  仕入先存在チェック時に企業仕入先マスタのみを見るよう修正 by 森川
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
Const P_CON_TITLE_BROWSER    = "企業食材一覧"	'ブラウザのタイトルバーに表示されるタイトル
Const P_CON_TITLE_SEARCH     = "企業食材一覧"
Const P_CON_TITLE_KOUMOKU    = "企業食材一覧（表示項目設定）"
Const P_CON_TITLE_KOUMOKU_DL = "企業食材一覧（ダウンロード出力項目設定）"
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13010
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("Ichiran_Search", 1)
Call apDescriptionIdList.Add("TankaTani", 1)
Call apDescriptionIdList.Add("HacchuIrisu", 1)
Call apDescriptionIdList.Add("HacchuTani", 1)
Call apDescriptionIdList.Add("HacchuKubun", 1)
Call apDescriptionIdList.Add("ButsuryuKubun", 1)
Call apDescriptionIdList.Add("ShokuchiKubun", 1)
Call apDescriptionIdList.Add("SoubahinKubun", 1)
Call apDescriptionIdList.Add("HaisouBumon", 1)
Call apDescriptionIdList.Add("ChouriTani", 1)
Call apDescriptionIdList.Add("ChouriRate", 1)
Call apDescriptionIdList.Add("HaikiRate", 1)
Call apDescriptionIdList.Add("ShiireKubun", 1)
Call apDescriptionIdList.Add("KeihiKubun", 1)
Call apDescriptionIdList.Add("TanabanKubun", 1)
Call apDescriptionIdList.Add("ShohinKubun", 1)
Call apDescriptionIdList.Add("JishaKanriKoumoku", 1)
Call apDescriptionIdList.Add("LossKanriTaishoKubun", 1)
Call apDescriptionIdList.Add("OldFurikaeTanka", 1)
Call apDescriptionIdList.Add("NewFurikaeTanka", 1)
Call apDescriptionIdList.Add("ShokuzaiOyaCd", 1)
Call apDescriptionIdList.Add("DecimalHacchu", 1)
Call apDescriptionIdList.Add("HonbuZaikoTani", 1)
Call apDescriptionIdList.Add("HonbuHacchuTani", 1)
Call apDescriptionIdList.Add("HonbuIrisu", 1)
Call apDescriptionIdList.Add("GyoshaTankaTani", 1)
Call apDescriptionIdList.Add("GyoshaHacchuIrisu", 1)
Call apDescriptionIdList.Add("GyoshaHacchuTani", 1)
Call apDescriptionIdList.Add("GyoshaHacchuKubun", 1)
Call apDescriptionIdList.Add("GyoshaButuryuKubun", 1)
Call apDescriptionIdList.Add("GyoshaSoubahinKubun", 1)
Call apDescriptionIdList.Add("HacchuIrisu2", 1)
Call apDescriptionIdList.Add("HacchuTani2", 1)
Call apDescriptionIdList.Add("HacchuIrisu3", 1)
Call apDescriptionIdList.Add("HacchuTani3", 1)
Call apDescriptionIdList.Add("GyoshaHacchuIrisu2", 1)
Call apDescriptionIdList.Add("GyoshaHacchuTani2", 1)
Call apDescriptionIdList.Add("GyoshaHacchuIrisu3", 1)
Call apDescriptionIdList.Add("GyoshaHacchuTani3", 1)
Call apDescriptionIdList.Add("GyoshaDecimalHacchu", 1)

Call apDescriptionIdList.Add("HK_SentakuHissuItem", 1)
Call apDescriptionIdList.Add("KoteiKoumoku", 1)
Call apDescriptionIdList.Add("ShuturyokuFormat", 1)

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【作成日時】
'Ajax呼出時は適切に受け渡すこと
Dim apstrDateTime

'【セッションID】
'Ajax呼出時に設定
Dim apstrSessionID

'【FC区分】
'0:SYS_PORTAL_ID_LOGIN_KBN_NORMAL、1:SYS_PORTAL_ID_LOGIN_KBN_SEE、2:SYS_PORTAL_ID_LOGIN_KBN_SOR、3:SYS_PORTAL_ID_LOGIN_KBN_SVR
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

'【仕入先：企業のみで絞り込む】
Const P_CON_FLAG_REFINE_ONLY_KIGYO = 1

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	        = 1  '明細検索（初期表示）
Const P_CON_SHORI_MODE_KOUMOKU	        = 2	 '画面表示項目設定
Const P_CON_SHORI_MODE_KOUMOKU_DL       = 3	 'ダウンロード表示項目設定
Const P_CON_SHORI_MODE_DOWNLOAD_ERROR   = 4  'ダウンロード処理中にエラー発生

'【区分値】
'処理結果
Const P_CON_RESULT_SUCCESS = 1	'処理成功
Const P_CON_RESULT_NONE    = 2	'データ無し
Const P_CON_RESULT_ERROR   = 3	'処理エラー

'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15

'検索条件
Const P_CON_MEISAI_KENSAKU_KIGYOU         = 1   '企業食材
Const P_CON_MEISAI_KENSAKU_USED           = 2   '使用分
Const P_CON_MEISAI_KENSAKU_UNUSED         = 3   '未使用分
Const P_CON_MEISAI_KENSAKU_ALLUNUSED      = 4   '全店未使用分
Const P_CON_MEISAI_KENSAKU_TANKA_UNMATCH  = 5   '単価ｱﾝﾏｯﾁ分
Const P_CON_MEISAI_KENSAKU_TANKA_ZERO     = 6   '単価0円分     

'食材コード（検索範囲）
Const P_CON_FOODRANGE_VALUE         = 1    '値指定
Const P_CON_FOODRANGE_MULTI         = 2    '複数指定
Const P_CON_FOODRANGE_FRONTMATCH    = 3    '前方一致
Const P_CON_FOODRANGE_FANGE         = 4    '範囲指定
Const P_CON_RAD_FOODRANGE_DEFAULT   = 1    'デフォルト値

'表示項目設定（左）
Const P_CON_KOUMOKU_DEFAULT_ID          = 0      '項目ID
Const P_CON_KOUMOKU_DEFAULT_NAME        = 1      '項目名
Const P_CON_KOUMOKU_DEFAULT_ID_SUB      = 2      '項目ID(設定済み分)
Const P_CON_KOUMOKU_DEFAULT_KOTEI       = 3      '固定項目区分
Const P_CON_KOUMOKU_DEFAULT_SETUMEI     = 4      '項目説明ID
Const P_CON_KOUMOKU_DEFAULT_HISSU       = 5      '選択必須区分
Const P_CON_KOUMOKU_DEFAULT_FORMAT      = 6      '出力フォーマット

'表示項目設定（右）
Const P_CON_KOUMOKU_ID      = 0      '項目ID
Const P_CON_KOUMOKU_NAME    = 1      '項目名
Const P_CON_KOUMOKU_KOTEI   = 2      '固定項目区分
Const P_CON_KOUMOKU_ORDER   = 3      '項目順
Const P_CON_KOUMOKU_FORMAT  = 4      '出力フォーマット
Const P_CON_KOUMOKU_HISSU   = 5      '選択必須区分


'検索明細項目（データ判別必須分）
Const P_CON_MEISAI_SHOUNIN                      = 0     '承認ｽﾃｰﾀｽ
Const P_CON_MEISAI_MOROKUCHI                    = 1     '諸口区分
Const P_CON_MEISAI_HAISOU_KUBUN                 = 2     '配送区分
Const P_CON_MEISAI_SIYOU_KUBUN                  = 3     '使用区分
Const P_CON_MEISAI_TANKA_UNMATCH                = 4     '単価ｱﾝﾏｯﾁ区分
Const P_CON_MEISAI_TENPOFOOD_ENDDAY             = 5     '店舗別食材終了日
Const P_CON_MEISAI_FOOD_FLG                     = 6     '食材設定FLG
Const P_CON_MEISAI_SIIRE_FLG                    = 7     '仕入先選択FLG
Const P_CON_MEISAI_USE_ENDDAY                   = 8     '取扱終了日
Const P_CON_MEISAI_HANSEIHIN                    = 9     '半製品区分
Const P_CON_MEISAI_KIGYO_FOOD_CD                = 10    '企業食材コード
Const P_CON_MEISAI_GYOSHA_CD                    = 11    '業者コード
Const P_CON_MEISAI_GYOSHA_FOOD_CD               = 12    '業者食材コード
Const P_CON_MEISAI_KIGYO_FOOD_ID                = 13    '企業食材ID
Const P_CON_MEISAI_TENPOTANKA_KUBUN             = 14    '店舗旧単価適用区分
Const P_CON_MEISAI_TENPOTANKA_KUBUN2            = 15    '店舗旧単価適用区分2
Const P_CON_MEISAI_TENPOTANKA_KUBUN3            = 16    '店舗旧単価適用区分3
Const P_CON_MEISAI_SINTENPOTANKA_KUBUN          = 17    '店舗新単価適用区分
Const P_CON_MEISAI_SINTENPOTANKA_KUBUN2         = 18    '店舗新単価適用区分2
Const P_CON_MEISAI_SINTENPOTANKA_KUBUN3         = 19    '店舗新単価適用区分3
Const P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN       = 20    '業者店舗旧単価適用区分
Const P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN2      = 21    '業者店舗旧単価適用区分2
Const P_CON_MEISAI_GYOSHATENPOTANKA_KUBUN3      = 22    '業者店舗旧単価適用区分3
Const P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN    = 23    '業者店舗新単価適用区分
Const P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN2   = 24    '業者店舗新単価適用区分2
Const P_CON_MEISAI_SINGYOSHATENPOTANKA_KUBUN3   = 25    '業者店舗新単価適用区分3
Const P_CON_MEISAI_TENPOTANKA                   = 26    '店舗旧単価
Const P_CON_MEISAI_TENPOTANKA2                  = 27    '店舗旧単価2
Const P_CON_MEISAI_TENPOTANKA3                  = 28    '店舗旧単価3
Const P_CON_MEISAI_SINTENPOTANKA                = 29    '店舗新単価
Const P_CON_MEISAI_SINTENPOTANKA2               = 30    '店舗新単価2
Const P_CON_MEISAI_SINTENPOTANKA3               = 31    '店舗新単価3
Const P_CON_MEISAI_GYOSHATENPOTANKA             = 32    '業者店舗旧単価
Const P_CON_MEISAI_GYOSHATENPOTANKA2            = 33    '業者店舗旧単価2
Const P_CON_MEISAI_GYOSHATENPOTANKA3            = 34    '業者店舗旧単価3
Const P_CON_MEISAI_SINGYOSHATENPOTANKA          = 35    '業者店舗新単価
Const P_CON_MEISAI_SINGYOSHATENPOTANKA2         = 36    '業者店舗新単価2
Const P_CON_MEISAI_SINGYOSHATENPOTANKA3         = 37    '業者店舗新単価3
Const P_CON_MEISAI_HONBUTANKA                   = 38    '本部旧単価
Const P_CON_MEISAI_HONBUTANKA2                  = 39    '本部旧単価2
Const P_CON_MEISAI_HONBUTANKA3                  = 40    '本部旧単価3
Const P_CON_MEISAI_SINHONBUTANKA                = 41    '本部新単価
Const P_CON_MEISAI_SINHONBUTANKA2               = 42    '本部新単価2
Const P_CON_MEISAI_SINHONBUTANKA3               = 43    '本部新単価3
Const P_CON_MEISAI_GYOSHAHONBUTANKA             = 44    '業者本部旧単価
Const P_CON_MEISAI_GYOSHAHONBUTANKA2            = 45    '業者本部旧単価2
Const P_CON_MEISAI_GYOSHAHONBUTANKA3            = 46    '業者本部旧単価3
Const P_CON_MEISAI_SINGYOSHAHONBUTANKA          = 47    '業者本部新単価
Const P_CON_MEISAI_SINGYOSHAHONBUTANKA2         = 48    '業者本部新単価2
Const P_CON_MEISAI_SINGYOSHAHONBUTANKA3         = 49    '業者本部新単価3
Const P_CON_MEISAI_HAISOU_BUMON                 = 50    '配送部門
Const P_CON_MEISAI_HAISOU_BUMONNM               = 51    '配送部門名称
Const P_CON_MEISAI_SINKAISI                     = 52    '新単価開始日
Const P_CON_MEISAI_SINKAISI2                    = 53    '新単価開始日2
Const P_CON_MEISAI_SINKAISI3                    = 54    '新単価開始日3
Const P_CON_MEISAI_SINGYOSHAKAISI               = 55    '業者新単価開始日
Const P_CON_MEISAI_SINGYOSHAKAISI2              = 56    '業者新単価開始日2
Const P_CON_MEISAI_SINGYOSHAKAISI3              = 57    '業者新単価開始日3
Const P_CON_MEISAI_SINHURIKAEKAISI              = 58    '新振替単価開始日
Const P_CON_MEISAI_SINHANSEIHINKAISI            = 59    '新半製品開始日
Const P_CON_MEISAI_HAISOU_CD                    = 60    '配送ﾊﾟﾀｰﾝｺｰﾄﾞ
Const P_CON_MEISAI_HONBU_HAISOU_CD              = 61    '本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ
Const P_CON_MEISAI_START                        = 62    '実際に表示するデータの開始位置

'DL明細項目
Const P_CON_DL_HAISOU                           = 0     '配送ﾊﾟﾀｰﾝｺｰﾄﾞ
Const P_CON_DL_HONBU_HAISOU                     = 1     '本部配送ﾊﾟﾀｰﾝｺｰﾄﾞ
Const P_CON_DL_BIKOU1                           = 2     '備考
Const P_CON_DL_BIKOU2                           = 3     '備考2
Const P_CON_DL_BIKOU3                           = 4     '備考3
Const P_CON_DL_GYOSHA_BIKOU1                    = 5     '業者備考
Const P_CON_DL_GYOSHA_BIKOU2                    = 6     '業者備考2
Const P_CON_DL_GYOSHA_BIKOU3                    = 7     '業者備考3
Const P_CON_DL_START                            = 8     '実際に表示するデータの開始位置

'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材用
Const P_CON_JIKONITIJI      = 0		'実行日時
Const P_CON_KIGYOCD         = 1		'企業CD
Const P_CON_USERID          = 2		'ﾕｰｻﾞID
Const P_CON_SYORISTATUS     = 3		'処理ｽﾃｰﾀｽ
Const P_CON_TAISYO_KENSU    = 4	    '対象件数
Const P_CON_SYORI_KENSU     = 5	    '処理件数
Const P_CON_ERR_KENSU       = 6	    'ｴﾗｰ件数
Const P_CON_FILENM          = 7		'送信ﾌｧｲﾙ名
Const P_CON_BACKUP_FILENM   = 8		'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名
Const P_CON_ERR_FILENM      = 9		'ｴﾗｰﾌｧｲﾙ名
Const P_CON_SYORIID         = 10	'処理ID

'画面スタート区分
Dim aplngRequest_StartMode
Const P_CON_START_MODE_NORMAL           = 1     '通常
Const P_CON_START_MODE_SENNI_TMFK00     = 2     '画面遷移(tmfk00からの遷移時)
Const P_CON_START_MODE_SENNI_TMFK20     = 3     '画面遷移(tmfk20からの遷移時) 
	
'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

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
