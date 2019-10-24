<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.10.4 新規作成 by森川
'*  更新履歴    : Rev 14.6.6  項目説明追加 by 原田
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
Const P_CON_TITLE_BROWSER = "発注分類マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13003
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("HacchuBunruiTanni", 1)
Call apDescriptionIdList.Add("HacchuBunruiTanni_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiCD", 1)
Call apDescriptionIdList.Add("HacchuBunruiCD_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiNM", 1)
Call apDescriptionIdList.Add("HacchuBunruiNM_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiShiyouKikan", 1)
Call apDescriptionIdList.Add("HacchuBunruiStartDay", 1)
Call apDescriptionIdList.Add("HacchuBunruiStartDay_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiEndDay", 1)
Call apDescriptionIdList.Add("HacchuBunruiEndDay_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiGyomuKbn", 1)
Call apDescriptionIdList.Add("HacchuBunruiGyomuKbn_Layer", 1)
Call apDescriptionIdList.Add("OBCtrl_Shiire", 1)
Call apDescriptionIdList.Add("OBCtrl_Shiire_Layer", 1)
Call apDescriptionIdList.Add("OBCtrl_Tenpo", 1)
Call apDescriptionIdList.Add("OBCtrl_Tenpo_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiDispCtrl_Shiire_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiDispCtrl_Bumon_Layer", 1)
Call apDescriptionIdList.Add("HacchuBunruiDispCtrl_Shiire", 1)
Call apDescriptionIdList.Add("HacchuBunruiDispCtrl_Bumon", 1)
Call apDescriptionIdList.Add("HacchuBunruiDefault_Layer", 1)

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

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【ログオン店舗CD】
Dim apintLogonTenpoCd
apintLogonTenpoCd = cfTryCInt(Trim(Session("wk_BrcCd")),0)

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
'初期表示画面
Const P_CON_SHORI_MODE_MEISAI	         = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_TOUROKU_COPY 	 = 2	'複写登録画面表示


'複写登録画面
Const P_CON_COPYTOUROKU_KENSAKU			= 0		'検索処理
Const P_CON_COPYTOUROKU_CHECK			= 1		'データチェック処理（ワーク更新前）
Const P_CON_COPYTOUROKU_KAKUNIN			= 2		'確認ボタン押下後
Const P_CON_COPYTOUROKU_TOUROKU         = 3     '更新ボタン押下後

'登録レイヤー
Const P_CON_TOUROKU_LAYER_OPEN_MODE_SHINKI    = 0     '初期表示（新規用）
Const P_CON_TOUROKU_LAYER_OPEN_MODE_KOUSHIN   = 1     '初期表示（更新用）
Const P_CON_TOUROKU_LAYER_INSERT_MODE         = 2     '新規登録処理
Const P_CON_TOUROKU_LAYER_UPDATE_MODE         = 3     '更新処理
Const P_CON_TOUROKU_LAYER_DELETE_MODE         = 4     '削除処理

'設定レイヤー
Const P_CON_SETTEI_LAYER_OPEN_MODE      = 0      '初期表示
Const P_CON_SETTEI_LAYER_KENSAKU_MODE   = 1      '検索モード
Const P_CON_SETTEI_LAYER_TEMPSAVE_MODE  = 2      '一時保存モード

'複写登録時・設定レイヤー(OBメンテナンス仕入先)
Const P_CON_COPY_LAYER_SOURCE_DATA  = 0     '複写元情報表示
Const P_CON_COPY_LAYER_COMPARE_DATA = 1     '複写元・複写先比較表示

'【エラーコード】
Const P_CON_ERR_CODE_SUCCESS          = 0	        	'エラーなし
Const P_CON_ERR_CODE_KIGYO_NONE       = 1	        	'「企業マスタが登録されていません。」
Const P_CON_ERR_CODE_TENPO_NONE       = 2	        	'「店舗マスタが登録されていません。」
Const P_CON_ERR_CODE_GYOTAI_NONE      = 3	            '「業態マスタが登録されていません。」
Const P_CON_ERR_CODE_KESSAN_FAILED    = 4	    	    '「企業マスタより決算月・決算日を取得できませんでした。」
Const P_CON_ERR_CODE_ERROR_ELSE       = 99	    	    '「処理がタイムアウトになりました。<br>時間をおいて再度実行してください。」

'【区分値】
'検索実行結果
Const P_CON_MEISAI_KENSAKU_SUCCESS      = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE         = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR        = 3	'処理エラー

'複写登録実行結果
Const P_CON_COPY_PROC_SUCCESS      = 1	'処理成功
Const P_CON_COPY_PROC_DATANONE     = 2	'データ無し
Const P_CON_COPY_PROC_ERROR        = 3	'処理エラー
Const P_CON_COPY_PROC_REGISTERED   = 4	'データ重複エラー（複写登録時）
Const P_CON_COPY_PROC_NOSELECT	   = 5	'複写対象無しエラー

'レイヤー・実行結果
Const P_CON_LAYER_PROC_DISPLAY      = 1  '初期表示・成功
Const P_CON_LAYER_PROC_TOUROKU      = 2  '新規登録・成功
Const P_CON_LAYER_PROC_KENSAKU      = 3  '検索・成功
Const P_CON_LAYER_PROC_NONE         = 4	 'データ無し
Const P_CON_LAYER_PROC_REGISTERED   = 5  '新規登録・データ重複エラー
Const P_CON_LAYER_PROC_DELETED      = 6  '更新削除・対象無しエラー
Const P_CON_LAYER_PROC_ERROR        = 7	 '処理エラー

'設定レイヤー・表示モード
Const P_CON_SETTEI_LAYER_DISP_SHIIRE   = 0 '仕入先別表示制御
Const P_CON_SETTEI_LAYER_DISP_BUMON    = 1 '部門別表示制御
Const P_CON_SETTEI_LAYER_OBCTRL_SHIIRE = 2 'オーダーブックメンテナンス権限設定

'使用業務区分
Const P_CON_GYOMU_ZAIKO_HACCHU = 0  '在庫・発注で使用
Const P_CON_GYOMU_HACCHU_ONLY  = 1  '発注でのみ使用
Const P_CON_GYOMU_ZAIKO_ONLY   = 2  '在庫でのみ使用

'コード指定ラジオボックスの値
Const P_CON_INPUT_SHITEI_VALUE      = 0     '値指定
Const P_CON_INPUT_SHITEI_MULTI      = 1     '複数指定
Const P_CON_INPUT_SHITEI_FRONTMATCH = 2     '前方一致
Const P_CON_INPUT_SHITEI_RANGE      = 3     '範囲指定

'M_発注分類制御_仕入先.OB制御区分
Const P_CON_OBCONTROL_SHIIRE_UNLIMITED      = 0     '制限なし
Const P_CON_OBCONTROL_SHIIRE_ADD_ONLY       = 1     '追加のみ可
Const P_CON_OBCONTROL_SHIIRE_UNAVAIRABLE    = 2     '全て不可

'M_発注分類制御_仕入先.優先順位権限区分
Const P_CON_OBPRIORITY_DISABLED  = 0    '不可
Const P_CON_OBPRIORITY_ENABLED   = 1    '可

'オーダーブックメンテナンス権限設定(店舗)
Const P_CON_OB_TENPO_ADD_DELETE       = 0     '追加・削除可（※登録時はデータ無し）
Const P_CON_OB_TENPO_DELETE_ONLY      = 1     '削除のみ可
Const P_CON_OB_TENPO_UNAVAILABLE      = 2     '全て不可

'ワーク作成フラグ
Const P_CON_WK_NOT_CREATE = 0    'ワークテーブルを作成しない
Const P_CON_WK_CREATE     = 1    'ワークテーブルを作成する

'設定データ有無フラグ
Const P_CON_SETTEI_NONE  = 0    '設定無し
Const P_CON_SETTEI_EXIST = 1    '設定有り

'ワークテーブルデータ存在フラグ
Const P_CON_WK_DATA_NONE  = 0    'データ無し
Const P_CON_WK_DATA_EXIST = 1    'データ有り

'M_企業仕入先.OBﾒﾝﾃ区分
Const P_CON_OBMAINTENANCE_DISABLED  = 0     'ﾒﾝﾃ不可
Const P_CON_OBMAINTENANCE_ENABLED   = 1     'ﾒﾝﾃ可
Const P_CON_OBMAINTENANCE_LIMITED   = 2     '特定分類のみ可

'複写登録時・登録状況
Const P_CON_COPYTOUROKU_SHINKI    = 0       '新規登録
Const P_CON_COPYTOUROKU_KOUSHIN   = 1       '既存の発注分類に上書き

'設定レイヤー・チェックボックス
Const P_CON_SETTEI_CHECKBOX_DISPLAY = 1
Const P_CON_SETTEI_CHECKBOX_DEFAULT = 2

'【「選択無し」の値】
Const P_CON_NO_SELECT = 99999			'コードの最大値(4桁＋1桁)

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5
'コード検索複数指定可能件数
Const P_CON_MAX_CODE_MULTIPLE = 1000

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100


'【クッキー保存値】
'発注分類設定単位
Const P_CON_HB_TANNI_GYOTAI = 0      '業態
Const P_CON_HB_TANNI_TENPO  = 1      '店舗

'【L_ログ用】
Const P_CON_INS_UPD_DEL = 1						'登録・更新・削除

'【複写登録結果】
Const P_CON_COPY_TOUROKU_CANCEL =  "0"     '複写中止時
Const P_CON_COPY_TOUROKU_SUCCESS = "1"     '複写完了時

%>
