<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27  No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 23.4.17 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 23.10.27 V2A9-963 企業仕入先マスタにて項目が増え適格事業者番号が出力できない by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle

'【エラーコード】
Dim apintErrorCode
    apintErrorCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim apintDefault_ShoriMode
    apintDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim apintKessanDay              '決算日
Dim apintGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日
Dim apstrBumonKitenDay          '部門基点日


'【検索画面用】
Dim apintDisplayCount           '表示件数
Dim apstrShiiresakiCodeFrom        '仕入先コード(From)
Dim apstrShiiresakiCodeTo          '仕入先コード(To)
Dim apintShiiresakiCodeMethod      '仕入先コード
Dim apstrJishaShiiresakiCodeFrom   '自社仕入先コード(From)
Dim apstrJishaShiiresakiCodeTo     '自社仕入先コード(To)
Dim apintJishaShiiresakiCodeMethod '自社仕入先コード
Dim apstrShiiresakiName            '仕入先名称
Dim apintShiiresakiNameMethod      '仕入先名称
Dim apintSettingMethod             '設定有無
Dim apintHyojijunMethod            '表示順
Dim apblnPrecedence                '設定済を優先とする

'【企業仕入先設定レイヤ表示用】
Dim aplngShiiresakiCode          '仕入先コード
Dim apintKigyoShiiresakiExistFlg '企業仕入先存在ﾌﾗｸﾞ
Dim aplngRecordCnt_Setting       '表示レコード件数(企業仕入先設定)
Dim aparrRecordTbl_Setting()     '表示レコード配列(企業仕入先設定)
Dim apDBResult_ShoninRoute       '表示レコードオブジェクト(食材承認ルート)
Dim aplngDefault_ShoninRouteCode '食材承認ルートセレクトの初期値

Dim apblnCenterFeeKigyo         'ﾛｸﾞｲﾝ企業がｾﾝﾀｰﾌｨｰ企業かどうかを判別

'【M_請求発行個別設定取得用】
Dim aplngSeikyu_Setting         '取得レコード件数(請求発行個別設定)
Dim aparrSeikyu_Setting()       '請求DB取得値保存用配列(請求発行個別設定)

'【M_仕入先営業所取得用】
Dim aparrShiiresakiEigyousyo_Setting     'M_仕入先営業所のカウント数保存用

'【FCｵｰﾅｰ企業の有無取得用】
Dim apblnExistsFcOwner           'FCｵｰﾅｰ企業の有無

'【企業仕入先設定レイヤの「承認ルート一括更新」処理用】
Dim aplngShoninRouteCode         '食材承認ルートCD

'【企業仕入先設定レイヤから立ち上がる食材レイヤ用】
Dim apintSetUpKubun             '食材レイヤの起動元の種別
Dim aplngShokuzaiCnt            '食材リスト件数
Dim aparrShokuzaiTbl()          '食材リスト配列

'【店舗毎単価使用区分 表示用】
Dim apblnTenpogotoTankaUseKubunFlg
'【店舗毎単価使用区分 非活性用】
Dim apblnTorihikiSetteiNkaUseKubunFlg

'【企業仕入先設定レイヤ登録用】
Dim apstrShiiresakiRyakuName	            '仕入先略称
Dim apstrJishaShiiresakCode	                '自社仕入先コード
Dim apintShimebi     		                '締め日
Dim apintShiharaiSite		                '支払いサイト
Dim apintShiharaibi  		                '支払日
Dim apintShiharaiKubun		                '支払いのラジオボタン
Dim apintShiharaiHouhou		                '支払い方法
Dim apintGokeiHasuKetasu		            '合計端数桁数
Dim apintGokeiHasuShoriKubun	            '合計端数処理区分
Dim apintShohizeiKubun		                '消費税区分
Dim aplngDaihyoTaxKubun                     '代表消費税区分
Dim apblnDaihyoTaxKubunUpdateFlg            '代表消費税区分ラジオボタン存在フラグ(ラベル表示であれば更新しない)
Dim apintSetteiKengenKubun                  '特定項目設定権限区分
Dim apintShohizeiKeisanKubun	            '消費税計算区分
Dim apstrSeikyuSystemSyutsuryokuKubun       '請求システム出力区分
Dim apintShohizeiHasuKetasu	                '消費税端数桁数
Dim apintShohizeiHasuShoriKubun	            '消費税端数処理区分
Dim apstrTaxKeisanHouhouKirikaeGatsudo      '消費税計算方法切替月度
Dim aplngTaxKeisanHouhouKubun	            '消費税計算方法区分
Dim apintHacchuKubun                        '発注区分
Dim apintShiiresakiHacchuKubun              '仕入先発注区分
Dim apintShiharaiTuuchishoMeisaiKubun	    '支払通知書明細区分
Dim apintDenpyoControlKubun	                '伝票制御区分
Dim apintSoubahinUseKubun		            '相場品使用区分
Dim apintGyoshaInin			                '業者委任
Dim apintKaikakeshimeShoninKubun	        '買掛締承認区分
Dim apintShokuzaiJidoShoninKubun	        '食材自動承認区分
Dim apintMasterTankaJidoHaneiKubun	        'マスタ単価自動反映区分
Dim apintMasterTenpoShiireTankaSetteiKubun	'マスタ店舗仕入単価設定区分
Dim aplngTenpogotoTankaUseKubun	            '店舗毎単価使用区分
Dim apintOBmaintKubun			            'OBﾒﾝﾃ区分
Dim apintShoninNijukaUseFlg	                '承認２重化仕様ﾌﾗｸﾞ
Dim apintChoseiDenpyoOutputTenpo	        '調整伝票出力店舗表示順
Dim aplngTenpoCode_ChoseiDenpyo	            '調整伝票出力店舗コード
Dim apintChoseiDenpyoOutputBumon	        '調整伝票出力部門
Dim apintChoseiDenpyoOutputKamoku	        '調整伝票出力科目
Dim apintHacchuMishiyoKubun                 '発注未使用区分
Dim apintTenpoTankaKyoseiKubun              '店舗単価強制自動反映区分
Dim apintDenpyoTankaControlKubun	        '伝票単価制御区分
Dim apintShokuzaiJidoKirikaeKubun	        '食材自動り替え区分
Dim apintShokuchiToriatukaiKubun			'諸口置換
Dim apstrShokuzaiCode_Shokuchi              '諸口置換企業食材
Dim aplngShiiresakiUseShokuzaiSettingKubun	'仕入先使用食材設定可否区分
Dim aplngShokuzaiShoninRouteUseKubun        '食材承認ルート使用有無区分
Dim aplngInvoiceRegistrationNumberOutputKubun   '適格請求書発行事業者登録番号出力区分
Dim apstrInvoice_ShiiresakiRegistrationNumber   '企業発行適格請求書 仕入先登録番号
Dim apblnDisplay_Invoice_ShiiresakiRegistrationNumber   '企業発行適格請求書 仕入先登録番号 テキストボックス表示フラグ(非表示項目であれば更新しない)
Dim aplngInvoice_ZigyosyaKubun              '企業発行適格請求書 事業者区分
Dim apblnDisplay_Invoice_ZigyosyaKubun      '企業発行適格請求書 事業者区分 セレクトボックス表示フラグ(非表示項目であれば更新しない)
Dim aplngInvoice_ShinZigyosyaKubun          '企業発行適格請求書 新事業者区分
Dim apblnDisplay_Invoice_ShinZigyosyaKubun  '企業発行適格請求書 新事業者区分 セレクトボックス表示フラグ(非表示項目であれば更新しない)
Dim aplngInvoice_TaxSanteiKubun             '企業発行適格請求書 税額算定区分
Dim apblnDisplay_Invoice_TaxSanteiKubun     '企業発行適格請求書 税額算定区分 ラジオボタン表示フラグ(非表示項目であれば更新しない)
Dim aplngInvoice_ShinTaxSanteiKubun         '企業発行適格請求書 新税額算定区分
Dim apblnDisplay_Invoice_ShinTaxSanteiKubun '企業発行適格請求書 新税額算定区分 ラジオボタン表示フラグ(非表示項目であれば更新しない)
Dim apstrInvoice_DateZigyosyaNo             '企業発行適格請求書 事業者登録番号出力適用日
Dim apblnDisplay_Invoice_DateZigyosyaNo     '企業発行適格請求書 事業者登録番号出力適用日 セレクトボックス表示フラグ(非表示項目であれば更新しない)
Dim apstrInvoice_DateShinZigyosyaKubun      '企業発行適格請求書 新事業者区分開始日
Dim apblnDisplay_Invoice_DateShinZigyosyaKubun '企業発行適格請求書 新事業者区分開始日 セレクトボックス表示フラグ(非表示項目であれば更新しない)
Dim apstrInvoice_Message                   '企業発行適格請求書 確認メッセージ
Dim aplngZenginFormatTesuryoKubun	       '全銀フォーマット手数料区分
Dim aplngRebateSettingsUseKubun	            '割戻設定使用区分
Dim aplngRebateKingakuTaxRateKubun          '割戻金額税率区分
Dim aplngRebateDenpyoCreateKubun            '割戻伝票作成区分
Dim aplngRebateDenpyoOutputKubun            '割戻伝票出力区分
Dim apstrShokuzaiCode_CenterFee_Normal      'ｾﾝﾀｰﾌｨｰ対象企業食材コード(標準税率)
Dim apstrShokuzaiCode_CenterFee_Keigen	    'ｾﾝﾀｰﾌｨｰ対象企業食材コード(軽減税率)
Dim apstrShokuzaiCode_CenterFee_Hikazei     'ｾﾝﾀｰﾌｨｰ対象企業食材コード(非課税)
Dim aplngTenpoCode_RebateDenpyo	            '割戻伝票出力店舗コード
Dim aplngTenpoIndex_RebateDenpyo	        '割戻伝票出力店舗表示順
Dim aplngBumonCode_RebateDenpyo	            'ｾﾝﾀｰﾌｨｰ対象部門コード
Dim aplngRebateCalculateTiming              '割戻計算タイミング
Dim aplngRebateTankaKetaSu                  '割戻単価桁数
Dim aplngRebateTankaHasuShori               '割戻単価端数処理
Dim aplngRebateKingakuCalculateTanni        '割戻金額計算単位
Dim aplngRebateKingakuHasuShori             '割戻金額端数処理
Dim aplngShiireDataUpLoadAutoSyukkaKubun	'仕入ﾃﾞｰﾀUL自動出荷区分
Dim apintNewDenpyoInsertKubun               '新規伝票登録制御区分
Dim apintZandakaKanri                       '残高管理
Dim apintKamokuHininKubun                   '科目違い伝票登録否認区分
Dim aplngKenpinControlKubun                 '検品制御区分
Dim apintSetteiKengenKubun_BeforeChange     '特定項目設定権限区分（変更確認用）

Dim apstrTekikakuSeikyuStartDate            '適格請求書開始日

Dim apintResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim aplngRecordCnt              '表示レコード件数
Dim aparrRecordTbl()            '表示レコード配列
Dim apintCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim apintPageMove

Dim apblnExistMaster_KigyoShiiresaki    'M_企業仕入先の存在ﾌﾗｸﾞ(新規登録か更新かの判断で必要)
Dim apblnExistMaster_CenterFee          'M_ｾﾝﾀｰﾌｨｰの存在ﾌﾗｸﾞ(新規登録か更新かの判断で必要)
Dim apblnExistMaster_RebateSettings     'M_割戻基本設定の存在ﾌﾗｸﾞ(新規登録か更新かの判断で必要)

Dim apHasuShoriKubunList(1, 2)          '端数処理セレクトボックス内リスト
    apHasuShoriKubunList(0, 0) = 0
    apHasuShoriKubunList(1, 0) = "切捨て"
    apHasuShoriKubunList(0, 1) = 1
    apHasuShoriKubunList(1, 1) = "四捨五入"
    apHasuShoriKubunList(0, 2) = 2
    apHasuShoriKubunList(1, 2) = "切上げ"

Dim apRebateKingakuCalcTanniList(1, 0)   '割戻金額計算単位セレクトボックス内リスト
    apRebateKingakuCalcTanniList(0, 0) = 0
    apRebateKingakuCalcTanniList(1, 0) = "伝票単位"
    '↓選択肢として考えているが、割戻機能側が未対応のため現時点ではコメントアウト
    'apRebateKingakuCalcTanniList(0, 1) = 1
    'apRebateKingakuCalcTanniList(1, 1) = "日単位"
    'apRebateKingakuCalcTanniList(0, 2) = 2
    'apRebateKingakuCalcTanniList(1, 2) = "期間"

%>
