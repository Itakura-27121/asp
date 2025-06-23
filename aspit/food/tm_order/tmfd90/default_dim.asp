<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 適格請求書発行事業者登録番号、代表消費税率区分、消費税率区分追加 by田原
'*              : Rev 23.4.20   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.02.21  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************

'【デバッグモードフラグ】※food/common/const.aspで定義
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
agblnDebugMode = False
'agblnDebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ログ出力用名称】※food/common/const.aspで定義
'Ajax呼出時は適切に受け渡すこと
'Dim agstrLogName

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle

'【結果コード】
Dim aplngResultCode
    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【標準定義変数（テンプレートで使用など）】
'・テンプレート内
Dim apRequestDataMap            'パラメータリスト取得用
Dim apPageMoveUtil              'プログラム間画面遷移用
'・セレクト・レイヤ向け
Dim apstrKitenDay               '基点日
'・Ajax処理で頻出
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim apstrSourceId               'イベント起動元ID


'【取引情報明細検索画面用】
Dim aplngDisplayCount           '表示件数
Dim apstrKigyoCodeFrom          'コード(From)
Dim apstrKigyoCodeTo            'コード(To)
Dim aplngKigyoCodeShiteiMethod  'コード(指定条件)
Dim apstrKigyoName              '企業名称
Dim aplngKigyoNameShiteiMethod  '企業名称(指定条件)
Dim aplngSettingMethod          '設定有無
Dim apblnPrecedence             '設定済を優先とする

Dim aplngDataCount              'データ件数
Dim aplngPageHoukou             'ページ方向
Dim aplngRcdNumber              '検索開始レコード位置
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngCurrentPage            '現在ページ

'【基本設定画面用】
Dim apstrShiireName
Dim apstrShiireRyakusho
Dim apstrShiireZipCode
Dim apstrShiireAddress1
Dim apstrShiireAddress2
Dim apstrShiireTel
Dim apstrShiireFax
Dim aplngShiireBankCode
Dim aplngShiireBankBranchCode
Dim aplngShiireYokinType
Dim apstrShiireKouzaNumber
Dim apstrShiireKouzaName
Dim apstrSeikyusyoHakkouZigyosyaNo
Dim apintDaihyoTaxRateKubun
Dim aplngZigyosyaKubun 
Dim aplngTaxSanteiKubun
Dim apstrDateZigyosyaNo
Dim aplngZigyosyaKubunNew 
Dim aplngTaxSanteiKubunNew
Dim apstrDateZigyosyaStart

Dim apstrTekikakuSeikyuStartDate

'【営業所情報明細検索画面用】
Dim apstrEigyoshoCodeFrom
Dim apstrEigyoshoCodeTo
Dim apstrEigyoshoName
Dim apstrLayerName
Dim aplngSelectedKigyoCode

'【自社管理コード明細検索画面用】
Dim aplngTenpoCode
Dim aplngBumonCode
'Dim aplngSelectedKigyoCode このレイヤでも使用
Dim apJishaKanriMeisaiDBResult

'【取引情報更新用】
Dim aplngExistsSelectedKigyoSetting ' 取引設定ﾏｽﾀの有無（画面）
Dim aplngExistsSelectedKigyoRecord  ' 取引設定ﾏｽﾀの有無（トランザクション内）
Dim aplngKigyoExecuteMode           ' 取引設定ﾏｽﾀの処理モード

' 取引設定情報タブPOST値
Dim aplngKigyoJidoSyukkaKbn
Dim aplngKigyoOroshizaikoKbn
Dim aplngKigyoFtpDataKbn
Dim aplngKigyoHacchuCommentKbn
Dim aplngKigyoHacchuMailKbn
Dim aplngKigyoTsuikaHaisoKbn
Dim aplngKigyoNKaUseKbn
Dim aplngKigyoKigyoEigyoshoKbn
Dim aplngKigyoSyukkaDataAutoSyokuzaiCdKbn
Dim apintTaxRateKubun
Dim apintSetteiKengenKubun
Dim apintShimebi     		                '締日
Dim apintShiharaiSite		                '支払いサイト
Dim apintShiharaibi  		                '支払日
Dim apintShiharaiKubun		                '支払区分
Dim apintShiharaiHouhou		                '支払方法
Dim apintShohizeiKubun
Dim apintShohizeiKeisanKubun
Dim apstrSeikyuSystemSyutsuryokuKubun
Dim apintShohizeiHasuShoriKubun
Dim apintJishaKanriCodeUseKubun
Dim aplngInvoiceRegistrationNumberOutputKubun
Dim apintSetteiKengenKubun_BeforeChange
Dim apstrKigyoName_mail

' 請求先情報タブPOST値
Dim aplngKigyoSakiNameDisplayKbn
Dim apstrKigyoSakiName
Dim aplngKigyoSakiAddressDisplayKbn
Dim apstrKigyoSakiZipCode
Dim apstrKigyoSakiAddress1
Dim apstrKigyoSakiAddress2
Dim aplngKigyoSakiFcKbn

' 請求元情報タブPOST値
Dim aplngKigyoMotoNameDisplayKbn
Dim apstrKigyoMotoName
Dim aplngKigyoMotoAddressDisplayKbn
Dim apstrKigyoMotoZipCode
Dim apstrKigyoMotoAddress1
Dim apstrKigyoMotoAddress2
Dim apstrKigyoMotoTel
Dim apstrKigyoMotoFax
Dim aplngKigyoMotoFurikomiDisplayKbn
Dim aplngKigyoMotoBankCd
Dim aplngKigyoMotoBankBranchCd
Dim aplngKigyoMotoYokinType
Dim apstrKigyoMotoBankAccountNumber
Dim apstrKigyoMotoBankAccountName
Dim aplngKigyoMotoEigyoshoOutputKbn

' 表示制御ﾌﾗｸﾞPOST値
Dim apbolKigyoSakiNameUpdateFlg
Dim apbolKigyoSakiAddressUpdateFlg
Dim apbolKigyoMotoNameUpdateFlg
Dim apbolKigyoMotoAddressUpdateFlg
Dim apbolKigyoMotoBankUpdateFlg

'【営業所情報設定更新用】
Dim apblnEigyoshoInfoTempUpdateFlg

'【営業所設定更新用】
Dim apblnEigyoshoTempUpdateFlg
Dim aplngEigyoshoCheckAll

'【自社管理コード設定更新用】
Dim apblnJishaKanriCodeTempUpdateFlg

'【帳票出力用】
Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName                'PDFファイル名

'【店舗単価使用区分取得(Ｎ価使用区分 非活性用)】
Dim apblnTenpogotoTankaUseKubunFlg
'【M_FTP企業管理_新の存在可否(店舗毎単価使用区分表示用)】
Dim apblnFTPKigyoKanriNewFlg

'【M_請求発行個別設定取得用】
Dim aplngSeikyu_Setting         '取得レコード件数(請求発行個別設定)
Dim aparrSeikyu_Setting()       '請求DB取得値保存用配列(請求発行個別設定)

'【M_仕入先営業所取得用】
Dim aparrShiiresakiEigyousyo_Setting     'M_仕入先営業所のカウント数保存用
    
'【FCｵｰﾅｰ企業の有無取得用】
Dim apblnExistsFcOwner           'FCｵｰﾅｰ企業の有無

'【自社管理コード使用設定存在チェック用】
Dim apblnExistJishaKanriCodeUseKbn  '自社管理コードを使用する設定の存在チェック用

'【自社管理コードダウンロード用】
Dim apintJishaKanriCodeRecordCount  '自社管理コードの設定レコード数
Dim apMeisaiDBResult_JishaKanriCode '自社管理コードダウンロード用のDBResult
Dim aplngCSVDownloadResultCode      'CSVダウンロードの終了値

Dim apCsvHeaderNameList(4)
apCsvHeaderNameList(0) = "仕入先CD"
apCsvHeaderNameList(1) = "企業CD"
apCsvHeaderNameList(2) = "店舗CD"
apCsvHeaderNameList(3) = "部門CD"
apCsvHeaderNameList(4) = "自社管理CD"

%>
