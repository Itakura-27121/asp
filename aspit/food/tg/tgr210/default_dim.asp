<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  グローバル変数のデバッグモードフラグに反映
    agblnDebugMode = apblnConst_DebugMode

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


'【検索画面用】
Dim apintDisplayCount           '表示件数
Dim apintResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrExeKickDateTime        'バッチ実行日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim aplngMeisaiSelListCnt       '明細部 企業or店舗セレクトリスト件数
Dim aparrMeisaiSelListTbl()     '明細部 企業or店舗セレクトリスト配列
Dim aplngMeisaiBumonSelListCnt   '明細部 部門セレクトリスト件数
Dim aparrMeisaiBumonSelListTbl() '明細部 部門セレクトリスト配列
Dim aplngRecordCnt              '表示レコード件数
Dim aparrRecordTbl()            '表示レコード配列
Dim apintCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap

Dim apstrSelTanaoroshiDate              '棚卸実施日(日付セレクト)
Dim apstrdateTanaoroshiDate             '棚卸実施日(日付指定)
Dim apintHyojijun                       '表示順
Dim apintShuturyokuTanni                '出力単位
Dim apstrShuturyokuTanniMeisho          '出力単位(名称)
Dim aplngKigyoCd                        '企業CD
Dim apintTenpoCd                        '店舗CD
Dim apintBumonCd                        '部門CD
Dim apstrHacchuBunrui                   '発注分類CD
Dim apstrHacchuBunrui_tenpo             '発注分類CD(店舗)
Dim apstrHacchuBunrui_gyotai            '発注分類CD(業態)
Dim apintHacchuBunrui_NotIncludedFlg    '発注分類CD(「いずれの発注分類にも含まれない食材」の項目が選択されているかの判断ﾌﾗｸﾞ)
Dim apintDaiBunrui                      '食材大分類CD
Dim apintChuBunrui                      '食材中分類CD
Dim apintJittanaHyojiKubun              '実棚表示区分
Dim apintJittanaMinyuryokuHyojiKubun    '実棚未入力表示区分

Dim apintBumonListExistFlg                   '部門リスト存在ﾌﾗｸﾞ
Dim apintJittanaMinyuryokuHyojiControlFlg    '実棚未入力制御ﾌﾗｸﾞ(from M_在庫ｺﾝﾄﾛｰﾙ)
Dim apintHacchuBunruiBumonRendoFlg           '発注分類表示制御使用ﾌﾗｸﾞ_部門(from M_発注ｺﾝﾄﾛｰﾙ)
Dim apintShokuzaiFukusuHacchuBunruiExistFlg  '同じ食材が複数の発注分類に含まれているかどうかのﾌﾗｸﾞ
Dim apintBunruiBetuTanaoroshiKubun           '表示対象店舗企業のM_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分

Dim aplngMeisaiSelCd				'明細部の絞り込みセレクトのCD(企業CD,店舗CD,部門CD)

Dim aplngZaikoControlCnt              '表示レコード件数(M_在庫ｺﾝﾄﾛｰﾙ)
Dim aparrZaikoControlTbl()            '表示レコード配列(M_在庫ｺﾝﾄﾛｰﾙ)

Dim apstrZaikoShimeYMDfrom            '在庫締め年月日From
Dim apstrZaikoShimeYMDfrom_Next2      '在庫締め年月日From+2ヶ月目の終了日

Dim aplngTanaOroshiJisshibiListCnt              '表示レコード件数(棚卸実施日(from G_棚卸F))
Dim aparrTanaOroshiJisshibiListTbl()            '表示レコード配列(棚卸実施日(from G_棚卸F))

'【帳票出力用】
Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                '"tgr210_1":棚卸一覧(表示順:食材ｺｰﾄﾞ・発注分類順)、"tgr210_2":棚卸一覧(表示順:大分類/中分類順)
Dim apstrPdfName                'PDFファイル名

%>
