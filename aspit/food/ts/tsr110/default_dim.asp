<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'*                Rev 24.8.27 V2A9-991 食材別推移表のCSV出力対応 by 高柳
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

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim aplngFcMode

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle

'【エラーコード】
Dim aplngErrorCode
    aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim apdateShiireDateFrom        '仕入日(From)
Dim apdateShiireDateTo          '仕入日(To)
Dim aplngSyutsuryokuTanni       '出力単位
Dim aplngMeisaiTanni            '明細単位
Dim aplngChikuKei               '地区計
Dim aplngSouGoukei              '総合計
Dim apblnJisseki_Kingaku        '実績種別_金額
Dim apblnJisseki_Suryo          '実績種別_数量
Dim apblnJisseki_HeikinTanka    '実績種別_平均単価
Dim aplngKigyoCode              '企業CD
Dim apstrKigyoName              '企業名称
Dim aplngShiiresakiCode         '仕入先CD
Dim apstrShiiresakiName         '仕入先名称
Dim apstrTenpoCodeCsv           '店舗CD
Dim apstrDaiBunruiCodeCsv       '大分類CD
Dim apstrDaiBunruiNameCsv       '大分類名称
Dim apstrShokuzaiCodeFrom       '食材コード(From)
Dim apstrShokuzaiCodeTo         '食材コード(To)
Dim apstrShokuzaiCode           '食材コード(複数)
Dim aplngShokuzaiCodeMethod     '食材コード(指定条件)
Dim apstrShokuzaiName           '食材名称
Dim aplngKouseihi               '構成比
Dim aplngHyojijun               '表示順
Dim apblnHyojiTanka_Flag        '表示単価表示フラグ
Dim apblnHyojiTanka_Honbu       '表示単価_本部単価
Dim apblnHyojiTanka_Tenpo       '表示単価_店舗単価

Dim aplngDisplayCount           '表示件数
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim aplngDataCount              'データ件数
Dim apTenpoListMeisaiDBResult   '明細上部店舗セレクト用のDBResult
Dim apBumonListMeisaiDBResult   '明細上部部門セレクト用のDBResult
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim apHyojiTankaDBResult        '表示単価用のDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove

Dim aplngMonthCnt               '検索画面で指定された仕入日範囲の月数

Dim apblnIsBumonExist          '部門が存在するかどうかの判定ﾌﾗｸﾞ
Dim apblnIsSvrExist            'Svrがテーブルに存在するかどうかの判定ﾌﾗｸﾞ
Dim aplngWorkRegistFirst_Jisseki '実績からワークへ登録されたタイミングを区分値で保持

Dim apstrMeisaiSelect_TenpoKeyCode   '明細上部の店舗セレクトのKey値(企業CD(8ｹﾀ)+地区CD(5ｹﾀ)+店舗CD(5ｹﾀ))
Dim apstrMeisaiSelect_BumonCode      '明細上部の部門セレクトの値

Dim aplngMeisaiKingakuSum()               '明細テーブルフッター部分の金額合計変数(月01～月12)
Dim aplngMeisaiHonbuKingakuSum()          '明細テーブルフッター部分の本部金額合計変数(月01～月12)
Dim aplngMeisaiTenpoKingakuSum()          '明細テーブルフッター部分の店舗金額合計変数(月01～月12)
Dim aplngMeisaiKingakuSum_Soukei          '明細テーブルフッター部分の金額合計変数(横計分の縦計)
Dim aplngMeisaiHonbuKingakuSum_Soukei     '明細テーブルフッター部分の本部金額合計変数(横計分の縦計)
Dim aplngMeisaiTenpoKingakuSum_Soukei     '明細テーブルフッター部分の店舗金額合計変数(横計分の縦計)
Dim aplngMeisaiKingakuSum_Kouseihi        '明細テーブルフッター部分の金額合計変数(構成比計)
Dim aplngMeisaiHonbuKingakuSum_Kouseihi   '明細テーブルフッター部分の本部金額合計変数(構成比計)
Dim aplngMeisaiTenpoKingakuSum_Kouseihi   '明細テーブルフッター部分の店舗金額合計変数(構成比計)

'【帳票出力用】
Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName                'PDFファイル名

Dim aplngFormatPage               'ページ番号フォーマット
Dim aplngFormatDate               '出力日付フォーマット
Dim aplngFormatTime               '出力時間フォーマット

%>
