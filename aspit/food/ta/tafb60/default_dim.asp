<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 17.5.10 No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'               : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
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
Dim apstrKitenDay                     '基点日
Dim aplngKessanDay                    '決算日
Dim aplngGatsudoFlg                   '月度ﾌﾗｸﾞ
Dim apstrGatsudo                      '月度
Dim apstrEndDay                       '月度終了日

'【検索画面用】
Dim apdateUriagebi                    '売上日
Dim aplngDisplayCount                 '表示件数
Dim aplngTenpo                        '店舗インデックス
Dim apblnIsError                      'エラー区分
Dim aplngResultCode                   '結果コード
Dim apstrWorkCreateDate               'ワーク作成日時
Dim aplngDataCount                    'データ件数
Dim aplngTmpCount                     '店舗カウント
Dim apMeisaiDBResult                  '明細表示用のDBResult
Dim aplngCurrentPage                  '現在ページ
Dim aplngPageHoukou                   'ページ方向
Dim apstrSourceId                     'イベント起動元ID
Dim apRequestDataMap                  'データマップ
Dim apPageMoveUtil
Dim aplngHyojijun                     '表示順
Dim aplngKigyoSelector                '選択企業CD
Dim apstrGyotaiSelectorCsv            '選択業態CDリストCSV
Dim apstrTenpoSelectorCsv             '選択店舗CDリストCSV
Dim aplngShuturyoku                   '出力内容
Dim aplngSokuhouHibetuFlg             '速報日別存在ﾌﾗｸﾞ
Dim aplngHyojijouken                  '表示条件
Dim aplngTaishoujouken                '対象条件
Dim aplngShuturyokujun                '出力順(時間別)
Dim aplngShuturyokujun_ABC            '出力順(ﾒﾆｭｰ別)
Dim apblnFlgUriKihonDiff_jikanbetu    '売上基本マスタの相違フラグ(True:相違あり False:相違なし)
Dim apblnFlgUriKihonDiff_menubetu     '売上基本マスタの相違フラグ(True:相違あり False:相違なし)
Dim apMeisaiDBResult_gyotaiCD
Dim apMeisaiDBResult_checkUriageKihon
Dim aplngTorikeshiKoumokuHhyoji       '取消項目表示
Dim aplngKigyoCD                      '企業CD
Dim apintTenpoCD                      '店舗CD
Dim apintExeKickFlg                   '取込処理起動フラグ
Dim apMeisaiDBResult_ResetDate
Dim apstrTorikomiExePath              '取込処理EXEのパス

'【帳票出力用】
Dim bHeaderAdded                      'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType                      '"sample_1":縦の帳票、"sample_2":横の帳票
Dim apstrPdfName                      'PDFファイル名
Dim apstrReducedTaxRateStartDate      '軽減税率開始日
%>
