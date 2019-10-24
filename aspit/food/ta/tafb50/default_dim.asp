<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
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
Dim aplngKessanMonth            '決算月
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日
Dim apUriageShokiDate           '売上初期日付


'【検索画面用】
Dim apstrDateType               '指定日時の形式
Dim apstrDateKikan              '指定日時の期間
Dim apstrTenpoDispNo            '選択店舗表示順
Dim apPageMoveTenpoDispNo       '選択店舗表示順
Dim apstrSelectKigyoCD          '選択企業コード
Dim apArrSelTenpo               '選択店舗情報
Dim apstrTantoushaCodeFrom      'コード(From)
Dim apstrTantoushaCodeTo        'コード(To)
Dim apstrTantoushaCode          'コード(複数)
Dim aplngTantoushaCodeMethod    'コード(指定条件)
Dim apstrTantoushaName          '名称
Dim apdateUpdateDateFrom        '更新日付(From)
Dim apdateUpdateDateTo          '更新日付(To)
Dim apPageMoveDateFrom          'ページ移動時更新日付(From)
Dim apPageMoveDateToYear        'ページ移動時更新年(To)
Dim apPageMoveDateToMonth       'ページ移動時更新月(To)
Dim apchkKbn_Before_Kaikei      '選択取消区分 会計前一括取消
Dim apchkKbn_After_Kaikei       '選択取消区分 会計後一括取消
Dim apchkKbn_Handy_Menu         '選択取消区分 ﾊﾝﾃﾞｨﾒﾆｭｰ取消
Dim apchkKbn_POS_Menu           '選択取消区分 POSﾒﾆｭｰ取消
Dim aplngDisplayCount           '表示件数
Dim aplngDispOrder              '表示順
Dim aplngReason                 '理由
Dim apblnIsError                'エラー区分
Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim aplngCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap            'Ajax引き渡し用
Dim apPageMoveUtil              '
         

Dim apArrSearchJouken          '画面遷移時検索条件保持用配列
                           

%>
