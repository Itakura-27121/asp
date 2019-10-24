<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) ドキュメントモード：Edge対応 by 吉村
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************

'【デバッグモードフラグ】※food/common/const.aspで定義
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

'【インデックス】
Dim aplngIdx_Meisai             'ループインデックス

'【検索画面用】
Dim apintResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim aplngDataCount              'データ件数
Dim aplngRecordCnt              '表示レコード件数
Dim aparrRecordTbl()            '表示レコード配列
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim apintPageMove
Dim apblnSelectDispFlg          'セレクト表示フラグ(True:表示、False:非表示)
Dim apintDefaultTenpoIndex      '初期選択店舗インデックス
Dim apintDefaultChikuCd         '初期選択地区CD
Dim apintDefaultGyotaiCd        '初期選択業態CD
Dim apintCurrentPage            '現在ページ
Dim apintPopupMode              'ポップアップ

Dim apintSearchContent          '検索内容
Dim apintSearchCondition        '検索条件
Dim apintTaishoKikan            '対象期間(単日指定/範囲指定)
Dim apdateTaishoKikanFrom       '対象期間(From)
Dim apdateTaishoKikanTo         '対象期間(To)
Dim apintOutPutKbn              '出力区分
Dim apintTenpoIndex             '店舗コード
Dim apintChikuCd                '地区コード
Dim apintChikuSelect            '地区計選択
Dim apintGyotaiCd               '業態コード
Dim apintGyotaiSelect           '業態計選択
Dim apintCommentState           'コメント状態
Dim apblnIsShowContent          '表示内容
Dim apintCommentInput           'コメント入力

'【明細画面用(状況一覧)】
Dim aplngUriageRecordCnt        '売上日レコード件数
Dim aparrUriageRecordTbl()      '売上日レコード配列
Dim aplngTenpoRecordCnt         '店舗レコード件数
Dim aparrTenpoRecordTbl()       '店舗レコード配列
Dim apstrSelUriageDate          '選択売上日
Dim apintSelTenpoCd             '選択店舗CD
Dim apintSelChikuCd             '選択地区CD
Dim apintSelGyotaiCd            '選択業態CD
Dim apintCompKigyoCd            '企業CD比較用
Dim apintAllTenpo               '全ての店舗
Dim apintKensakuTenpo           '検索条件で指定された店舗
Dim apintKensakuChiku           '検索条件で指定された地区
Dim apintKensakuGyotai          '検索条件で指定された業態
'合計表示用
Dim aplngGokeiRecordCnt         '合計レコード件数
Dim aparrGokeiRecordTbl()       '合計レコード配列
Dim aplngGokeiIndex             '合計インデックス
'【明細画面用(実績項目集計)】
Dim aplngKeyRecordCnt           'Key項目レコード件数
Dim aparrKeyRecordTbl()         'Key項目レコード配列
Dim aplngMeisaiCount            '明細データカウント
Dim aplngSelKey                 '選択Key
'【明細画面用(コメント一覧)】
Dim aplngCommentSettingRecordCnt    'コメント設定レコード件数
Dim aparrCommentSettingRecordTbl()  'コメント設定レコード配列
'【他画面遷移用】
Dim apstrMoveFrom
Dim apblnUseKintai              '勤怠入力使用フラグ(True:使用、False:使用できない)

%>
