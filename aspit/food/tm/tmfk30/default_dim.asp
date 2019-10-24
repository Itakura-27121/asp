<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

'【デバッグモードフラグ】※food/common/const.aspで定義
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
agblnDebugMode = True
agblnDebugMode = False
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

Dim apblnKigyoKihonSetteiFlag   '企業基本設定の有無フラグ
Dim aplngSetteiTani             '設定単位（0：企業基本 1:業態 2:店舗）

'【検索画面用】
Dim apstrTenpoCodeFrom          'コード(From)
Dim apstrTenpoCodeTo            'コード(To)
Dim aplngTenpoCodeMethod        'コード(指定条件)
Dim apstrTenpoName              '名称
Dim aplngTenpoNameMethod        '名称(指定条件)
Dim aplngSetteiUmu              '生産時間帯設定
Dim aplngOrderBy                '表示順
Dim apintDisplayCount           '表示件数
Dim apstrGyotaiName             '業態名称
Dim aplngGyotaiSettei           '業態設定
Dim aplngTenpoSettei            '店舗設定
Dim aplngRcdNumber              '検索開始レコード位置
Dim apintPageHoukou             '初回(=0),次ページ処理(=1),前ページ処理(=0,1以外)
Dim aplngCurrentPage            '現在ページ

'【生産時間帯マスタ設定画面用】
Dim aplngJikantaiFlag(8)                '時間帯n使用有無
Dim apstrJikantaiName(8)                '時間帯n名称
Dim apstrJikantaiStartTime(8)           '時間帯n開始時刻
Dim apstrJikantaiEndTime(8)             '時間帯n終了時刻
Dim aplngJikantaiFlag_GyoutaiTenpo(8)   '時間帯n使用有無(業態店舗設定)
Dim apstrJikantaiName_GyoutaiTenpo(8)   '時間帯n名称(業態店舗設定)
Dim aplngJikantaiFlag_Old(8)            '時間帯n使用有無(元々の設定用)
Dim aplngTenpoCode                      '店舗コード
Dim aplngGyotaiCode                     '業態コード
Dim apstrGyotaiTenpoName                '業態or店舗名称
Dim aplngGyotaiTenpoRecordUmu           '業態or店舗単位での設定有無フラグ
    


Dim aplngResultCode             '結果コード
Dim aplngDataCount              'データ件数
Dim apMeisaiDBResult            '明細表示用のDBResult
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove

%>
