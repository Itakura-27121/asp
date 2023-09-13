<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はconst.asp
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 16.3.28  大分類、中分類ヘッダ表示対応 by 末永
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.7.9   No.19_014 棚棚卸入力Ｗボタン「部門＝未設定」時の仕様の件(s-963) by tamura
'*              : Rev 23.2.8   V2A9-398 棚卸関連機能の改修（先行着手分) by 村山
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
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
'検索条件
Dim apintDisplayCount               '表示件数
Dim apblnShowSupportButton          '入力補助ボタン表示可否
Dim apblnShowTanaSummaryInfo        '棚卸情報表示可否
Dim apintSortOrder                  '表示順
Dim apintShowShokuzaiCode           '食材コード表示区分
Dim apdateTanaoroshiDate            '棚卸実施日
Dim apstrTanaoroshiGatsudo          '棚卸実施月度
Dim apblnIsEndDate                  '棚卸実施が月末日か否か
Dim aplngKigyo                      '企業(企業CD)
Dim apintTenpo                      '店舗(店舗INDEX)
Dim apintTenpoCd                    '店舗(店舗CD)
Dim apintBumon                      '部門(部門CD)
Dim apblnBumonIsSelected            '部門が"未設定"以外の場合True
Dim aplngHacchuBunrui               '発注分類(1～9999:店舗発注分類、10001～19999:業態発注分類、888888888＆999999999:特殊値)
Dim apintSyokuzaiDaiBunrui          '食材大分類
Dim apintSyokuzaiChuBunrui          '食材中分類
Dim apstrKigyoShokuzaiCodeFrom      '企業食材コード(From)
Dim apstrKigyoShokuzaiCodeTo        '企業食材コード(To)
Dim apstrKigyoShokuzaiCode          '企業食材コード(複数)
Dim apintKigyoShokuzaiCodeMethod    '企業食材コード(指定条件)
Dim apstrKigyoShokuzaiName          '企業食材名称
Dim apintHanseihinKubun             '半製品区分
Dim apintIncludeKeihiKamokuShokuzai '経費科目食材包含区分
Dim apintTanaoroshiInputStatus      '棚卸入力状況別表示区分
Dim apblnShowOnlyZaikoPositive      '理論在庫ゼロ以下除外フラグ
Dim apblnFilterNoUseShokuzai        '未使用食材絞込フラグ
Dim apintMonthOfNoUseForFilter      '未使用食材絞込用の月数
Dim apblnBikoDispFlg                '備考表示フラグ
'その他
Dim apobjZaikoCtl               '[M_在庫ｺﾝﾄﾛｰﾙ]情報(Class ZaikoCtl)
Dim apobjHacchuControl          '[M_発注ｺﾝﾄﾛｰﾙ]情報(Class HacchuControl)
Dim apdateHacchuBunruiUseDateFrom   '発注分類使用期間(From)
Dim apdateHacchuBunruiUseDateTo     '発注分類使用期間(To)
Dim aplngTanaCalendarCnt        '棚卸カレンダー情報件数
Dim aparrTanaCalendarTbl()      '棚卸カレンダー情報配列
Dim apblnExistBumon             '部門定義有無
Dim apstrBumonKitenDate         '部門基点日
Dim apstrShimeEndDate           '締年月の月度終了日
Dim apblnIsReadOnly             '明細部読取専用フラグ（True:読み取り専用）
Dim apstrTenpoNameText          '検索条件店舗名テキスト
Dim apstrBumonNameText          '検索条件部門名テキスト
Dim apcurKonTanaKingakuText     '今回棚卸金額テキスト (23.2～ apcurOutputKonTanaKingakuTextに切り替え)
Dim apcurOutputKonTanaKingakuText   '出力用の今回棚卸金額テキスト
Dim apcurZenTanaKingakuText     '前回棚卸金額テキスト (23.2～ apcurOutputZenTanaKingakuTextに切り替え)
Dim apcurOutputZenTanaKingakuText   '出力用の前回棚卸金額テキスト
Dim apdateZenTanaoroshiDate     '前回棚卸日
Dim apcurKonTanaKingakuExceptCurrent    '今回棚卸金額-現在ページ表示金額
Dim apstrWarningCount           '警告の件数
Dim apstrErrorCount             'エラーの件数
Dim apblnExistsDiscontinued     '取扱終了分の有無
Dim apblnShowShokuzaiTani       '食材単位表示要否（PC/タブレット用）
Dim apstrShimeShoriYM           '締め処理中年月(エラーメッセージ用)
Dim apintResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrExeKickDateTime        'バッチ実行日時
Dim apstrUpdateDate             '更新日付
Dim apblnIsTougetsu             '当月翌月区分（True:棚卸年月日が[G_在庫].[年月]、False:棚卸年月日が翌月）
Dim apMeisaiColspan             '明細テーブルの列数
Dim aplngDataCount              'データ件数
Dim aplngRecordCnt              '表示レコード件数
Dim aparrRecordTbl()            '表示レコード配列
Dim apintCurrentPage            '現在ページ
Dim apstrSourceId               'イベント起動元ID
Dim apRequestDataMap
Dim apPageMoveUtil
Dim apintPageMove
Dim apstrEditCautioin           '更新中メッセージ
Dim apNotUpdateRecords()        '更新不可レコード
Dim apNotUpdateRecordsCnt       '更新不可レコード件数
Dim apstrSystemDate             'システム日付
%>
