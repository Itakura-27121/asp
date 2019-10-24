<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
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
    apintDefault_ShoriMode = P_CON_SHORI_MODE_ZAIKOSHIME

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim apintKessanDay              '決算日
Dim apintGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日

'【処理モード(1:在庫締・2:単価再計算)】
Dim apintShoriMode

'【検索画面用】
Dim apintResultCode             '結果コード
Dim apstrTenpoList              '店舗CDリスト
Dim apstrWorkCreateDate         'ワーク作成日時
Dim apstrUpdateDate             '更新日付
Dim aplngRecordCnt              '表示レコード件数
Dim aparrRecordTbl()            '表示レコード配列
Dim apstrSourceId               'イベント起動元ID
Dim apblnShimebiIsToday         '本日が締め日当日かどうかのﾌﾗｸﾞ
Dim apintKyouseiSyuryoFlg       '処理開始より１時間経過後に強制終了を行うときの判断ﾌﾗｸﾞ
Dim apRequestDataMap

'【在庫ｺﾝﾄﾛｰﾙ】
Dim aplngZaikoControlCnt     '在庫ｺﾝﾄﾛｰﾙ 件数
Dim aparrZaikoControlTbl()   '在庫ｺﾝﾄﾛｰﾙ 配列

'【在庫締管理F】
Dim aplngZaikoShimeKanriCnt     '在庫締管理F 件数
Dim aparrZaikoShimeKanriTbl()   '在庫締管理F 配列

'【L_在庫締結果ｴﾗｰ詳細】
Dim aplngZaikoShimeErrorCnt     '在庫締結果ｴﾗｰ詳細 件数
Dim aparrZaikoShimeErrorTbl()   '在庫締結果ｴﾗｰ詳細 配列

'【WG_単価洗替店舗】
Dim aplngTankaAraigaeTenpoCnt   '単価洗替店舗 件数
Dim apstrTankaAraigaeTenpoTbl() '単価洗替店舗 配列

'【在庫締の年月】
Dim apstrZaikoShimeDate_Zenkai   '前回締めた年月
Dim apstrZaikoShimeDate          '今回締める年月
Dim apstrZaikoShimeDateMsg       '今回締める年月(Formatが"xxxx年yy月度"の文字列)

Dim apstrZaikoShimeKitenDay               '在庫締め月度の基点日(開始日)
Dim apstrZaikoShimeEndDay                 '在庫締め月度の終了日

%>
