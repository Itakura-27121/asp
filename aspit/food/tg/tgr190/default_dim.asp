<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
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
Dim apstrKitenDay                           '基点日
Dim apintKessanDay                          '決算日
Dim apintGatsudoFlg                         '月度ﾌﾗｸﾞ
Dim apstrGatsudo                            '月度
Dim apstrStartDay                           '月度開始日
Dim apstrEndDay                             '月度終了日
Dim apstrShimeYm                            '締年月
Dim apstrTaisyoFrom                         '対象期間From
Dim apstrTaisyoTo                           '対象期間To

'【検索画面用】
Dim apintResultCode                         '結果コード
Dim apstrWorkCreateDate                     'ワーク作成日時
Dim apstrSourceId                           'イベント起動元ID
Dim apRequestDataMap

'【検索画面用】
Dim apstrdateKijunDate                      '基準日(日付指定)
Dim apintHyojijun                           '表示順
Dim apintShuturyokuTanni                    '出力単位
Dim aplngKigyoCd                            '企業CD
Dim apintTenpoCd                            '店舗CD
Dim apintBumonCd                            '部門CD
Dim aplngHacchuBunruiCd                     '発注分類CD(画面)
Dim apstrHacchuBunrui                       '発注分類CD(引渡し値)
Dim apintDaiBunrui                          '食材大分類CD
Dim apintChuBunrui                          '食材中分類CD
Dim apintBumonListExistFlg                  '部門リスト存在ﾌﾗｸﾞ
Dim aplngOutputConf                         '出力設定
Dim apintVarCode                            'バーコード出力
Dim apintHanseihinKubun                     '半製品区分
Dim aplngShowHanseihinKubun                 '半製品区分帳票表示
Dim apintIncludeKeihiKamokuShokuzai         '経費科目食材包含区分
Dim aplngShowKeihiKamokuShokuzai            '経費科目食材包含区分帳票表示
Dim apblnShowOnlyZaikoPositive              '理論在庫ゼロ以下除外フラグ
Dim apblnFilterNoUseShokuzai                '未使用食材絞込フラグ
Dim apintMonthOfNoUseForFilter              '未使用食材絞込用の月数
Dim apintRironZaikoDispKubun                '理論在庫表示区分
Dim apintTanaorosiJisiKubun                 '棚卸実施区分(M_在庫ｺﾝﾄﾛｰﾙ)
Dim apintBunruiTanaorosiKubun               '分類別棚卸区分(M_在庫ｺﾝﾄﾛｰﾙ)
Dim apintTanaorosiRironUseKubun             '棚卸理論値使用区分(M_在庫ｺﾝﾄﾛｰﾙ)
Dim aplngTankaTaniUseKubun                  '単価単位使用区分(M_在庫ｺﾝﾄﾛｰﾙ)
Dim aplngBikouDispFlg                       '備考表示ﾌﾗｸﾞ(M_在庫ｺﾝﾄﾛｰﾙ)
Dim apintBumonFlagNoSelect                  '部門セレクトボックス用(選択無し表示フラグ)
Dim apintBumonEnableNoConfig                '部門セレクトボックス用(選択なし項目のラベル区分)
Dim aplngRecordCnt                          'SVRセレクトボックス用カウンタ
Dim aparrRecordTbl()                        'SVRセレクトボックス用TBL
Dim apstrShimeYmFc                          '締日チェック用(FCｼﾞｰｻﾞｰ)
Dim apstrShimeYmFc2                         '締日チェック用2ヵ月後(FCｼﾞｰｻﾞｰ)
Dim apstrBumonListEndDay                    '部門リスト用基点日終了日
Dim aplngKigyoCdSvr                         'SVRﾕｰｻﾞ選択企業CD
Dim apintHacchuBunruiBindBumonKubun         'M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門

'【帳票出力用】
Dim apstrPdfType                            '"tgr190_1～4":棚卸記入表A、"tgr190_5～8":棚卸記入表B、"tgr190_9":棚卸記入表(バーコードCODE128)、"tgr190_10":棚卸記入表(バーコードCODEJAN)
Dim apstrPdfName                            'PDFファイル名

%>
