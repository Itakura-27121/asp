<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : 「在庫回転期間」検索画面のVBScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
    
    '■変数宣言
    Dim apintKessanDay                  '決算日
    Dim apintGatsudoFlg                 '月度ﾌﾗｸﾞ 
    Dim apstrGatsudo_PreviousDay        '月度
    Dim apintKijunTenpo                 '基準店舗
    Dim apstrKijunTenpoName             '基準店舗名
    Dim apintKijunBumon                 '基準部門
    Dim apstrKijunBumonName             '基準部門名
    Dim apintExistsKijunDataFlg         '基準店舗部門データ存在フラグ
    Dim apintChkSaveTenpoBumon          '関連店舗部門保存チェック
    Dim apstrTargetTenpoBumonList       '対象店舗部門リスト
    Dim apintTargetTenpoCnt             '対象店舗部門件数
    Dim apstrTargetTenpoName            '対象店舗名称
    Dim apstrTargetTenpoCD              '対象店舗CD
    Dim apstrTargetBumonCD              '対象部門CD
    Dim apstrTargetBumonName            '対象部門名称
    Dim apintTargetShokuzaiCnt          '対象食材件数
    Dim apstrTargetShokuzaiCd           '対象食材CD
    Dim apstrTargetShokuzaiName         '対象食材名称
    Dim apstrShokuzaiCodeFrom           '食材コード(From)
    Dim apstrShokuzaiCodeTo             '食材コード(To)
    Dim apstrShokuzaiCode               '食材コード(複数)
    Dim apintShokuzaiCodeMethod         '食材コード(指定条件)
    Dim apstrShokuzaiName               '名称
    Dim apdateKijun                     '基準日
    Dim apstrKijunGatsudo               '基準日月度
    Dim apstrKijunGatsudoFirstDate      '基準日月度開始日
    Dim apintPreTargetDateKbn           '遷移前対象日付区分
    Dim apintTargetDateKbn              '対象日付区分
    Dim apdateTargetDateFrom            '対象日付(From)
    Dim apdateTargetDateTo              '対象日付(To)
    Dim apstrDateFromGatsudoFirstDate   '対象日付Fromの月度開始年月日
    Dim apstrDateFromPreviousDate       '対象日付From - 1日の年月日
    Dim apstrDateToPreviousDate         '対象日付To - 1日の年月日
    Dim apintTenpoBumonCnt              'WTG_在庫照会_店舗部門への登録件数
    Dim apintShokuzaiCnt                'WTG_在庫照会_食材への登録件数
    Dim apintJissekiCnt                 'WTG_在庫照会_実績への登録件数
    Dim apintDisplayCount               '表示件数
    Dim apintChkKetaFlg                 '表示桁数
    Dim apblnIsError                    'エラー区分
    Dim apstrKigyoShokuzaiCd            '企業食材CD
    Dim apintSenniFlg                   '遷移フラグ
    Dim apintMeisaiGyoKbn               '明細行区分
    Dim apintMeisaiValueKbn             '明細値区分
    Dim apintTanaoroshiJisshiKbn        '棚卸実績区分
    Dim apintKeihiKamokuKbn             '経費科目計上区分
    Dim apintTankaKeisanKbn             '単価計算区分(0:最終仕入単価、1:月別総平均単価、2:マスタ単価、3:先入先出法単価)
    Dim apintHanseihinKbn               '半製品区分
    Dim apintLossKbn                    'ロス管理対象区分
    Dim apintLossRateKbn                'ロス率区分 1:ロス率 2:ロス金額
    Dim aplngLossRate                   'ロス率
    Dim apintLossRateBorderKbn          'ロス率条件区分
    Dim apintMinusLossRateFlg           'マイナスロス率表示フラグ（0:表示しない、1:表示する）

    Dim apstrShimeNengetsu              '締年月
    Dim apstrShimeMatsubi               '締年月末日
    Dim apstrShimeNextNengetsu          '締年月翌月
    Dim apstrDateFromGatsudoFirstDay    '指定期間Fromの月度開始日 TODO
    Dim apstrDateToGatsudoLastDay       '指定期間Toの月度終了日
    Dim apstrGatsudoDateFrom            '指定期間Fromの月度
    Dim apstrGatsudoDateTo              '指定期間Toの月度
    Dim apintTanaoroshiNyuryokuFlg      '期間中棚卸入力実施フラグ
    Dim apblnCalcFlg_Jisseki            '実績を集計するかどうか
    Dim apblnCalcFlg_MaeRiron           '指定期間前理論残を計算するかどうか
    Dim apblnCalcFlg_AtoRiron           '指定期間終了時理論在庫を計算するかどうか
    Dim apblnCalcFlg_TanaMoney          '棚卸金額を計算するかどうか
    
    Dim aplngSelKigyoCd                 '選択企業CD
    Dim apstrSelKigyoName               '選択企業名称
    Dim apstrSelShokuzaiBunrui          '選択食材分類
    Dim apstrSelChiku                   '選択地区
    Dim apstrSelGyotai                  '選択業態
    Dim apstrSelTenpo                   '選択店舗
    Dim apstrSelBumon                   '選択部門
    
    Dim apintLogonTenpoCdIdx            'ログイン店舗CDIdx
    
    Dim aparrZaikoControlTbl()          '在庫ｺﾝﾄﾛｰﾙ配列
    Dim apintZaikoControlCnt            '在庫ｺﾝﾄﾛｰﾙ件数
    
    '■変数宣言(振替伝票遷移用)
    Dim apstrShokuzaiCdList             '食材CDリスト
    Dim apstrShokuzaiNmList             '食材名称リスト
    Dim apstrShokuzaiTaniList           '食材単位リスト
    Dim apstrShokuzaiTankaList          '食材単価リスト

    '■変数宣言(ajax処理用)
    Dim apintResultCode             '結果コード
    Dim apstrWorkCreateDate         'ワーク作成日時
    Dim apstrExeKickDateTime        'バッチ実行日時
    Dim aplngDataCount              'データ件数
    Dim aplngRecordCnt              '表示レコード件数
    Dim aparrRecordTbl()            '表示レコード配列
    Dim aplngTenpoBumonCnt          '店舗部門情報件数
    Dim aparrTenpoBumonTbl()        '店舗部門情報
    Dim aplngShokuzaiCnt            '食材情報件数
    Dim aparrShokuzaiTbl()          '食材情報
    Dim apintCurrentPage            '現在ページ
    Dim apstrSourceId               'イベント起動元ID
    Dim apintShoriMode              '処理モード
    Dim aplngResultCnt              '明細表示用データ件数
    Dim aparrResultTbl()            '明細表示用データ
    Dim apintTenpoCd                '引継店舗CD
    Dim apintBumonCd                '引継部門CD
    Dim apintPreShoriMode            '直前処理モード
    
    Dim apintBackFlg                '戻るボタン表示フラグ
    Dim apintPreBackFlg             '遷移前ボタン表示フラグ
    Dim apintPreCurrentPage         '直前遷移前ページ位置
    Dim apintPrePreCurrentPage      '初期遷移前ページ位置
    Dim apRequestDataMap
    
    '■変数宣言(帳票用・ダウンロード処理用変数)
    Dim apblnValueMoney             '金額表示
    Dim apblnValueAmount            '数量表示
    Dim apblnDispTanka              '単価表示
    Dim apblnDispUnit               '単位表示
    Dim apstrSystemdate             '現在時刻
    '帳票
    Dim bHeaderAdded                'SendHTMLHeader内で使用するグローバル変数・
    Dim apstrPdfType                '出力帳票ファイル名
    Dim apstrPdfName                'PDFファイル
    'ダウンロード
    Dim apstrTargetHeaderName       '対象ヘッダー項目名
    Dim apstrShiteiKikan            '指定期間(ヘッダー)
    Dim aparrDataTbl()              '明細データ格納配列
%>