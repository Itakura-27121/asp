<!-- Rev 23.3.8 vbs_sql_shokuzai.asp -->
<%
'************************************************************************
'*  モジュール名    : 共通SQL関数(食材関連)
'*  機能概要        : 
'*  備考            : 
'*  更新履歴        : Rev 13.10.22 新規作成 by 田坂
'*                  : Rev 13.11.27 M_企業食材.更新日付追加 by 福岡
'*                  : Rev 14.1.31  本部売価・店舗売価のN価対応 by 福岡
'*                  : Rev 14.3.27  発注量制限数追加 by 田坂
'*                  : Rev 14.3.28  半製品の場合、M_店舗仕入先選択のMIN(仕入先CD)取引終了日を見てしまう不具合を修正 by 田坂
'*                  : Rev 14.4.24  企業CD取得のＦＣザー対応 by 安田
'*                  : Rev 14.5.13  M_店舗仕入単価設定に設定が無い場合、店舗単価が本部単価で出力される不具合を修正 by 田坂
'*                  : Rev 14.5.14  M_業者企業食材_単価に設定が有る場合、店舗単価適用区分が効いてない不具合を修正 by 田坂
'*                  : Rev 14.8.20  半製品取扱開始日、終了日に対応 by 鈴木
'*                  : Rev 14.8.27  業態にも取扱終了日_在庫を追加 by 吉村
'*                  : Rev 14.12.18 週間発注量制限数追加 by 森川
'*                  : Rev 14.12.19 M_店舗仕入単価設定に設定が無い場合、店舗単価を適用しない店舗でも店舗単価が出力される不具合を修正 by 森川
'*                  : Rev 15.1.27  [M_食材別発注制限設定]の[発注制限数]、[週間発注制限数]の取得方法の変更 by 森川
'*                  :               (※店舗単位で設定した食材がある店舗では業態単位の設定を取得しない)
'*                  : Rev 15.2.12  M_店舗仕入単価設定にレコードが存在しない場合、N価の店舗売価が取得できない不具合を修正 by 福岡
'*                  : Rev 15.2.25  新取扱終了日の取得方法修正（cfGetSubQuery_KigyoGyotaiShokuzai） by 酒匂
'*                  : Rev 15.3.6   M_店舗仕入単価設定有りで仕入先ログイン時、N価を取得できない不具合を修正 by 福岡
'*                  : Rev 15.3.20  取得項目に配送区分を追加（cfGetSubQuery_KigyoGyotaiShokuzai） by 福岡
'*                  : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*                  : Rev 16.3.8   レスポンス改善(関数(fn_GetTenpoShiireTanka)を使うとレスポンスが悪い為、ASPの関数に置き換える) by 田坂
'*                  : Rev 16.5.11  No.16_013 本部発注入力 新受発注対応 発注量制限数取得は「Condition_TenpoCd > 0」or「Select_HacchuAmountLimit = True」を前提とするように修正。
'*                  :              また、[M_食材別発注制限設定]は店舗単位設定のみとする（※ghf020やthf390やthf410の実装に合わせる） By 吉村
'*                  : Rev 16.5.19  No.16_007 ホンダ開発 cfGetSubQuery_TenpoShiyoShokuzai関数の取得項目に『自社管理項目』追加 by 末永
'*                  : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'*                  : Rev 17.5.17  仕入先ログオン時に企業CDの複数指定を可能とする by 吉村
'*                  : Rev 17.10.4  No.17_052 食材マスタの中間テーブル構築(s-768) by 鈴木
'*                  : Rev 18.4.22  No.17_081 新サーバー移行作業 by 鈴木
'*                  : Rev 19.5.13  No.18_015 消費税率区分、新消費税区分、新消費税区分開始日の項目追加対応 by 松尾
'*                  : Rev 19.7.11  No.19_007  イートアンド新受発注対応「DisableAddedDelivery」追加 by 吉村
'*                  : Rev 23.3.8   V2A9-104 食材マスタ自動削除プログラム構築（s-859）"削除予定日付"を追加 by 吉村
'************************************************************************
'************************************************************************
' 使い方(店舗使用食材)
'************************************************************************
'1.当ファイルをインクルード
'    <!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
'2.オブジェクト格納用の変数を宣言
'    Dim xObjArgument 
'3.オブジェクト生成
'    Set xObjArgument = New Argument_TenpoShiyoShokuzai
'4.取得したい項目にTrueを格納
'    xObjArgument.Select_KigyoItem = True
'    xObjArgument.Select_ShiiresakiItem = True
'    xObjArgument.Select_HaisoPatternCd = True
'    xObjArgument.Select_BaikaItem = True
'5.仕入先・FCジー・FCザー・SVRログインの場合、抽出対象の企業を指定 ※カンマ区切りで10個までの複数指定も可能。ただしその場合は店舗CD指定不可。
'    xObjArgument.Condition_KigyoCd = 55555555
'6.発注量制限数を取得する場合はさらに店舗を特定するかSelect_HacchuAmountLimitにTrueを設定
'    xObjArgument.Condition_TenpoCd = 2222
'    xObjArgument.Select_HacchuAmountLimit = True
'7.生成したオブジェクトを引数として関数を呼び出す
'    xSql = xSql & cfGetSubQuery_TenpoShiyoShokuzai(xObjArgument)

'************************************************************************
' 使い方(企業業態食材)
'************************************************************************
'1.当ファイルをインクルード
'    <!--#INCLUDE FILE="../../common_t/vbs_sql_shokuzai.asp"-->
'2.オブジェクト格納用の変数を宣言
'    Dim xObjArgument 
'3.オブジェクト生成
'    Set xObjArgument = New Argument_KigyoGyotaiShokuzai
'4.取得したい項目にTrueを格納
'    xObjArgument.Select_KigyoItem = True
'    xObjArgument.Select_ShiiresakiItem = True
'5.生成したオブジェクトを引数として関数を呼び出す
'    xSql = xSql & cfGetSubQuery_KigyoGyotaiShokuzai(xObjArgument)

'************************************************************************
'*  クラス名  : Argument_TenpoShiyoShokuzai
'*  機能概要  : cfGetSubQuery_TenpoShiyoShokuzaiの引数用
'*  備考      :
'*  更新履歴  : Rev 13.10.22 新規作成 by 田坂
'*            : Rev 17.10.4  中間テーブル利用判定プロパティ追加 by 鈴木
'*            : Rev 19.7.11  No.19_007  イートアンド新受発注対応「DisableAddedDelivery」追加 by 吉村
'************************************************************************
Class Argument_TenpoShiyoShokuzai
    
    ' コンストラクタ
    Private Sub Class_Initialize
      ' 処理
        Call Clear
    End Sub
    
    ' デストラクタ
    Private Sub Class_Terminate
      ' 処理
    End Sub
    
  '************************************************************************
  ' 取得可能項目
  ' 変数をTrueにする事で配下の項目名が取得項目に加わる
    Public Select_KigyoItem                 '企業項目
    Public Select_ShiiresakiItem            '仕入先項目
    Public Select_BaikaItem                 '売価項目
    Public Select_HaisoPatternCd            '配送パターンCD
    Public Select_HacchuAmountLimit         '発注量制限数の参照（※Select_KigyoItem = Trueが前提）
    Public DisableAddedDelivery             '追加配送パターンを参照しない場合はTrue（※Select_HaisoPatternCd = Trueが前提）
  '************************************************************************
  '************************************************************************
  ' 取得条件指定
  ' 変数に値を格納する事で不要なJOINを無くす
    Public Condition_KigyoCd                '企業CD
  ' [M_食材別発注制限設定]の設定階層の判断に使用する(※その他のテーブルの存在チェックには使用していません)
  '※発注量制限数、週間発注量制限数を取得する必要がある場合はこれを指定するか、「Select_HacchuAmountLimit = True」とする
    Public Condition_TenpoCd                '店舗CD
  '************************************************************************
    '==================================================================
    '   必ず取得する項目(ここから)
    '==================================================================
        '企業CD
        '店舗CD
        '企業食材CD
        '開始日
        '終了日
    '==================================================================
    '   必ず取得する項目(ここまで)
    '==================================================================
    
    '==================================================================
    '企業項目
    '
    '   新仕入先開始日による新旧が無い項目(ここから)
    '   Select_KigyoItem = True とした場合、取得可
    '==================================================================
        '企業名称
        '店舗名称
        '業態CD
        'FAX番号
        'FC区分
        'FCｵｰﾅｰ企業CD
        '企業食材名称
        '企業食材ｶﾅ名称
        '半製品区分
        '大分類CD
        '中分類CD
        '調理単位CD
        '調理倍率
        '棚番CD
        '本部在庫単位
        '本部発注単位
        '本部入数
        '新振替単価開始日
        '振替単価適用区分
        '振替単価
        '新振替単価適用区分
        '新振替単価
        '半製品原価
        '本部配送ﾊﾟﾀｰﾝCD
        'ロス管理対象区分
        '新半製品開始日
        '新半製品原価
        '更新日付
        '発注量制限数     (※Condition_TenpoCd = 0 かつ Select_HacchuAmountLimit = Falseの場合０固定）
        '週間発注量制限数 (※同上）
        '半製品取扱開始日
        '半製品取扱終了日
        '自社管理項目
        '削除予定日付
   '==================================================================
    '   新仕入先開始日による新旧が無い項目(ここまで)
    '==================================================================
    
    '==================================================================
    '仕入先項目
    '
    '   新仕入先開始日による新旧が有る項目を取得したい場合は
    '       Select_ShiiresakiItem = True とし 開始日、終了日をJOIN条件とする
    '       例)
    '       xSql = xSql & "開始日 <= " & x指定日付
    '       xSql = xSql & "終了日 > "  & x指定日付
    '   新仕入先開始日による新旧が有る項目(ここから)
    '   Select_ShiiresakiItem = True とした場合、取得可
    '==================================================================
        '食材ID
        '食材ID枝番
        '仕入先CD
        '自動検品区分
        '取扱終了日_在庫
        '配送区分
        '配送部門CD
        '配送部門名称
        '業者食材CD
        '業者食材名称
        '業者食材ｶﾅ名称
        '規格
        '規格ｶﾅ名称
        '取扱開始日
        '取扱終了日
        '業者本部旧売価
        '業者本部新売価
        '業者店舗旧売価
        '業者店舗新売価
        '業者前回本部旧売価
        '業者前回本部新売価
        '業者前回店舗旧売価
        '業者前回店舗新売価
        '業者店舗旧単価適用区分
        '業者店舗新単価適用区分
        '新単価開始日
        '本部旧売価
        '本部新売価
        '店舗旧売価
        '店舗新売価
        '店舗旧単価適用区分
        '店舗新単価適用区分
        '前回本部旧売価
        '前回本部新売価
        '前回店舗旧売価
        '前回店舗新売価
        '発注入数
        '発注単位
        '元店舗旧売価
        '元店舗新売価
        '単価単位
        '消費税区分
        '消費税率区分
        '新消費税区分
        '新消費税区分開始日
        '発注区分
        '諸口区分
        '相場品区分
        '小数発注
        '店舗単価適用ﾌﾗｸﾞ
    '==================================================================
    '   新仕入先開始日による新旧が有る項目(ここまで)
    '==================================================================
    
    '==================================================================
    '配送パターンCD
    '
    '   配送パターンCDを取得したい場合は
    '       Select_HaisoPatternCd = True とし 開始日、終了日をJOIN条件とする
    '       例)
    '       xSql = xSql & "開始日 <= " & x指定日付
    '       xSql = xSql & "終了日 > "  & x指定日付
    '   Select_HaisoPatternCd = True とした場合、取得可
    '   追加配送パターンが存在する場合、追加配送パターン分 同一食材のレコードが抽出される
    '   仕入先、配送部門を考慮した値が入る
    '==================================================================
        '配送パターンCD
        '配送パターン名称
    '==================================================================
    '売価項目
    '
    '   売価の情報を取得したい場合は
    '       Select_BaikaItem = True とし 開始日、終了日をJOIN条件とする
    '       例)
    '       xSql = xSql & "開始日 <= " & x指定日付
    '       xSql = xSql & "終了日 > "  & x指定日付
    '
    '   売価項目(ここから)
    '   Select_BaikaItem = True とした場合、取得可
    '==================================================================
        '本部売価
        '店舗売価
    '==================================================================
    '   売価項目(ここまで)
    '==================================================================
    
    'クリア
    Public Sub Clear
        Select_KigyoItem         = False '企業項目
        Select_ShiiresakiItem    = False '仕入先項目
        Select_BaikaItem         = False '売価項目
        Select_HaisoPatternCd    = False '配送パターンCD
        DisableAddedDelivery     = False '追加配送パターンを参照しない場合はTrue
    End Sub
    
    '中間テーブル利用フラグ
    Public Property Get IsUseTmpTable
        IsUseTmpTable = False
    End Property

End Class

'************************************************************************
'*  関数名      : cfGetSubQuery_TenpoShiyoShokuzai()
'*  機能概要    : 店舗使用食材のサブクエリを生成
'*  引数        : ByVal vObjSelectItem : Argument_TenpoShiyoShokuzaiオブジェクト(IN)
'*  戻り値      : SQL文字列
'*  備考        : VM_店舗使用食材一覧を共通関数化
'*  更新履歴    : Rev 13.10.22 新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 14.8.20  半製品取扱開始日、終了日に対応 by 鈴木
'*              : Rev 15.1.27  [M_食材別発注制限設定]の取得方法の変更 By 森川
'*              : Rev 15.2.12  M_店舗仕入単価設定にレコードが存在しない場合のN価の店舗売価取得処理を追加 by 福岡
'*              : Rev 16.3.8   レスポンス改善(関数(fn_GetTenpoShiireTanka)を使うとレスポンスが悪い為、ASPの関数に置き換える) by 田坂
'*              : Rev 16.5.11  No.16_013 本部発注入力 新受発注対応 [M_食材別発注制限設定]は店舗単位設定のみとする（※ghf020やthf390やthf410の実装に合わせる） By 吉村
'*              : Rev 16.5.19  No.16_007 ホンダ開発 cfGetSubQuery_TenpoShiyoShokuzai関数の取得項目に『自社管理項目』追加 by 末永
'*              : Rev 23.3.8   V2A9-104 食材マスタ自動削除プログラム構築（s-859）"削除予定日付"を追加 by 吉村
'************************************************************************
Function cfGetSubQuery_TenpoShiyoShokuzai(ByVal vObjArgument)
    Dim xSql
    Dim xSql_TempTenpoTanka
    Dim xTempTbl
    Dim xObjDataExistsInformation
    
    'オブジェクト生成
    Set xObjDataExistsInformation = New DataExistsInformationForTenpoShiyoShokuzai
    
    'データ存在情報取得
    Call afGetDataExistsInformation(vObjArgument,xObjDataExistsInformation)
    
    xSql = ""
    xSql = xSql & " SELECT WK_企業店舗食材.企業CD "
    xSql = xSql & "      , WK_企業店舗食材.店舗CD "
    xSql = xSql & "      , M_企業食材.企業食材CD "
    
    If vObjArgument.Select_BaikaItem Then
        '売価項目取得の場合
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN WK_企業店舗食材.開始日 > ISNULL(TMP_M_業者企業食材.開始日,'0000/00/00')  "
        If xObjDataExistsInformation.M_TenpoShireTankaSettei Then
            'M_店舗仕入単価設定にレコードが存在する場合
            xSql = xSql & "        THEN CASE  "
            xSql = xSql & "               WHEN WK_企業店舗食材.開始日 > ISNULL(VM_店舗仕入単価設定.開始日,'0000/00/00')  "
            xSql = xSql & "               THEN WK_企業店舗食材.開始日  "
            xSql = xSql & "               ELSE ISNULL(VM_店舗仕入単価設定.開始日,'0000/00/00')  "
            xSql = xSql & "               END  "
            xSql = xSql & "        ELSE CASE  "
            xSql = xSql & "               WHEN ISNULL(TMP_M_業者企業食材.開始日,'0000/00/00') > ISNULL(VM_店舗仕入単価設定.開始日,'0000/00/00')  "
            xSql = xSql & "               THEN ISNULL(TMP_M_業者企業食材.開始日,'0000/00/00')  "
            xSql = xSql & "               ELSE ISNULL(VM_店舗仕入単価設定.開始日,'0000/00/00')  "
            xSql = xSql & "               END  "
        Else
            xSql = xSql & "        THEN WK_企業店舗食材.開始日 "
            xSql = xSql & "        ELSE ISNULL(TMP_M_業者企業食材.開始日,'0000/00/00') "
        End If
        xSql = xSql & "        END AS 開始日 "
        
        xSql = xSql & "    , CASE  "
        xSql = xSql & "        WHEN WK_企業店舗食材.終了日 < ISNULL(TMP_M_業者企業食材.終了日,'9999/99/99')  "
        If xObjDataExistsInformation.M_TenpoShireTankaSettei Then
            'M_店舗仕入単価設定にレコードが存在する場合
            xSql = xSql & "        THEN CASE  "
            xSql = xSql & "               WHEN WK_企業店舗食材.終了日 < ISNULL(VM_店舗仕入単価設定.終了日,'9999/99/99')  "
            xSql = xSql & "               THEN WK_企業店舗食材.終了日  "
            xSql = xSql & "               ELSE ISNULL(VM_店舗仕入単価設定.終了日,'9999/99/99')  "
            xSql = xSql & "               END  "
            xSql = xSql & "        ELSE CASE  "
            xSql = xSql & "               WHEN ISNULL(TMP_M_業者企業食材.終了日,'9999/99/99') < ISNULL(VM_店舗仕入単価設定.終了日,'9999/99/99')  "
            xSql = xSql & "               THEN ISNULL(TMP_M_業者企業食材.終了日,'9999/99/99')  "
            xSql = xSql & "               ELSE ISNULL(VM_店舗仕入単価設定.終了日,'9999/99/99')  "
            xSql = xSql & "               END  "
        Else
            xSql = xSql & "        THEN WK_企業店舗食材.終了日 "
            xSql = xSql & "        ELSE ISNULL(TMP_M_業者企業食材.終了日,'9999/99/99') "
        End If
        xSql = xSql & "        END AS 終了日 "
    Else
        xSql = xSql & "      , WK_企業店舗食材.開始日 "
        xSql = xSql & "      , WK_企業店舗食材.終了日 "
    End If
    
    If vObjArgument.Select_KigyoItem Then
        '企業項目取得の場合
        xSql = xSql & "      , M_企業.企業名称 "
        xSql = xSql & "      , M_店舗.店舗名称 "
        xSql = xSql & "      , M_店舗.業態CD "
        xSql = xSql & "      , M_店舗.FAX番号 "
        xSql = xSql & "      , M_店舗.FC区分 "
        xSql = xSql & "      , M_店舗.FCｵｰﾅｰ企業CD "
        xSql = xSql & "      , M_企業食材.企業食材名称 "
        xSql = xSql & "      , M_企業食材.企業食材ｶﾅ名称 "
        xSql = xSql & "      , M_企業食材.半製品区分 "
        xSql = xSql & "      , M_企業食材.大分類CD "
        xSql = xSql & "      , M_企業食材.中分類CD "
        xSql = xSql & "      , M_企業食材.調理単位CD "
        xSql = xSql & "      , M_企業食材.調理倍率 "
        xSql = xSql & "      , M_企業食材.棚番CD "
        xSql = xSql & "      , M_企業食材.本部在庫単位 "
        xSql = xSql & "      , M_企業食材.本部発注単位 "
        xSql = xSql & "      , M_企業食材.本部入数 "
        xSql = xSql & "      , M_企業食材.新振替単価開始日 "
        xSql = xSql & "      , M_企業食材.振替単価適用区分 "
        xSql = xSql & "      , M_企業食材.振替単価 "
        xSql = xSql & "      , M_企業食材.新振替単価適用区分 "
        xSql = xSql & "      , M_企業食材.新振替単価 "
        xSql = xSql & "      , M_企業食材.半製品原価 "
        xSql = xSql & "      , M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "      , M_企業食材.ロス管理対象区分 "
        xSql = xSql & "      , M_企業食材.新半製品開始日 "
        xSql = xSql & "      , M_企業食材.新半製品原価 "
        xSql = xSql & "      , M_企業食材.更新日付 "
        If xObjDataExistsInformation.M_ShokuzaibetsuHatchuSeigenSettei Then
            'M_食材別発注制限設定にレコードが存在する場合
            xSql = xSql & "      , ISNULL(Wk_食材別発注制限設定.発注制限数,0) AS 発注量制限数 "
            xSql = xSql & "      , ISNULL(Wk_食材別発注制限設定.週間発注制限数,0) AS 週間発注量制限数 "
        Else
            xSql = xSql & "      , 0 AS 発注量制限数 "
            xSql = xSql & "      , 0 AS 週間発注量制限数 "
        End If
        xSql = xSql & "      , M_企業食材.半製品取扱開始日 "
        xSql = xSql & "      , M_企業食材.半製品取扱終了日 "
        xSql = xSql & "      , M_企業食材.自社管理項目"
        xSql = xSql & "      , ISNULL(M_企業食材.削除予定日付, '9999/99/99') AS 削除予定日付"
    End If
    
    If vObjArgument.Select_ShiiresakiItem Then
        '仕入先項目取得の場合
        xSql = xSql & "      , WK_企業店舗食材.食材ID "
        xSql = xSql & "      , WK_企業店舗食材.食材ID枝番 "
        xSql = xSql & "      , CASE WHEN M_企業食材.半製品区分 = 0 THEN WK_企業店舗食材.仕入先CD ELSE 0 END AS 仕入先CD "    '半製品は仕入先CDを 0 にする
        xSql = xSql & "      , WK_企業店舗食材.自動検品区分 "
        xSql = xSql & "      , WK_企業店舗食材.取扱終了日_在庫 "
        xSql = xSql & "      , WK_企業店舗食材.配送区分 "
        xSql = xSql & "      , CASE WHEN WK_企業店舗食材.配送部門CD = WK_企業店舗食材.店舗CD THEN 0 ELSE WK_企業店舗食材.配送部門CD END AS 配送部門CD "
        xSql = xSql & "      , CASE WHEN WK_企業店舗食材.配送部門CD = WK_企業店舗食材.店舗CD THEN '' ELSE WK_配送.配送部門名称 END AS 配送部門名称"
        xSql = xSql & "      , WK_企業店舗食材.配送部門CD AS 発注配送部門CD "
        
        xSql = xSql & "      , M_業者企業食材.業者食材CD "
        xSql = xSql & "      , M_業者企業食材.業者食材名称 "
        xSql = xSql & "      , M_業者企業食材.業者食材ｶﾅ名称 "
        
        If xObjDataExistsInformation.M_GyoshaKigyoShokuzai_Tanka Then
            'M_業者企業食材_単価のレコードが使用されている場合(M_業者企業食材_単価があれば優先、無ければM_業者企業食材を使う)
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.規格 ELSE M_業者企業食材_単価.規格 END AS 規格 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.規格ｶﾅ名称 ELSE M_業者企業食材_単価.規格ｶﾅ名称 END AS 規格ｶﾅ名称 "
            xSql = xSql & "      , CASE WHEN M_企業食材.半製品区分 = 1"
            xSql = xSql & "             THEN M_企業食材.半製品取扱開始日"
            xSql = xSql & "             ELSE CASE WHEN M_業者企業食材_単価.食材ID IS NULL"
            xSql = xSql & "                       THEN ISNULL(M_業者企業食材.取扱開始日, '0000/00/00')"
            xSql = xSql & "                       ELSE ISNULL(M_業者企業食材_単価.取扱開始日, '0000/00/00')"
            xSql = xSql & "                   END "
            xSql = xSql & "         END AS 取扱開始日 "
            xSql = xSql & "      , CASE WHEN M_企業食材.半製品区分 = 1"
            xSql = xSql & "             THEN CASE WHEN WK_企業店舗食材.取扱終了日 < M_企業食材.半製品取扱終了日"
            xSql = xSql & "                       THEN WK_企業店舗食材.取扱終了日"
            xSql = xSql & "                       ELSE M_企業食材.半製品取扱終了日"
            xSql = xSql & "                   END "
            xSql = xSql & "             ELSE CASE WHEN WK_企業店舗食材.取扱終了日 < ISNULL(CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.取扱終了日 ELSE M_業者企業食材_単価.取扱終了日 END, '9999/99/99')  "
            xSql = xSql & "                       THEN WK_企業店舗食材.取扱終了日  "
            xSql = xSql & "                       ELSE ISNULL(CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.取扱終了日 ELSE M_業者企業食材_単価.取扱終了日 END, '9999/99/99')  "
            xSql = xSql & "                   END "
            xSql = xSql & "         END AS 取扱終了日 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者本部旧売価 ELSE M_業者企業食材_単価.業者本部旧売価 END AS 業者本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者本部新売価 ELSE M_業者企業食材_単価.業者本部新売価 END AS 業者本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗旧売価 ELSE M_業者企業食材_単価.業者店舗旧売価 END AS 業者店舗旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗新売価 ELSE M_業者企業食材_単価.業者店舗新売価 END AS 業者店舗新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回本部旧売価 ELSE M_業者企業食材_単価.業者前回本部旧売価 END AS 業者前回本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回本部新売価 ELSE M_業者企業食材_単価.業者前回本部新売価 END AS 業者前回本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回店舗旧売価 ELSE M_業者企業食材_単価.業者前回店舗旧売価 END AS 業者前回店舗旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者前回店舗新売価 ELSE M_業者企業食材_単価.業者前回店舗新売価 END AS 業者前回店舗新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗旧単価適用区分 ELSE M_業者企業食材_単価.業者店舗旧単価適用区分 END AS 業者店舗旧単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.業者店舗新単価適用区分 ELSE M_業者企業食材_単価.業者店舗新単価適用区分 END AS 業者店舗新単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.新単価開始日 ELSE M_業者企業食材_単価.新単価開始日 END AS 新単価開始日"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部旧売価 ELSE M_業者企業食材_単価.本部旧売価 END AS 本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部新売価 ELSE M_業者企業食材_単価.本部新売価 END AS 本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材.店舗旧単価適用区分 "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材.店舗旧売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材.本部旧売価 "
            xSql = xSql & "            END "
            xSql = xSql & "        ELSE "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材_単価.店舗旧単価適用区分 "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材_単価.本部旧売価*(1+M_業者企業食材_単価.店舗旧売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材_単価.店舗旧売価+M_業者企業食材_単価.本部旧売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材_単価.店舗旧売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材_単価.本部旧売価 "
            xSql = xSql & "            END "
            xSql = xSql & "        END AS 店舗旧売価 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材.店舗新単価適用区分  "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材.店舗新売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材.本部新売価 "
            xSql = xSql & "             END "
            xSql = xSql & "        ELSE "
            xSql = xSql & "            CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "                 THEN CASE M_業者企業食材_単価.店舗新単価適用区分  "
            xSql = xSql & "                           WHEN 0 THEN ROUND(M_業者企業食材_単価.本部新売価*(1+M_業者企業食材_単価.店舗新売価/100)*100,0)/100 "
            xSql = xSql & "                           WHEN 1 THEN M_業者企業食材_単価.店舗新売価+M_業者企業食材_単価.本部新売価 "
            xSql = xSql & "                                  ELSE M_業者企業食材_単価.店舗新売価 "
            xSql = xSql & "                       END  "
            xSql = xSql & "                 ELSE M_業者企業食材_単価.本部新売価 "
            xSql = xSql & "             END "
            xSql = xSql & "        END AS 店舗新売価 "
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.店舗旧単価適用区分 ELSE M_業者企業食材_単価.店舗旧単価適用区分 END AS 店舗旧単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.店舗新単価適用区分 ELSE M_業者企業食材_単価.店舗新単価適用区分 END AS 店舗新単価適用区分"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回本部旧売価 ELSE M_業者企業食材_単価.前回本部旧売価 END AS 前回本部旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回本部新売価 ELSE M_業者企業食材_単価.前回本部新売価 END AS 前回本部新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回店舗旧売価 ELSE M_業者企業食材_単価.前回店舗旧売価 END AS 前回店舗旧売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.前回店舗新売価 ELSE M_業者企業食材_単価.前回店舗新売価 END AS 前回店舗新売価"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.発注入数 ELSE M_業者企業食材_単価.発注入数 END AS 発注入数"
            xSql = xSql & "      , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.発注単位 ELSE M_業者企業食材_単価.発注単位 END AS 発注単位"
        Else
            'M_業者企業食材_単価のレコードが使用されていない場合
            xSql = xSql & "      , M_業者企業食材.規格 "
            xSql = xSql & "      , M_業者企業食材.規格ｶﾅ名称 "
            xSql = xSql & "      , CASE WHEN M_企業食材.半製品区分 = 1"
            xSql = xSql & "             THEN M_企業食材.半製品取扱開始日"
            xSql = xSql & "             ELSE ISNULL(M_業者企業食材.取扱開始日, '0000/00/00')"
            xSql = xSql & "         END AS 取扱開始日 "
            xSql = xSql & "      , CASE WHEN M_企業食材.半製品区分 = 1"
            xSql = xSql & "             THEN CASE WHEN WK_企業店舗食材.取扱終了日 < M_企業食材.半製品取扱終了日"
            xSql = xSql & "                       THEN WK_企業店舗食材.取扱終了日"
            xSql = xSql & "                       ELSE M_企業食材.半製品取扱終了日"
            xSql = xSql & "                   END "
            xSql = xSql & "             ELSE CASE WHEN WK_企業店舗食材.取扱終了日 < IsNull(M_業者企業食材.取扱終了日, '9999/99/99')  "
            xSql = xSql & "                       THEN WK_企業店舗食材.取扱終了日  "
            xSql = xSql & "                       ELSE ISNULL(M_業者企業食材.取扱終了日, '9999/99/99') "
            xSql = xSql & "                   END "
            xSql = xSql & "         END AS 取扱終了日 "
            xSql = xSql & "      , M_業者企業食材.業者本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者本部新売価 "
            xSql = xSql & "      , M_業者企業食材.業者店舗旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回本部新売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回店舗旧売価 "
            xSql = xSql & "      , M_業者企業食材.業者前回店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.業者店舗旧単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.業者店舗新単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.新単価開始日 "
            xSql = xSql & "      , M_業者企業食材.本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.本部新売価 "
            xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "             THEN CASE M_業者企業食材.店舗旧単価適用区分 "
            xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
            xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
            xSql = xSql & "                              ELSE M_業者企業食材.店舗旧売価 "
            xSql = xSql & "                   END  "
            xSql = xSql & "             ELSE M_業者企業食材.本部旧売価 "
            xSql = xSql & "         END AS 店舗旧売価 "
            xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
            xSql = xSql & "             THEN CASE M_業者企業食材.店舗新単価適用区分  "
            xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
            xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
            xSql = xSql & "                              ELSE M_業者企業食材.店舗新売価 "
            xSql = xSql & "                   END  "
            xSql = xSql & "             ELSE M_業者企業食材.本部新売価 "
            xSql = xSql & "         END AS 店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.店舗旧単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.店舗新単価適用区分 "
            xSql = xSql & "      , M_業者企業食材.前回本部旧売価 "
            xSql = xSql & "      , M_業者企業食材.前回本部新売価 "
            xSql = xSql & "      , M_業者企業食材.前回店舗旧売価 "
            xSql = xSql & "      , M_業者企業食材.前回店舗新売価 "
            xSql = xSql & "      , M_業者企業食材.発注入数 "
            xSql = xSql & "      , M_業者企業食材.発注単位 "
        End If
        xSql = xSql & "      , M_業者企業食材.店舗旧売価 元店舗旧売価 "
        xSql = xSql & "      , M_業者企業食材.店舗新売価 元店舗新売価 "
        xSql = xSql & "      , M_業者企業食材.単価単位 "
        xSql = xSql & "      , M_業者企業食材.消費税区分 "
        xSql = xSql & "      , M_業者企業食材.消費税率区分 "
        xSql = xSql & "      , M_業者企業食材.新消費税区分 "
        xSql = xSql & "      , CASE WHEN ISNULL(M_業者企業食材.新消費税区分開始日, '') = '' THEN '9999/99/99' ELSE M_業者企業食材.新消費税区分開始日 END AS 新消費税区分開始日 "
        xSql = xSql & "      , M_業者企業食材.発注区分 "
        xSql = xSql & "      , M_業者企業食材.諸口区分 "
        xSql = xSql & "      , M_業者企業食材.相場品区分 "
        xSql = xSql & "      , M_業者企業食材.小数発注 "
        xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END AS 店舗単価適用ﾌﾗｸﾞ "
    End If
    If vObjArgument.Select_HaisoPatternCd Then
        '配送パターンCD取得の場合
        xSql = xSql & "      , CASE WHEN (WK_企業店舗食材.配送区分 = 0 AND WK_企業店舗食材.配送部門CD = 0 OR (WK_企業店舗食材.店舗CD = WK_企業店舗食材.配送部門CD)) "
        xSql = xSql & "          THEN TMP_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "          ELSE TMP_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "        END AS 配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "      , CASE WHEN (WK_企業店舗食材.配送区分 = 0 AND WK_企業店舗食材.配送部門CD = 0 OR (WK_企業店舗食材.店舗CD = WK_企業店舗食材.配送部門CD)) "
        xSql = xSql & "          THEN TMP_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "          ELSE TMP_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称 "
        xSql = xSql & "        END AS 配送ﾊﾟﾀｰﾝ名称 "    
    End If
    
    If vObjArgument.Select_BaikaItem Then
        '売価項目取得の場合
         If xObjDataExistsInformation.M_GyoshaKigyoShokuzai_Tanka Then
            'M_業者企業食材_単価のレコードが使用されている場合(M_業者企業食材_単価があれば優先、無ければM_業者企業食材を使う) 
            xSql = xSql & "      , CASE WHEN TMP_M_業者企業食材.開始日 = '0000/00/00' THEN "
            '開始日が'0000/00/00'ならば旧単価
            xSql = xSql & "          CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部旧売価 ELSE M_業者企業食材_単価.本部旧売価 END "
            xSql = xSql & "        ELSE "
            '開始日が'0000/00/00'以外は新単価
            xSql = xSql & "          CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN M_業者企業食材.本部新売価 ELSE M_業者企業食材_単価.本部新売価 END "
            xSql = xSql & "        END 本部売価 "
            If xObjDataExistsInformation.M_TenpoShireTankaSettei Then
                'M_店舗仕入単価設定にレコードが存在する場合
                xSql = xSql & "      , CASE WHEN TMP_M_業者企業食材.開始日 = '0000/00/00' THEN "
                '開始日が'0000/00/00'ならば旧単価
                xSql = xSql & "      CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "

                    xSql_TempTenpoTanka = ""
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "CASE M_業者企業食材.店舗旧単価適用区分   "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100  "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価  "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     ELSE M_業者企業食材.店舗旧売価   "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "END "

                xSql = xSql & "        " & afCreateSql_TenpoShiireTanka("M_業者企業食材.本部旧売価",xSql_TempTenpoTanka,xObjDataExistsInformation.M_TenpoShireTankaHasuSettei)

                xSql = xSql & "      ELSE "

                    xSql_TempTenpoTanka = ""
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "CASE M_業者企業食材_単価.店舗旧単価適用区分   "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     WHEN 0 THEN ROUND(M_業者企業食材_単価.本部旧売価*(1+M_業者企業食材_単価.店舗旧売価/100)*100,0)/100  "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     WHEN 1 THEN M_業者企業食材_単価.店舗旧売価+M_業者企業食材_単価.本部旧売価  "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     ELSE M_業者企業食材_単価.店舗旧売価  "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "END  "    

                xSql = xSql & "        " & afCreateSql_TenpoShiireTanka("M_業者企業食材_単価.本部旧売価",xSql_TempTenpoTanka,xObjDataExistsInformation.M_TenpoShireTankaHasuSettei)
                xSql = xSql & "      END "
                '開始日が'0000/00/00'以外は新単価
                xSql = xSql & "    ELSE "
                xSql = xSql & "      CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "

                    xSql_TempTenpoTanka = ""
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "CASE M_業者企業食材.店舗新単価適用区分   "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "      WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100  "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "      WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価  "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "      ELSE M_業者企業食材.店舗新売価   "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "END "
                xSql = xSql & "        " & afCreateSql_TenpoShiireTanka("M_業者企業食材.本部新売価",xSql_TempTenpoTanka,xObjDataExistsInformation.M_TenpoShireTankaHasuSettei)

                xSql = xSql & "      ELSE "

                    xSql_TempTenpoTanka = ""
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "CASE M_業者企業食材_単価.店舗新単価適用区分 "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     WHEN 0 THEN ROUND(M_業者企業食材_単価.本部新売価*(1+M_業者企業食材_単価.店舗新売価/100)*100,0)/100 "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     WHEN 1 THEN M_業者企業食材_単価.店舗新売価+M_業者企業食材_単価.本部新売価 "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "     ELSE M_業者企業食材_単価.店舗新売価 "
                    xSql_TempTenpoTanka = xSql_TempTenpoTanka & "END "

                xSql = xSql & "        " & afCreateSql_TenpoShiireTanka("M_業者企業食材_単価.本部新売価",xSql_TempTenpoTanka,xObjDataExistsInformation.M_TenpoShireTankaHasuSettei)
                xSql = xSql & "      END"
                xSql = xSql & "      END AS 店舗売価"
            Else
'                'M_店舗仕入単価設定にレコードが存在しない場合
                 xSql = xSql & "       , CASE WHEN M_業者企業食材_単価.食材ID IS NULL THEN "
                 xSql = xSql & "             CASE "
                 xSql = xSql & "             WHEN (M_店舗.FC区分 = 1 AND WK_企業店舗食材.配送部門CD = 0) OR  (WK_配送.配送FC = 1 AND WK_企業店舗食材.配送部門CD <> 0) "
                 xSql = xSql & "                 THEN CASE TMP_M_業者企業食材.店舗単価適用区分 "
                 xSql = xSql & "                     WHEN 0 THEN ROUND(TMP_M_業者企業食材.本部売価 * (1 + TMP_M_業者企業食材.店舗売価 / 100) * 100, 0) / 100  "
                 xSql = xSql & "                     WHEN 1 THEN TMP_M_業者企業食材.店舗売価 + TMP_M_業者企業食材.本部売価  "
                 xSql = xSql & "                     ELSE TMP_M_業者企業食材.店舗売価  "
                 xSql = xSql & "                 END "
                 xSql = xSql & "             ELSE TMP_M_業者企業食材.本部売価 "
                 xSql = xSql & "             END "
                 xSql = xSql & "         ELSE  "
                 xSql = xSql & "             CASE WHEN TMP_M_業者企業食材.開始日 = '0000/00/00' THEN "
                 xSql = xSql & "               CASE "
                 xSql = xSql & "               WHEN (M_店舗.FC区分 = 1 AND WK_企業店舗食材.配送部門CD = 0) OR (WK_配送.配送FC = 1 AND WK_企業店舗食材.配送部門CD <> 0) "
                 xSql = xSql & "                   THEN CASE M_業者企業食材_単価.店舗旧単価適用区分 "
                 xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材_単価.本部旧売価 * (1 + M_業者企業食材_単価.店舗旧売価 / 100) * 100, 0) / 100 "
                 xSql = xSql & "                       WHEN 1 THEN M_業者企業食材_単価.店舗旧売価 + M_業者企業食材_単価.本部旧売価 "
                 xSql = xSql & "                       ELSE M_業者企業食材_単価.店舗旧売価 "
                 xSql = xSql & "                   END "
                 xSql = xSql & "               ELSE M_業者企業食材_単価.本部旧売価 "
                 xSql = xSql & "               END "
                 xSql = xSql & "             ELSE "
                 xSql = xSql & "                 CASE "
                 xSql = xSql & "                 WHEN (M_店舗.FC区分 = 1 AND WK_企業店舗食材.配送部門CD = 0) OR (WK_配送.配送FC = 1 AND WK_企業店舗食材.配送部門CD <> 0) "
                 xSql = xSql & "                     THEN CASE M_業者企業食材_単価.店舗新単価適用区分 "
                 xSql = xSql & "                         WHEN 0 THEN ROUND(M_業者企業食材_単価.本部新売価 * (1 + M_業者企業食材_単価.店舗新売価 / 100) * 100, 0) / 100 "
                 xSql = xSql & "                         WHEN 1 THEN M_業者企業食材_単価.店舗新売価 + M_業者企業食材_単価.本部新売価 "
                 xSql = xSql & "                         ELSE M_業者企業食材_単価.店舗新売価 "
                 xSql = xSql & "                     END "
                 xSql = xSql & "                 ELSE M_業者企業食材_単価.本部新売価 "
                 xSql = xSql & "                 END "
                 xSql = xSql & "             END "
                 xSql = xSql & "         END AS 店舗売価 "
            End If
        Else
        'M_業者企業食材_単価のレコードが使用されていない場合
' Add -E- Rev 14.1.31
            xSql = xSql & "      , TMP_M_業者企業食材.本部売価 "
            If xObjDataExistsInformation.M_TenpoShireTankaSettei Then
            'M_店舗仕入単価設定にレコードが存在する場合
                xSql_TempTenpoTanka = ""
                xSql_TempTenpoTanka = xSql_TempTenpoTanka & "CASE TMP_M_業者企業食材.店舗単価適用区分  "
                xSql_TempTenpoTanka = xSql_TempTenpoTanka & "    WHEN 0 THEN ROUND(TMP_M_業者企業食材.本部売価 * (1 + TMP_M_業者企業食材.店舗売価 / 100) * 100, 0) / 100  "
                xSql_TempTenpoTanka = xSql_TempTenpoTanka & "    WHEN 1 THEN TMP_M_業者企業食材.店舗売価 + TMP_M_業者企業食材.本部売価  "
                xSql_TempTenpoTanka = xSql_TempTenpoTanka & "    ELSE TMP_M_業者企業食材.店舗売価  "
                xSql_TempTenpoTanka = xSql_TempTenpoTanka & "    END "

                xSql = xSql & "      , " & afCreateSql_TenpoShiireTanka("TMP_M_業者企業食材.本部売価",xSql_TempTenpoTanka,xObjDataExistsInformation.M_TenpoShireTankaHasuSettei)
                xSql = xSql & "        AS 店舗売価"
            Else
                'M_店舗仕入単価設定にレコードが存在しない場合
                xSql = xSql & "       , CASE  "
                xSql = xSql & "         WHEN (M_店舗.FC区分 = 1 AND WK_企業店舗食材.配送部門CD = 0)  "
                xSql = xSql & "           OR (WK_配送.配送FC = 1 AND WK_企業店舗食材.配送部門CD <> 0)  "
                xSql = xSql & "         THEN CASE TMP_M_業者企業食材.店舗単価適用区分  "
                xSql = xSql & "              WHEN 0 THEN ROUND(TMP_M_業者企業食材.本部売価 * (1 + TMP_M_業者企業食材.店舗売価 / 100) * 100, 0) / 100  "
                xSql = xSql & "              WHEN 1 THEN TMP_M_業者企業食材.店舗売価 + TMP_M_業者企業食材.本部売価  "
                xSql = xSql & "              ELSE TMP_M_業者企業食材.店舗売価  "
                xSql = xSql & "              END  "
                xSql = xSql & "         ELSE TMP_M_業者企業食材.本部売価  "
                xSql = xSql & "         END AS 店舗売価 "
            End If
        End If
    End If
    
    xSql = xSql & "   FROM (SELECT WK_食材単価.企業CD "
    xSql = xSql & "              , WK_食材単価.店舗CD "
    xSql = xSql & "              , WK_食材単価.企業食材CD "
    xSql = xSql & "              , WK_食材単価.開始日 "
    xSql = xSql & "              , WK_食材単価.終了日 "
    xSql = xSql & "              , WK_食材単価.食材ID "
    xSql = xSql & "              , WK_食材単価.食材ID枝番 "
    xSql = xSql & "              , ISNULL(M_店舗仕入先選択.仕入先CD,0) AS 仕入先CD "
    xSql = xSql & "              , ISNULL(M_店舗仕入先選択.自動検品区分,0) AS 自動検品区分 "
    
    If xObjDataExistsInformation.M_TempobetsuShokuzaiShuryobiSettei Then
        'M_店舗別食材終了日設定にレコードが存在する場合
        If xObjDataExistsInformation.M_GyotaibetsuShokuzaiShuryobiSettei Then
            'M_業態別食材終了日設定にレコードが存在する場合
            xSql = xSql & "              , " & cfGetMinVarchar3("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_業態別食材終了日設定.取扱終了日_発注仕入", "M_店舗仕入先選択.取引終了日", "'9999/99/99'") & " AS 取扱終了日 "
            xSql = xSql & "              , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_在庫", "M_業態別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " AS 取扱終了日_在庫 "
        Else
            'M_業態別食材終了日設定にレコードが存在しない場合
            xSql = xSql & "              , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_店舗仕入先選択.取引終了日", "'9999/99/99'") & " AS 取扱終了日 "
            xSql = xSql & "              , " & cfGetMinVarchar1("M_店舗別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " AS 取扱終了日_在庫 "
        End If
    Else
        'M_店舗別食材終了日設定にレコードが存在しない場合
        If xObjDataExistsInformation.M_GyotaibetsuShokuzaiShuryobiSettei Then
            'M_業態別食材終了日設定にレコードが存在する場合
            xSql = xSql & "              , " & cfGetMinVarchar2("M_業態別食材終了日設定.取扱終了日_発注仕入", "M_店舗仕入先選択.取引終了日", "'9999/99/99'") & " AS 取扱終了日 "
            xSql = xSql & "              , " & cfGetMinVarchar1("M_業態別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " AS 取扱終了日_在庫 "
        Else
            'M_業態別食材終了日設定にレコードが存在しない場合
            xSql = xSql & "              , " & cfGetMinVarchar1("M_店舗仕入先選択.取引終了日", "'9999/99/99'") & " AS 取扱終了日 "
            xSql = xSql & "              , '9999/99/99' AS 取扱終了日_在庫 "
        End If
    End If
    xSql = xSql & "              , WK_食材単価.配送区分 "
    
    If xObjDataExistsInformation.M_HaisoTenpoSettei Then
        'M_配送店舗設定にレコードが存在する場合
        xSql = xSql & "              , CASE WHEN WK_食材単価.配送区分=1 THEN IsNull(M_配送店舗設定.配送部門CD, 0) ELSE WK_食材単価.配送部門CD END 配送部門CD "
    Else
        'M_配送店舗設定にレコードが存在しない場合
        xSql = xSql & "              , CASE WHEN WK_食材単価.配送区分=1 THEN 0 ELSE WK_食材単価.配送部門CD END 配送部門CD "
    End If
    
    xSql = xSql & "           FROM (SELECT DISTINCT "
    xSql = xSql & "                        M_店舗.企業CD "
    xSql = xSql & "                      , M_店舗.店舗CD "
    xSql = xSql & "                      , M_店舗.業態CD "
    
    If xObjDataExistsInformation.ShinShokuzai Then
        '新仕入先が設定されている食材が存在する場合
        xSql = xSql & "                  , M_食材企業単価一覧.企業食材CD "
        xSql = xSql & "                  , M_食材企業単価一覧.配送区分 "
        xSql = xSql & "                  , M_食材企業単価一覧.配送部門CD "
    Else
        '新仕入先が設定されている食材が存在しない場合
        xSql = xSql & "                  , M_企業食材.企業食材CD "
        xSql = xSql & "                  , M_企業食材.配送区分 "
        xSql = xSql & "                  , M_企業食材.配送部門CD "
    End If
    
    If (Not xObjDataExistsInformation.M_ShokuzaiTenpoTanka) And (Not xObjDataExistsInformation.M_ShokuzaiChikuTanka) Then
        'M_食材店舗単価にレコードが存在しない かつ M_食材地区単価にレコードが存在しない→CASE式は不要
        If Not xObjDataExistsInformation.ShinShokuzai Then
            '新仕入先が設定されている食材が存在しない
            xSql = xSql & "                  , '0000/00/00' AS 開始日 "
            xSql = xSql & "                  , '9999/99/99' AS 終了日 "
            xSql = xSql & "                  , M_企業食材.旧食材ID AS 食材ID"
            xSql = xSql & "                  , 0 AS 食材ID枝番 "
        Else
            xSql = xSql & "                  , M_食材企業単価一覧.開始日 "
            xSql = xSql & "                  , M_食材企業単価一覧.終了日 "
            xSql = xSql & "                  , M_食材企業単価一覧.食材ID "
            xSql = xSql & "                  , 0 AS 食材ID枝番 "
        End If
    Else
        'M_食材店舗単価にレコードが存在する 又は M_食材地区単価にレコードが存在する→CASE式が必要
        
        '開始日
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.M_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.開始日 "
        End If
        If xObjDataExistsInformation.M_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.開始日 "
        End If
        If xObjDataExistsInformation.ShinShokuzai Then
            xSql = xSql & "                             ELSE M_食材企業単価一覧.開始日 "
        Else
            xSql = xSql & "                             ELSE '0000/00/00' "
        End If
        xSql = xSql & "                         END AS 開始日 "
        
        '終了日
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.M_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.終了日 "
        End If
        If xObjDataExistsInformation.M_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.終了日 "
        End If
        If xObjDataExistsInformation.ShinShokuzai Then
            xSql = xSql & "                             ELSE M_食材企業単価一覧.終了日 "
        Else
            xSql = xSql & "                             ELSE '9999/99/99' "
        End If
        xSql = xSql & "                         END AS 終了日 "

        '食材ID
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.M_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID "
        End If
        If xObjDataExistsInformation.M_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID "
        End If
        If xObjDataExistsInformation.ShinShokuzai Then
            xSql = xSql & "                             ELSE M_食材企業単価一覧.食材ID "
        Else
            xSql = xSql & "                             ELSE M_企業食材.旧食材ID "
        End If
        xSql = xSql & "                         END AS 食材ID "
        
        '食材ID枝番
        xSql = xSql & "                      , CASE "
        If xObjDataExistsInformation.M_ShokuzaiTenpoTanka Then
            xSql = xSql & "                             WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID枝番 "
        End If
        If xObjDataExistsInformation.M_ShokuzaiChikuTanka Then
            xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID枝番 "
        End If
        xSql = xSql & "                             ELSE 0 "
        xSql = xSql & "                         END AS 食材ID枝番 "
    End If
    
    xSql = xSql & "                   FROM M_店舗 WITH (NOLOCK)"
    
    If xObjDataExistsInformation.ShinShokuzai Then
        '新仕入先が設定されている食材が存在する場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_食材企業単価一覧 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_食材企業単価一覧.企業CD "
    Else
        '新仕入先が設定されている食材が存在しない場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_企業食材 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_企業食材.企業CD "
    End If
    
    If xObjDataExistsInformation.M_ShokuzaiChikuTanka Then
        'M_食材地区単価にレコードが存在する場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_食材地区単価一覧 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_食材地区単価一覧.企業CD "
        xSql = xSql & "                    AND M_店舗.地区CD = M_食材地区単価一覧.地区CD "
        If xObjDataExistsInformation.ShinShokuzai Then
            xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材地区単価一覧.企業食材CD "
        Else
            xSql = xSql & "                    AND M_企業食材.企業食材CD = M_食材地区単価一覧.企業食材CD "
        End If
    End If
    
    If xObjDataExistsInformation.M_ShokuzaiTenpoTanka Then
        'M_食材店舗単価にレコードが存在する場合
        xSql = xSql & "                   LEFT JOIN "
        xSql = xSql & "                        M_食材店舗単価一覧 WITH (NOLOCK)"
        xSql = xSql & "                     ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD "
        xSql = xSql & "                    AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD "
        If xObjDataExistsInformation.ShinShokuzai Then
            xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材店舗単価一覧.企業食材CD "
        Else
            xSql = xSql & "                    AND M_企業食材.企業食材CD = M_食材店舗単価一覧.企業食材CD "
        End If
    End If
    
    xSql = xSql & "                ) WK_食材単価 "
    
    If xObjDataExistsInformation.M_HaisoTenpoSettei Then
        'M_配送店舗設定にレコードが存在する場合
        xSql = xSql & "           LEFT JOIN "
        xSql = xSql & "                M_配送店舗設定 WITH (NOLOCK)"
        xSql = xSql & "             ON WK_食材単価.企業CD = M_配送店舗設定.企業CD "
        xSql = xSql & "            AND WK_食材単価.店舗CD = M_配送店舗設定.店舗CD "
    End If
    
    xSql = xSql & "          LEFT JOIN "
    xSql = xSql & "                M_店舗仕入先選択 WITH (NOLOCK)"
    xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗仕入先選択.企業CD "
    
    xSql = xSql & "            AND CASE "
    If xObjDataExistsInformation.M_HaisoTenpoSettei Then
        'M_配送店舗設定にレコードが存在する場合
        xSql = xSql & "                 WHEN WK_食材単価.配送区分 = 1 AND IsNull(M_配送店舗設定.配送部門CD, 0) <> 0 THEN M_配送店舗設定.配送部門CD "
    End If
    xSql = xSql & "                     WHEN WK_食材単価.配送区分 <> 1 AND WK_食材単価.配送部門CD <> 0 THEN WK_食材単価.配送部門CD "
    xSql = xSql & "                     ELSE WK_食材単価.店舗CD "
    xSql = xSql & "                 END = M_店舗仕入先選択.店舗CD "
    
    '半製品が店舗仕入先選択のレコード分出力されるのを防止
    xSql = xSql & "            AND CASE  "
    xSql = xSql & "                WHEN WK_食材単価.食材ID = 0  "
    xSql = xSql & "                THEN 0 "
    xSql = xSql & "                ELSE M_店舗仕入先選択.仕入先CD  "
    xSql = xSql & "                END = M_店舗仕入先選択.仕入先CD "
    
    If xObjDataExistsInformation.M_TempobetsuShokuzaiShuryobiSettei Then
        'M_店舗別食材終了日設定にレコードが存在する場合
        xSql = xSql & "           LEFT JOIN "
        xSql = xSql & "                M_店舗別食材終了日設定 WITH (NOLOCK)"
        xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗別食材終了日設定.企業CD "
        xSql = xSql & "            AND WK_食材単価.店舗CD = M_店舗別食材終了日設定.店舗CD "
        xSql = xSql & "            AND WK_食材単価.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
    End If
    If xObjDataExistsInformation.M_GyotaibetsuShokuzaiShuryobiSettei Then
        'M_業態別食材終了日設定にレコードが存在する場合
        xSql = xSql & "           LEFT JOIN "
        xSql = xSql & "                M_業態別食材終了日設定 WITH (NOLOCK)"
        xSql = xSql & "             ON M_業態別食材終了日設定.企業CD = WK_食材単価.企業CD "
        xSql = xSql & "            AND M_業態別食材終了日設定.業態CD = WK_食材単価.業態CD  "
        xSql = xSql & "            AND M_業態別食材終了日設定.企業食材CD = WK_食材単価.企業食材CD "
    End If
    
    xSql = xSql & "                WHERE "
    xSql = xSql & "                    WK_食材単価.食材ID = 0  "
    xSql = xSql & "                    OR (WK_食材単価.食材ID <> 0 AND M_店舗仕入先選択.企業CD IS NOT NULL) "
    
    xSql = xSql & "        ) WK_企業店舗食材 "
    xSql = xSql & "  INNER JOIN "
    xSql = xSql & "        M_企業食材 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業食材.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = M_企業食材.企業食材CD "
    xSql = xSql & "   LEFT JOIN "
    xSql = xSql & "        M_業者企業食材 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.仕入先CD = M_業者企業食材.業者CD "
    xSql = xSql & "    AND WK_企業店舗食材.食材ID = M_業者企業食材.食材ID "
    
    If xObjDataExistsInformation.M_GyoshaKigyoShokuzai_Tanka Then
        'M_業者企業食材_単価のレコードが使用されている場合
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "        M_業者企業食材_単価 WITH (NOLOCK)"
        xSql = xSql & "     ON WK_企業店舗食材.食材ID = M_業者企業食材_単価.食材ID "
        xSql = xSql & "    AND WK_企業店舗食材.食材ID枝番 = M_業者企業食材_単価.食材ID枝番 "
    End If
    
    If vObjArgument.Select_BaikaItem Then
        '売価項目取得の場合
        xSql = xSql & "    LEFT JOIN "
        xSql = xSql & "         ( "
        xSql = xSql & "          SELECT M_業者企業食材.企業CD "
        xSql = xSql & "               , M_店舗仕入先選択.店舗CD "
        xSql = xSql & "               , M_業者企業食材.食材ID "
        xSql = xSql & "               , '0000/00/00' AS 開始日 "
        xSql = xSql & "               , M_業者企業食材.新単価開始日 AS 終了日 "
        xSql = xSql & "               , M_業者企業食材.本部旧売価 AS 本部売価 "
        xSql = xSql & "               , M_業者企業食材.店舗旧単価適用区分 AS 店舗単価適用区分 "
        xSql = xSql & "               , M_業者企業食材.店舗旧売価 AS 店舗売価 "
        xSql = xSql & "            FROM M_業者企業食材 WITH (NOLOCK)"
        xSql = xSql & "           INNER JOIN M_店舗仕入先選択 WITH(NOLOCK) "
        xSql = xSql & "              ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD  "
        xSql = xSql & "             AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
        xSql = xSql & "           UNION ALL "
        xSql = xSql & "          SELECT M_業者企業食材.企業CD "
        xSql = xSql & "               , M_店舗仕入先選択.店舗CD "
        xSql = xSql & "               , M_業者企業食材.食材ID "
        xSql = xSql & "               , M_業者企業食材.新単価開始日 AS 開始日 "
        xSql = xSql & "               , '9999/99/99' AS 終了日 "
        xSql = xSql & "               , M_業者企業食材.本部新売価 AS 本部売価 "
        xSql = xSql & "               , M_業者企業食材.店舗新単価適用区分 AS 店舗単価適用区分 "
        xSql = xSql & "               , M_業者企業食材.店舗新売価 AS 店舗売価 "
        xSql = xSql & "            FROM M_業者企業食材 WITH (NOLOCK)"
        xSql = xSql & "           INNER JOIN M_店舗仕入先選択 WITH(NOLOCK) "
        xSql = xSql & "              ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD  "
        xSql = xSql & "             AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
        xSql = xSql & "           WHERE IsNull(M_業者企業食材.新単価開始日, '9999/99/99') <> '9999/99/99' "
        xSql = xSql & "         ) AS TMP_M_業者企業食材 "
        xSql = xSql & "      ON WK_企業店舗食材.企業CD = TMP_M_業者企業食材.企業CD "
        xSql = xSql & "     AND WK_企業店舗食材.食材ID = TMP_M_業者企業食材.食材ID "
        xSql = xSql & "     AND CASE WHEN WK_企業店舗食材.配送部門CD <> 0 THEN WK_企業店舗食材.配送部門CD ELSE WK_企業店舗食材.店舗CD END = TMP_M_業者企業食材.店舗CD "
        xSql = xSql & "     AND WK_企業店舗食材.開始日 < TMP_M_業者企業食材.終了日 "
        xSql = xSql & "     AND WK_企業店舗食材.終了日 > TMP_M_業者企業食材.開始日 "
        
        If xObjDataExistsInformation.M_TenpoShireTankaSettei Then
            'M_店舗仕入単価設定にレコードが存在する場合
            xSql = xSql & "    LEFT LOOP JOIN "
            xSql = xSql & "         VM_店舗仕入単価設定 WITH(NOLOCK) "
            xSql = xSql & "      ON WK_企業店舗食材.企業CD = VM_店舗仕入単価設定.企業CD  "
            xSql = xSql & "     AND WK_企業店舗食材.店舗CD = VM_店舗仕入単価設定.店舗CD  "
            xSql = xSql & "     AND WK_企業店舗食材.仕入先CD = VM_店舗仕入単価設定.仕入先CD "
            xSql = xSql & "     AND WK_企業店舗食材.企業食材CD = VM_店舗仕入単価設定.企業食材CD "
            xSql = xSql & "     AND WK_企業店舗食材.開始日 < VM_店舗仕入単価設定.終了日 "
            xSql = xSql & "     AND WK_企業店舗食材.終了日 > VM_店舗仕入単価設定.開始日 "
        End If
        If xObjDataExistsInformation.M_TenpoShireTankaHasuSettei Then
            'M_店舗仕入単価端数設定にレコードが存在する場合
            xSql = xSql & "    LEFT LOOP JOIN "
            xSql = xSql & "         VM_店舗仕入単価端数設定 WITH(NOLOCK) "
            xSql = xSql & "      ON WK_企業店舗食材.企業CD = VM_店舗仕入単価端数設定.企業CD "
            xSql = xSql & "     AND WK_企業店舗食材.店舗CD = VM_店舗仕入単価端数設定.店舗CD  "
        End If
    End If
    
    xSql = xSql & "   LEFT JOIN "
    If xObjDataExistsInformation.M_Tenpo_Haisou Then
        'M_店舗に配送店舗が存在する場合
        xSql = xSql & "        (SELECT 企業CD "
        xSql = xSql & "              , 店舗CD "
        xSql = xSql & "              , FC区分 配送FC "
        xSql = xSql & "              , 店舗名称 AS 配送部門名称 "
        xSql = xSql & "           FROM M_店舗 WITH (NOLOCK)"
        xSql = xSql & "          WHERE 店舗区分=2 "
        xSql = xSql & "        ) WK_配送 "
    Else
        'M_店舗に配送店舗が存在しない場合
        xSql = xSql & "        (SELECT NULL AS 企業CD "
        xSql = xSql & "              , NULL AS 店舗CD "
        xSql = xSql & "              , NULL AS 配送FC "
        xSql = xSql & "              , NULL AS 配送部門名称 "
        xSql = xSql & "        ) WK_配送 "
    End If
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_配送.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.配送部門CD = WK_配送.店舗CD "
    xSql = xSql & "  INNER JOIN "
    xSql = xSql & "        M_企業 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業.企業CD "
    xSql = xSql & "  INNER JOIN "
    xSql = xSql & "        M_店舗 WITH (NOLOCK)"
    xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_店舗.企業CD "
    xSql = xSql & "    AND WK_企業店舗食材.店舗CD = M_店舗.店舗CD "
    
    If vObjArgument.Select_HaisoPatternCd Then
        '配送パターンCD取得の場合
        '配送部門配送パターン用
        xSql = xSql & "            LEFT JOIN  "
        If xObjDataExistsInformation.M_KigyoShokuzai_Haisou Or xObjDataExistsInformation.M_HaisouBumonTsuikaHaisouPattern Then
            xSql = xSql & "                (  "
            xSql = xSql & "                    SELECT "
            xSql = xSql & "                          WK_配送部門配送ﾊﾟﾀｰﾝ.企業CD "
            xSql = xSql & "                        , WK_配送部門配送ﾊﾟﾀｰﾝ.企業食材CD "
            xSql = xSql & "                        , WK_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
            xSql = xSql & "                        , CASE WK_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
            xSql = xSql & "                            WHEN 0 THEN '基本配送'  "
            xSql = xSql & "                            ELSE M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称  "
            xSql = xSql & "                            END AS 配送ﾊﾟﾀｰﾝ名称  "
            xSql = xSql & "                    FROM "
            xSql = xSql & "                        (  "
            If xObjDataExistsInformation.M_KigyoShokuzai_Haisou Then
                'M_企業食材に配送設定が存在する場合
                xSql = xSql & "                            SELECT "
                xSql = xSql & "                                  M_企業食材.企業CD "
                xSql = xSql & "                                , M_企業食材.企業食材CD "
                xSql = xSql & "                                , M_企業食材.配送部門CD "
                xSql = xSql & "                                , M_企業食材.本部配送ﾊﾟﾀｰﾝCD AS 配送ﾊﾟﾀｰﾝCD  "
                xSql = xSql & "                            FROM "
                xSql = xSql & "                                M_企業食材 WITH(NOLOCK) "
                xSql = xSql & "                            WHERE "
                xSql = xSql & "                                M_企業食材.配送区分 = 1  "
                xSql = xSql & "                                OR M_企業食材.配送部門CD <> 0  "
            End If
            If Not vObjArgument.DisableAddedDelivery Then
                If xObjDataExistsInformation.M_KigyoShokuzai_Haisou And xObjDataExistsInformation.M_HaisouBumonTsuikaHaisouPattern Then
                    xSql = xSql & "                            UNION ALL  "
                End If
                If xObjDataExistsInformation.M_HaisouBumonTsuikaHaisouPattern Then
                    'M_配送部門追加配送ﾊﾟﾀｰﾝにレコードが存在する場合
                    xSql = xSql & "                            SELECT "
                    xSql = xSql & "                                  M_配送部門追加配送ﾊﾟﾀｰﾝ.企業CD "
                    xSql = xSql & "                                , M_配送部門追加配送ﾊﾟﾀｰﾝ.企業食材CD "
                    xSql = xSql & "                                , M_配送部門追加配送ﾊﾟﾀｰﾝ.配送部門CD "
                    xSql = xSql & "                                , M_配送部門追加配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
                    xSql = xSql & "                            FROM "
                    xSql = xSql & "                                M_配送部門追加配送ﾊﾟﾀｰﾝ WITH(NOLOCK) "
                End If
            End If
            xSql = xSql & "                        ) AS WK_配送部門配送ﾊﾟﾀｰﾝ  "
            xSql = xSql & "                        LEFT JOIN M_配送ﾊﾟﾀｰﾝ WITH(NOLOCK) "
            xSql = xSql & "                            ON M_配送ﾊﾟﾀｰﾝ.企業CD = WK_配送部門配送ﾊﾟﾀｰﾝ.企業CD  "
            xSql = xSql & "                            AND M_配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = WK_配送部門配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
            xSql = xSql & "                ) AS TMP_配送部門配送ﾊﾟﾀｰﾝ "
        Else
            'M_企業食材に配送設定が存在せず、M_配送部門追加配送ﾊﾟﾀｰﾝにレコードが存在しない場合
            xSql = xSql & "                (  "
            xSql = xSql & "                    SELECT "
            xSql = xSql & "                          NULL AS 企業CD "
            xSql = xSql & "                        , NULL AS 企業食材CD "
            xSql = xSql & "                        , NULL AS 配送ﾊﾟﾀｰﾝCD "
            xSql = xSql & "                        , NULL AS 配送ﾊﾟﾀｰﾝ名称  "
            xSql = xSql & "                ) AS TMP_配送部門配送ﾊﾟﾀｰﾝ "
        End If
        xSql = xSql & "                 ON TMP_配送部門配送ﾊﾟﾀｰﾝ.企業CD = WK_企業店舗食材.企業CD "
        xSql = xSql & "                 AND TMP_配送部門配送ﾊﾟﾀｰﾝ.企業食材CD = WK_企業店舗食材.企業食材CD "
        xSql = xSql & "                 AND (WK_企業店舗食材.配送区分 = 1 OR WK_企業店舗食材.配送部門CD <> 0) "
        xSql = xSql & "                 AND WK_企業店舗食材.配送部門CD <> WK_企業店舗食材.店舗CD "
        
        '仕入先配送パターン用
        xSql = xSql & "            LEFT JOIN  "
        xSql = xSql & "                (  "
        xSql = xSql & "                    SELECT "
        xSql = xSql & "                          WK_仕入先配送ﾊﾟﾀｰﾝ.企業CD "
        xSql = xSql & "                        , WK_仕入先配送ﾊﾟﾀｰﾝ.企業食材CD "
        xSql = xSql & "                        , WK_仕入先配送ﾊﾟﾀｰﾝ.食材ID "
        xSql = xSql & "                        , WK_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                        , CASE WK_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            WHEN 0 THEN '基本配送'  "
        xSql = xSql & "                            ELSE M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝ名称  "
        xSql = xSql & "                            END AS 配送ﾊﾟﾀｰﾝ名称  "
        xSql = xSql & "                    FROM "
        xSql = xSql & "                        (  "
        xSql = xSql & "                            SELECT "
        xSql = xSql & "                                  M_業者企業食材.企業CD "
        xSql = xSql & "                                , M_業者企業食材.企業食材CD "
        xSql = xSql & "                                , M_業者企業食材.食材ID "
        xSql = xSql & "                                , M_業者企業食材.業者CD AS 仕入先CD "
        xSql = xSql & "                                , M_業者企業食材.配送ﾊﾟﾀｰﾝCD  "
        xSql = xSql & "                            FROM "
        xSql = xSql & "                                M_業者企業食材 WITH(NOLOCK) "
        If Not vObjArgument.DisableAddedDelivery Then
            If xObjDataExistsInformation.M_ShiiresakiTsuikaHaisouPattern Then
                'M_仕入先追加配送ﾊﾟﾀｰﾝにレコードが存在する場合
                xSql = xSql & "                            UNION ALL  "
                xSql = xSql & "                            SELECT "
                xSql = xSql & "                                  M_仕入先追加配送ﾊﾟﾀｰﾝ.企業CD "
                xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.企業食材CD "
                xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.食材ID "
                xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.仕入先CD "
                xSql = xSql & "                                , M_仕入先追加配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD  "
                xSql = xSql & "                            FROM "
                xSql = xSql & "                                M_仕入先追加配送ﾊﾟﾀｰﾝ WITH(NOLOCK) "
            End If
        End If
        xSql = xSql & "                        ) AS WK_仕入先配送ﾊﾟﾀｰﾝ  "
        xSql = xSql & "                        LEFT JOIN M_仕入先配送ﾊﾟﾀｰﾝ WITH(NOLOCK) "
        xSql = xSql & "                            ON M_仕入先配送ﾊﾟﾀｰﾝ.企業CD = WK_仕入先配送ﾊﾟﾀｰﾝ.企業CD  "
        xSql = xSql & "                            AND M_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD = WK_仕入先配送ﾊﾟﾀｰﾝ.仕入先CD  "
        xSql = xSql & "                            AND M_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD = WK_仕入先配送ﾊﾟﾀｰﾝ.配送ﾊﾟﾀｰﾝCD "
        xSql = xSql & "                ) AS TMP_仕入先配送ﾊﾟﾀｰﾝ "
        xSql = xSql & "                 ON TMP_仕入先配送ﾊﾟﾀｰﾝ.食材ID = WK_企業店舗食材.食材ID "
        xSql = xSql & "                 AND ((WK_企業店舗食材.配送区分 = 0 AND WK_企業店舗食材.配送部門CD = 0) OR (WK_企業店舗食材.店舗CD = WK_企業店舗食材.配送部門CD)) "
    End If
    
    If xObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Gyotai Then
        'M_使用食材選択(業態)にレコードが存在する場合
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=0) WK_業態食材 "
        xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_業態食材.企業CD "
        xSql = xSql & "    AND M_店舗.業態CD = WK_業態食材.KeyCD "
        xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_業態食材.企業食材CD "
    End If
    If xObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Tenpo Then
        'M_使用食材選択(店舗)にレコードが存在する場合
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=1) WK_店舗食材 "
        xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_店舗食材.企業CD "
        xSql = xSql & "    AND WK_企業店舗食材.店舗CD = WK_店舗食材.KeyCD "
        xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_店舗食材.企業食材CD "
    End If
    
    If xObjDataExistsInformation.M_ShokuzaibetsuHatchuSeigenSettei Then
        'M_食材別発注制限設定にレコードが存在する場合
        '店舗単位設定のみとする（※ghf020やthf390やthf410の実装に合わせる）
        xSql = xSql & "   LEFT JOIN "
        xSql = xSql & "        M_食材別発注制限設定 AS Wk_食材別発注制限設定 WITH(NOLOCK)"
        xSql = xSql & "     ON Wk_食材別発注制限設定.企業CD = WK_企業店舗食材.企業CD "
        xSql = xSql & "    AND Wk_食材別発注制限設定.企業食材CD = WK_企業店舗食材.企業食材CD "
        xSql = xSql & "    AND Wk_食材別発注制限設定.業態CD = 0 "
        xSql = xSql & "    AND Wk_食材別発注制限設定.店舗CD = WK_企業店舗食材.店舗CD "
    End If
    
    xSql = xSql & "  WHERE (   (M_企業食材.半製品区分 = 0 AND M_業者企業食材.食材ID Is Not Null) "
    xSql = xSql & "         OR M_企業食材.半製品区分 = 1 "
    xSql = xSql & "        ) "
    If xObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Gyotai Then
        'M_使用食材選択(業態)にレコードが存在する場合
        xSql = xSql & "    AND WK_業態食材.企業食材CD IS NULL "
    End If
    If xObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Tenpo Then
        'M_使用食材選択(店舗)にレコードが存在する場合
        xSql = xSql & "    AND WK_店舗食材.企業食材CD IS NULL "
    End If
    
    '生成SQLを返却
    cfGetSubQuery_TenpoShiyoShokuzai = xSql
    
    'オブジェクトを破棄
    Set xObjDataExistsInformation = Nothing

End Function

'************************************************************************
'*  関数名      : afCreateSql_TenpoShiireTanka()
'*  機能概要    : 店舗仕入単価を求めるSQLを生成
'*  引数        : vHonbuTanka                 ：本部単価
'*              : vTenpoTanka                 ：店舗単価
'*              : vM_TenpoShireTankaHasuSettei：M_店舗仕入単価端数設定のレコード有無フラグ()
'*  戻り値      : 店舗仕入単価を求めるSQL
'*  備考        : afCreateSql_TenpoShiireTankaBaseを引数を省略して呼び出すための関数
'*              : cfGetSubQuery_TenpoShiyoShokuzaiからの使用が前提、それ以外では使わない！
'*  更新履歴    : Rev 16.3.8   新規作成 by 田坂
'************************************************************************
Function afCreateSql_TenpoShiireTanka(ByVal vHonbuTanka,ByVal vTenpoTanka,ByVal vM_TenpoShireTankaHasuSettei)
    Dim xSql
    Dim xSql_TenpoTankaTekiyoFlag   '店舗単価適用フラグ(0:適用しない 1:適用する)
    Dim xSql_ShoriKubun             '端数処理区分(1:切捨て 2:四捨五入 3:切り上げ)
    Dim xSql_Ketasu                 '処理端数桁数(1:1円 2:小数第一 3:小数第二)

    xSql_TenpoTankaTekiyoFlag = "CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END "

    If vM_TenpoShireTankaHasuSettei Then
        'M_店舗仕入単価端数設定にレコードが存在する場合
        xSql_ShoriKubun = "VM_店舗仕入単価端数設定.端数処理区分"
        xSql_Ketasu = "VM_店舗仕入単価端数設定.端数桁数"
    Else
        xSql_ShoriKubun = "NULL"
        xSql_Ketasu = "NULL"
    End If

    afCreateSql_TenpoShiireTanka = afCreateSql_TenpoShiireTankaBase(vHonbuTanka _
                                                                   ,vTenpoTanka _
                                                                   ,xSql_TenpoTankaTekiyoFlag _
                                                                   ,"VM_店舗仕入単価設定.UP率" _
                                                                   ,"VM_店舗仕入単価設定.UP額" _
                                                                   ,xSql_ShoriKubun _
                                                                   ,xSql_Ketasu _
                                                                   )
End Function

'************************************************************************
'*  関数名      : afCreateSql_TenpoShiireTankaBase()
'*  機能概要    : 店舗仕入単価を求めるSQLを生成
'*  引数        : vHonbuTanka          ：本部単価
'*              : vTenpoTanka          ：店舗単価
'*              : vTenpoTankaTekiyoFlag：店舗単価適用フラグ(0:適用しない 1:適用する)
'*              : vUpRate              ：UP率
'*              : vUpMoney             ：UP額
'*              : vShoriKubun          ：処理区分(1:切捨て 2:四捨五入 3:切り上げ)
'*              : vKetasu              ：処理桁数(1:1円 2:小数第一 3:小数第二)
'*  戻り値      : 店舗仕入単価を求めるSQL
'*  備考        : 関数(fn_GetTenpoShiireTanka)を使うとレスポンスが悪い為、ASPの関数に置き換えたもの
'*              : cfGetSubQuery_TenpoShiyoShokuzaiからの使用が前提、それ以外では使わない！
'*  更新履歴    : Rev 16.3.8   新規作成 by 田坂
'************************************************************************
Function afCreateSql_TenpoShiireTankaBase(ByVal vHonbuTanka _
                                         ,ByVal vTenpoTanka _
                                         ,ByVal vTenpoTankaTekiyoFlag _
                                         ,ByVal vUpRate _
                                         ,ByVal vUpMoney _
                                         ,ByVal vShoriKubun _
                                         ,ByVal vKetasu _
                                         )
    Dim xSql
    Dim xSql_TempTanka              '計算用単価(本部単価にUP率、UP額加味、端数処理を行う)

    xSql_TempTanka = "((" & vHonbuTanka & " * " & vUpRate & ") + " & vUpMoney & ")"

    xSql = ""
    xSql = xSql &  "CASE "
    xSql = xSql &  "    WHEN " & vTenpoTankaTekiyoFlag & " = 0 THEN"
    xSql = xSql &  "       " & vHonbuTanka    '店舗単価適用しない場合、本部単価使用
    xSql = xSql &  "    WHEN (" & vUpRate & " IS NULL AND " & vUpMoney & " IS NULL) THEN "
    xSql = xSql &  "       " & vTenpoTanka    '店舗単価適用する、かつUP率,UP額の設定が無い場合、店舗単価をそのまま使用
    xSql = xSql &  "    ELSE"               '店舗単価適用する、かつUP率,UP額の設定が有る場合、UP率,UP額,端数処理区分,端数桁数の設定を反映したものを使用
    xSql = xSql &  "        CASE ISNULL(" & vShoriKubun & ",2)"
    xSql = xSql &  "            WHEN 1 THEN"    '切り捨て
    xSql = xSql &  "                CASE ISNULL(" & vKetasu & ",3)"
    xSql = xSql &  "                    WHEN 1 THEN"    '1円
    xSql = xSql &  "                        FLOOR(" & xSql_TempTanka & ")"
    xSql = xSql &  "                    WHEN 2 THEN"    '小数第1位
    xSql = xSql &  "                        FLOOR(" & xSql_TempTanka & "*10)/10"
    xSql = xSql &  "                    ELSE"           '小数第2位
    xSql = xSql &  "                        FLOOR(" & xSql_TempTanka & "*100)/100"
    xSql = xSql &  "                END"
    xSql = xSql &  "            WHEN 2 THEN"    '四捨五入
    xSql = xSql &  "                CASE ISNULL(" & vKetasu & ",3)"
    xSql = xSql &  "                    WHEN 1 THEN"    '1円
    xSql = xSql &  "                        ROUND(" & xSql_TempTanka &     ",0)"
    xSql = xSql &  "                    WHEN 2 THEN"    '小数第1位
    xSql = xSql &  "                        ROUND(" & xSql_TempTanka &  "*10,0)/10"
    xSql = xSql &  "                    ELSE"           '小数第2位
    xSql = xSql &  "                        ROUND(" & xSql_TempTanka & "*100,0)/100"
    xSql = xSql &  "                END"
    xSql = xSql &  "            ELSE"           '切り上げ
    xSql = xSql &  "                CASE ISNULL(" & vKetasu & ",3)"
    xSql = xSql &  "                    WHEN 1 THEN"    '1円
    xSql = xSql &  "                        CEILING(" & xSql_TempTanka & ")"
    xSql = xSql &  "                    WHEN 2 THEN"    '小数第1位
    xSql = xSql &  "                        CEILING(" & xSql_TempTanka & "*10)/10"
    xSql = xSql &  "                    ELSE"           '小数第2位
    xSql = xSql &  "                        CEILING(" & xSql_TempTanka & "*100)/100"
    xSql = xSql &  "                END"
    xSql = xSql &  "        END"
    xSql = xSql &  "    END"

    afCreateSql_TenpoShiireTankaBase = xSql
End Function

'************************************************************************
'*  関数名      : afGetDataExistsInformation()
'*  機能概要    : 各テーブルのレコード有無(JOINの必要有無)を取得しオブジェクトにセット
'*  引数        : ByVal vObjArgument : Argument_TenpoShiyoShokuzaiオブジェクト(IN)
'*              : ByRef rObjDataExistsInformation : DataExistsInformationForTenpoShiyoShokuzaiオブジェクト(IN/OUT)
'*  戻り値      : True：成功、False：失敗
'*  備考        : 
'*  更新履歴    : Rev 13.10.22 新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 14.4.24  企業CD取得のＦＣザー対応 By 安田
'*              : Rev 15.1.27  [M_食材別発注制限設定]の取得方法の変更 By 森川
'*              : Rev 15.3.6   M_店舗仕入単価設定有りで仕入先ログイン時、N価を取得できない不具合を修正 by 福岡
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 16.5.11  No.16_013 本部発注入力 新受発注対応 発注量制限数取得は「Condition_TenpoCd > 0」or「Select_HacchuAmountLimit = True」を前提とするように修正。
'*              :              また、[M_食材別発注制限設定]は店舗単位設定のみとする（※ghf020やthf390やthf410の実装に合わせる） By 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】SQLチューニングとして店舗指定がある場合のレコード有無チェックを修正 by 吉村
'*              : Rev 17.5.17  仕入先ログオン時に企業CDの複数指定を可能とする by 吉村
'************************************************************************
Function afGetDataExistsInformation(ByVal vObjArgument ,ByRef rObjDataExistsInformation)
    Dim xSql
    Dim xParameterList
    Dim xKigyoCd
    Dim xTenpoCd
    Dim xGyotaiCd
    Dim xChikuCd
    Dim xTempCnt
    Dim xTempTbl()
    Dim xArray
    
On Error Resume Next
    
    
    'デフォルトは各テーブルとも参照必要（参照不要とみなされない限りはFalseにしない）
    rObjDataExistsInformation.ShinShokuzai                          = True  '新食材
    rObjDataExistsInformation.M_ShokuzaiChikuTanka                  = True  'M_食材地区単価
    rObjDataExistsInformation.M_ShokuzaiTenpoTanka                  = True  'M_食材店舗単価
    rObjDataExistsInformation.M_HaisoTenpoSettei                    = True  'M_配送店舗設定
    rObjDataExistsInformation.M_TempobetsuShokuzaiShuryobiSettei    = True  'M_店舗別食材終了日設定
    rObjDataExistsInformation.M_GyotaibetsuShokuzaiShuryobiSettei   = True  'M_業態別食材終了日設定
    rObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Gyotai         = True  'M_使用食材選択(業態)
    rObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Tenpo          = True  'M_使用食材選択(店舗)
    rObjDataExistsInformation.M_TenpoShireTankaSettei               = True  'M_店舗仕入単価設定
    rObjDataExistsInformation.M_TenpoShireTankaHasuSettei           = True  'M_店舗仕入単価端数設定
    rObjDataExistsInformation.M_GyoshaKigyoShokuzai_Tanka           = True  'M_業者企業食材_単価
    rObjDataExistsInformation.M_ShokuzaibetsuHatchuSeigenSettei     = True  'M_食材別発注制限設定
    rObjDataExistsInformation.M_Tenpo_Haisou                        = True  'M_店舗(配送店舗)
    rObjDataExistsInformation.M_KigyoShokuzai_Haisou                = True  'M_企業食材(配送設定)
    rObjDataExistsInformation.M_HaisouBumonTsuikaHaisouPattern      = True  'M_配送部門追加配送ﾊﾟﾀｰﾝ
    rObjDataExistsInformation.M_ShiiresakiTsuikaHaisouPattern       = True  'M_仕入先追加配送ﾊﾟﾀｰﾝ
    
    
    'レコード有無判定用の企業CDを取得
    xKigyoCd = "0"
    If CStr(Session("Wk_ComType")) = CStr(CON_HONBU) Or CStr(Session("Wk_ComType")) = CStr(CON_TENPO) Then
        If Len(vObjArgument.Condition_KigyoCd) Then
            '企業CDが指定されていたら、指定された企業CDを使用
            xKigyoCd = CStr(vObjArgument.Condition_KigyoCd)
        Else
            '企業ログイン(本部ログインor店舗ログイン)時はセッションの企業CDを使用
            xKigyoCd = Session("wk_ComCd")
        End If
    Else
        If CStr(Session("Wk_ComType")) = CStr(CON_SIIRE) AND Len(vObjArgument.Condition_KigyoCd) Then
            '仕入先ログイン時は指定された企業CDを使用
            xKigyoCd = CStr(vObjArgument.Condition_KigyoCd)
        Else
            xKigyoCd = "0"
        End If
        If InStr(xKigyoCd, ",") > 0 Then
            xArray = Split(xKigyoCd, ",")
            If UBound(xArray) >= 10 Then
                '指定企業数が多い場合は指定なしとみなす
                xKigyoCd = "0"
            End If
        End If
    End If
    
    If xKigyoCd = "0" Then
        '企業ログイン以外で企業CDが指定されていない場合及び、企業指定数が10を超える場合は各テーブルレコード有りと見なす
        'ＡＬＬ Trueのまま終了
        afGetDataExistsInformation = True
        Exit Function
    End If
    
    'レコード有無判定用の店舗CDを取得 ※企業CD複数指定時は店舗CD無効
    xTenpoCd = 0
    If InStr(xKigyoCd, ",") = 0 Then
        '[M_食材別発注制限設定]の設定階層判定用の店舗CDを取得
        If Len(vObjArgument.Condition_TenpoCd) Then
            '指定された店舗CDを使用
            xTenpoCd = vObjArgument.Condition_TenpoCd
        End If
    End If
    
    '業態CD、地区CDを取得 ※店舗CD指定有り時のみ
    Set xParameterList = New ParameterList
    If xTenpoCd > 0 Then
        '[M_店舗]よりキー情報取得
        xSql = "SELECT [業態CD],[地区CD] FROM [M_店舗] WITH(NOLOCK) WHERE [企業CD] = ? AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
        Call xParameterList.AddNumeric(xTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
        Select Case cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "afGetDataExistsInformation(vbs_sql_shokuzai.asp)", "vbs_sql_shokuzai", False)
        Case SQL_SUCCESS
            xGyotaiCd       = xTempTbl(0, 0)
            xChikuCd        = xTempTbl(1, 0)
        Case SQL_DATA_NONE
            Call csOutputSqlLogError_Param("afGetDataExistsInformation(vbs_sql_shokuzai.asp)", xSql, xParameterList)
            Set xParameterList = Nothing
            Exit Function
        Case Else
            'SQL_NG
            Set xParameterList = Nothing
            Exit Function
        End Select
    End If
    
    'パラメータリスト生成
    xParameterList.Clear()
    xSql = ""
    If InStr(xKigyoCd, ",") = 0 Then
        xSql = xSql & "SELECT "
        xSql = xSql & "     (SELECT 1 WHERE EXISTS (SELECT * FROM M_企業食材 WITH (NOLOCK) WHERE 企業CD = ? AND  新食材ID > 0))"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)      '企業CD:Numeric(8, 0)
        If xTenpoCd > 0 Then
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材地区単価 WITH (NOLOCK) WHERE 企業CD = ? AND 地区CD = ?))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xChikuCd, 4, 0)  '地区CD:Numeric(4, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材店舗単価 WITH (NOLOCK) WHERE 企業CD = ? AND 店舗CD = ?))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_配送店舗設定 WITH (NOLOCK) WHERE 企業CD = ? AND 店舗CD = ?))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗別食材終了日設定 WITH (NOLOCK) WHERE 企業CD = ? AND 店舗CD = ?))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_業態別食材終了日設定 WITH (NOLOCK) WHERE 企業CD = ? AND 業態CD = ?))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xGyotaiCd, 4, 0) '業態CD:Numeric(4, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD = ? AND KeyCD = ? AND 区分 = 0))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xGyotaiCd, 4, 0) '業態CD:Numeric(4, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD = ? AND KeyCD = ? AND 区分 = 1))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗仕入単価設定 WITH (NOLOCK) WHERE 企業CD = ?))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗仕入単価端数設定 WITH (NOLOCK) WHERE 企業CD = ?))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          '企業CD:Numeric(8, 0)
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材地区単価一覧 WITH(NOLOCK) WHERE 企業CD = ? AND 地区CD = ? AND 食材ID枝番 > 0)"
            xSql = xSql & "                  OR EXISTS (SELECT * FROM M_食材店舗単価一覧 WITH(NOLOCK) WHERE 企業CD = ? AND 店舗CD = ? AND 食材ID枝番 > 0))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xChikuCd, 4, 0)  '地区CD:Numeric(4, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
            '食材別発注制限設定
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材別発注制限設定 WITH (NOLOCK) WHERE 企業CD = ? AND 業態CD = 0 AND 店舗CD = ? AND 店舗CD <> 0"
            xSql = xSql & "                                      AND EXISTS (SELECT * FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE 企業CD = M_食材別発注制限設定.企業CD AND 発注入力制限機能 = 1)"
            xSql = xSql & "                            ))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)  '企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xTenpoCd, 4, 0)  '店舗CD:Numeric(4, 0)
        Else
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材地区単価 WITH (NOLOCK) WHERE 企業CD = ?))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材店舗単価 WITH (NOLOCK) WHERE 企業CD = ?))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_配送店舗設定 WITH (NOLOCK) WHERE 企業CD = ?))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗別食材終了日設定 WITH (NOLOCK) WHERE 企業CD = ?))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_業態別食材終了日設定 WITH (NOLOCK) WHERE 企業CD = ?))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD = ? AND 区分 = 0))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD = ? AND 区分 = 1))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗仕入単価設定 WITH (NOLOCK) WHERE 企業CD = ?))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗仕入単価端数設定 WITH (NOLOCK) WHERE 企業CD = ?))"
            xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材地区単価一覧 WITH(NOLOCK) WHERE 企業CD = ? AND 食材ID枝番 > 0)"
            xSql = xSql & "                  OR EXISTS (SELECT * FROM M_食材店舗単価一覧 WITH(NOLOCK) WHERE 企業CD = ? AND 食材ID枝番 > 0))"
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_食材地区単価.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_食材店舗単価.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_配送店舗設定.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_店舗別食材終了日設定.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_業態別食材終了日設定.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_使用食材選択.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_使用食材選択.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_店舗仕入単価設定.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_店舗仕入単価端数設定.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_食材地区単価一覧.企業CD:Numeric(8, 0)
            Call xParameterList.AddNumeric(xKigyoCd, 8, 0)          'M_食材店舗単価一覧.企業CD:Numeric(8, 0)
            '食材別発注制限設定
            If vObjArgument.Select_HacchuAmountLimit Then
                xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_食材別発注制限設定 WITH (NOLOCK) WHERE 企業CD = ? AND 業態CD = 0 AND 店舗CD <> 0"
                xSql = xSql & "                                      AND EXISTS (SELECT * FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE 企業CD = M_食材別発注制限設定.企業CD AND 発注入力制限機能 = 1)"
                xSql = xSql & "                            ))"
                Call xParameterList.AddNumeric(xKigyoCd, 8, 0)      'M_食材別発注制限設定.企業CD:Numeric(8, 0)
            Else
                xSql = xSql & "    ,(SELECT 0)"
            End If
        End If
        xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_店舗 WITH (NOLOCK) WHERE 企業CD = ? AND 店舗区分=2))"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)      '企業CD:Numeric(8, 0)
        xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_企業食材 WITH (NOLOCK) WHERE 企業CD = ? AND (配送区分 = 1 OR 配送部門CD <> 0)))"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)      '企業CD:Numeric(8, 0)
        xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_配送部門追加配送ﾊﾟﾀｰﾝ WITH (NOLOCK) WHERE 企業CD = ?))"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)      '企業CD:Numeric(8, 0)
        xSql = xSql & "    ,(SELECT 1 WHERE EXISTS (SELECT * FROM M_仕入先追加配送ﾊﾟﾀｰﾝ WITH (NOLOCK) WHERE 企業CD = ?))"
        Call xParameterList.AddNumeric(xKigyoCd, 8, 0)      '企業CD:Numeric(8, 0)
    Else
        '企業CD複数指定時
        Dim xIdx
        Dim xSqlParams
        Dim xParamsCount
        Dim xParamsIdx
        
        xSqlParams = ""
        For xIdx = 0 To UBound(xArray)
            If xIdx > 0 Then
                xSqlParams = xSqlParams & ","
            End If
            xSqlParams = xSqlParams & "?"
        Next
        
        xSql = xSql & "SELECT"
        xSql = xSql & " (CASE WHEN EXISTS (SELECT * FROM M_企業食材 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND 新食材ID > 0) THEN 1 ELSE 0 END) AS 有無_新食材"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_食材地区単価 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & "))              THEN 1 ELSE 0 END) AS 有無_M_食材地区単価"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_食材店舗単価 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & "))              THEN 1 ELSE 0 END) AS 有無_M_食材店舗単価"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_配送店舗設定 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & "))              THEN 1 ELSE 0 END) AS 有無_M_配送店舗設定"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_店舗別食材終了日設定 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & "))      THEN 1 ELSE 0 END) AS 有無_M_店舗別食材終了日設定"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_業態別食材終了日設定 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & "))      THEN 1 ELSE 0 END) AS 有無_M_業態別食材終了日設定"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND 区分 = 0) THEN 1 ELSE 0 END) AS 有無_M_使用食材選択_業態"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND 区分 = 1) THEN 1 ELSE 0 END) AS 有無_M_使用食材選択_店舗"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_店舗仕入単価設定 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & "))          THEN 1 ELSE 0 END) AS 有無_M_店舗仕入単価設定"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_店舗仕入単価端数設定 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & "))      THEN 1 ELSE 0 END) AS 有無_M_店舗仕入単価端数設定"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_食材地区単価一覧 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND 食材ID枝番 > 0)"
        xSql = xSql & "         OR EXISTS (SELECT * FROM M_食材店舗単価一覧 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND 食材ID枝番 > 0) THEN 1 ELSE 0 END) AS 有無_業者企業食材_単価"
        If vObjArgument.Select_HacchuAmountLimit Then
            xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_食材別発注制限設定 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND 業態CD = 0 AND 店舗CD <> 0"
            xSql = xSql & "        AND EXISTS (SELECT * FROM M_発注ｺﾝﾄﾛｰﾙ WITH(NOLOCK) WHERE 企業CD = M_食材別発注制限設定.企業CD AND 発注入力制限機能 = 1)) THEN 1 ELSE 0 END) AS 有無_食材別発注制限設定"
        Else
            xSql = xSql & ",(SELECT 0) AS 有無_食材別発注制限設定"
        End If
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_店舗 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND 店舗区分=2) THEN 1 ELSE 0 END) AS 有無_配送店舗"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_企業食材 WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ") AND (配送区分 = 1 OR 配送部門CD <> 0)) THEN 1 ELSE 0 END) AS 有無_M_企業食材_配送設定"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_配送部門追加配送ﾊﾟﾀｰﾝ WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ")) THEN 1 ELSE 0 END) AS 有無_M_配送部門追加配送ﾊﾟﾀｰﾝ"
        xSql = xSql & ",(CASE WHEN EXISTS (SELECT * FROM M_仕入先追加配送ﾊﾟﾀｰﾝ WITH (NOLOCK) WHERE 企業CD IN (" & xSqlParams & ")) THEN 1 ELSE 0 END) AS 有無_M_仕入先追加配送ﾊﾟﾀｰﾝ"
        
        If vObjArgument.Select_HacchuAmountLimit Then
            xParamsCount = 17
        Else
            xParamsCount = 16
        End If
        
        For xParamsIdx = 1 To xParamsCount
            For xIdx = 0 To UBound(xArray)
                Call xParameterList.AddNumeric(Trim(xArray(xIdx)), 8, 0)    '企業CD, numeric(8, 0)
            Next
        Next 
    End If
    
    'SQL実行
    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "afGetDataExistsInformation(vbs_sql_shokuzai.asp)", "vbs_sql_shokuzai", False)
    Case SQL_NG
        Set xParameterList = Nothing
        Exit Function
    Case SQL_DATA_NONE
        Call csOutputSqlLogError_Param("afGetDataExistsInformation(vbs_sql_shokuzai.asp)", xSql, xParameterList)
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_SUCCESS
        
        '指定の企業（、店舗）単位でデータが無かったテーブルはFalse、データありはTrue
        rObjDataExistsInformation.ShinShokuzai                              = (cfNullToDefault(xTempTbl( 0, 0), 0) = 1)   '新食材
        rObjDataExistsInformation.M_ShokuzaiChikuTanka                      = (cfNullToDefault(xTempTbl( 1, 0), 0) = 1)   'M_食材地区単価
        rObjDataExistsInformation.M_ShokuzaiTenpoTanka                      = (cfNullToDefault(xTempTbl( 2, 0), 0) = 1)   'M_食材店舗単価
        rObjDataExistsInformation.M_HaisoTenpoSettei                        = (cfNullToDefault(xTempTbl( 3, 0), 0) = 1)   'M_配送店舗設定
        rObjDataExistsInformation.M_TempobetsuShokuzaiShuryobiSettei        = (cfNullToDefault(xTempTbl( 4, 0), 0) = 1)   'M_店舗別食材終了日設定
        rObjDataExistsInformation.M_GyotaibetsuShokuzaiShuryobiSettei       = (cfNullToDefault(xTempTbl( 5, 0), 0) = 1)   'M_業態別食材終了日設定
        rObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Gyotai             = (cfNullToDefault(xTempTbl( 6, 0), 0) = 1)   'M_使用食材選択(業態)
        rObjDataExistsInformation.M_ShiyoShokuzaiSentaku_Tenpo              = (cfNullToDefault(xTempTbl( 7, 0), 0) = 1)   'M_使用食材選択(店舗)
        rObjDataExistsInformation.M_TenpoShireTankaSettei                   = (cfNullToDefault(xTempTbl( 8, 0), 0) = 1)   'M_店舗仕入単価設定
        rObjDataExistsInformation.M_TenpoShireTankaHasuSettei               = (cfNullToDefault(xTempTbl( 9, 0), 0) = 1)   'M_店舗仕入単価端数設定
        rObjDataExistsInformation.M_GyoshaKigyoShokuzai_Tanka               = (cfNullToDefault(xTempTbl(10, 0), 0) = 1)   'M_業者企業食材_単価
        rObjDataExistsInformation.M_ShokuzaibetsuHatchuSeigenSettei         = (cfNullToDefault(xTempTbl(11, 0), 0) = 1)   'M_食材別発注制限設定
        rObjDataExistsInformation.M_Tenpo_Haisou                            = (cfNullToDefault(xTempTbl(12, 0), 0) = 1)   'M_店舗(配送店舗)
        rObjDataExistsInformation.M_KigyoShokuzai_Haisou                    = (cfNullToDefault(xTempTbl(13, 0), 0) = 1)   'M_企業食材(配送設定)
        rObjDataExistsInformation.M_HaisouBumonTsuikaHaisouPattern          = (cfNullToDefault(xTempTbl(14, 0), 0) = 1)   'M_配送部門追加配送ﾊﾟﾀｰﾝ
        rObjDataExistsInformation.M_ShiiresakiTsuikaHaisouPattern           = (cfNullToDefault(xTempTbl(15, 0), 0) = 1)   'M_仕入先追加配送ﾊﾟﾀｰﾝ
        
        afGetDataExistsInformation = True
    End Select
    
    
    Set xParameterList = Nothing

End Function

'************************************************************************
'*  クラス名    : DataExistsInformationForTenpoShiyoShokuzai
'*  機能概要    : 各テーブルのレコード有無の保持用
'*  備考        : cfGetSubQuery_TenpoShiyoShokuzai内で使用
'*  更新履歴    : Rev 13.10.22 新規作成 by 田坂
'*              : Rev 14.3.27  発注量制限数追加 by 田坂
'*              : Rev 15.1.27  [M_食材別発注制限設定]の取得方法の変更 By 森川
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 16.5.11  No.16_013 本部発注入力 新受発注対応 [M_食材別発注制限設定]は店舗単位設定のみとする（※ghf020やthf390やthf410の実装に合わせる） By 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】配送店舗有無を追加 by 吉村
'************************************************************************
Class DataExistsInformationForTenpoShiyoShokuzai
    
    ' コンストラクタ
    Private Sub Class_Initialize
      ' 処理
        Call Clear
    End Sub
    
    Public ShinShokuzai                             '新食材
    Public M_ShokuzaiChikuTanka                     'M_食材地区単価
    Public M_ShokuzaiTenpoTanka                     'M_食材店舗単価
    Public M_HaisoTenpoSettei                       'M_配送店舗設定
    Public M_TempobetsuShokuzaiShuryobiSettei       'M_店舗別食材終了日設定
    Public M_GyotaibetsuShokuzaiShuryobiSettei      'M_業態別食材終了日設定
    Public M_ShiyoShokuzaiSentaku_Gyotai            'M_使用食材選択(業態)
    Public M_ShiyoShokuzaiSentaku_Tenpo             'M_使用食材選択(店舗)
    Public M_TenpoShireTankaSettei                  'M_店舗仕入単価設定
    Public M_TenpoShireTankaHasuSettei              'M_店舗仕入単価端数設定
    Public M_GyoshaKigyoShokuzai_Tanka              'M_業者企業食材_単価
    Public M_ShokuzaibetsuHatchuSeigenSettei        'M_食材別発注制限設定
    Public M_Tenpo_Haisou                           'M_店舗(配送店舗)
    Public M_KigyoShokuzai_Haisou                   'M_企業食材(配送設定)
    Public M_HaisouBumonTsuikaHaisouPattern         'M_配送部門追加配送ﾊﾟﾀｰﾝ
    Public M_ShiiresakiTsuikaHaisouPattern          'M_仕入先追加配送ﾊﾟﾀｰﾝ
    
    'クリア
    Private Sub Clear
        ShinShokuzai                                = True '新食材
        M_ShokuzaiChikuTanka                        = True 'M_食材地区単価
        M_ShokuzaiTenpoTanka                        = True 'M_食材店舗単価
        M_HaisoTenpoSettei                          = True 'M_配送店舗設定
        M_TempobetsuShokuzaiShuryobiSettei          = True 'M_店舗別食材終了日設定
        M_GyotaibetsuShokuzaiShuryobiSettei         = True 'M_業態別食材終了日設定
        M_ShiyoShokuzaiSentaku_Gyotai               = True 'M_使用食材選択(業態)
        M_ShiyoShokuzaiSentaku_Tenpo                = True 'M_使用食材選択(店舗)
        M_TenpoShireTankaSettei                     = True 'M_店舗仕入単価設定
        M_TenpoShireTankaHasuSettei                 = True 'M_店舗仕入単価端数設定
        M_GyoshaKigyoShokuzai_Tanka                 = True 'M_業者企業食材_単価
        M_ShokuzaibetsuHatchuSeigenSettei           = True 'M_食材別発注制限設定
        M_Tenpo_Haisou                              = True 'M_店舗(配送店舗)
        M_KigyoShokuzai_Haisou                      = True 'M_企業食材(配送設定)
        M_HaisouBumonTsuikaHaisouPattern            = True 'M_配送部門追加配送ﾊﾟﾀｰﾝ
        M_ShiiresakiTsuikaHaisouPattern             = True 'M_仕入先追加配送ﾊﾟﾀｰﾝ
    End Sub
    
End Class

'************************************************************************
'*  クラス名  : Argument_KigyoGyotaiShokuzai
'*  機能概要  : cfGetSubQuery_KigyoGyotaiShokuzaiの引数用
'*  備考      :
'*  更新履歴  : Rev 2013.11.25 新規作成 by 福岡
'*            : Rev 2014. 8.20 半製品取扱開始日、終了日に対応 by 鈴木
'************************************************************************
Class Argument_KigyoGyotaiShokuzai
    
    ' コンストラクタ
    Private Sub Class_Initialize
      ' 処理
        Call Clear
    End Sub
    
    ' デストラクタ
    Private Sub Class_Terminate
      ' 処理
    End Sub
    
  '************************************************************************
  ' 取得可能項目
  ' 変数をTrueにする事で配下の項目名が取得項目に加わる
    Public Select_KigyoItem                 '企業項目
    Public Select_ShiiresakiItem            '仕入先項目
  '************************************************************************
    '==================================================================
    '   必ず取得する項目(ここから)
    '==================================================================
        '企業CD
        '業態CD
        '業態名称
        '企業食材CD
    '==================================================================
    '   必ず取得する項目(ここまで)
    '==================================================================
    
    '==================================================================
    '企業項目
    '
    '   新仕入先開始日による新旧が無い項目(ここから)
    '   Select_KigyoItem = True とした場合、取得可
    '==================================================================
        '企業名称
        '企業食材名称
        '企業食材ｶﾅ名称
        '半製品区分
        '新仕入先開始日
        '大分類CD
        '中分類CD
        '配送部門CD
        '調理単位CD
        '廃棄率
        '仕入区分
        '経費区分
        '棚番CD
        '本部在庫単位
        '本部発注単位
        '本部入数
        '振替単価
        '更新日付
        '調理倍率
        '半製品取扱開始日
        '半製品取扱終了日
    '==================================================================
    '   新仕入先開始日による新旧が無い項目(ここまで)
    '==================================================================
    
    '==================================================================
    '仕入先項目
    '
    '   新仕入先開始日による新旧が有る項目(ここから)
    '   Select_ShiiresakiItem = True とした場合、取得可
    '==================================================================
        '仕入先CD
        '業者食材CD
        '業者食材名称
        '業者食材ｶﾅ名称
        '規格
        '規格ｶﾅ名称
        '取扱開始日
        '取扱終了日
        '取扱終了日_在庫
        '新単価開始日
        '本部旧売価
        '本部新売価
        '店舗旧売価
        '店舗新売価
        '店舗旧売価 元店舗旧売価
        '店舗新売価 元店舗新売価
        '単価単位
        '発注入数
        '発注単位
        '消費税区分
        '諸口区分
        '相場品区分
        '新二次店開始日
        '二次店仕入先CD
        '二次店新仕入先CD
        '新仕入先CD
        '新業者食材CD
        '新業者食材名称 
        '新業者食材ｶﾅ名称
        '新規格
        '新規格ｶﾅ名称
        '新取扱開始日
        '新取扱終了日
        '新新単価開始日
        '新本部旧売価
        '新本部新売価
        '新店舗旧売価
        '新店舗新売価
        '元新店舗旧売価
        '元新店舗新売価
        '新単価単位
        '新発注入数
        '新発注単位
        '新消費税区分
        '新諸口区分
        '新相場品区分
        '新新二次店開始日
        '新二次店仕入先CD
        '新二次店新仕入先CD
    '==================================================================
    '   新仕入先開始日による新旧が有る項目(ここまで)
    '==================================================================
    
    'クリア
    Public Sub Clear
        Select_KigyoItem         = False '企業項目
        Select_ShiiresakiItem    = False '仕入先項目
    End Sub

End Class

'************************************************************************
'*  関数名      : cfGetSubQuery_KigyoGyotaiShokuzai()
'*  機能概要    : 企業業態食材のサブクエリを生成
'*  引数        : ByVal vObjSelectItem : Argument_KigyoGyotaiShokuzaiオブジェクト(IN)
'*  戻り値      : SQL文字列
'*  備考        : VM_企業業態食材を共通関数化
'*  更新履歴    : Rev 13.11.25 新規作成 by 福岡
'*              : Rev 14.8.20  半製品取扱開始日、終了日に対応 by 鈴木
'*              : Rev 14.8.27  業態にも取扱終了日_在庫を追加 by 吉村
'*              : Rev 15.2.25  新取扱終了日の取得方法修正 by 酒匂
'*              : Rev 15.3.20  取得項目に配送区分を追加 by 福岡
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************
Function cfGetSubQuery_KigyoGyotaiShokuzai(ByVal vObjArgument)
    Dim xSql
    Dim xTempTbl
    
    xSql = ""
    xSql = xSql & " SELECT  "
    xSql = xSql & "      VM_企業業態食材WK.企業CD "
    xSql = xSql & "     ,VM_企業業態食材WK.業態CD "
    xSql = xSql & "     ,VM_企業業態食材WK.業態名称 "
    xSql = xSql & "     ,VM_企業業態食材WK.企業食材CD "
    
    If vObjArgument.Select_KigyoItem Then
        '企業項目取得の場合
        xSql = xSql & "     ,VM_企業業態食材WK.企業名称 "
        xSql = xSql & "     ,VM_企業業態食材WK.企業食材名称 "
        xSql = xSql & "     ,VM_企業業態食材WK.企業食材ｶﾅ名称 "
        xSql = xSql & "     ,VM_企業業態食材WK.半製品区分 "
        xSql = xSql & "     ,VM_企業業態食材WK.新仕入先開始日 "
        xSql = xSql & "     ,VM_企業業態食材WK.大分類CD "
        xSql = xSql & "     ,VM_企業業態食材WK.中分類CD "
        xSql = xSql & "     ,VM_企業業態食材WK.配送部門CD "
        xSql = xSql & "     ,VM_企業業態食材WK.調理単位CD "
        xSql = xSql & "     ,VM_企業業態食材WK.廃棄率 "
        xSql = xSql & "     ,VM_企業業態食材WK.仕入区分 "
        xSql = xSql & "     ,VM_企業業態食材WK.経費区分 "
        xSql = xSql & "     ,VM_企業業態食材WK.棚番CD "
        xSql = xSql & "     ,VM_企業業態食材WK.本部在庫単位 "
        xSql = xSql & "     ,VM_企業業態食材WK.本部発注単位 "
        xSql = xSql & "     ,VM_企業業態食材WK.本部入数 "
        xSql = xSql & "     ,VM_企業業態食材WK.振替単価 "
        xSql = xSql & "     ,VM_企業業態食材WK.更新日付 "
        xSql = xSql & "     ,VM_企業業態食材WK.調理倍率 "
        xSql = xSql & "     ,VM_企業業態食材WK.半製品取扱開始日 "
        xSql = xSql & "     ,VM_企業業態食材WK.半製品取扱終了日 "
        xSql = xSql & "     ,VM_企業業態食材WK.配送区分 "
    End If
    
    If vObjArgument.Select_ShiiresakiItem Then
        '仕入先項目取得の場合
        xSql = xSql & "     ,M_業者企業食材.業者CD AS 仕入先CD "
        xSql = xSql & "     ,M_業者企業食材.業者食材CD "
        xSql = xSql & "     ,M_業者企業食材.業者食材名称 "
        xSql = xSql & "     ,M_業者企業食材.業者食材ｶﾅ名称 "
        xSql = xSql & "     ,M_業者企業食材.規格 "
        xSql = xSql & "     ,M_業者企業食材.規格ｶﾅ名称 "
        xSql = xSql & "     ,CASE WHEN VM_企業業態食材WK.半製品区分 = 1"
        xSql = xSql & "           THEN IsNull(VM_企業業態食材WK.半製品取扱開始日,'0000/00/00')"
        xSql = xSql & "           ELSE IsNull(M_業者企業食材.取扱開始日,'0000/00/00')"
        xSql = xSql & "       END AS 取扱開始日"
        xSql = xSql & "     ,CASE WHEN VM_企業業態食材WK.半製品区分 = 1"
        xSql = xSql & "           THEN " & cfGetMinVarchar1("VM_企業業態食材WK.半製品取扱終了日", "'9999/99/99'")
        xSql = xSql & "           ELSE " & cfGetMinVarchar2("業態別食材終了日設定.取扱終了日_発注仕入", "M_業者企業食材.取扱終了日", "'9999/99/99'")
        xSql = xSql & "       END AS 取扱終了日"
        xSql = xSql & "     ,IsNull(業態別食材終了日設定.取扱終了日_在庫, '9999/99/99') AS 取扱終了日_在庫 "
        xSql = xSql & "     ,M_業者企業食材.新単価開始日 "
        xSql = xSql & "     ,M_業者企業食材.本部旧売価 "
        xSql = xSql & "     ,M_業者企業食材.本部新売価 "
        xSql = xSql & "     ,CASE M_業者企業食材.店舗旧単価適用区分  "
        xSql = xSql & "      WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
        xSql = xSql & "      WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
        xSql = xSql & "      ELSE M_業者企業食材.店舗旧売価 END 店舗旧売価 "
        xSql = xSql & "     ,CASE M_業者企業食材.店舗新単価適用区分  "
        xSql = xSql & "      WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
        xSql = xSql & "      WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
        xSql = xSql & "      ELSE M_業者企業食材.店舗新売価 END 店舗新売価 "
        xSql = xSql & "     ,M_業者企業食材.店舗旧売価 元店舗旧売価 "
        xSql = xSql & "     ,M_業者企業食材.店舗新売価 元店舗新売価 "
        xSql = xSql & "     ,M_業者企業食材.単価単位 "
        xSql = xSql & "     ,M_業者企業食材.発注入数 "
        xSql = xSql & "     ,M_業者企業食材.発注単位 "
        xSql = xSql & "     ,M_業者企業食材.消費税区分 "
        xSql = xSql & "     ,M_業者企業食材.諸口区分 "
        xSql = xSql & "     ,M_業者企業食材.相場品区分 "
        xSql = xSql & "     ,M_業者企業食材.新二次店開始日 "
        xSql = xSql & "     ,M_業者企業食材.二次店仕入先CD "
        xSql = xSql & "     ,M_業者企業食材.新二次店仕入先CD    二次店新仕入先CD "
        xSql = xSql & "     ,新M_業者企業食材.業者CD AS 新仕入先CD "
        xSql = xSql & "     ,新M_業者企業食材.業者食材CD AS 新業者食材CD "
        xSql = xSql & "     ,新M_業者企業食材.業者食材名称    新業者食材名称  "
        xSql = xSql & "     ,新M_業者企業食材.業者食材ｶﾅ名称    新業者食材ｶﾅ名称 "
        xSql = xSql & "     ,新M_業者企業食材.規格    新規格 "
        xSql = xSql & "     ,新M_業者企業食材.規格ｶﾅ名称    新規格ｶﾅ名称 "
        xSql = xSql & "     ,新M_業者企業食材.取扱開始日    新取扱開始日 "
        xSql = xSql & "     ,CASE WHEN VM_企業業態食材WK.半製品区分 = 1"
        xSql = xSql & "           THEN " & cfGetMinVarchar1("VM_企業業態食材WK.半製品取扱終了日", "'9999/99/99'")
        xSql = xSql & "           ELSE " & cfGetMinVarchar2("業態別食材終了日設定.取扱終了日_発注仕入", "新M_業者企業食材.取扱終了日", "'9999/99/99'")
        xSql = xSql & "       END AS 新取扱終了日"
        xSql = xSql & "     ,新M_業者企業食材.新単価開始日    新新単価開始日 "
        xSql = xSql & "     ,新M_業者企業食材.本部旧売価    新本部旧売価 "
        xSql = xSql & "     ,新M_業者企業食材.本部新売価    新本部新売価 "
        xSql = xSql & "     ,CASE 新M_業者企業食材.店舗旧単価適用区分  "
        xSql = xSql & "      WHEN 0 THEN ROUND(新M_業者企業食材.本部旧売価*(1+新M_業者企業食材.店舗旧売価/100)*100,0)/100 "
        xSql = xSql & "      WHEN 1 THEN 新M_業者企業食材.店舗旧売価+新M_業者企業食材.本部旧売価 "
        xSql = xSql & "      ELSE 新M_業者企業食材.店舗旧売価 END 新店舗旧売価 "
        xSql = xSql & "     ,CASE 新M_業者企業食材.店舗新単価適用区分  "
        xSql = xSql & "      WHEN 0 THEN ROUND(新M_業者企業食材.本部新売価*(1+新M_業者企業食材.店舗新売価/100)*100,0)/100 "
        xSql = xSql & "      WHEN 1 THEN 新M_業者企業食材.店舗新売価+新M_業者企業食材.本部新売価 "
        xSql = xSql & "      ELSE 新M_業者企業食材.店舗新売価 END 新店舗新売価 "
        xSql = xSql & "     ,新M_業者企業食材.店舗旧売価 元新店舗旧売価 "
        xSql = xSql & "     ,新M_業者企業食材.店舗新売価 元新店舗新売価 "
        xSql = xSql & "     ,新M_業者企業食材.単価単位    新単価単位 "
        xSql = xSql & "     ,新M_業者企業食材.発注入数    新発注入数 "
        xSql = xSql & "     ,新M_業者企業食材.発注単位    新発注単位 "
        xSql = xSql & "     ,新M_業者企業食材.消費税区分    新消費税区分 "
        xSql = xSql & "     ,新M_業者企業食材.諸口区分  新諸口区分 "
        xSql = xSql & "     ,新M_業者企業食材.相場品区分  新相場品区分 "
        xSql = xSql & "     ,新M_業者企業食材.新二次店開始日    新新二次店開始日 "
        xSql = xSql & "     ,新M_業者企業食材.二次店仕入先CD    新二次店仕入先CD "
        xSql = xSql & "     ,新M_業者企業食材.新二次店仕入先CD    新二次店新仕入先CD "
    End If
    
    xSql = xSql & " FROM  "
    xSql = xSql & "     (SELECT  "
    xSql = xSql & "         M_業態.企業CD "
    xSql = xSql & "         ,M_企業.企業名称 "
    xSql = xSql & "         ,M_業態.業態CD "
    xSql = xSql & "         ,M_企業食材.企業食材CD "
    xSql = xSql & "         ,M_企業食材.企業食材名称 "
    xSql = xSql & "         ,M_企業食材.企業食材ｶﾅ名称 "
    xSql = xSql & "         ,M_企業食材.半製品区分 "
    xSql = xSql & "         ,M_業態.業態名称 "
    xSql = xSql & "         ,M_企業食材.更新日付 "
    xSql = xSql & "         ,M_企業食材.新仕入先開始日 "
    xSql = xSql & "         ,M_企業食材.旧食材ID "
    xSql = xSql & "         ,M_企業食材.新食材ID "
    xSql = xSql & "         ,M_企業食材.大分類CD "
    xSql = xSql & "         ,M_企業食材.中分類CD "
    xSql = xSql & "         ,M_企業食材.配送部門CD "
    xSql = xSql & "         ,M_企業食材.調理単位CD "
    xSql = xSql & "         ,M_企業食材.調理倍率 "
    xSql = xSql & "         ,M_企業食材.廃棄率 "
    xSql = xSql & "         ,M_企業食材.仕入区分 "
    xSql = xSql & "         ,M_企業食材.経費区分 "
    xSql = xSql & "         ,M_企業食材.棚番CD "
    xSql = xSql & "         ,M_企業食材.本部在庫単位 "
    xSql = xSql & "         ,M_企業食材.本部発注単位 "
    xSql = xSql & "         ,M_企業食材.本部入数 "
    xSql = xSql & "         ,M_企業食材.振替単価 "
    xSql = xSql & "         ,M_企業食材.半製品取扱開始日 "
    xSql = xSql & "         ,M_企業食材.半製品取扱終了日 "
    xSql = xSql & "         ,M_企業食材.配送区分 "
    xSql = xSql & "     FROM  "
    xSql = xSql & "         M_業態 WITH (NOLOCK) "
    xSql = xSql & "     INNER JOIN "
    xSql = xSql & "         M_企業食材 WITH (NOLOCK) "
    xSql = xSql & "     LEFT JOIN "
    xSql = xSql & "         M_業者企業食材 WITH (NOLOCK) "
    xSql = xSql & "     ON "
    xSql = xSql & "         M_企業食材.企業CD = M_業者企業食材.企業CD "
    xSql = xSql & "     AND "
    xSql = xSql & "         case when 新仕入先開始日 <= REPLACE(CONVERT(varchar,GETDATE(),120),'-','/')  "
    xSql = xSql & "         then M_企業食材.新食材ID  else M_企業食材.旧食材ID end = M_業者企業食材.食材ID "
    xSql = xSql & "     AND "
    xSql = xSql & "         M_企業食材.企業食材CD = M_業者企業食材.企業食材CD "
    xSql = xSql & "     ON "
    xSql = xSql & "         M_業態.企業CD = M_企業食材.企業CD "
    xSql = xSql & "     INNER JOIN "
    xSql = xSql & "         M_企業 WITH(NOLOCK) "
    xSql = xSql & "     ON "
    xSql = xSql & "         M_業態.企業CD = M_企業.企業CD "
    xSql = xSql & "     LEFT JOIN "
    xSql = xSql & "         (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=0) WK_業者使用食材 "
    xSql = xSql & "     ON "
    xSql = xSql & "         M_企業食材.企業CD=WK_業者使用食材.企業CD "
    xSql = xSql & "     AND "
    xSql = xSql & "         M_業態.業態CD=WK_業者使用食材.KeyCD "
    xSql = xSql & "     AND "
    xSql = xSql & "         M_企業食材.企業食材CD=WK_業者使用食材.企業食材CD "
    xSql = xSql & "     WHERE WK_業者使用食材.企業食材CD Is NULL "
    xSql = xSql & "     ) AS VM_企業業態食材WK "
    
    If vObjArgument.Select_ShiiresakiItem Then
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "      M_業者企業食材 WITH (NOLOCK) "
        xSql = xSql & " ON     "
        xSql = xSql & "     M_業者企業食材.食材ID   = VM_企業業態食材WK.旧食材ID  "
        xSql = xSql & " AND "
        xSql = xSql & "     M_業者企業食材.企業CD   = VM_企業業態食材WK.企業CD "
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "     M_業者企業食材 新M_業者企業食材 WITH (NOLOCK) "
        xSql = xSql & " ON      "
        xSql = xSql & "     新M_業者企業食材.食材ID = VM_企業業態食材WK.新食材ID  "
        xSql = xSql & " AND "
        xSql = xSql & "     新M_業者企業食材.企業CD = VM_企業業態食材WK.企業CD "
        xSql = xSql & " LEFT JOIN [M_業態別食材終了日設定] AS 業態別食材終了日設定 WITH(NOLOCK)"
        xSql = xSql & " ON  業態別食材終了日設定.企業CD = VM_企業業態食材WK.企業CD"
        xSql = xSql & " AND 業態別食材終了日設定.業態CD = VM_企業業態食材WK.業態CD"
        xSql = xSql & " AND 業態別食材終了日設定.企業食材CD = VM_企業業態食材WK.企業食材CD"
        xSql = xSql & "  WHERE (   (VM_企業業態食材WK.半製品区分 = 0 AND (M_業者企業食材.食材ID Is Not Null OR 新M_業者企業食材.食材ID Is Not Null)) "
        xSql = xSql & "         OR VM_企業業態食材WK.半製品区分 = 1 "
        xSql = xSql & "        ) "
   End If
    
    '生成SQLを返却
    cfGetSubQuery_KigyoGyotaiShokuzai = xSql
    
End Function
%>
