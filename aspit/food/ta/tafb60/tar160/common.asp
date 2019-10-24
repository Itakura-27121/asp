<!-- common.asp Rev 16.10.7 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%
'************************************************************************
'*  ファイル名　  : common.asp
'*  機能概要      : 初期画面を表示
'*  備考          :
'*  更新履歴      : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
   
    Dim aplngResultCode_tar160
    Dim aplngLogonKigyoCD_tar160                'ログオン企業CD
    Dim aplngKigyoCD_tar160                     '企業CD
    Dim aplngTenpoCD_tar160                     '店舗CD
    Dim apstrUriagebi_tar160                    '売上日
    Dim apstrHyojijouken_tar160                 '表示条件
    Dim apstrShuturyokujun_tar160               '出力順
    Dim aplngFcMode_tar160                      'FCモード
    Dim apstrWorkCreateDate_tar160              'WTA_売上速報の作成日時
    Dim apstrServerName_tar160                  'サーバー名
    Dim apMeisaiDBResult_goukei                 '合計を取得
    Dim aplngGoukeiSuuryou                      '合計数量
    Dim aplngGoukeiBaikaKingaku                 '合計売価金額
    Dim aplngGoukeiGenkaKingaku                 '合計原価金額
    Dim aplngGoukeiArari                        '合計粗利
    apstrServerName_tar160 = cfGetServerName()
    aplngResultCode_tar160 = G_CON_RESULT_CODE_SUCCESSFUL

Function afDeleteWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afDeleteWork_MeisaiSearch
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afDeleteWork_MeisaiSearch = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " DELETE FROM [SVA_ABC分析]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)

    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
End Function

Function afInsertWork_MeisaiSearch()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xMeisaiDBResult_kouseihi    '構成比のために合計を取得

    afInsertWork_MeisaiSearch = False
    
    If Not afCheckUriageKihonMaster() Then
        '売上基本マスタの設定なし
        Exit Function
    End If    
       
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_ABC分析] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[作成日時]"'2
    xSql = xSql & ",[企業CD]"'3
    xSql = xSql & ",[企業CDL]"'4
    xSql = xSql & ",[企業名称L]"'5
    xSql = xSql & ",[店舗CD]"'6
    xSql = xSql & ",[店舗名称]"'7
    xSql = xSql & ",[地区業態CD]"'8
    xSql = xSql & ",[地区業態名称]"'9
    xSql = xSql & ",[天候]"'10
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"'11
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"'12
    xSql = xSql & ",[ﾒﾆｭｰ部門KEY]"'13
    xSql = xSql & ",[ﾒﾆｭｰCD]"'14
    xSql = xSql & ",[ﾒﾆｭｰ名称]"'15
    xSql = xSql & ",[数量]"'16
    xSql = xSql & ",[売価金額]"'17
    xSql = xSql & ",[原価金額]"'18
    xSql = xSql & ",[粗利]"'19
    xSql = xSql & ",[RANKA]"'28
    xSql = xSql & ",[RANKB]"'29
    xSql = xSql & ",[売価]"'30
    xSql = xSql & ",[原価]"'31
    xSql = xSql & ",[原価率]"'32
    xSql = xSql & ",[ランク]"'35
    xSql = xSql & ",[企業名称R]"'36
    xSql = xSql & ") "
    xSql = xSql & "SELECT"
    xSql = xSql & " ? AS [SESSIONID]"'1
    xSql = xSql & ",? AS [作成日時]"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[企業CD]"'3
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[企業CD]"'4
    xSql = xSql & ",[M_企業].[企業略称]"'5
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[店舗CD]"'6
    xSql = xSql & ",[M_店舗].[店舗名称]"'7
    xSql = xSql & ",0"'8
    xSql = xSql & ",''"'9
    xSql = xSql & ",[A_速報_日別売上F].[天候]"'10
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰ部門CD]"'11
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰ部門名称]"'12
    xSql = xSql & ",''"'13
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰCD]"'14
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰ名称]"'15
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[数量]"'16
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[売価金額]"'17
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[原価金額]"'18
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[売価金額]-[WK_速報_日別ﾒﾆｭｰF].[原価金額]"'19
    xSql = xSql & ",ISNULL([M_売上業態基本].[ABCﾗﾝｸ_A],[M_売上基本].[ABCﾗﾝｸ_A])"'28
    xSql = xSql & ",ISNULL([M_売上業態基本].[ABCﾗﾝｸ_B],[M_売上基本].[ABCﾗﾝｸ_B])"'29
    xSql = xSql & ",CASE WHEN [WK_速報_日別ﾒﾆｭｰF].[数量] = 0 THEN 0"
    xSql = xSql & " ELSE [WK_速報_日別ﾒﾆｭｰF].[売価金額]/[WK_速報_日別ﾒﾆｭｰF].[数量] END"'30
    xSql = xSql & ",CASE WHEN [WK_速報_日別ﾒﾆｭｰF].[数量] = 0 THEN 0"
    xSql = xSql & " ELSE [WK_速報_日別ﾒﾆｭｰF].[原価金額]/[WK_速報_日別ﾒﾆｭｰF].[数量] END"'31
    xSql = xSql & ",CASE WHEN [WK_速報_日別ﾒﾆｭｰF].[売価金額] = 0 THEN 0"
    xSql = xSql & " ELSE [WK_速報_日別ﾒﾆｭｰF].[原価金額]/[WK_速報_日別ﾒﾆｭｰF].[売価金額] END"'32
    xSql = xSql & ",''"'35
    xSql = xSql & ",NULL"'36
    xSql = xSql & " FROM"
    xSql = xSql & " (SELECT"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",SUM([数量]) AS 数量"
    xSql = xSql & ",SUM([売価金額]) AS 売価金額"
    xSql = xSql & ",SUM([原価金額]) AS 原価金額"
    xSql = xSql & " FROM [A_速報_日別ﾒﾆｭｰF]"
    xSql = xSql & " WHERE [企業CD] = ?"
    If aplngTenpoCD_tar160 <> 99999 Then
        Call xParameterList.AddNumeric(aplngKigyoCD_tar160, 8, 0)           '企業CD, numeric(8, 0)
        xSql = xSql & " AND [店舗CD] = ?"
        Call xParameterList.AddNumeric(aplngTenpoCD_tar160, 5, 0)           '店舗CD, numeric(5, 0)
    Else
        Call xParameterList.AddNumeric(aplngLogonKigyoCD_tar160, 8, 0)      'ログオン企業CD, numeric(8, 0)
    End If
    xSql = xSql & " AND [売上日] = ?"
    Call xParameterList.AddVarchar(apstrUriagebi_tar160, 19)                '売上日, varchar(19)
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [企業CD]"
    xSql = xSql & ",[店舗CD]"
    xSql = xSql & ",[売上日]"
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]) AS [WK_速報_日別ﾒﾆｭｰF]"    
    xSql = xSql & " INNER JOIN [M_企業] WITH(NOLOCK)"
    xSql = xSql & " ON [WK_速報_日別ﾒﾆｭｰF].[企業CD] = [M_企業].[企業CD]"        
    xSql = xSql & " INNER JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & " ON [WK_速報_日別ﾒﾆｭｰF].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [WK_速報_日別ﾒﾆｭｰF].[店舗CD] = [M_店舗].[店舗CD]"    
    xSql = xSql & " LEFT JOIN [M_売上基本] WITH(NOLOCK)"
    xSql = xSql & " ON [WK_速報_日別ﾒﾆｭｰF].[企業CD] = [M_売上基本].[企業CD]"
    xSql = xSql & " LEFT JOIN [M_売上業態基本] WITH(NOLOCK)"
    xSql = xSql & " ON [M_売上業態基本].[企業CD] = [M_店舗].[企業CD]"
    xSql = xSql & " AND [M_売上業態基本].[業態CD] = [M_店舗].[業態CD]"
    xSql = xSql & " LEFT JOIN [A_速報_日別売上F]"
    xSql = xSql & " ON [WK_速報_日別ﾒﾆｭｰF].[企業CD] = [A_速報_日別売上F].[企業CD]"
    xSql = xSql & " AND [WK_速報_日別ﾒﾆｭｰF].[店舗CD] = [A_速報_日別売上F].[店舗CD]"
    xSql = xSql & " AND [WK_速報_日別ﾒﾆｭｰF].[売上日] = [A_速報_日別売上F].[売上日]"
    If aplngTenpoCD_tar160 <> 99999 Then    
        xSql = xSql & " WHERE [WK_速報_日別ﾒﾆｭｰF].[企業CD] = ?"        
        xSql = xSql & " AND [WK_速報_日別ﾒﾆｭｰF].[店舗CD] = ?"    
        xSql = xSql & " AND [WK_速報_日別ﾒﾆｭｰF].[売上日] = ?"
        Call xParameterList.AddNumeric(aplngKigyoCD_tar160, 8, 0)           '企業CD, numeric(8, 0)
        Call xParameterList.AddNumeric(aplngTenpoCD_tar160, 5, 0)           '店舗CD, numeric(5, 0)
        Call xParameterList.AddVarchar(apstrUriagebi_tar160, 19)            '売上日, varchar(19)
    Else
        xSql = xSql & " INNER JOIN [WTA_売上速報] WITH(NOLOCK)"
        xSql = xSql & " ON [WK_速報_日別ﾒﾆｭｰF].[企業CD] = [WTA_売上速報].[企業CD]" 
        xSql = xSql & " AND [WK_速報_日別ﾒﾆｭｰF].[店舗CD] = [WTA_売上速報].[店舗CD]" 
        xSql = xSql & " AND [WK_速報_日別ﾒﾆｭｰF].[売上日] = ?"
        xSql = xSql & " AND [WTA_売上速報].[SESSIONID] = ?"
        xSql = xSql & " AND [WTA_売上速報].[作成日時] = ?"
        xSql = xSql & " AND [WTA_売上速報].[サーバー名] = ?"    
        Call xParameterList.AddVarchar(apstrUriagebi_tar160, 19)            '売上日, varchar(19)
        Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
        Call xParameterList.AddVarchar(apstrWorkCreateDate_tar160, 19)      'WTA_売上速報の作成日時, varchar(19)
        Call xParameterList.AddVarchar(apstrServerName_tar160, 20)          'サーバー名, varchar(20)
    End If

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    '構成比のために合計を取得
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""    
    xSql = xSql & "SELECT"        
    xSql = xSql & " SUM([SVA_ABC分析].[数量])"'0
    xSql = xSql & ",SUM([SVA_ABC分析].[売価金額])"'1
    xSql = xSql & ",SUM([SVA_ABC分析].[原価金額])"'2
    xSql = xSql & ",SUM([SVA_ABC分析].[粗利])"'3
    xSql = xSql & " FROM [SVA_ABC分析]"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[作成日時] = ?" 
    xSql = xSql & " AND [SVA_ABC分析].[企業CD] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[店舗CD] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[地区業態CD] = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar160, 8, 0)       '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar160, 5, 0)       '店舗CD, numeric(5, 0)
    
    Set xMeisaiDBResult_kouseihi = cfSelectArrayData(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xMeisaiDBResult_kouseihi.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch = False
        If xMeisaiDBResult_kouseihi.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

    '取得した合計を変数に格納
    aplngGoukeiSuuryou      = xMeisaiDBResult_kouseihi.RecordTbl(0,0)
    aplngGoukeiBaikaKingaku = xMeisaiDBResult_kouseihi.RecordTbl(1,0)
    aplngGoukeiGenkaKingaku = xMeisaiDBResult_kouseihi.RecordTbl(2,0)
    aplngGoukeiArari        = xMeisaiDBResult_kouseihi.RecordTbl(3,0)
    
End Function

Function afInsertWork_MeisaiSearch_Sougoukei_Meisai()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Goukei
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xMeisaiDBResult_kouseihi    '構成比のために合計を取得

    afInsertWork_MeisaiSearch_Sougoukei_Meisai = False
    
    If Not afCheckUriageKihonMaster() Then
        '売上基本マスタの設定なし
        Exit Function
    End If    
       
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_ABC分析] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[作成日時]"'2
    xSql = xSql & ",[企業CD]"'3
    xSql = xSql & ",[企業CDL]"'4
    xSql = xSql & ",[企業名称L]"'5
    xSql = xSql & ",[店舗CD]"'6
    xSql = xSql & ",[店舗名称]"'7
    xSql = xSql & ",[地区業態CD]"'8
    xSql = xSql & ",[地区業態名称]"'9
    xSql = xSql & ",[天候]"'10
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"'11
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"'12
    xSql = xSql & ",[ﾒﾆｭｰ部門KEY]"'13
    xSql = xSql & ",[ﾒﾆｭｰCD]"'14
    xSql = xSql & ",[ﾒﾆｭｰ名称]"'15
    xSql = xSql & ",[数量]"'16
    xSql = xSql & ",[売価金額]"'17
    xSql = xSql & ",[原価金額]"'18
    xSql = xSql & ",[粗利]"'19
    xSql = xSql & ",[RANKA]"'20
    xSql = xSql & ",[RANKB]"'21
    xSql = xSql & ",[売価]"'22
    xSql = xSql & ",[原価]"'23
    xSql = xSql & ",[原価率]"'24
    xSql = xSql & ",[ランク]"'25
    xSql = xSql & ",[企業名称R]"'26
    xSql = xSql & ") "
    xSql = xSql & " SELECT"
    xSql = xSql & " ? AS [SESSIONID]"'1
    xSql = xSql & ",? AS [作成日時]"'2
    Call xParameterList.AddVarchar(Session.SessionID, 20)        'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)      '作成日時, varchar(19)
    xSql = xSql & ",99999999"'3
    xSql = xSql & ",99999999"'4
    xSql = xSql & ",'総合計'"'5
    xSql = xSql & ",99999"'6
    xSql = xSql & ",''"'7
    xSql = xSql & ",0"'8
    xSql = xSql & ",''"'9
    xSql = xSql & ",0"'10
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰ部門CD]"'11
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰ部門名称]"'12
    xSql = xSql & ",0"'13
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰCD]"'14
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[ﾒﾆｭｰ名称]"'15
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[数量]"'16
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[売価金額]"'17
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[原価金額]"'18
    xSql = xSql & ",[WK_速報_日別ﾒﾆｭｰF].[売価金額] - [WK_速報_日別ﾒﾆｭｰF].[原価金額]"'19
    xSql = xSql & ",ISNULL([M_売上業態基本].[ABCﾗﾝｸ_A], [M_売上基本].[ABCﾗﾝｸ_A])"'20
    xSql = xSql & ",ISNULL([M_売上業態基本].[ABCﾗﾝｸ_B], [M_売上基本].[ABCﾗﾝｸ_B])"'21
    xSql = xSql & ",CASE WHEN [WK_速報_日別ﾒﾆｭｰF].[数量] = 0 THEN 0"
    xSql = xSql & " ELSE [WK_速報_日別ﾒﾆｭｰF].[売価金額] / [WK_速報_日別ﾒﾆｭｰF].[数量] END"'22
    xSql = xSql & ",CASE WHEN [WK_速報_日別ﾒﾆｭｰF].[数量] = 0 THEN 0"
    xSql = xSql & " ELSE [WK_速報_日別ﾒﾆｭｰF].[原価金額] / [WK_速報_日別ﾒﾆｭｰF].[数量] END"'23
    xSql = xSql & ",CASE WHEN [WK_速報_日別ﾒﾆｭｰF].[売価金額] = 0 THEN 0"
    xSql = xSql & " ELSE [WK_速報_日別ﾒﾆｭｰF].[原価金額] / [WK_速報_日別ﾒﾆｭｰF].[売価金額] END"'24
    xSql = xSql & ",''"'25
    xSql = xSql & ",NULL"'26
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & " SELECT"
    xSql = xSql & " [ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & ",SUM([数量]) AS 数量"
    xSql = xSql & ",SUM([売価金額]) AS 売価金額"
    xSql = xSql & ",SUM([原価金額]) AS 原価金額"
    xSql = xSql & " FROM [A_速報_日別ﾒﾆｭｰF]"
    xSql = xSql & " INNER JOIN WTA_売上速報"
    xSql = xSql & " ON A_速報_日別ﾒﾆｭｰF.企業CD = WTA_売上速報.企業CD"
    xSql = xSql & " AND A_速報_日別ﾒﾆｭｰF.店舗CD = WTA_売上速報.店舗CD"
    xSql = xSql & " AND A_速報_日別ﾒﾆｭｰF.売上日 = ?"
    xSql = xSql & " AND WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    Call xParameterList.AddVarchar(apstrUriagebi_tar160, 19)            '売上日, varchar(19)
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar160, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar160, 20)          'サーバー名, varchar(20)         
    xSql = xSql & " GROUP BY"
    xSql = xSql & " [ﾒﾆｭｰ部門CD]"
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"
    xSql = xSql & ",[ﾒﾆｭｰCD]"
    xSql = xSql & ",[ﾒﾆｭｰ名称]"
    xSql = xSql & " ) AS [WK_速報_日別ﾒﾆｭｰF]"
    xSql = xSql & " INNER JOIN M_店舗"
    xSql = xSql & " ON M_店舗.企業CD = ("
    xSql = xSql & " SELECT"
    xSql = xSql & " TOP 1 企業CD"
    xSql = xSql & " FROM"
    xSql = xSql & " WTA_売上速報"
    xSql = xSql & " WHERE"
    xSql = xSql & " WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"    
    xSql = xSql & " AND WTA_売上速報.店舗CD <> 99999"
    xSql = xSql & " AND 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ = 1)"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar160, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar160, 20)          'サーバー名, varchar(20) 
    xSql = xSql & " AND M_店舗.店舗CD = ("
    xSql = xSql & " SELECT"
    xSql = xSql & " TOP 1 店舗CD"
    xSql = xSql & " FROM"
    xSql = xSql & " WTA_売上速報"
    xSql = xSql & " WHERE"
    xSql = xSql & " WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"    
    xSql = xSql & " AND WTA_売上速報.店舗CD <> 99999"
    xSql = xSql & " AND 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ = 1)"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar160, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar160, 20)          'サーバー名, varchar(20)
    xSql = xSql & " LEFT JOIN M_売上基本"
    xSql = xSql & " ON M_売上基本.企業CD = M_店舗.企業CD"
    xSql = xSql & " LEFT JOIN M_売上業態基本"
    xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD" 
    xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD"

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch_Sougoukei_Meisai(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Sougoukei_Meisai = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    '構成比のために合計を取得
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""    
    xSql = xSql & "SELECT"        
    xSql = xSql & " SUM([SVA_ABC分析].[数量])"'0
    xSql = xSql & ",SUM([SVA_ABC分析].[売価金額])"'1
    xSql = xSql & ",SUM([SVA_ABC分析].[原価金額])"'2
    xSql = xSql & ",SUM([SVA_ABC分析].[粗利])"'3
    xSql = xSql & " FROM [SVA_ABC分析]"
    xSql = xSql & " WHERE [SESSIONID] = ?"    
    xSql = xSql & " AND [SVA_ABC分析].[作成日時] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[店舗CD] = 99999"
    xSql = xSql & " AND [SVA_ABC分析].[地区業態CD] = 0"
    Call xParameterList.AddVarchar(Session.SessionID, 20)       'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)     '作成日時, varchar(19)
    
    Set xMeisaiDBResult_kouseihi = cfSelectArrayData(xSql, xParameterList, "afInsertWork_MeisaiSearch_Sougoukei_Meisai(kensakuLoad_meisai.asp)")

    Select Case xMeisaiDBResult_kouseihi.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Sougoukei_Meisai = True
    Case Else
        'SQL_NG
        afInsertWork_MeisaiSearch_Sougoukei_Meisai = False
        If xMeisaiDBResult_kouseihi.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
    End Select

    Set xParameterList = Nothing

    '取得した合計を変数に格納
    aplngGoukeiSuuryou      = xMeisaiDBResult_kouseihi.RecordTbl(0,0)
    aplngGoukeiBaikaKingaku = xMeisaiDBResult_kouseihi.RecordTbl(1,0)
    aplngGoukeiGenkaKingaku = xMeisaiDBResult_kouseihi.RecordTbl(2,0)
    aplngGoukeiArari        = xMeisaiDBResult_kouseihi.RecordTbl(3,0)

End Function

Function afInsertWork_MeisaiSearch_Goukei()
'************************************************************************
'*  関数名      : Function afInsertWork_MeisaiSearch_Goukei
'*  機能概要    : 検索結果の合計をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWork_MeisaiSearch_Goukei = False

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [SVA_ABC分析] "
    xSql = xSql & "([SESSIONID]"'1
    xSql = xSql & ",[作成日時]"'2
    xSql = xSql & ",[企業CD]"'3
    xSql = xSql & ",[店舗CD]"'5
    xSql = xSql & ",[地区業態CD]"'6
    xSql = xSql & ",[ﾒﾆｭｰ部門CD]"'7
    xSql = xSql & ",[ﾒﾆｭｰ部門名称]"'8
    xSql = xSql & ",[ﾒﾆｭｰCD]"'9
    xSql = xSql & ",[ﾒﾆｭｰ名称]"'10
    xSql = xSql & ",[ﾒﾆｭｰ部門KEY]"'15
    If aplngTenpoCD_tar160 <> 99999 Then
        xSql = xSql & ",[合計数量]"'11
        xSql = xSql & ",[合計金額]"'12
        xSql = xSql & ",[合計原価]"'13
        xSql = xSql & ",[合計粗利]"'14
    Else
        xSql = xSql & ",[総合計数量]"'11
        xSql = xSql & ",[総合計金額]"'12
        xSql = xSql & ",[総合計原価]"'13
        xSql = xSql & ",[総合計粗利]"'14
    End If
    xSql = xSql & ",[店舗名称]"'16
    xSql = xSql & ")"
    xSql = xSql & " VALUES("
    xSql = xSql & " ?"'1
    xSql = xSql & ",?"'2
    xSql = xSql & ",?"'3
    xSql = xSql & ",?"'5
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)             '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar160, 8, 0)           '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar160, 5, 0)           '店舗CD, numeric(5, 0)
    xSql = xSql & ",0"'6
    xSql = xSql & ",0"'7
    xSql = xSql & ",''"'8
    xSql = xSql & ",0"'9
    xSql = xSql & ",''"'10
    xSql = xSql & ",''"'15    
    xSql = xSql & ",?"'11
    xSql = xSql & ",?"'12
    xSql = xSql & ",?"'13
    xSql = xSql & ",?"'14
    xSql = xSql & ",'合計')"'16
    Call xParameterList.AddNumeric(aplngGoukeiSuuryou, 12, 0)            '合計数量, numeric(12, 0)
    Call xParameterList.AddNumeric(aplngGoukeiBaikaKingaku, 12, 0)       '合計売価金額, numeric(12, 0)
    Call xParameterList.AddNumeric(aplngGoukeiGenkaKingaku, 12, 0)       '合計原価金額, numeric(12, 0)
    Call xParameterList.AddNumeric(aplngGoukeiArari, 12, 0)              '合計粗利, numeric(12, 0)

    'INSERT実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWork_MeisaiSearch(kensakuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWork_MeisaiSearch_Goukei = True
    Case Else
        'SQL_NG        
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList = False

    '明細を取得    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " [SVA_ABC分析].[順位]"'0:index
    xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰCD]"'1
    xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰ名称]"'2
    xSql = xSql & ",[SVA_ABC分析].[原価率]*100"'3
    xSql = xSql & ",[SVA_ABC分析].[数量]"'4
    xSql = xSql & ",[SVA_ABC分析].[売価]"'5
    xSql = xSql & ",[SVA_ABC分析].[売価金額]"'6
    xSql = xSql & ",[SVA_ABC分析].[原価]"'7
    xSql = xSql & ",[SVA_ABC分析].[原価金額]"'8
    xSql = xSql & ",[SVA_ABC分析].[粗利]"'9
    If apstrShuturyokujun_tar160 = "金額順" Then
        xSql = xSql & ",CASE WHEN ? = 0 THEN 0 ELSE [SVA_ABC分析].[売価金額]/? *100 END"'10
        Call xParameterList.AddNumeric(aplngGoukeiBaikaKingaku, 12, 0)       '合計売価金額, numeric(12, 0)
        Call xParameterList.AddNumeric(aplngGoukeiBaikaKingaku, 12, 0)       '合計売価金額, numeric(12, 0)
    ElseIf apstrShuturyokujun_tar160 = "数量順" Then
        xSql = xSql & ",CASE WHEN ? = 0 THEN 0 ELSE [SVA_ABC分析].[数量]/? *100 END"'10
        Call xParameterList.AddNumeric(aplngGoukeiSuuryou, 12, 0)            '合計数量, numeric(12, 0)
        Call xParameterList.AddNumeric(aplngGoukeiSuuryou, 12, 0)            '合計数量, numeric(12, 0)
    ElseIf apstrShuturyokujun_tar160 = "粗利順" Then
        xSql = xSql & ",CASE WHEN ? = 0 THEN 0 ELSE [SVA_ABC分析].[粗利]/? *100 END"'10
        Call xParameterList.AddNumeric(aplngGoukeiArari, 12, 0)              '合計粗利, numeric(12, 0)
        Call xParameterList.AddNumeric(aplngGoukeiArari, 12, 0)              '合計粗利, numeric(12, 0)   
    End If
    xSql = xSql & ",[SVA_ABC分析].[累計比]"'11
    xSql = xSql & ",[SVA_ABC分析].[ランク]"'12
    xSql = xSql & ",[SVA_ABC分析].[店舗名称]"'13
    If aplngTenpoCD_tar160 <> 99999 Then
        xSql = xSql & ",[A_速報_日別売上F].[速報ﾃﾞｰﾀ作成日時]"'14
    Else
        xSql = xSql & ",''"'14
    End If
    xSql = xSql & ",[SVA_ABC分析].[RANKA]"'15
    xSql = xSql & ",[SVA_ABC分析].[RANKB]"'16
    xSql = xSql & ",[SVA_ABC分析].[天候]"'17
    xSql = xSql & ",[SVA_ABC分析].[企業名称L]"'18
    xSql = xSql & " FROM [SVA_ABC分析] WITH(NOLOCK)"
    If aplngTenpoCD_tar160 <> 99999 Then
        xSql = xSql & " INNER JOIN [A_速報_日別売上F]"
        xSql = xSql & " ON [A_速報_日別売上F].[企業CD] = [SVA_ABC分析].[企業CD]"
        xSql = xSql & " AND [A_速報_日別売上F].[店舗CD] = [SVA_ABC分析].[店舗CD]"
        xSql = xSql & " AND [A_速報_日別売上F].[売上日] = ?"    
        Call xParameterList.AddVarchar(apstrUriagebi_tar160, 19)    '売上日, varchar(19)
    End If
    xSql = xSql & " WHERE [SESSIONID] = ?"    
    xSql = xSql & " AND [SVA_ABC分析].[作成日時] = ?"       
    xSql = xSql & " AND [SVA_ABC分析].[企業CD] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[店舗CD] = ?"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar160, 8, 0)       '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar160, 5, 0)       '店舗CD, numeric(5, 0)        
    xSql = xSql & " AND [SVA_ABC分析].[地区業態CD] = 0"
    xSql = xSql & " AND [SVA_ABC分析].[店舗名称] <> '合計'"
    xSql = xSql & " ORDER BY"
    If apstrShuturyokujun_tar160 = "金額順" Then
        xSql = xSql & " [SVA_ABC分析].[売価金額] DESC"
        xSql = xSql & ",[SVA_ABC分析].[数量] DESC"
        xSql = xSql & ",[SVA_ABC分析].[粗利] DESC"
        xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰCD]"
        xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰ名称]"
    ElseIf apstrShuturyokujun_tar160 = "数量順" Then
        xSql = xSql & " [SVA_ABC分析].[数量] DESC"
        xSql = xSql & ",[SVA_ABC分析].[売価金額] DESC"
        xSql = xSql & ",[SVA_ABC分析].[粗利] DESC"
        xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰCD]"
        xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰ名称]"
    ElseIf apstrShuturyokujun_tar160 = "粗利順" Then
        xSql = xSql & " [SVA_ABC分析].[粗利] DESC"
        xSql = xSql & ",[SVA_ABC分析].[売価金額] DESC"
        xSql = xSql & ",[SVA_ABC分析].[数量] DESC"
        xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰCD]"
        xSql = xSql & ",[SVA_ABC分析].[ﾒﾆｭｰ名称]"    
    End If

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(kensakuLoad_meisai.asp)")

    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
        afGetWorkDataList = True
    Case Else
        'SQL_NG        
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
End Function

Function afGetWorkDataList_Goukei()
'************************************************************************
'*  関数名      : Function afGetWorkDataList
'*  機能概要    : 明細表示用データの合計を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetWorkDataList_Goukei = False

    '合計を取得
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "SELECT"
    If aplngTenpoCD_tar160 <> 99999 Then
        xSql = xSql & " [SVA_ABC分析].[合計数量]"'0
        xSql = xSql & ",[SVA_ABC分析].[合計金額]"'1
        xSql = xSql & ",[SVA_ABC分析].[合計原価]"'2
        xSql = xSql & ",[SVA_ABC分析].[合計粗利]"'3    
        xSql = xSql & ",CASE WHEN [SVA_ABC分析].[合計金額] = 0 THEN 0"
        xSql = xSql & " ELSE [SVA_ABC分析].[合計原価]/[SVA_ABC分析].[合計金額]*100 END"'4       
    Else
        xSql = xSql & " [SVA_ABC分析].[総合計数量]"'0
        xSql = xSql & ",[SVA_ABC分析].[総合計金額]"'1
        xSql = xSql & ",[SVA_ABC分析].[総合計原価]"'2
        xSql = xSql & ",[SVA_ABC分析].[総合計粗利]"'3
        xSql = xSql & ",CASE WHEN [SVA_ABC分析].[総合計金額] = 0 THEN 0"
        xSql = xSql & " ELSE [SVA_ABC分析].[総合計原価]/[SVA_ABC分析].[総合計金額]*100 END"'4 
    End If
    xSql = xSql & " FROM [SVA_ABC分析] WITH(NOLOCK)"
    xSql = xSql & " WHERE [SESSIONID] = ?"
    xSql = xSql & " AND [作成日時] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[企業CD] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[店舗CD] = ?"
    xSql = xSql & " AND [SVA_ABC分析].[地区業態CD] = 0"
    xSql = xSql & " AND [SVA_ABC分析].[店舗名称] = '合計'"
    Call xParameterList.AddVarchar(Session.SessionID, 20)           'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar160, 8, 0)       '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar160, 5, 0)       '店舗CD, numeric(5, 0)
    
    Set apMeisaiDBResult_goukei = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList_Goukei(kensakuLoad_meisai.asp)")

    Select Case apMeisaiDBResult_goukei.Code
    Case SQL_SUCCESS
        afGetWorkDataList_Goukei = True
    Case Else
        'SQL_NG        
        If apMeisaiDBResult_goukei.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
End Function

Function afWkUpdate()
'************************************************************************
'*  関数名　　: Function afWkUpdate()
'*  機能概要　: SVA_ABC分析の更新
'*  引数　　　: 無し
'*  戻り値　　: 成功: True / 失敗: False
'*  備考　　　: 以前の処理がレスポンス低下させていたので、処理改善。
'*  　　　　　: 元の処理はafWkUpdate_()に記載しています。
'*  更新履歴　: Rev 13.1.18 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xIdx
Dim xTemp
Dim xTempData()

On Error Resume Next

	afWkUpdate = False

	'--------------------------------------------------------------------
	' 更新対象データ抽出
	'--------------------------------------------------------------------    
    xSql = ""
	xSql = xSql & " SELECT SESSIONID "
	xSql = xSql & "      , 作成日時 "
	xSql = xSql & "      , 企業CD "
	xSql = xSql & "      , 地区業態CD "
	xSql = xSql & "      , 店舗CD "
	xSql = xSql & "      , ﾒﾆｭｰ部門KEY "
	xSql = xSql & "   FROM SVA_ABC分析"
	xSql = xSql & "  WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "    AND 作成日時  = '" & apstrWorkCreateDate & "'"
	xSql = xSql & "  GROUP BY SESSIONID "
	xSql = xSql & "         , 作成日時 "
	xSql = xSql & "         , 企業CD "
	xSql = xSql & "         , 地区業態CD "
	xSql = xSql & "         , 店舗CD "
	xSql = xSql & "         , ﾒﾆｭｰ部門Key "
	xSql = xSql & "  ORDER BY 企業CD "
	xSql = xSql & "         , 地区業態CD "
	xSql = xSql & "         , 店舗CD "
	xSql = xSql & "         , ﾒﾆｭｰ部門Key "
	xResult = cfMkArraySearchData(xSql, xCnt, xTempData, False)
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function
		Case SQL_NG
		'Dbエラー時処理
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrLogName)
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
			Exit Function
	End Select

	Dim xOrder_1
	Dim xOrder_2
	Dim xOrder_3
	Dim xSumName
	Dim xOrderBy
    Dim xGoukei

	'表示順
	Select Case apstrShuturyokujun_tar160
		Case "金額順"	'金額順
			xOrder_1 = "売価金額"
			xOrder_2 = "数量"
			xOrder_3 = "粗利"
			xSumName = "合計金額"
            xGoukei  = aplngGoukeiBaikaKingaku
		Case "数量順"	'数量順
			xOrder_1 = "数量"
			xOrder_2 = "売価金額"
			xOrder_3 = "粗利"
			xSumName = "合計数量"
            xGoukei  = aplngGoukeiSuuryou
		Case "粗利順"	'粗利順
			xOrder_1 = "粗利"
			xOrder_2 = "数量"
			xOrder_3 = "売価金額"
			xSumName = "合計粗利"
            xGoukei  = aplngGoukeiArari
	End Select
	'順位取得順
	xOrderBy = " ORDER BY " &   xOrder_1 & " DESC "
	xOrderBy = xOrderBy & "," & xOrder_2 & " DESC "
	xOrderBy = xOrderBy & "," & xOrder_3 & " DESC "
	xOrderBy = xOrderBy & ", ﾒﾆｭｰCD "
	xOrderBy = xOrderBy & ", ﾒﾆｭｰ名称 "

	'--------------------------------------------------------------------
	' 対象データ更新(売価・原価・原価率・構成比・累計比・ランク・順位)
	'--------------------------------------------------------------------
	For xIdx = 0 To xCnt-1
		'売価・原価・原価率・構成比・累計比・ランクの更新
		xSql = "UPDATE SVA_ABC分析 SET "
		xSql = xSql & "   売価   = WK_計算結果.売価 "
		xSql = xSql & " , 原価   = WK_計算結果.原価 "
		xSql = xSql & " , 原価率 = WK_計算結果.原価率 "
		xSql = xSql & " , 構成比 = WK_計算結果.構成比 "
		xSql = xSql & " , 累計比 = WK_計算結果.累計比 "
		xSql = xSql & " , ランク = CASE WHEN WK_計算結果.累計比 <= WK_計算結果.RANKA THEN 'A' "
		xSql = xSql & "                 ELSE CASE WHEN WK_計算結果.累計比 <= WK_計算結果.RANKB THEN 'B' "
		xSql = xSql & "                           ELSE 'C' "
		xSql = xSql & "                      END "
		xSql = xSql & "            END "
        xSql = xSql & " , 総合計数量 = " & aplngGoukeiSuuryou
        xSql = xSql & " , 総合計金額 = " & aplngGoukeiBaikaKingaku
        xSql = xSql & " , 総合計原価 = " & aplngGoukeiGenkaKingaku
        xSql = xSql & " , 総合計粗利 = " & aplngGoukeiArari
		xSql = xSql & "   FROM "
		xSql = xSql & " (SELECT SVA_ABC分析.SESSIONID"
		xSql = xSql & "       , SVA_ABC分析.作成日時 "
		xSql = xSql & "       , SVA_ABC分析.企業CD "
		xSql = xSql & "       , SVA_ABC分析.地区業態CD "
		xSql = xSql & "       , SVA_ABC分析.店舗CD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "       , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析.数量 = 0 THEN 0 ELSE SVA_ABC分析.売価金額/SVA_ABC分析.数量 END AS 売価 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析.数量 = 0 THEN 0 ELSE SVA_ABC分析.原価金額/SVA_ABC分析.数量 END AS 原価 "
		xSql = xSql & "       , CASE WHEN SVA_ABC分析.売価金額 = 0 THEN 0 ELSE SVA_ABC分析.原価金額/SVA_ABC分析.売価金額 END AS 原価率 "
		xSql = xSql & "       , CASE WHEN " & xGoukei & " = 0 THEN 0 ELSE SVA_ABC分析." & xOrder_1 & "/" & xGoukei & " * 100 END AS 構成比 "
		xSql = xSql & "       , CASE WHEN " & xGoukei & " = 0 "
		xSql = xSql & "              THEN 0 "
		xSql = xSql & "              ELSE ROUND(((SVA_ABC分析." & xOrder_1 & " + SUM(IsNull(TBL_構成比." & xOrder_1 & ",0)))/" & xGoukei & " * 100),1) END AS 累計比 "
		xSql = xSql & "       , SVA_ABC分析.RANKA "
		xSql = xSql & "       , SVA_ABC分析.RANKB "
		xSql = xSql & "    FROM SVA_ABC分析 "
		xSql = xSql & "    LEFT JOIN" 
		xSql = xSql & "         (SELECT SESSIONID "
		xSql = xSql & "               , 作成日時 "
		xSql = xSql & "               , 企業CD "
		xSql = xSql & "               , 地区業態CD "
		xSql = xSql & "               , 店舗CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門KEY "
		xSql = xSql & "               , ﾒﾆｭｰCD "
		xSql = xSql & "               , ﾒﾆｭｰ部門CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門名称 "
		xSql = xSql & "               , ﾒﾆｭｰ名称 "
		xSql = xSql & "               , 数量 "
		xSql = xSql & "               , 売価金額 "
		xSql = xSql & "               , 粗利 "
		xSql = xSql & "            FROM SVA_ABC分析 "
		xSql = xSql & "           WHERE SESSIONID   = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "             AND 作成日時    = '" & xTempData(1,xIdx) & "'"
        If aplngTenpoCD_tar160 <> 99999 Then
		    xSql = xSql & "             AND 企業CD      = "  & xTempData(2,xIdx)
		    xSql = xSql & "             AND 地区業態CD  = "  & xTempData(3,xIdx)
		    xSql = xSql & "             AND 店舗CD      = "  & xTempData(4,xIdx)
		    xSql = xSql & "             AND ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
        Else
            xSql = xSql & "             AND 店舗名称      <> '合計'"'合計の行は順位から外すため
        End If
		xSql = xSql & "         ) TBL_構成比 "
		xSql = xSql & "      ON SVA_ABC分析.SESSIONID   = TBL_構成比.SESSIONID "
		xSql = xSql & "     AND SVA_ABC分析.作成日時    = TBL_構成比.作成日時 "
		xSql = xSql & "     AND SVA_ABC分析.企業CD      = TBL_構成比.企業CD "
		xSql = xSql & "     AND SVA_ABC分析.地区業態CD  = TBL_構成比.地区業態CD "
        If aplngTenpoCD_tar160 <> 99999 Then
		    xSql = xSql & "     AND SVA_ABC分析.店舗CD      = TBL_構成比.店舗CD "
		End If
        xSql = xSql & "     AND SVA_ABC分析.ﾒﾆｭｰ部門KEY = TBL_構成比.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "     AND ( SVA_ABC分析." & xOrder_1 & " < TBL_構成比." & xOrder_1
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " < TBL_構成比." & xOrder_2 & " ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " < TBL_構成比." & xOrder_3 & " ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD > TBL_構成比.ﾒﾆｭｰCD ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 > TBL_構成比.ﾒﾆｭｰ名称 ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 = TBL_構成比.ﾒﾆｭｰ名称 AND SVA_ABC分析.ﾒﾆｭｰ部門CD > TBL_構成比.ﾒﾆｭｰ部門CD ) "
		xSql = xSql & "           OR "
		xSql = xSql & "           (SVA_ABC分析." & xOrder_1 & " = TBL_構成比." & xOrder_1 & " AND SVA_ABC分析." & xOrder_2 & " = TBL_構成比." & xOrder_2 & " AND SVA_ABC分析." & xOrder_3 & " = TBL_構成比." & xOrder_3 & " AND SVA_ABC分析.ﾒﾆｭｰCD = TBL_構成比.ﾒﾆｭｰCD AND SVA_ABC分析.ﾒﾆｭｰ名称 = TBL_構成比.ﾒﾆｭｰ名称 AND SVA_ABC分析.ﾒﾆｭｰ部門CD = TBL_構成比.ﾒﾆｭｰ部門CD AND SVA_ABC分析.ﾒﾆｭｰ部門名称 > TBL_構成比.ﾒﾆｭｰ部門名称 ) "
		xSql = xSql & "         ) "
		xSql = xSql & "   WHERE SVA_ABC分析.SESSIONID   = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "     AND SVA_ABC分析.作成日時    = '" & xTempData(1,xIdx) & "'"
        If aplngTenpoCD_tar160 <> 99999 Then
		    xSql = xSql & "             AND SVA_ABC分析.企業CD      = "  & xTempData(2,xIdx)
		    xSql = xSql & "             AND SVA_ABC分析.地区業態CD  = "  & xTempData(3,xIdx)
		    xSql = xSql & "             AND SVA_ABC分析.店舗CD      = "  & xTempData(4,xIdx)
		    xSql = xSql & "             AND SVA_ABC分析.ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
        Else
            xSql = xSql & "             AND SVA_ABC分析.店舗名称      <> '合計'"'合計の行は順位から外すため
        End If    
    	xSql = xSql & "   GROUP BY SVA_ABC分析.SESSIONID"
		xSql = xSql & "          , SVA_ABC分析.作成日時 "
		xSql = xSql & "          , SVA_ABC分析.企業CD "
		xSql = xSql & "          , SVA_ABC分析.地区業態CD "
		xSql = xSql & "          , SVA_ABC分析.店舗CD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰCD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門CD "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "          , SVA_ABC分析.ﾒﾆｭｰ名称 "
		xSql = xSql & "          , SVA_ABC分析.数量 "
		xSql = xSql & "          , SVA_ABC分析.売価金額 "
		xSql = xSql & "          , SVA_ABC分析.原価金額 "
		xSql = xSql & "          , SVA_ABC分析." & xSumName
		xSql = xSql & "          , SVA_ABC分析." & xOrder_1
		xSql = xSql & "          , SVA_ABC分析.RANKA "
		xSql = xSql & "          , SVA_ABC分析.RANKB "
		xSql = xSql & " ) WK_計算結果 "
		xSql = xSql & " WHERE SVA_ABC分析.SESSIONID    = WK_計算結果.SESSIONID "
		xSql = xSql & "   AND SVA_ABC分析.作成日時     = WK_計算結果.作成日時 "
		xSql = xSql & "   AND SVA_ABC分析.企業CD       = WK_計算結果.企業CD "
		xSql = xSql & "   AND SVA_ABC分析.地区業態CD   = WK_計算結果.地区業態CD "
		xSql = xSql & "   AND SVA_ABC分析.店舗CD       = WK_計算結果.店舗CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門KEY  = WK_計算結果.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰCD       = WK_計算結果.ﾒﾆｭｰCD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門CD   = WK_計算結果.ﾒﾆｭｰ部門CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門名称 = WK_計算結果.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ名称     = WK_計算結果.ﾒﾆｭｰ名称 "
		objConn.execute xSql,xTemp
		If err<>0 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrLogName)
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
			Exit Function
		End If
		If xTemp < 1 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(0, "afWkUpdate(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error",agstrLogName)
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
			Exit Function
		End If

		'順位の更新
		xSql = "UPDATE SVA_ABC分析 SET "
		xSql = xSql & " 順位 = TBL_順位.順位 "
		xSql = xSql & "   FROM ( SELECT SESSIONID "
		xSql = xSql & "               , 作成日時 "
		xSql = xSql & "               , 企業CD "
		xSql = xSql & "               , 地区業態CD "
		xSql = xSql & "               , 店舗CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門KEY "
		xSql = xSql & "               , ﾒﾆｭｰCD "
		xSql = xSql & "               , ﾒﾆｭｰ部門CD "
		xSql = xSql & "               , ﾒﾆｭｰ部門名称 "
		xSql = xSql & "               , ﾒﾆｭｰ名称 "
		xSql = xSql & "               , ROW_NUMBER() OVER( " & xOrderBy & " ) AS 順位 "
		xSql = xSql & "            FROM SVA_ABC分析 "
		xSql = xSql & "           WHERE SESSIONID   = '" & xTempData(0,xIdx) & "'"
		xSql = xSql & "             AND 作成日時    = '" & xTempData(1,xIdx) & "'"		
        If aplngTenpoCD_tar160 <> 99999 Then 
            xSql = xSql & "             AND 企業CD      = "  & xTempData(2,xIdx)
		    xSql = xSql & "             AND 地区業態CD  = "  & xTempData(3,xIdx)
		    xSql = xSql & "             AND 店舗CD      = "  & xTempData(4,xIdx)
		    xSql = xSql & "             AND ﾒﾆｭｰ部門KEY = '" & xTempData(5,xIdx) & "'"
		Else
            xSql = xSql & "             AND 店舗名称      <> '合計'"'合計の行は順位から外すため
        End If    
    xSql = xSql & "         ) TBL_順位 "
		xSql = xSql & " WHERE SVA_ABC分析.SESSIONID    = TBL_順位.SESSIONID "
		xSql = xSql & "   AND SVA_ABC分析.作成日時     = TBL_順位.作成日時 "
		xSql = xSql & "   AND SVA_ABC分析.企業CD       = TBL_順位.企業CD "
		xSql = xSql & "   AND SVA_ABC分析.地区業態CD   = TBL_順位.地区業態CD "
		xSql = xSql & "   AND SVA_ABC分析.店舗CD       = TBL_順位.店舗CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門KEY  = TBL_順位.ﾒﾆｭｰ部門KEY "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰCD       = TBL_順位.ﾒﾆｭｰCD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門CD   = TBL_順位.ﾒﾆｭｰ部門CD "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ部門名称 = TBL_順位.ﾒﾆｭｰ部門名称 "
		xSql = xSql & "   AND SVA_ABC分析.ﾒﾆｭｰ名称     = TBL_順位.ﾒﾆｭｰ名称 "
		objConn.execute xSql,xTemp
		If err<>0 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",agstrLogName)
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
			Exit Function
		End If
		If xTemp < 1 Then
			Call asErrorHTML(SQL_NG)
			Call csOutputLogTxt(0, "afWkUpdate(crw.asp):" & "UPDATE件数無し" & "【SQL】" & xSql, "Error",agstrLogName)
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
			Exit Function
		End If

	Next

	afWkUpdate = True

End Function

Function afUpdateWork_Kigyo()
'************************************************************************
'*  関数名      : Function afUpdateWork_Kigyo
'*  機能概要    : 企業情報を更新
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xstrJoinSql
    Dim xstrItemKigyoCD_L
    Dim xstrItemKigyoNM_L
    Dim xstrItemKigyoDisp_R
    Dim xstrItemTenpoNM

    afUpdateWork_Kigyo = False

	'帳票表示設定を取得
	If Not cfGetRptDispConf(aplngLogonKigyoCD_tar160, Session("wk_BrcCd"), Session("wk_ComType"), "SVA_ABC分析", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
        Call csOutputLogTxt(err.number, "afUpdateWork_Kigyo(common.asp):帳票表示設定取得エラー:" , "Error", "tafb60")
        aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
		Exit Function
	End If
    
    Set xParameterList = New ParameterList        
    'SQL文
	xSql = ""
	xSql = xSql & "UPDATE SVA_ABC分析"
	xSql = xSql & "   SET 企業CDL   = IsNull(" & xstrItemKigyoCD_L & ", 0)"
	xSql = xSql & "     , 企業名称L = " & xstrItemKigyoNM_L
    If aplngTenpoCD_tar160 <> 99999 Then
	    xSql = xSql & "     , 店舗名称  = " & xstrItemTenpoNM
	    xSql = xSql & "     , 企業名称R = " & xstrItemKigyoDisp_R
    End If
	xSql = xSql & "  FROM SVA_ABC分析"
    If aplngTenpoCD_tar160 <> 99999 Then
	    xSql = xSql & xstrJoinSql
    Else
        xSql = xSql & " LEFT JOIN M_企業 WK_企業_L" 
        xSql = xSql & " ON WK_企業_L.企業CD = ?"
    Call xParameterList.AddNumeric(aplngLogonKigyoCD_tar160, 8, 0)      'ログオン企業CD, numeric(8, 0)
    End If
	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrWorkCreateDate & "'"

    'UPDATE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWork_Kigyo(common.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWork_Kigyo = True
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
     
End Function

Function afCheckUriageKihonMaster()
'************************************************************************
'*  関数名      : Function afCheckUriageKihonMaster
'*  機能概要    : 売上基本マスタに設定があるかチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    
    afCheckUriageKihonMaster = False

    '売上基本マスタ相違判断
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT distinct"
    xSql = xSql & " isnull(isnull(M_売上業態基本.ABCﾗﾝｸ_A,M_売上基本.ABCﾗﾝｸ_A), 999) AS ABCﾗﾝｸ_A"
    xSql = xSql & ",isnull(isnull(M_売上業態基本.ABCﾗﾝｸ_B,M_売上基本.ABCﾗﾝｸ_B), 999) AS ABCﾗﾝｸ_B"
    xSql = xSql & " FROM WTA_売上速報"
    xSql = xSql & " LEFT JOIN M_売上基本"
    xSql = xSql & " ON M_売上基本.企業CD = WTA_売上速報.企業CD" 
    xSql = xSql & " LEFT JOIN M_店舗"
    xSql = xSql & " ON M_店舗.企業CD = WTA_売上速報.企業CD" 
    xSql = xSql & " AND M_店舗.店舗CD = WTA_売上速報.店舗CD" 
    xSql = xSql & " LEFT JOIN M_売上業態基本" 
    xSql = xSql & " ON M_売上業態基本.企業CD = M_店舗.企業CD" 
    xSql = xSql & " AND M_売上業態基本.業態CD = M_店舗.業態CD" 
    xSql = xSql & " WHERE WTA_売上速報.SESSIONID = ?"
    xSql = xSql & " AND WTA_売上速報.作成日時 = ?"
    xSql = xSql & " AND WTA_売上速報.サーバー名 = ?"
    If aplngTenpoCD_tar160 = 99999 Then
        xSql = xSql & " AND WTA_売上速報.企業CD <> ?"
        xSql = xSql & " AND WTA_売上速報.店舗CD <> ?"
    Else
        xSql = xSql & " AND WTA_売上速報.企業CD = ?"
        xSql = xSql & " AND WTA_売上速報.店舗CD = ?"
    End If
    xSql = xSql & " AND 速報ﾒﾆｭｰ別存在ﾌﾗｸﾞ = 1"
    Call xParameterList.AddVarchar(Session.SessionID, 20)               'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate_tar160, 19)      '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName_tar160, 20)          'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCD_tar160, 8, 0)           '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCD_tar160, 5, 0)           '店舗CD, numeric(5, 0)

    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afCheckUriageKihonMaster(common.asp)")

    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        '売上基本マスタの設定なし   
        aplngResultCode_tar160 = P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
        Set xParameterList = Nothing
        Exit Function
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode_tar160 = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    If apMeisaiDBResult.RecordTbl(0,0) = "999" Then
        '売上基本マスタの設定なし
        aplngResultCode_tar160 = P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE
        Set xParameterList = Nothing
        Exit Function
    End If

    afCheckUriageKihonMaster = True

End Function
%>

