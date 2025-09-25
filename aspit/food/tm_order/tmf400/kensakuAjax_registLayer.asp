<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf400/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : kensakuAjax_registLayer.asp
'*  機能概要    : 企業仕入先設定レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 23.4.17 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 23.10.27 V2A9-963 企業仕入先マスタにて項目が増え適格事業者番号が出力できない by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.3.29 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 横尾
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfValidateSessionConnection) Then
        Response.End
    End If
    
    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    apstrLogName                 = apRequestDataMap.GetStr("strLogName")
    aplngShiiresakiCode          = apRequestDataMap.GetLng("lngShiiresakiCode",0)
    apintKigyoShiiresakiExistFlg = apRequestDataMap.GetInt("intSetteiZumiFlg",0)
    apintResultCode = G_CON_RESULT_CODE_NG
    
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    
    '--------------------------------------------------
    ' メイン処理
    '--------------------------------------------------
    Call asMain_registLayer()
    
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    
    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
    If apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        Call asCreateHtml_MeisaiSearch()
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    
Sub asMain_registLayer()
'************************************************************************
'*  関数名      : Sub asMain_registLayer()
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'************************************************************************

    '--------------------------------------------------------
    ' 基点日の取得（部門セレクト用）
    '--------------------------------------------------------
    '決算日＆月度ﾌﾗｸﾞを取得
    If Not(afGetKessanDayGatsudoFlg(0, apintKessanDay, apintGatsudoFlg)) Then
        Exit Sub
    End If
    
    '月度開始日を取得
    Call csGetGetudo(cfSetDatetime, apintKessanDay, apintGatsudoFlg, apstrGatsudo)
    Call csGetGetudoDate(apstrGatsudo, apintKessanDay, apintGatsudoFlg, apstrBumonKitenDay, apstrEndDay)

    '--------------------------------------------------------
    ' データ取得処理(M_ｺﾝﾄﾛｰﾙ)
    '--------------------------------------------------------
    If Not afGetTekikakuSeikyuStartDate() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' データ取得処理(M_企業仕入先 , M_仕入先 , M_企業 , M_ｾﾝﾀｰﾌｨｰ)
    '--------------------------------------------------------
    If Not afGetKigyoShiiresakiInfoList() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' データ取得処理(M_請求書発行個別設定)
    '--------------------------------------------------------
    If Not afCheckSeikyuInfoList() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' データ取得処理(M_仕入先営業所)
    '--------------------------------------------------------
    If Not afGetShiiresakiEigyousyoCount() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' データ取得処理(FCｵｰﾅｰ企業の有無)
    '--------------------------------------------------------
    If Not afExistsFcOwner() Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' データ取得処理(M_食材承認ルート(M_企業修正.食材承認ルート設定使用段階が0(:使用しない)以外の場合のみ))
    '--------------------------------------------------------
    If CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_SHONIN_ROUTE_USE_KIGYO,0)) <> 0 Then
        If Not afGetShokuzaiShoninRouteInfoList() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    ' 'M_FTP企業管理_新の存在チェック(店舗毎単価使用区分 表示用)
    '--------------------------------------------------------
    If Not afIsExistFTPKigyoKanriNew(apblnTenpogotoTankaUseKubunFlg) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    ' '取引設定マスタでのＮ価取得(店舗毎単価使用区分 非活性用)
    '--------------------------------------------------------
    If Not afIsExistTorihikiSetteiNkaUseKubun(apblnTorihikiSetteiNkaUseKubunFlg) Then
        Exit Sub
    End If

    '--------------------------------------------------------
    apintResultCode = G_CON_RESULT_CODE_SUCCESSFUL

End Sub


Function afGetKigyoShiiresakiInfoList()
'************************************************************************
'*  関数名      : Function afGetKigyoShiiresakiInfoList
'*  機能概要    : M_企業仕入先 , M_仕入先 , M_企業 , M_ｾﾝﾀｰﾌｨｰより必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 23.10.27 V2A9-963 企業仕入先マスタにて項目が増え適格事業者番号が出力できない by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xSystemDate
    xSystemDate = LEFT(cfSetDatetime(),10)
    
    afGetKigyoShiiresakiInfoList = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT"
    xSql = xSql & "   [M_仕入先].[仕入先CD]"                '0
    xSql = xSql & " , [M_仕入先].[仕入先名称]"              '1
    xSql = xSql & " , [M_仕入先].[仕入先ｶﾅ名称]"            '2
    xSql = xSql & " , ISNULL([M_企業仕入先].[仕入先略称]"
    xSql = xSql & "             ,[M_仕入先].[仕入先略称]) AS 仕入先略称 "              '3
    xSql = xSql & " , [M_仕入先].[代表者名]"                '4

    xSql = xSql & " , CASE WHEN IsNull([M_取引設定].[請求元所在地郵便番号], '') <> '' THEN [M_取引設定].[請求元所在地郵便番号] "
    xSql = xSql & "     ELSE [M_仕入先].[所在地郵便番号] END AS 所在地郵便番号 "       '5
    xSql = xSql & " , CASE WHEN IsNull([M_取引設定].[請求元所在地郵便番号], '') <> '' THEN [M_取引設定].[請求元所在地1] "
    xSql = xSql & "     ELSE [M_仕入先].[所在地1] END AS 所在地1 "                     '6
    xSql = xSql & " , CASE WHEN IsNull([M_取引設定].[請求元所在地郵便番号], '') <> '' THEN [M_取引設定].[請求元所在地2] "
    xSql = xSql & "     ELSE [M_仕入先].[所在地2] END AS 所在地2 "                     '7
    xSql = xSql & " , CASE WHEN IsNull([M_取引設定].[請求元所在地郵便番号], '') <> '' THEN [M_取引設定].[請求元電話番号] "
    xSql = xSql & "     ELSE [M_仕入先].[電話番号] END AS 電話番号 "                   '8
    xSql = xSql & " , CASE WHEN IsNull([M_取引設定].[請求元所在地郵便番号], '') <> '' THEN [M_取引設定].[請求元FAX番号] "
    xSql = xSql & "     ELSE [M_仕入先].[FAX番号] END AS FAX番号 "                     '9

    xSql = xSql & " , [M_仕入先].[ASP担当窓口]"             '10
    xSql = xSql & " , [M_仕入先].[ASP担当窓口連絡先]"       '11
    xSql = xSql & " , [M_仕入先].[ASP担当窓口ﾒｰﾙｱﾄﾞﾚｽ]"     '12
    xSql = xSql & " , [M_仕入先].[ASP担当窓口副窓口]"           '13
    xSql = xSql & " , [M_仕入先].[ASP担当窓口副窓口連絡先]"     '14
    xSql = xSql & " , [M_仕入先].[ASP担当窓口副窓口ﾒｰﾙｱﾄﾞﾚｽ]"   '15
    xSql = xSql & " , [M_企業仕入先].[自社仕入先CD]"        '16

    xSql = xSql & " , [M_銀行].[銀行CD] AS 取引銀行CD "                                '17
    xSql = xSql & " , [M_銀行].[銀行名] "                                              '18
    xSql = xSql & " , [M_銀行支店].[銀行支店CD] AS 取引銀行支店CD "                    '19
    xSql = xSql & " , [M_銀行支店].[支店名] "                                          '20
    xSql = xSql & " , CASE WHEN ISNULL([M_取引設定].[請求元取引銀行CD], 0) = 0 THEN [M_仕入先].[預金種別] "
    xSql = xSql & "     ELSE [M_取引設定].[請求元預金種別] END AS 預金種別 "           '21
    xSql = xSql & " , CASE WHEN ISNULL([M_取引設定].[請求元取引銀行CD], 0) = 0 THEN [M_仕入先].[口座番号] "
    xSql = xSql & "     ELSE [M_取引設定].[請求元口座番号] END AS 口座番号 "           '22
    xSql = xSql & " , CASE WHEN ISNULL([M_取引設定].[請求元取引銀行CD], 0) = 0 THEN [M_仕入先].[口座名] "
    xSql = xSql & "     ELSE [M_取引設定].[請求元口座名] END AS 口座名 "               '23
    
    xSql = xSql & " , ISNULL([M_企業仕入先].[締日]"
    xSql = xSql & "               ,[M_企業].[締日]) AS 締日 "                          '24
    xSql = xSql & " , ISNULL([M_企業仕入先].[支払ｻｲﾄ]"
    xSql = xSql & "               ,[M_企業].[支払ｻｲﾄ]) AS 支払ｻｲﾄ "                    '25
    xSql = xSql & " , ISNULL([M_企業仕入先].[支払区分],0)"                             '26
    xSql = xSql & " , ISNULL([M_企業仕入先].[支払日]"
    xSql = xSql & "               ,[M_企業].[支払日]) AS 支払日 "                      '27
    xSql = xSql & " , ISNULL([M_企業仕入先].[支払方法]"
    xSql = xSql & "               ,[M_企業].[支払方法]) AS 支払方法 "                  '28
    xSql = xSql & " , ISNULL([M_企業仕入先].[合計端数桁数]"
    xSql = xSql & "               ,[M_企業].[合計端数桁数]) AS 合計端数桁数 "          '29
    xSql = xSql & " , ISNULL([M_企業仕入先].[合計端数処理区分]"
    xSql = xSql & "               ,[M_企業].[合計端数処理区分]) AS 合計端数処理区分 "  '30
    xSql = xSql & " , ISNULL([M_企業仕入先].[消費税区分]"
    xSql = xSql & "               ,[M_企業].[消費税区分]) AS 消費税区分 "              '31
    xSql = xSql & " , ISNULL([M_企業仕入先].[消費税計算区分]"
    xSql = xSql & "               ,[M_企業].[消費税計算区分]) AS 消費税計算区分 "      '32
    xSql = xSql & " , ISNULL([M_企業仕入先].[消費税端数桁数]"
    xSql = xSql & "               ,[M_企業].[消費税端数桁数]) AS 消費税端数桁数 "          '33
    xSql = xSql & " , ISNULL([M_企業仕入先].[消費税端数処理区分]"
    xSql = xSql & "               ,[M_企業].[消費税端数処理区分]) AS 消費税端数処理区分 "  '34
    xSql = xSql & " , ISNULL([M_企業仕入先].[発注区分]"
    xSql = xSql & "             ,[M_仕入先].[発注区分]) AS 発注区分 "                  '35
    xSql = xSql & " , [M_仕入先].[発注FAX番号1]"        '36
    xSql = xSql & " , [M_仕入先].[発注FAX番号2]"        '37
    xSql = xSql & " , ISNULL([M_企業仕入先].[支払通知書明細区分]"
    xSql = xSql & "             ,[M_仕入先].[支払通知書明細区分]) AS 支払通知書明細区分 "  '38
    xSql = xSql & " , [M_仕入先].[自社開始伝票番号]"        '39
    xSql = xSql & " , [M_仕入先].[自社終了伝票番号]"        '40
    xSql = xSql & " , [M_仕入先].[自社最終伝票番号]"        '41 
    xSql = xSql & " , ISNULL([M_企業仕入先].[伝票制御区分],0) AS 伝票制御区分 "                         '42
    xSql = xSql & " , ISNULL([M_企業仕入先].[相場品使用区分],0) AS 相場品使用区分 "                     '43
    xSql = xSql & " , ISNULL([M_企業仕入先].[業者委任ﾌﾗｸﾞ],0) AS 業者委任ﾌﾗｸﾞ "                         '44
    xSql = xSql & " , ISNULL([M_企業仕入先].[買掛締承認区分],0) AS 買掛締承認区分 "                     '45
    xSql = xSql & " , ISNULL([M_企業仕入先].[食材自動承認区分],0) AS 食材自動承認区分 "                 '46
    xSql = xSql & " , ISNULL([M_企業仕入先].[ﾏｽﾀ単価自動反映区分],1) AS ﾏｽﾀ単価自動反映区分 "           '47
    xSql = xSql & " , ISNULL([M_企業仕入先].[店舗仕入単価設定区分],0) AS 店舗仕入単価設定区分 "         '48
    xSql = xSql & " , ISNULL([M_企業仕入先].[OBﾒﾝﾃ区分],1) AS OBﾒﾝﾃ区分 "                               '49
    xSql = xSql & " , ISNULL([M_企業仕入先].[調整伝票出力店舗],0) AS 調整伝票出力店舗 "                 '50
    xSql = xSql & " , ISNULL([M_企業仕入先].[発注未使用区分],0) AS 発注未使用区分 "                     '51
    xSql = xSql & " , ISNULL([M_企業仕入先].[店舗単価強制自動反映区分],0) AS 店舗単価強制自動反映区分 " '52
    xSql = xSql & " , ISNULL([M_企業仕入先].[伝票単価制御区分],1) AS 伝票単価制御区分 "                 '53
    xSql = xSql & " , ISNULL([M_企業仕入先].[食材自動切換区分],0) AS 食材自動切換区分 "                 '54
    xSql = xSql & " , ISNULL([M_企業仕入先].[諸口企業食材CD取扱区分],2) AS 諸口企業食材CD取扱区分 "     '55
    xSql = xSql & " , ISNULL([M_企業仕入先].[諸口企業食材CD],'') AS 諸口企業食材CD "                    '56
    xSql = xSql & " , ISNULL([M_企業食材_諸口].[企業食材名称],'') AS 諸口企業食材名称 "                 '57
    xSql = xSql & " , ISNULL([M_企業仕入先].[割戻設定使用区分],0) AS 割戻設定使用区分 "                 '58
    xSql = xSql & " , ISNULL([M_ｾﾝﾀｰﾌｨｰ].[企業食材CD_標準税率],'') AS ｾﾝﾀｰﾌｨｰ対象企業食材CD_標準税率 "  '59
    xSql = xSql & " , ISNULL([M_企業食材_ｾﾝﾀｰﾌｨｰ_標準税率].[企業食材名称],'') AS ｾﾝﾀｰﾌｨｰ対象企業食材名称_標準税率 " '60
    xSql = xSql & " , ISNULL([M_企業仕入先].[新規伝票登録制御区分],0)"                                  '61
    xSql = xSql & " , ISNULL([MT_店舗選択表示].[表示順],0) AS 割戻伝票出力店舗INDEX "                   '62
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻伝票出力部門CD],0) AS 割戻伝票出力部門CD "           '63
    xSql = xSql & " , ISNULL([M_ｾﾝﾀｰﾌｨｰ].[仕入ﾃﾞｰﾀUL自動出荷区分],0) "                                  '64
    xSql = xSql & " , ISNULL([M_企業仕入先].[残高管理区分],0) AS 残高管理区分 "                         '65
    xSql = xSql & " , ISNULL([M_企業仕入先].[科目違い伝票登録否認区分],0) AS 科目違い伝票登録否認区分 " '66
    xSql = xSql & " , ISNULL([M_企業仕入先].[検品制御区分],0) AS 検品制御区分 "                         '67
    xSql = xSql & " , ISNULL([M_企業仕入先].[仕入先使用食材設定可否区分],0) AS 仕入先使用食材設定可否区分 " '68
    xSql = xSql & " , ISNULL([M_企業修正].[食材承認ルート設定使用段階],0) AS 食材承認ルート使用段階_企業修正" '69
    xSql = xSql & " , ISNULL([M_企業仕入先].[食材承認ルート使用有無区分],1) AS 食材承認ルート使用有無区分 " '70
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻伝票作成区分],0) AS 割戻伝票作成区分 "               '71
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻伝票出力区分],0) AS 割戻伝票出力区分 "               '72
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻計算区分],0) AS 割戻計算タイミング "                 '73
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻単価桁数],1) AS 割戻単価桁数 "                       '74
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻単価端数処理],0) AS 割戻単価端数処理 "               '75
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻金額計算単位],0) AS 割戻金額計算単位 "               '76
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻金額端数処理],0) AS 割戻金額端数処理 "               '77
    xSql = xSql & " , [M_仕入先].[適格請求書発行事業者登録番号] "                                       '78
    xSql = xSql & " , ISNULL([M_取引設定].[消費税率区分], [M_仕入先].[消費税率区分]) AS 消費税率区分" '79
    xSql = xSql & " , ISNULL([M_企業仕入先].[消費税計算方法切替月度],LEFT([M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日],7)) AS 消費税計算方法切替月度 " '80
    xSql = xSql & " , LEFT([M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日],7)   AS 消費税計算方法切替月度_年月範囲開始 " '81
    xSql = xSql & " , LEFT([M_ｺﾝﾄﾛｰﾙ].[適格請求書開始日],7) AS 消費税計算方法切替月度_年月範囲終了 " '82
    xSql = xSql & " , ISNULL(LEFT(買掛締.買掛締最大年月日,7),'0000/00') AS 買掛締最大年月 " '83
    xSql = xSql & " , ISNULL([M_企業仕入先].[消費税計算方法区分]," & G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX & ") AS 消費税計算方法区分 " '84
    xSql = xSql & " , ISNULL([M_企業仕入先].[適格請求書発行事業者登録番号出力区分]," & G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING & ") AS 適格請求書発行事業者登録番号出力区分 " '85
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_仕入先登録番号] , [M_仕入先].[適格請求書発行事業者登録番号]) AS 企業発行適格請求書_仕入先登録番号 " '86
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_確認メッセージ] , '内容に訂正・誤り等がありましたら、１０日以内にご連絡ください。') AS 企業発行適格請求書_確認メッセージ " '87
    xSql = xSql & " , ISNULL([M_割戻基本設定].[割戻金額税率区分] , " & P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_STANDARD & ") AS 割戻金額税率区分 " '88
    xSql = xSql & " , CASE WHEN EXISTS ("
    xSql = xSql & "               SELECT * FROM S_入出荷予定伝票HF WITH(NOLOCK) "
    xSql = xSql & "                WHERE S_入出荷予定伝票HF.企業CD   = M_企業選択.企業CD"
    xSql = xSql & "                  AND S_入出荷予定伝票HF.仕入先CD = M_企業選択.仕入先CD"
    xSql = xSql & "                  AND S_入出荷予定伝票HF.精算仕入日 > ISNULL(買掛締.買掛締最大年月日, '0000/00/00') "
    xSql = xSql & "                  AND S_入出荷予定伝票HF.精算仕入日 < LEFT(dbo.fn_GetGetsudoHanni2(M_ｺﾝﾄﾛｰﾙ.軽減税率開始日,ISNULL([M_企業仕入先].締日,[M_企業].決算日),1),10) "
    xSql = xSql & "   ) THEN 1 ELSE 0 END AS 旧税率買掛未締伝票存在フラグ "     '89
    xSql = xSql & " , ISNULL([M_ｾﾝﾀｰﾌｨｰ].[企業食材CD_軽減税率],'') AS ｾﾝﾀｰﾌｨｰ対象企業食材CD_軽減税率 "              '90
    xSql = xSql & " , ISNULL([M_企業食材_ｾﾝﾀｰﾌｨｰ_軽減税率].[企業食材名称],'') AS ｾﾝﾀｰﾌｨｰ対象企業食材名称_軽減税率 " '91
    xSql = xSql & " , ISNULL([M_ｾﾝﾀｰﾌｨｰ].[企業食材CD_非課税],'') AS ｾﾝﾀｰﾌｨｰ対象企業食材CD_非課税 "                  '92
    xSql = xSql & " , ISNULL([M_企業食材_ｾﾝﾀｰﾌｨｰ_非課税].[企業食材名称],'') AS ｾﾝﾀｰﾌｨｰ対象企業食材名称_非課税 "     '93
    xSql = xSql & " , WK_食材.標準税率食材存在フラグ"     '94
    xSql = xSql & " , WK_食材.軽減税率食材存在フラグ "    '95
    xSql = xSql & " , WK_食材.非課税食材存在フラグ "      '96
    xSql = xSql & " , ISNULL([M_企業仕入先].[全銀フォーマット手数料区分],1) AS 全銀フォーマット手数料区分 " '97
    xSql = xSql & " , ISNULL([M_企業仕入先].[店舗毎単価使用区分],0) AS 店舗毎単価使用区分 " '98
    xSql = xSql & " , ISNULL([M_仕入先].[事業者区分],0) AS 事業者区分 "                                             '99
    xSql = xSql & " , ISNULL([M_仕入先].[税額算定区分],0) AS 税額算定区分 "                                         '100
    xSql = xSql & " , ISNULL([M_仕入先].[事業者登録番号出力適用日],'') AS 事業者登録番号出力適用日 "                '101
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_事業者区分]," & P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON & ") AS 企業発行適格請求書_事業者区分 "                 '102
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_税額算定区分]," & P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL & ") AS 企業発行適格請求書_税額算定区分 "       '103
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_事業者登録番号出力適用日], ?) AS 企業発行適格請求書_事業者登録番号出力適用日 "                                                       '104
    Call xParameterList.addVarchar(apstrTekikakuSeikyuStartDate,10) '適格請求書開始日  , varchar(10, 0)
    xSql = xSql & " , [M_仕入先].[発注区分] AS 仕入先発注区分 "                     '105
    xSql = xSql & " , ISNULL([M_企業仕入先].[特定項目設定権限区分],1) AS 特定項目設定権限区分 "                     '106
    xSql = xSql & " , ISNULL([M_企業仕入先].[請求システム出力区分],'') AS 請求システム出力区分 "                     '107
    xSql = xSql & " , [M_仕入先].[新事業者区分開始日] AS 新事業者区分開始日 "         '108
    xSql = xSql & " , [M_仕入先].[新事業者区分] AS 新事業者区分 "                    '109
    xSql = xSql & " , [M_仕入先].[新税額算定区分] AS 新税額算定区分 "                '110
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_新事業者区分開始日], '') AS 企業発行適格請求書_新事業者区分開始日 " '111
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_新事業者区分]," & P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON & ") AS 企業発行適格請求書_新事業者区分 "           '112
    xSql = xSql & " , ISNULL([M_企業仕入先].[企業発行適格請求書_新税額算定区分]," & P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL & ") AS 企業発行適格請求書_新税額算定区分 "  '113
    xSql = xSql & " , ISNULL([M_企業仕入先].[調整伝票出力部門],0) AS 調整伝票出力部門 "                 '114
    xSql = xSql & " , ISNULL([M_企業仕入先].[調整伝票出力科目],0) AS 調整伝票出力科目 "                 '115
    xSql = xSql & " , [WK_店舗].表示順 "                 '116

    xSql = xSql & " FROM [M_仕入先] WITH(NOLOCK)"
    xSql = xSql & " INNER JOIN [M_企業選択] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_仕入先].[仕入先CD] = [M_企業選択].[仕入先CD] "
    xSql = xSql & " LEFT JOIN [M_企業仕入先] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_企業選択].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "  AND [M_企業選択].[企業CD]   = [M_企業仕入先].[企業CD] "
    xSql = xSql & " LEFT JOIN [M_企業] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_企業].[企業CD]   = [M_企業選択].[企業CD] "
    xSql = xSql & " LEFT JOIN [M_企業修正] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_企業].[企業CD]   = [M_企業修正].[企業CD] "
    xSql = xSql & " LEFT JOIN [M_企業食材] M_企業食材_諸口 WITH(NOLOCK)"
    xSql = xSql & "   ON [M_企業仕入先].[企業CD]           = [M_企業食材_諸口].[企業CD] "
    xSql = xSql & "  AND [M_企業仕入先].[諸口企業食材CD]   = [M_企業食材_諸口].[企業食材CD] "
    xSql = xSql & " LEFT JOIN [M_ｾﾝﾀｰﾌｨｰ] WITH(NOLOCK)"
    xSql = xSql & "   ON [M_ｾﾝﾀｰﾌｨｰ].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "  AND [M_ｾﾝﾀｰﾌｨｰ].[企業CD]   = [M_企業仕入先].[企業CD] "
    xSql = xSql & " LEFT JOIN [M_企業食材] M_企業食材_ｾﾝﾀｰﾌｨｰ_標準税率 WITH(NOLOCK) "
    xSql = xSql & "   ON [M_ｾﾝﾀｰﾌｨｰ].[企業CD]              = [M_企業食材_ｾﾝﾀｰﾌｨｰ_標準税率].[企業CD] "
    xSql = xSql & "  AND [M_ｾﾝﾀｰﾌｨｰ].[企業食材CD_標準税率] = [M_企業食材_ｾﾝﾀｰﾌｨｰ_標準税率].[企業食材CD] "
    xSql = xSql & " LEFT JOIN [M_企業食材] M_企業食材_ｾﾝﾀｰﾌｨｰ_軽減税率 WITH(NOLOCK) "
    xSql = xSql & "   ON [M_ｾﾝﾀｰﾌｨｰ].[企業CD]              = [M_企業食材_ｾﾝﾀｰﾌｨｰ_軽減税率].[企業CD] "
    xSql = xSql & "  AND [M_ｾﾝﾀｰﾌｨｰ].[企業食材CD_軽減税率] = [M_企業食材_ｾﾝﾀｰﾌｨｰ_軽減税率].[企業食材CD] "
    xSql = xSql & " LEFT JOIN [M_企業食材] M_企業食材_ｾﾝﾀｰﾌｨｰ_非課税 WITH(NOLOCK) "
    xSql = xSql & "   ON [M_ｾﾝﾀｰﾌｨｰ].[企業CD]            = [M_企業食材_ｾﾝﾀｰﾌｨｰ_非課税].[企業CD] "
    xSql = xSql & "  AND [M_ｾﾝﾀｰﾌｨｰ].[企業食材CD_非課税] = [M_企業食材_ｾﾝﾀｰﾌｨｰ_非課税].[企業食材CD] "
    xSql = xSql & " LEFT JOIN [M_取引設定] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_企業選択].[仕入先CD] = [M_取引設定].[仕入先CD] "
    xSql = xSql & "  AND [M_企業選択].[企業CD]   = [M_取引設定].[企業CD] "
    xSql = xSql & " LEFT JOIN [M_銀行] WITH(NOLOCK) "
    xSql = xSql & "   ON CASE WHEN ISNULL([M_取引設定].[請求元取引銀行CD], 0) = 0 THEN [M_仕入先].[取引銀行CD] "
    xSql = xSql & "             ELSE [M_取引設定].[請求元取引銀行CD] END = [M_銀行].[銀行CD] "
    xSql = xSql & " LEFT JOIN [M_銀行支店] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_銀行].[銀行CD] = [M_銀行支店].[銀行CD] "
    xSql = xSql & "  AND CASE WHEN ISNULL([M_取引設定].[請求元取引銀行CD], 0) = 0 THEN [M_仕入先].[取引銀行支店CD] "
    xSql = xSql & "             ELSE [M_取引設定].[請求元取引銀行支店CD] END = [M_銀行支店].[銀行支店CD] "
    xSql = xSql & " LEFT JOIN [M_割戻基本設定] WITH(NOLOCK)"
    xSql = xSql & "   ON [M_割戻基本設定].[仕入先CD] = [M_企業仕入先].[仕入先CD] "
    xSql = xSql & "  AND [M_割戻基本設定].[企業CD]   = [M_企業仕入先].[企業CD]   "
    xSql = xSql & " LEFT JOIN [MT_店舗選択表示] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_割戻基本設定].[企業CD]   = [MT_店舗選択表示].[表示企業CD] "
    xSql = xSql & "  AND [M_割戻基本設定].[割戻伝票出力店舗CD]   = [MT_店舗選択表示].[表示店舗CD] "
    xSql = xSql & " LEFT JOIN [M_ｺﾝﾄﾛｰﾙ] WITH(NOLOCK) "
    xSql = xSql & "   ON [M_ｺﾝﾄﾛｰﾙ].[ID] = 1 "
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT 企業CD , 仕入先CD , MAX(S_買掛締F.買掛締年月日) AS 買掛締最大年月日"
    xSql = xSql & "       FROM S_買掛締F WITH(NOLOCK)"
    xSql = xSql & "     GROUP BY 企業CD , 仕入先CD "
    xSql = xSql & " ) 買掛締 "
    xSql = xSql & "   ON 買掛締.[企業CD]   = [M_企業選択].[企業CD] "
    xSql = xSql & "  AND 買掛締.[仕入先CD] = [M_企業選択].[仕入先CD] "
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "     SELECT 企業CD"
    xSql = xSql & "          , 業者CD"
    xSql = xSql & "          , MAX(CASE WHEN (消費税区分 <> " & P_CON_SHOHIZEI_KUBUN_HIKAZEI & " OR 新消費税区分 <> " & P_CON_SHOHIZEI_KUBUN_HIKAZEI & ") AND 消費税率区分 = 1 THEN 1 ELSE 0 END) AS 標準税率食材存在フラグ"
    xSql = xSql & "          , MAX(CASE WHEN (消費税区分 <> " & P_CON_SHOHIZEI_KUBUN_HIKAZEI & " OR 新消費税区分 <> " & P_CON_SHOHIZEI_KUBUN_HIKAZEI & ") AND 消費税率区分 = 0 THEN 1 ELSE 0 END) AS 軽減税率食材存在フラグ"
    xSql = xSql & "          , MAX(CASE WHEN  消費税区分  = " & P_CON_SHOHIZEI_KUBUN_HIKAZEI & " OR 新消費税区分  = " & P_CON_SHOHIZEI_KUBUN_HIKAZEI & "                       THEN 1 ELSE 0 END) AS 非課税食材存在フラグ"
    xSql = xSql & "       FROM M_業者企業食材 WITH(NOLOCK)"
    xSql = xSql & "      WHERE 企業CD =  ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    xSql = xSql & "      GROUP BY 企業CD, 業者CD"
    xSql = xSql & " ) WK_食材 "
    xSql = xSql & "   ON WK_食材.[企業CD] = [M_企業選択].[企業CD] "
    xSql = xSql & "  AND WK_食材.[業者CD] = [M_企業選択].[仕入先CD] "
	xSql = xSql & " LEFT JOIN ( "
	xSql = xSql & cfGetSelectedTenpoSubQuery_Param(apintFcMode, aplngLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, aplngLogonKigyoCd, "0", xParameterList)
	xSql = xSql & ") AS [WK_店舗]"
	xSql = xSql & "  ON [WK_店舗].[企業CD] = [M_企業仕入先].[企業CD]"
	xSql = xSql & " AND [WK_店舗].[店舗CD] = [M_企業仕入先].[調整伝票出力店舗]"

    xSql = xSql & " WHERE [M_企業選択].[企業CD] = ? "
    xSql = xSql & "   AND [M_企業選択].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngRecordCnt_Setting, aparrRecordTbl_Setting, "afGetKigyoShiiresakiInfoList(kensakuAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case SQL_DATA_NONE
        Erase aparrRecordTbl_Setting
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afGetKigyoShiiresakiInfoList = True
    
End Function


Function afCheckSeikyuInfoList()
'************************************************************************
'*  関数名      : Function afCheckSeikyuInfoList
'*  機能概要    : M_請求書発行個別設定より必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xResultCode
    Dim xSystemDate
    xSystemDate = LEFT(cfSetDatetime(),10)
    
    afCheckSeikyuInfoList = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT * FROM " & LINK_SERVER_SEIKYU & "[M_請求書発行個別設定] WITH(NOLOCK)"

    xSql = xSql & " WHERE [M_請求書発行個別設定].[利用者区分] = 2 "
    xSql = xSql & "   AND [M_請求書発行個別設定].[階層1CD] = ? "
    xSql = xSql & "   AND [M_請求書発行個別設定].[請求書書式] = 0 "
    xSql = xSql & "   AND [M_請求書発行個別設定].[受取利用者区分] = 3 "
    xSql = xSql & "   AND [M_請求書発行個別設定].[受取階層1CD] = ? "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 18,0) '階層1CD, numeric(18, 0)
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 18,0) '受取階層1CD, numeric(18, 0)
    
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, aplngSeikyu_Setting, aparrSeikyu_Setting, "afCheckSeikyuInfoList(kensakuAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS

    Case SQL_DATA_NONE
        Erase aparrSeikyu_Setting
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing
    
    afCheckSeikyuInfoList = True
    
End Function


Function afGetShiiresakiEigyousyoCount()
'************************************************************************
'*  関数名      : Function afGetShiiresakiEigyousyoCount
'*  機能概要    : M_仕入先営業所より必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afGetShiiresakiEigyousyoCount = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT COUNT(*) FROM [M_仕入先営業所]"               
    xSql = xSql & " WHERE [M_仕入先営業所].[仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)    
    
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, aparrShiiresakiEigyousyo_Setting, "afGetShiiresakiEigyousyoCount(kensakuAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        aparrShiiresakiEigyousyo_Setting = CLng(aparrShiiresakiEigyousyo_Setting) 
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afGetShiiresakiEigyousyoCount = True
    
End Function


Function afExistsFcOwner()
'************************************************************************
'*  関数名      : Function afExistsFcOwner
'*  機能概要    : M_店舗よりFCｵｰﾅｰ企業の有無を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xResultCode
    
    afExistsFcOwner = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT * FROM [M_店舗]"               
    xSql = xSql & " WHERE [M_店舗].[企業CD] = ? "             
    xSql = xSql & "   AND [M_店舗].[FCｵｰﾅｰ企業CD] <> 0 "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0) '企業CD, numeric(8, 0)   

    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afExistsFcOwner(kensakuAjax_registLayer.asp)", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        apblnExistsFcOwner = true 
    Case SQL_DATA_NONE
        apblnExistsFcOwner = false
    Case Else
        'SQL_NG
        apintResultCode = cfIIf(cfSystemRetryPossible(xResultCode), G_CON_RESULT_CODE_NG_RETRY_POSSIBLE, G_CON_RESULT_CODE_NG)
        Set xParameterList = Nothing
        Exit Function
    End Select

    Set xParameterList = Nothing

    afExistsFcOwner = True
    
End Function


Function afGetShokuzaiShoninRouteInfoList()
'************************************************************************
'*  関数名      : Function afGetShokuzaiShoninRouteInfoList
'*  機能概要    : (M_食材承認ルート_仕入先) , M_食材承認ルートより必要情報を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*        　　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xIdx
    Dim xExistFlg_ShokuzaiShoninRoute_Shiiresaki
    
    afGetShokuzaiShoninRouteInfoList = False
    aplngDefault_ShoninRouteCode = 0
    
    Set xParameterList = New ParameterList

    '事前に[M_食材承認ルート_仕入先]の存在確認を行う
    If Not afGetExistFlg_ShokuzaiShoninRoute_Shiiresaki(xExistFlg_ShokuzaiShoninRoute_Shiiresaki) Then
        Exit Function
    End If
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT "
    xSql = xSql & "    [M_食材承認ルート].[企業CD]"
    xSql = xSql & "  , [M_食材承認ルート].[食材承認ﾙｰﾄCD]"
    xSql = xSql & "  , [M_食材承認ルート].[食材承認ﾙｰﾄ名]"
    If xExistFlg_ShokuzaiShoninRoute_Shiiresaki Then
        xSql = xSql & "  , [M_食材承認ルート_仕入先].[初期値区分] "
    Else
        xSql = xSql & "  , [M_食材承認ルート].[初期値区分] "
    End If
    xSql = xSql & " FROM [M_食材承認ルート] WITH(NOLOCK) "
    If xExistFlg_ShokuzaiShoninRoute_Shiiresaki Then
        xSql = xSql & " INNER JOIN [M_食材承認ルート_仕入先] WITH(NOLOCK) "
        xSql = xSql & "  ON [M_食材承認ルート_仕入先].[企業CD]        = [M_食材承認ルート].[企業CD] "
        xSql = xSql & " AND [M_食材承認ルート_仕入先].[仕入先CD]      = ? "
        Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
        xSql = xSql & " AND [M_食材承認ルート_仕入先].[食材承認ﾙｰﾄCD] = [M_食材承認ルート].[食材承認ﾙｰﾄCD] "
    End If

    xSql = xSql & " WHERE [M_食材承認ルート].[企業CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)

    xSql = xSql & "ORDER BY"
    xSql = xSql & "    [M_食材承認ルート].[企業CD]"
    xSql = xSql & "  , [M_食材承認ルート].[食材承認ﾙｰﾄCD]"
    
    Set apDBResult_ShoninRoute = cfSelectArrayData(xSql, xParameterList, "afGetShokuzaiShoninRouteInfoList(kensakuAjax_registLayer.asp)")
    Select Case apDBResult_ShoninRoute.Code
    Case SQL_SUCCESS
        '初期値設定がされている承認ルートコードを求める
        For xIdx = 0 to apDBResult_ShoninRoute.RecordCnt - 1            
            If CDbl(apDBResult_ShoninRoute.RecordTbl(P_CON_ROUTE_COL_IS_DEFALT,xIdx)) = 1 Then
                aplngDefault_ShoninRouteCode = apDBResult_ShoninRoute.RecordTbl(P_CON_ROUTE_COL_ROUTE_CODE,xIdx)
            End if
        Next
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apDBResult_ShoninRoute.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetShokuzaiShoninRouteInfoList = True
    
End Function


Function afGetExistFlg_ShokuzaiShoninRoute_Shiiresaki(rExistFlg)
'************************************************************************
'*  関数名      : Function afGetExistFlg_ShokuzaiShoninRoute_Shiiresaki
'*  機能概要    : M_食材承認ルート_仕入先の存在確認を行う
'*  引数        : rExistFlg : 存在フラグ(ByRef)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴　　: Rev 18.11.21 新規作成 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetExistFlg_ShokuzaiShoninRoute_Shiiresaki = False
    
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT * "
    xSql = xSql & "  FROM [M_食材承認ルート_仕入先] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ? "
    xSql = xSql & "   AND [仕入先CD] = ? "
    Call xParameterList.AddNumeric(aplngLogonKigyoCd, 8,0)   '企業CD  , numeric(8, 0)
    Call xParameterList.AddNumeric(aplngShiiresakiCode, 8,0) '仕入先CD, numeric(8, 0)
    
    'SQL実行
    Set xDBResult = cfIsExistData(xSql, xParameterList, "afGetExistFlg_ShokuzaiShoninRoute_Shiiresaki(kensakuAjax_registLayer.asp)")
    
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        rExistFlg = True
    Case SQL_DATA_NONE
        rExistFlg = False
    Case Else
        'SQL_NG
        If xDBResult.IsSystemRetryPossible() Then
            apintResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    
    Set xParameterList = Nothing
    
    afGetExistFlg_ShokuzaiShoninRoute_Shiiresaki = True

End Function

Function afGetTekikakuSeikyuStartDate()
'************************************************************************
'*  関数名      : Function afGetTekikakuSeikyuStartDate
'*  機能概要    : 適格請求書開始日を取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afGetTekikakuSeikyuStartDate = False
    Set xParameterList = New ParameterList
    
    'SQL文(表示用リスト取得)
    xSql =  " SELECT M_ｺﾝﾄﾛｰﾙ.適格請求書開始日 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1 "
    
    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetTekikakuSeikyuStartDate(kensakuAjax_registLayer.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apstrTekikakuSeikyuStartDate = CStr(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetTekikakuSeikyuStartDate = True
    
End Function

Sub asCreateHtml_MeisaiSearch()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.13  新規作成 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 23.10.27 V2A9-963 企業仕入先マスタにて項目が増え適格事業者番号が出力できない by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
Dim xintShokuchiToriatukaiKubun


    Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOKUCHI_TORIATUKAI_KUBUN,0))
    Case P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_ON_SHOKUZAI_ARI
        xintShokuchiToriatukaiKubun = P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON
    Case P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_ON_SHOKUZAI_NASHI
        xintShokuchiToriatukaiKubun = P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON
    Case P_CON_SHOKUCHI_TORIATUKAI_KUBUN_OFF
        xintShokuchiToriatukaiKubun = P_CON_SHOKUCHI_TORIATUKAI_KUBUN_OFF
    End Select

    If aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_SHIN_ZIGYOSYA_KUBUN, 0) = "9999/99/99" Then
        aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_SHIN_ZIGYOSYA_KUBUN, 0) = ""
    End If
    If aparrRecordTbl_Setting(P_CON_COL_SHINZIGYOSYA_KUBUN_START_DATE, 0) = "9999/99/99" Then
        aparrRecordTbl_Setting(P_CON_COL_SHINZIGYOSYA_KUBUN_START_DATE, 0) = ""
    End If
%>
<form id="frmSetting" name="frmSetting">
	<div id="divShiiresakiName" style="margin-top:20px;margin-bottom:10px;">
		<table>
		<tr>
            <td class="cell_header" width="720px">
                <% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIIRESAKI_NAME,0)) %>
            </td>
        </tr>
        <tr>
            <td class="container">
                <div class="sample-container">
                <%If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then %>
                    <div class="sample-SettingKengenKubun"></div>
                    <span>仕入先に設定権限がある項目です</span>
                <%End If%>
                </div>
                <div>
                    <img src="<% cwStr(G_CON_IMG_BTN_SUB_RESET) %>" name="imgReset_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;" alt="入力リセット" title="入力リセット" />
                </div>
            </td>
		</tr>
		</table>
	</div>

    <div style="width: 100%">

    </div>

    <%'--------- タブヘッダ部分 ---------- '%>
	<div id="divTab">
		<table width="150px" id="tab_Shiiresaki" class="tbl_TabHead" onClick="asjChangeTab(<% cwStr(P_CON_TAB_SHIIRESAKI) %>);">
		<tr>
			<td class="cell_tab cell_tab_on cell_center cell_tab" id="cell_Shiiresaki" nowrap>仕入先情報</td>
		</tr>
		</table>
		<table width="150px" id="tab_Torihiki" class="tbl_TabHead" onClick="asjChangeTab(<% cwStr(P_CON_TAB_TORIHIKI) %>);">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cell_Torihiki" nowrap>取引情報</td>
		</tr>
		</table>
		<table width="150px" id="tab_CenterFee" class="tbl_TabHead" onClick="asjChangeTab(<% cwStr(P_CON_TAB_CENTER_FEE) %>);">
		<tr>
			<td class="cell_tab cell_tab_off cell_center cell_tab" id="cell_CenterFee" nowrap>割戻設定</td>
		</tr>
		</table>
		<table width="820px" style="clear:both;">
		<tr>
			<td style="height: 1px; background-color: #ff3333; font-size: 1pt;">&nbsp</td>
		</tr>
		</table>
	</div>

    <%'--------- 仕入先情報タブ ---------- '%>
    <table width="100%" id="tbl_Shiiresaki" class="tbl_radius tbl_shadow tbl_border tbl_Tab">
        <% Call asOutputRowByArrIndex("仕入先コード",P_CON_COL_SHIIRESAKI_CODE) %>
        <% Call asOutputRowByArrIndex("仕入先名称",P_CON_COL_SHIIRESAKI_NAME) %>
        <% Call asOutputRowByArrIndex("仕入先ｶﾅ名称",P_CON_COL_SHIIRESAKI_KANA_NAME) %>
        <tr>
            <td class="cell_header">
                仕入先略称
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="strShiiresakiRyakuName" style="width:210px" maxlength="30" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIIRESAKI_RYAKU_NAME,0)) %>" />
                <img src="<% = G_CON_IMG_ICON_REQUIRED %>" style="margin-left:5px;"/>
            </td>
        </tr>
        <% Call asOutputRowByArrIndex("代表者名",P_CON_COL_DAIHYOSHA_NAME) %>
        <% Call asOutputRowByArrIndex("所在地郵便番号",P_CON_COL_YUBINBANGO) %>
        <% Call asOutputRowByArrIndex("所在地1",P_CON_COL_SHOZAICHI_1) %>
        <% Call asOutputRowByArrIndex("所在地2",P_CON_COL_SHOZAICHI_2) %>
        <% Call asOutputRowByArrIndex("電話番号",P_CON_COL_TEL_NUMBER) %>
        <% Call asOutputRowByArrIndex("FAX番号",P_CON_COL_FAX_NUMBER) %>
        <% Call asOutputRowByArrIndex("ASP担当窓口",P_CON_COL_ASP_TANTO_NAME) %>
        <% Call asOutputRowByArrIndex("ASP担当窓口連絡先",P_CON_COL_ASP_TANTO_TEL) %>
        <% Call asOutputRowByArrIndex("ASP担当窓口メールアドレス",P_CON_COL_ASP_TANTO_MAIL) %>
        <% Call asOutputRowByArrIndex("ASP担当副窓口",P_CON_COL_ASP_TANTO_NAME_SUB) %>
        <% Call asOutputRowByArrIndex("ASP担当副窓口連絡先",P_CON_COL_ASP_TANTO_TEL_SUB) %>
        <% Call asOutputRowByArrIndex("ASP担当副窓口メールアドレス",P_CON_COL_ASP_TANTO_MAIL_SUB) %>
        <tr>
            <td class="cell_header">
                自社仕入先コード
            </td>
            <td class="cell_field" colspan="4" nowrap>
                <input type="text" id="strJishaShiiresakCode" maxlength="8" style="width:85px" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_JISHA_SHIIRESAKI_CODE,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header" rowspan="6" nowrap style="border-bottom-left-radius:8px;">
                適格請求事業者情報
            </td>
        </tr>
        <tr>
            <td class="cell_field" colspan="2" nowrap></td>
            <td class="cell_header" nowrap>
                新事業者区分開始日
            </td>
            <td class="cell_field" nowrap width="80px">
                <% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHINZIGYOSYA_KUBUN_START_DATE, 0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header" nowrap>
                事業者区分
            </td>
            <td class="cell_field" width="80px" nowrap>
                <% Call asShowZigyosyaKubun(aparrRecordTbl_Setting(P_CON_COL_ZIGYOSYA_KUBUN, 0)) %>
            </td>
            <td class="cell_header" nowrap>
                新事業者区分
            </td>
            <td class="cell_field" nowrap>
                <% Call asShowZigyosyaKubun(aparrRecordTbl_Setting(P_CON_COL_SHINZIGYOSYA_KUBUN, 0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header" nowrap>
                税額算定区分
            </td>
            <td class="cell_field" nowrap>
                <% Call asCheckTaxSanteiKubun(aparrRecordTbl_Setting(P_CON_COL_TAX_SANTEI_KUBUN, 0), 0) %>
            </td>
            <td class="cell_header" nowrap>
                新税額算定区分
            </td>
            <td class="cell_field" nowrap>
                <% Call asCheckTaxSanteiKubun(aparrRecordTbl_Setting(P_CON_COL_SHINZIGYOSYA_TAX_SANTEI_KUBUN, 0), 1) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header" nowrap>
                事業者登録番号出力適用日
            </td>
            <td class="cell_field" colspan="3" nowrap>
                <% cwStr(aparrRecordTbl_Setting(P_CON_COL_DATE_ZIGYOSYA_TOUROKU_NUM, 0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header" nowrap style="border-bottom-left-radius:0px;">
                適格請求書発行事業者登録番号
            </td>
            <td class="cell_field" colspan="3" nowrap>
                <span><% cwStr(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER, 0)) %></span>
            </td>
            <input type="hidden" id="strTekikakuSeikyushoJigyoshaNumber" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER,0)) %>" />
        </tr>
    </table>

    <%'--------- 取引情報タブ ---------- '%>
    <table width="100%" id="tbl_Torihiki" class="tbl_radius tbl_shadow tbl_border tbl_Tab nodisp" style="width: 100%; table-layout: fixed;">
        <tr>
            <td class="cell_header" style="width: 22.5%;">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TMFD90_SetteiKengenKubun')">
                    特定項目設定権限区分
                </span>
            </td>
            <td class="cell_field" nowrap style="width: 77.5%;">
                <%If apstrComType = 1 Or CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO then%>
                <% '管理者ログオンまたは特定項目設定権限区分が1(企業)の場合、ラジオボタン表示%>
                <label for="intSetteiKengenKubunKigyo<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO) %>">
                    <input type="radio" name="intSetteiKengenKubun"
                        id="intSetteiKengenKubunKigyo<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO) %>"
                        value="<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0), P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO)) %> />企業
                </label>
                <label for="intSetteiKengenKubunShiiresaki<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI) %>">
                    <input type="radio" name="intSetteiKengenKubun"
                        id="intSetteiKengenKubunShiiresaki<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI) %>"
                        value="<% cwStr(P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0), P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI)) %> />仕入先
                </label>
                <%else %>
                <% 'それ以外のログオンの場合、ラベル表示%>
                <input id="intSetteiKengenKubun" type="hidden" name="intSetteiKengenKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>" />
                    <% If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then %>企業
                    <% Else %>仕入先
                    <% End If %>
                <%end if %>
                <input id="intSetteiKengenKubun_BeforeChange" type="hidden" name="intSetteiKengenKubun_BeforeChange" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                取引銀行
            </td>
            <td class="cell_field" nowrap>
                <%cwStr(aparrRecordTbl_Setting(P_CON_COL_TORIHIKI_GINKO_NAME,0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                取引銀行支店
            </td>
            <td class="cell_field" nowrap>
                <%cwStr(aparrRecordTbl_Setting(P_CON_COL_TORIHIKI_GINKO_SHITEN_NAME,0)) %>
                <input type="hidden" id="hidGinko_Shiten" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_TORIHIKI_GINKO_SHITEN_CODE,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                預金種別
            </td>
            <td class="cell_field" nowrap>
                <%Select Case CLng(aparrRecordTbl_Setting(P_CON_COL_YOKIN_SHUBETU,0)) %>
                <%       Case P_CON_YOKIN_FUTU %>
                            普通
                <%       Case P_CON_YOKIN_TOZA %>
                            当座
                <%       Case P_CON_YOKIN_NOSELECT %>
                <%End Select %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                口座番号
            </td>
            <td class="cell_field" nowrap>
                <%cwStr(aparrRecordTbl_Setting(P_CON_COL_KOZA_NUMBER,0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                口座名
            </td>
            <td class="cell_field" nowrap>
                <%cwStr(aparrRecordTbl_Setting(P_CON_COL_KOZA_NAME,0)) %>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                残高管理
            </td>
            <td class="cell_field" nowrap>
                <label for="intZandakaKanri<% cwStr(P_CON_ZANDAKAKANRI_ON) %>">
                    <input type="radio" name="intZandakaKanri"
                        id="intZandakaKanri<% cwStr(P_CON_ZANDAKAKANRI_ON) %>"
                        value="<% cwStr(P_CON_ZANDAKAKANRI_ON) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_ZANDAKAKANRI_KUBUN,0), P_CON_ZANDAKAKANRI_ON)) %>
                        />する
                </label>
                <label for="intZandakaKanri<% cwStr(P_CON_ZANDAKAKANRI_OFF) %>">
                    <input type="radio" name="intZandakaKanri"
                        id="intZandakaKanri<% cwStr(P_CON_ZANDAKAKANRI_OFF) %>"
                        value="<% cwStr(P_CON_ZANDAKAKANRI_OFF) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_ZANDAKAKANRI_KUBUN,0), P_CON_ZANDAKAKANRI_OFF)) %>
                        />しない
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                合計端数桁数
            </td>
            <td class="cell_field" nowrap>
                <select id="selGokeiHasuKetasu" style="HEIGHT: 22px; WIDTH: 80px">
                    <option value="<% cwStr(P_CON_HASU_KETA_1) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GOKEI_HASU_KETA,0), P_CON_HASU_KETA_1)) %>>1円</option>
                    <option value="<% cwStr(P_CON_HASU_KETA_10) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GOKEI_HASU_KETA,0), P_CON_HASU_KETA_10)) %>>10円</option>
                    <option value="<% cwStr(P_CON_HASU_KETA_100) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GOKEI_HASU_KETA,0), P_CON_HASU_KETA_100)) %>>100円</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                合計端数処理区分
            </td>
            <td class="cell_field" nowrap>
                <select id="selGokeiHasuShoriKubun" style="HEIGHT: 22px; WIDTH: 80px">
                    <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_KIRISUTE) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GOKEI_HASUSHORI_KUBUN,0), P_CON_HASU_SHORIKUBUN_KIRISUTE)) %>>切り捨て</option>
                    <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_SHISHAGONYU) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GOKEI_HASUSHORI_KUBUN,0), P_CON_HASU_SHORIKUBUN_SHISHAGONYU)) %>>四捨五入</option>
                    <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_KIRIAGE) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GOKEI_HASUSHORI_KUBUN,0), P_CON_HASU_SHORIKUBUN_KIRIAGE)) %>>切り上げ</option>
                </select>
            </td>
        </tr> 
        <tr>
            <td class="cell_header">
                代表消費税区分
            </td>
            <td class="cell_field" nowrap>
                <% '発注区分が 3(：FAX)または4(：不参加)の場合はラジオボタン選択、それ以外の場合はラベル表示とする %>
                <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_HACCHU_KUBUN, 0)) %>
                <% Case P_CON_HACCHU_KUBUN_FAX , P_CON_HACCHU_KUBUN_MISANKA %>
                    <label for="lngDaihyoTaxrateKubun<% cwStr(G_CON_TAXRATE_KUBUN_REDUCED) %>">
                        <input type="radio" name="lngDaihyoTaxrateKubun"
                            id="lngDaihyoTaxrateKubun<% cwStr(G_CON_TAXRATE_KUBUN_REDUCED) %>"
                            value="<% cwStr(G_CON_TAXRATE_KUBUN_REDUCED) %>"
                            <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_DAIHYO_TAXRATE_KUBUN,0), G_CON_TAXRATE_KUBUN_REDUCED)) %>
                            />軽減税率
                    </label>
                    <label for="lngDaihyoTaxrateKubun<% cwStr(G_CON_TAXRATE_KUBUN_STANDARD) %>">
                        <input type="radio" name="lngDaihyoTaxrateKubun"
                            id="lngDaihyoTaxrateKubun<% cwStr(G_CON_TAXRATE_KUBUN_STANDARD) %>"
                            value="<% cwStr(G_CON_TAXRATE_KUBUN_STANDARD) %>"
                            <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_DAIHYO_TAXRATE_KUBUN,0), G_CON_TAXRATE_KUBUN_STANDARD)) %>
                            />標準税率
                    </label>
                    <input type="hidden" id="hidRadioExistsFlg_DaihyoTaxrateKubun" name="hidRadioExistsFlg_DaihyoTaxrateKubun" value="1" />
                <% Case Else %>
                    <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_DAIHYO_TAXRATE_KUBUN,0)) %>
                    <% Case G_CON_TAXRATE_KUBUN_REDUCED %>
                        軽減税率
                    <% Case Else %>
                        標準税率
                    <% End Select %>
                    <input type="hidden" id="hidRadioExistsFlg_DaihyoTaxrateKubun" name="hidRadioExistsFlg_DaihyoTaxrateKubun" value="0" />
                <% End Select %>
            </td>
        </tr>
        <tr>
            <td class="cell_header" rowspan="2">
                請求書出力・計算設定
            </td>
        </tr>
        <tr>
            <td>
                <table style="width: 100.8%; margin: -1.5px -2px -2px -2px;">
                    <tr>
                        <%If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then %>
                        <td class="cell_header2"  width="150px">
                        <%Else %>
                        <td class="cell_header"  width="150px">
                        <%End If%>
                            消費税区分
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト表示 %>
                            <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <select id="selShohizeiKubun" style="HEIGHT: 22px; WIDTH: 80px">
                                <option value="<% cwStr(P_CON_SHOHIZEI_KUBUN_SOTOZEI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KUBUN,0), P_CON_SHOHIZEI_KUBUN_SOTOZEI)) %>>外税</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KUBUN_UCHIZEI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KUBUN,0), P_CON_SHOHIZEI_KUBUN_UCHIZEI)) %>>内税</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KUBUN_HIKAZEI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KUBUN,0), P_CON_SHOHIZEI_KUBUN_HIKAZEI)) %>>非課税</option>
                            </select>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <input id="selShohizeiKubun" type="hidden" name="selShohizeiKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KUBUN,0)) %>" />
                             <% If CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KUBUN,0)) = P_CON_SHOHIZEI_KUBUN_SOTOZEI Then %>外税
                             <% ElseIf CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KUBUN,0)) = P_CON_SHOHIZEI_KUBUN_UCHIZEI Then %>内税
                             <% Else %>非課税
                             <% End If %>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <%If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then %>
                        <td class="cell_header2">
                        <%Else %>
                        <td class="cell_header">
                        <%End If%>
                            消費税計算区分
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト表示 %>
                            <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <select id="selShohizeiKeisanKubun" style="HEIGHT: 22px; WIDTH: 150px" onchange="asShohizeiKeisanKubunChange();">
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO)) %>>企業請求単位</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO)) %>>店舗請求単位</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON)) %>>部門請求単位</option>
                                <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO)) %>>伝票単位</option>
                                <% '営業所マスタが存在する仕入先の場合、営業所請求単位も表示%>
                                <%if aparrShiiresakiEigyousyo_Setting >= 1 then%>
                                    <option value="<% cwStr(P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0), P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO)) %>>営業所請求単位</option>
                                <%end if %>
                            </select>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <input id="selShohizeiKeisanKubun" type="hidden" name="selShohizeiKeisanKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0)) %>" />
                             <% If CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO Then %>企業請求単位
                             <% ElseIf CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO Then %>店舗請求単位
                             <% ElseIf CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON Then %>部門請求単位
                             <% ElseIf CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_KEISAN_KUBUN,0)) = P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO Then %>営業所請求単位
                             <% Else %>伝票単位
                             <% End If %>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <%'請求DB. [M_請求書発行個別設定] に該当する企業・仕入先のレコードが存在する場合 %>
                        <%if aplngSeikyu_Setting = 1 then %>
                        <%If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then %>
                        <td class="cell_header2">
                        <%Else %>
                        <td class="cell_header">
                        <%End If%>
                            請求書システム出力区分
                        </td>
                        <%end if %>
                        <%'請求DB. [M_請求書発行個別設定] に該当する企業・仕入先のレコードが存在しない場合 %>
                        <%if aplngSeikyu_Setting = 0 then %>
                        <td class="cell_field" nowrap hidden>
                            <select id="strSeikyuSystemSyutsuryokuKubun" style="HEIGHT: 22px; WIDTH: 350px">
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A)) %> data-val='["0","1"]'>A：発行先企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B)) %> data-val='["2"]'>B：発行先企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C)) %> data-val='["3"]'>C：発行先企業>発行先店舗>発行先部門</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D)) %> data-val='["4"]'>D：発行元営業所>発行先企業</option>
                            </select>
                        </td>
                        <%'請求DB. [M_請求書発行個別設定] に該当する企業・仕入先のレコードが存在する場合 %>
                        <%else %>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト表示 %>
                            <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <select id="strSeikyuSystemSyutsuryokuKubun" style="HEIGHT: 22px; WIDTH: 450px">
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A)) %> data-val='["0","1"]'>A：発行先企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B)) %> data-val='["2","1"]'>B：発行先企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C)) %> data-val='["3","1"]'>C：発行先企業>発行先店舗>発行先部門</option>
                                <% '営業所マスタが存在する仕入先の場合、D～Fも表示%>
                                <%if aparrShiiresakiEigyousyo_Setting >= 1 then%>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D)) %> data-val='["0","1","4"]'>D：発行元営業所>発行先企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_E) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_E)) %> data-val='["2","1","4"]'>E：発行元営業所>発行先企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_F) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_F)) %> data-val='["3","1","4"]'>F：発行元営業所>発行先企業>発行先店舗>発行先部門</option>
                                <%end if %>
                                <% '店舗にFCオーナー企業設定が存在する場合、G～Iも表示%>
                                <%if apblnExistsFcOwner then%>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_G) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_G)) %> data-val='["0","1"]'>G：発行先FCオーナー企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_H) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_H)) %> data-val='["2","1"]'>H：発行先FCオーナー企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_I) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_I)) %> data-val='["3","1"]'>I：発行先FCオーナー企業>発行先店舗>発行先部門</option>
                                <%end if %>
                                <% '営業所マスタが存在する仕入先かつ店舗にFCオーナーが存在する場合、J～Lも表示%>
                                <%if aparrShiiresakiEigyousyo_Setting >= 1 AND apblnExistsFcOwner then%>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J)) %> data-val='["0","1","4"]'>J：発行元営業所>発行先FCオーナー企業</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_K) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_K)) %> data-val='["2","1","4"]'>K：発行元営業所>発行先FCオーナー企業>発行先店舗</option>
                                <option value="<% cwStr(P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_L) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0), P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_L)) %> data-val='["3","1","4"]'>L：発行元営業所>発行先FCオーナー企業>発行先店舗>発行先部門</option>
                                <%end if %>
                            </select>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <input id="strSeikyuSystemSyutsuryokuKubun" type="hidden" name="strSeikyuSystemSyutsuryokuKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) %>" />
                             <% If CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A Then %>A：発行先企業
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B Then %>B：発行先企業>発行先店舗
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C Then %>C：発行先企業>発行先店舗>発行先部門
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D Then %>D：発行元営業所>発行先企業
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_E Then %>E：発行元営業所>発行先企業>発行先店舗
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_F Then %>F：発行元営業所>発行先企業>発行先店舗>発行先部門
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_G Then %>G：発行先FCオーナー企業
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_H Then %>H：発行先FCオーナー企業>発行先店舗 
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_I Then %>I：発行先FCオーナー企業>発行先店舗>発行先部門
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J Then %>J：発行元営業所>発行先FCオーナー企業
                             <% ElseIf CStr(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN,0)) = P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_K Then %>K：発行元営業所>発行先FCオーナー企業>発行先店舗
                             <% Else %>L：発行元営業所>発行先FCオーナー企業>発行先店舗>発行先部門
                             <% End If %>
                            <% End Select %>
                        </td>
                        <%end if %>
                    </tr>
                    <tr>
                        <%If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then %>
                        <td class="cell_header2">
                        <%Else %>
                        <td class="cell_header">
                        <%End If%>
                            消費税端数処理区分
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト表示 %>
                            <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                            <select id="selShohizeiHasuShoriKubun" style="HEIGHT: 22px; WIDTH: 80px">
                                <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_KIRISUTE) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_HASUSHORI_KUBUN,0), P_CON_HASU_SHORIKUBUN_KIRISUTE)) %>>切り捨て</option>
                                <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_SHISHAGONYU) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_HASUSHORI_KUBUN,0), P_CON_HASU_SHORIKUBUN_SHISHAGONYU)) %>>四捨五入</option>
                                <option value="<% cwStr(P_CON_HASU_SHORIKUBUN_KIRIAGE) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_HASUSHORI_KUBUN,0), P_CON_HASU_SHORIKUBUN_KIRIAGE)) %>>切り上げ</option>
                            </select>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                            <input id="selShohizeiHasuShoriKubun" type="hidden" name="selShohizeiHasuShoriKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_HASUSHORI_KUBUN,0)) %>" />
                             <% If CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_HASUSHORI_KUBUN,0)) = P_CON_HASU_SHORIKUBUN_KIRISUTE Then %>切り捨て
                             <% ElseIf CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOHIZEI_HASUSHORI_KUBUN,0)) = P_CON_HASU_SHORIKUBUN_SHISHAGONYU Then %>四捨五入
                             <% Else %>切り上げ
                             <% End If %>
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI, "cell_header2", "cell_header") %>">
                            締日
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト表示 %>
                            <% Select Case CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <select id="selShimebiList" name="selShimebiList" style="HEIGHT: 22px; WIDTH: 80px">
                                    <% Call asMakeDateList(CDbl(aparrRecordTbl_Setting(P_CON_COL_SHIMEBI,0))) %>
                                </select>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <% If CInt(aparrRecordTbl_Setting(P_CON_COL_SHIMEBI,0)) = 99 Then %>月末
                                <% Else cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIMEBI,0) & "日") %>
                                <% End If %>
                                <input id="selShimebiList" type="hidden" name="selShimebiList" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIMEBI,0)) %>" />
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI, "cell_header2", "cell_header") %>">
                            支払サイト
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト表示 %>
                            <% Select Case CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <select id="selShiharaiSite" name="selShiharaiSite" style="HEIGHT: 22px; WIDTH: 80px">
                                    <% Call asMakeShiharaiSiteList(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_SITE,0)) %>
                                </select>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <%= afGetShiharaiSiteName(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_SITE,0))%>
                                <input id="selShiharaiSite" type="hidden" name="selShiharaiSite" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_SITE,0)) %>" />
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI, "cell_header2", "cell_header") %>">
                            支払日
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト・ラジオ表示 %>
                            <% Select Case CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <select id="selShiharaibiList" name="selShiharaibiList" style="HEIGHT: 22px; WIDTH: 80px">
                                    <% Call asMakeDateList(CDbl(aparrRecordTbl_Setting(P_CON_COL_SHIHARAIBI,0))) %>
                                </select>
                                <label for="intShiharaiKubun_<% cwStr(P_CON_SHIHARAI_KUBUN_BEFORE) %>">
                                    <input type="radio" name="intShiharaiKubun"
                                        id="intShiharaiKubun_<% cwStr(P_CON_SHIHARAI_KUBUN_BEFORE) %>"
                                        value="<% cwStr(P_CON_SHIHARAI_KUBUN_BEFORE) %>"
                                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_KUBUN,0), P_CON_SHIHARAI_KUBUN_BEFORE)) %>
                                        />土日祝祭日前
                                </label>
                                <label for="intShiharaiKubun_<% cwStr(P_CON_SHIHARAI_KUBUN_AFTER) %>">
                                    <input type="radio" name="intShiharaiKubun"
                                        id="intShiharaiKubun_<% cwStr(P_CON_SHIHARAI_KUBUN_AFTER) %>"
                                        value="<% cwStr(P_CON_SHIHARAI_KUBUN_AFTER) %>"
                                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_KUBUN,0), P_CON_SHIHARAI_KUBUN_AFTER)) %>
                                        />土日祝祭日明け
                                </label>
                                <label for="intShiharaiKubun_<% cwStr(P_CON_SHIHARAI_KUBUN_UNRELATED) %>">
                                    <input type="radio" name="intShiharaiKubun"
                                        id="intShiharaiKubun_<% cwStr(P_CON_SHIHARAI_KUBUN_UNRELATED) %>"
                                        value="<% cwStr(P_CON_SHIHARAI_KUBUN_UNRELATED) %>"
                                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_KUBUN,0), P_CON_SHIHARAI_KUBUN_UNRELATED)) %>
                                        />土日祝祭日考慮しない
                                </label>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <% If CInt(aparrRecordTbl_Setting(P_CON_COL_SHIHARAIBI,0)) = 99 Then %>月末
                                <% Else cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIHARAIBI,0) & "日") %>
                                <% End If %>
                                <%= afGetShiharaiKubunName(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_KUBUN,0))%>
                                <input id="selShiharaibiList" type="hidden" name="selShiharaibiList" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIHARAIBI,0)) %>" />
                                <input id="intShiharaiKubun" type="hidden" name="intShiharaiKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_KUBUN,0)) %>" />
                            <% End Select %>
                        </td>
                    </tr>
                    <tr>
                        <td class="<%=cfIIf(CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI, "cell_header2", "cell_header") %>">
                            支払方法
                        </td>
                        <td class="cell_field" nowrap>
                            <% '特定項目設定権限区分が 企業の場合、セレクト表示 %>
                            <% Select Case CInt(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN, 0)) %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO %>
                                <select id="selShiharaiHouhou" style="HEIGHT: 22px; WIDTH: 80px">
                                    <option value="<% cwStr(P_CON_SHIHARAI_HOUHOU_FURIKOMI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_HOUHOU,0), P_CON_SHIHARAI_HOUHOU_FURIKOMI)) %>>振込</option>
                                    <option value="<% cwStr(P_CON_SHIHARAI_HOUHOU_GENKIN) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_HOUHOU,0), P_CON_SHIHARAI_HOUHOU_GENKIN)) %>>現金</option>
                                    <option value="<% cwStr(P_CON_SHIHARAI_HOUHOU_KOGITTE) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_HOUHOU,0), P_CON_SHIHARAI_HOUHOU_KOGITTE)) %>>小切手</option>
                                    <option value="<% cwStr(P_CON_SHIHARAI_HOUHOU_TEGATA) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_HOUHOU,0), P_CON_SHIHARAI_HOUHOU_TEGATA)) %>>手形</option>
                                    <option value="<% cwStr(P_CON_SHIHARAI_HOUHOU_SOUSAI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_HOUHOU,0), P_CON_SHIHARAI_HOUHOU_SOUSAI)) %>>相殺</option>
                                </select>
                            <% '特定項目設定権限区分が 仕入先の場合、ラベル表示 %>
                            <% Case P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI %>
                                <%= afGetShiharaiHouhouName(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_HOUHOU,0))%>
                                <input id="selShiharaiHouhou" type="hidden" name="selShiharaiHouhou" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_HOUHOU,0)) %>" />
                            <% End Select %>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TaxKeisanHouhouKirikaeGatsudo')">
                    消費税計算方法切替月度
                </span>
            </td>
            <td class="cell_field" nowrap>
                <% '消費税計算方法切替月度が買掛締めされていない場合はセレクトボックス表示、締済みの場合はラベル表示とする %>
                <% If aparrRecordTbl_Setting(P_CON_COL_KAIKAKEJIME_MAX_NENGETSU,0) < aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO,0) Then %>
                    <select id="selTaxKeisanHouhouKirikaeGatsudo_Y" style="HEIGHT: 22px;" onchange="asChangeselTaxKeisanHouhouKirikaeGatsudo();">
                        <% Call csMakeNumberList(Left(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO_FROM,0),4) _
                                               , Left(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO_TO,0),4) , 4, LEFT(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO,0),4), Null) %>
                    </select>
                    <span>年</span>
                    <select id="selTaxKeisanHouhouKirikaeGatsudo_M" style="HEIGHT: 22px;" onchange="asChangeselTaxKeisanHouhouKirikaeGatsudo();">
                        <% Call csMakeNumberList(1 , 12 , 2, RIGHT(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO,0),2), Null) %>
                    </select>
                    <span>月度</span>
                    <input type="hidden" id="hidSelectExistsFlg_TaxKeisanHouhouKirikaeGatsudo" name="hidSelectExistsFlg_TaxKeisanHouhouKirikaeGatsudo" value="1" />
                    <input type="hidden" id="strTaxKeisanHouhouKirikaeGatsudoFrom" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO_FROM,0)) %>" />
                    <input type="hidden" id="strTaxKeisanHouhouKirikaeGatsudoTo"   value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO_TO  ,0)) %>" />
                <% Else %>
                    <% cwStr(LEFT(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO,0),4) & "年" _
                        & RIGHT(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO,0),2) & "月度") %>
                    <input type="hidden" id="hidSelectExistsFlg_TaxKeisanHouhouKirikaeGatsudo" name="hidSelectExistsFlg_TaxKeisanHouhouKirikaeGatsudo" value="0" />
                <% End If %>
                <input type="hidden" id="selTaxKeisanHouhouKirikaeGatsudo_Before" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO,0)) %>" />
                <input type="hidden" id="selTaxKeisanHouhouKirikaeGatsudo"        value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TaxKeisanHouhouKubun')">
                    消費税計算方法区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="lngTaxKeisanHouhouKubun<% cwStr(G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX) %>">
                    <input type="radio" name="lngTaxKeisanHouhouKubun"
                        id="lngTaxKeisanHouhouKubun<% cwStr(G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX) %>"
                        value="<% cwStr(G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_KUBUN,0), G_CON_TAX_CALC_METHOD_KUBUN_EXCLUDE_TAX)) %>
                        />税抜金額の積み上げ
                </label>
                <label for="lngTaxKeisanHouhouKubun<% cwStr(G_CON_TAX_CALC_METHOD_KUBUN_INCLUDE_TAX) %>">
                    <input type="radio" name="lngTaxKeisanHouhouKubun"
                        id="lngTaxKeisanHouhouKubun<% cwStr(G_CON_TAX_CALC_METHOD_KUBUN_INCLUDE_TAX) %>"
                        value="<% cwStr(G_CON_TAX_CALC_METHOD_KUBUN_INCLUDE_TAX) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_KUBUN,0), G_CON_TAX_CALC_METHOD_KUBUN_INCLUDE_TAX)) %>
                        />税込金額の積み上げ
                </label>
                <input type="hidden" id="lngTaxKeisanHouhouKubun_Before" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_TAX_CALC_METHOD_KUBUN,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header" width="200px" nowrap>
                発注区分
            </td>
            <td class="cell_field" nowrap>
                <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_HACCHU_KUBUN, 0)) %>
                <% Case P_CON_HACCHU_KUBUN_EOS %>
                    ＷＥＢ(DAT)
                <% Case P_CON_HACCHU_KUBUN_FTP %>
                    ＦＴＰ
                <% Case P_CON_HACCHU_KUBUN_HTML %>
                    ＷＥＢ
                <% Case P_CON_HACCHU_KUBUN_FAX %>
                    ＦＡＸ
                <% Case Else %>
                    不参加
                <% End Select %>
                <input type="hidden" id="intHacchuKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_HACCHU_KUBUN, 0)) %>" />
            </td>
        </tr>
        <% Call asOutputRowByArrIndex("発注FAX番号1",P_CON_COL_HACCHU_FAX_NUMBER_1) %>
        <% Call asOutputRowByArrIndex("発注FAX番号2",P_CON_COL_HACCHU_FAX_NUMBER_2) %>
            
        <tr>
            <td class="cell_header">
                支払通知書明細区分
            </td>
            <td class="cell_field" nowrap>
                <select id="selShiharaiTuuchishoMeisaiKubun" style="HEIGHT: 22px; WIDTH: 80px">
                    <option value="<% cwStr(P_CON_SHIHARAI_TUUCHISHO_KUBUN_NASHI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_TUUCHISHO_KUBUN,0), P_CON_SHIHARAI_TUUCHISHO_KUBUN_NASHI)) %>>無し</option>
                    <option value="<% cwStr(P_CON_SHIHARAI_TUUCHISHO_KUBUN_TENPO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_TUUCHISHO_KUBUN,0), P_CON_SHIHARAI_TUUCHISHO_KUBUN_TENPO)) %>>店舗単位</option>
                    <option value="<% cwStr(P_CON_SHIHARAI_TUUCHISHO_KUBUN_DENPYO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHIHARAI_TUUCHISHO_KUBUN,0), P_CON_SHIHARAI_TUUCHISHO_KUBUN_DENPYO)) %>>伝票単位</option>
                </select>
            </td>
        </tr>
        <% Call asOutputRowByArrIndex("自社開始伝票番号",P_CON_COL_JISHA_DENPYO_NUMBER_KAISHI) %>
        <% Call asOutputRowByArrIndex("自社終了伝票番号",P_CON_COL_JISHA_DENPYO_NUMBER_SYURYO) %>
        <% Call asOutputRowByArrIndex("自社最終伝票番号",P_CON_COL_JISHA_DENPYO_NUMBER_SAISYU) %>
        <tr>
            <td class="cell_header" rowspan="2">
                伝票制御区分
            </td>
            <td class="cell_field" nowrap>
                <select id="selDenpyoControlKubun" style="HEIGHT: 22px; WIDTH: 170px" onChange="asDenpyoControlKubunChange();">
                    <option value="<% cwStr(P_CON_DENPYO_CONTROL_KUBUN_NASHI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_DENPYO_SEIGYO_KUBUN,0), P_CON_DENPYO_CONTROL_KUBUN_NASHI)) %>>無し</option>
                    <option value="<% cwStr(P_CON_DENPYO_CONTROL_KUBUN_HACCHUJOJI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_DENPYO_SEIGYO_KUBUN,0), P_CON_DENPYO_CONTROL_KUBUN_HACCHUJOJI)) %>>発注分常時</option>
                    <option value="<% cwStr(P_CON_DENPYO_CONTROL_KUBUN_SOHO_HACCHUJOJI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_DENPYO_SEIGYO_KUBUN,0), P_CON_DENPYO_CONTROL_KUBUN_SOHO_HACCHUJOJI)) %>>双方確定後(発注分常時)</option>
                    <option value="<% cwStr(P_CON_DENPYO_CONTROL_KUBUN_SOHO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_DENPYO_SEIGYO_KUBUN,0), P_CON_DENPYO_CONTROL_KUBUN_SOHO)) %>>双方確定後</option>
                </select>
            </td>
        </tr>
        <tr>
            <td>
                <table style="width:100.8%;margin:-1.5px -2px -2px -2px;">
                    <tr>
                        <td class="cell_field" nowrap>
                                発注伝票
                        </td>
                        <td class="cell_field" style="width:360px;" nowrap>
                            <span id="spanHacchuDenpyo"></span>
                        </td>
                    </tr>
                    <tr>
                        <td class="cell_field" nowrap>
                                企業起票新規伝票
                        </td>
                        <td class="cell_field" nowrap>
                             <span id="spanKigyoKihyoShinkiDenpyo"></span>
                        </td>
                    </tr>
                    <tr>
                        <td class="cell_field" nowrap>
                                仕入先起票新規伝票
                        </td>
                        <td class="cell_field" nowrap>
                             <span id="spanShiiresakiKihyoShinkiDenpyo"></span>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
        
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_KenpinControlKubun')">
                    検品制御区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <label for="rdoKenpinControlKubun_<% cwStr(P_CON_KENPIN_CONTROL_KBN_NOT_EXIST) %>">
                    <input type="radio" name="rdoKenpinControlKubun"
                        id="rdoKenpinControlKubun_<% cwStr(P_CON_KENPIN_CONTROL_KBN_NOT_EXIST) %>"
                        value="<% cwStr(P_CON_KENPIN_CONTROL_KBN_NOT_EXIST) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KENPIN_CONTROL_KBN,0), P_CON_KENPIN_CONTROL_KBN_NOT_EXIST)) %>
                        />無し
                </label>
                <label for="rdoKenpinControlKubun_<% cwStr(P_CON_KENPIN_CONTROL_KBN_IMPOSSIBLE_KENPIN) %>">
                    <input type="radio" name="rdoKenpinControlKubun"
                        id="rdoKenpinControlKubun_<% cwStr(P_CON_KENPIN_CONTROL_KBN_IMPOSSIBLE_KENPIN) %>"
                        value="<% cwStr(P_CON_KENPIN_CONTROL_KBN_IMPOSSIBLE_KENPIN) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KENPIN_CONTROL_KBN,0), P_CON_KENPIN_CONTROL_KBN_IMPOSSIBLE_KENPIN)) %>
                        />未出荷時は検品不可
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                新規伝票登録制御区分
            </td>
            <td class="cell_field" nowrap>
			    <label for="rdoNewDenpyoInsertControlKubun_<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_ALL) %>">
			    <input type="radio" name="rdoNewDenpyoInsertControlKubun" id="rdoNewDenpyoInsertControlKubun_<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_ALL) %>" value="<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_ALL) %> " <%=cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_NEW_DENPYO_INSERT_KUBUN, 0), P_CON_NEW_DENPYO_INSERT_KBN_ALL) %>>本部・店舗ともに許可する
			    </label>
			    <label for="rdoNewDenpyoInsertControlKubun_<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_HONBU) %>">
			    <input type="radio" name="rdoNewDenpyoInsertControlKubun" id="rdoNewDenpyoInsertControlKubun_<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_HONBU) %>" value="<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_HONBU) %>" <%=cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_NEW_DENPYO_INSERT_KUBUN, 0), P_CON_NEW_DENPYO_INSERT_KBN_HONBU) %>/>本部のみ許可する
			    </label>
			    <label for="rdoNewDenpyoInsertControlKubun_<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_NONE) %>">
			    <input type="radio" name="rdoNewDenpyoInsertControlKubun" id="rdoNewDenpyoInsertControlKubun_<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_NONE) %>" value="<% CwStr(P_CON_NEW_DENPYO_INSERT_KBN_NONE) %>" <%=cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_NEW_DENPYO_INSERT_KUBUN, 0), P_CON_NEW_DENPYO_INSERT_KBN_NONE) %>/>本部・店舗ともに許可しない
			    </label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                科目違い伝票登録否認区分
            </td>
            <td class="cell_field" nowrap>
                <label for="intKamokuHininKubun<% cwStr(P_CON_KAMOKU_HININ_KBN_OK) %>">
                    <input type="radio" name="intKamokuHininKubun"
                        id="intKamokuHininKubun<% cwStr(P_CON_KAMOKU_HININ_KBN_OK) %>"
                        value="<% cwStr(P_CON_KAMOKU_HININ_KBN_OK) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KAMOKU_HININ_KUBUN,0), P_CON_KAMOKU_HININ_KBN_OK)) %>
                        />認める
                </label>
                <label for="intKamokuHininKubun<% cwStr(P_CON_KAMOKU_HININ_KBN_NG) %>">
                    <input type="radio" name="intKamokuHininKubun"
                        id="intKamokuHininKubun<% cwStr(P_CON_KAMOKU_HININ_KBN_NG) %>"
                        value="<% cwStr(P_CON_KAMOKU_HININ_KBN_NG) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KAMOKU_HININ_KUBUN,0), P_CON_KAMOKU_HININ_KBN_NG)) %>
                        />認めない
                </label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_SoubahinKubun')">
                    相場品使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selSoubahinUseKubun" style="HEIGHT: 22px; WIDTH: 80px">
                    <option value="<% cwStr(P_CON_SOUBAHIN_USE_KUBUN_ON) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SOUBAHIN_USE_KUBUN,0), P_CON_SOUBAHIN_USE_KUBUN_ON)) %>>可</option>
                    <option value="<% cwStr(P_CON_SOUBAHIN_USE_KUBUN_OFF) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SOUBAHIN_USE_KUBUN,0), P_CON_SOUBAHIN_USE_KUBUN_OFF)) %>>不可</option>
                </select>
            </td>
        </tr>
            
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_GyoshaInin')">
                    業者委任
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selGyoshaInin" style="HEIGHT: 22px; WIDTH: 80px">
                    <option value="<% cwStr(P_CON_GYOSHA_ININ_ON) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GYOSHA_ININ_FLG,0), P_CON_GYOSHA_ININ_ON)) %>>可</option>
                    <option value="<% cwStr(P_CON_GYOSHA_ININ_OFF) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_GYOSHA_ININ_FLG,0), P_CON_GYOSHA_ININ_OFF)) %>>不可</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_KaikakeShimeShoninKubun')">
                    買掛締承認区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selKaikakeshimeShoninKubun" style="HEIGHT: 22px; WIDTH: 110px">
                    <option value="<% cwStr(P_CON_KAIKAKESHIME_SHONIN_KUBUN_NASHI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KAIKAKESHIME_SHONIN_KUBUN,0), P_CON_KAIKAKESHIME_SHONIN_KUBUN_NASHI)) %>>無し</option>
                    <option value="<% cwStr(P_CON_KAIKAKESHIME_SHONIN_KUBUN_ARI_SHONINARI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KAIKAKESHIME_SHONIN_KUBUN,0), P_CON_KAIKAKESHIME_SHONIN_KUBUN_ARI_SHONINARI)) %>>有り（承認有り）</option>
                    <option value="<% cwStr(P_CON_KAIKAKESHIME_SHONIN_KUBUN_ARI_SHONINNASHI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KAIKAKESHIME_SHONIN_KUBUN,0), P_CON_KAIKAKESHIME_SHONIN_KUBUN_ARI_SHONINNASHI)) %>>有り（承認無し）</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ShokuzaiJidoShoninKubun')">
                    食材自動承認区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selShokuzaiJidoShoninKubun" style="HEIGHT: 22px; WIDTH: 230px" onChange="asShokuzaiJidoShoninKubunChange(true);">
                    <option value="<% cwStr(P_CON_SHOKUZAI_JIDO_KUBUN_NASHI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_JIDO_SHONIN_KUBUN,0), P_CON_SHOKUZAI_JIDO_KUBUN_NASHI)) %>>承認無し</option>
                    <option value="<% cwStr(P_CON_SHOKUZAI_JIDO_KUBUN_ARI_NEWONLY) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_JIDO_SHONIN_KUBUN,0), P_CON_SHOKUZAI_JIDO_KUBUN_ARI_NEWONLY)) %>>承認有り（新規食材のみ）</option>
                    <option value="<% cwStr(P_CON_SHOKUZAI_JIDO_KUBUN_ARI_UPDONLY) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_JIDO_SHONIN_KUBUN,0), P_CON_SHOKUZAI_JIDO_KUBUN_ARI_UPDONLY)) %>>承認有り（更新食材のみ）</option>
                    <option value="<% cwStr(P_CON_SHOKUZAI_JIDO_KUBUN_ARI_ALL) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_JIDO_SHONIN_KUBUN,0), P_CON_SHOKUZAI_JIDO_KUBUN_ARI_ALL)) %>>承認有り（新規食材・更新食材両方）</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_MasterTankaJidoHaneiKubun')">
                    マスタ単価自動反映区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selMasterTankaJidoHaneiKubun" style="HEIGHT: 22px; WIDTH: 130px">
                    <option value="<% cwStr(P_CON_MASTER_TANKA_JIDO_HANEI_KUBUN_NASHI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_MASTER_TANKA_HANEI_KUBUN,0), P_CON_MASTER_TANKA_JIDO_HANEI_KUBUN_NASHI)) %>>反映無し</option>
                    <option value="<% cwStr(P_CON_MASTER_TANKA_JIDO_HANEI_KUBUN_MIKENPIN) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_MASTER_TANKA_HANEI_KUBUN,0), P_CON_MASTER_TANKA_JIDO_HANEI_KUBUN_MIKENPIN)) %>>未検品伝票に反映</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TenpoShiireTankaSetteiKubun')">
                    店舗仕入単価設定区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selTenpoShiireTankaSetteiKubun" style="HEIGHT: 22px; WIDTH: 170px">
                    <option value="<% cwStr(P_CON_TENPOSHIIRE_TANKA_KUBUN_NASHI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_TENPO_SHIIRETANKA_KUBUN,0), P_CON_TENPOSHIIRE_TANKA_KUBUN_NASHI)) %>>無し</option>
                    <option value="<% cwStr(P_CON_TENPOSHIIRE_TANKA_KUBUN_KIGYOSETTEI_ETURAN_NG) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_TENPO_SHIIRETANKA_KUBUN,0), P_CON_TENPOSHIIRE_TANKA_KUBUN_KIGYOSETTEI_ETURAN_NG)) %>>企業設定(業者閲覧不可)</option>
                    <option value="<% cwStr(P_CON_TENPOSHIIRE_TANKA_KUBUN_KIGYOSETTEI_ETURAN_OK) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_TENPO_SHIIRETANKA_KUBUN,0), P_CON_TENPOSHIIRE_TANKA_KUBUN_KIGYOSETTEI_ETURAN_OK)) %>>企業設定(業者閲覧可)</option>
                </select>
            </td>
        </tr>
        <%
        '管理者ログインかつFTP管理表示パターンが「専用（トーホー発注）」の場合
        if apstrComType = 1 and apblnTenpogotoTankaUseKubunFlg = True then %>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TenpogotoTankaUseKubun')">
                店舗毎単価使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" id="rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG) %>" name="rdoTenpogotoTankaUseKubun" 
                value="<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_TENPOGOTO_TANKA_USE_KUBUN,0), P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG)) %> />
                <label for="rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG) %>">使用しない</label>
                <input type="radio" id="rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_OK) %>" name="rdoTenpogotoTankaUseKubun"
                value="<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_OK) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_TENPOGOTO_TANKA_USE_KUBUN,0), P_CON_TENPOGOTO_TANKA_USE_KUBUN_OK)) %> />
                <label for="rdoTenpogotoTankaUseKubun_<% cwStr(P_CON_TENPOGOTO_TANKA_USE_KUBUN_OK) %>">使用する</label>                
            </td>
        </tr>
        <% end if %>
        <input type="hidden" id="apblnTorihikiSetteiNkaUseKubun" value="<% cwStr(cfIIf(apblnTorihikiSetteiNkaUseKubunFlg,1,0)) %>" />
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_OBmaintKubun')">
                    OBメンテ区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selOBmaintKubun" style="HEIGHT: 22px; WIDTH: 120px">
                    <option value="<% cwStr(P_CON_OB_MAINT_KUBUN_NG) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_OB_MAINT_KUBUN,0), 0)) %>>メンテ不可</option>
                    <option value="<% cwStr(P_CON_OB_MAINT_KUBUN_OK) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_OB_MAINT_KUBUN,0), 1)) %>>メンテ可</option>
                    <option value="<% cwStr(P_CON_OB_MAINT_KUBUN_OK_TOKUTEIKUBUN_ONLY) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_OB_MAINT_KUBUN,0), 2)) %>>特定分類のみ可</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ChoseiDenpyoOutputTenpo')">
                    調整伝票出力店舗
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selChoseiDenpyoOutputTenpo" style="HEIGHT: 22px; WIDTH: 180px" disabled>
                </select>
                <input type="hidden" aspitignore="true" id="selChoseiDenpyoOutputTenpo_InitValue"          value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CHOSEIDENPYO_OUTPUT_KAMOKU_HYOJIJYUN,0)) %>">
                <input type="hidden" aspitignore="true" id="selChoseiDenpyoOutputTenpo_FlagNoSelect"       value="0">
                <input type="hidden" aspitignore="true" id="selChoseiDenpyoOutputTenpo_ValueType"          value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
            
                <input type="hidden" id="hidSelChoseiDenpyoOutputTenpo" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CHOSEIDENPYO_OUTPUT_TENPO,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ChoseiDenpyoOutputBumon')">
                    調整伝票出力部門
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selChoseiDenpyoOutputBumon" style="HEIGHT: 22px; WIDTH: 180px" disabled>
                </select>
				<input type="hidden" id="selChoseiDenpyoOutputBumon_InitValue"			value="<% = aparrRecordTbl_Setting(P_CON_COL_CHOSEIDENPYO_OUTPUT_BUMON,0) %>">
				<input type="hidden" id="selChoseiDenpyoOutputBumon_FlagNoSelect"		value="1">
				<input type="hidden" id="selChoseiDenpyoOutputBumon_NoSelectLabelType"	value="<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>">
				<input type="hidden" id="selChoseiDenpyoOutputBumon_ValueType"			value="<% = G_CON_BUMON_SELECT_VALUE_TYPE_CODE %>">
				<input type="hidden" id="selChoseiDenpyoOutputBumon_IdTenpoSelect"   	value="selChoseiDenpyoOutputTenpo">
                
                <input type="hidden" id="hidSelChoseiDenpyoOutputBumon" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CHOSEIDENPYO_OUTPUT_BUMON,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ChoseiDenpyoOutputKamoku')">
                    調整伝票出力科目
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selChoseiDenpyoOutputKamoku" style="HEIGHT: 22px; WIDTH: 180px" disabled>
                </select>
                <input type="hidden" aspitignore="true" id="selChoseiDenpyoOutputKamoku_InitValue"          value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CHOSEIDENPYO_OUTPUT_KAMOKU,0)) %>">
                <input type="hidden" aspitignore="true" id="selChoseiDenpyoOutputKamoku_FlagNoSelect"       value="1">
                <input type="hidden" aspitignore="true" id="selChoseiDenpyoOutputKamoku__NoSelectLabelType" value="<% = G_CON_NOSELECT_LABEL_TYPE_DEFAULT %>">
                <input type="hidden" aspitignore="true" id="selChoseiDenpyoOutputKamoku_ValueType"          value="<% cwStr(G_CON_KAMOKU_SELECT_VALUE_TYPE_CODE) %>">
                
                <input type="hidden" id="hidSelChoseiDenpyoOutputKamoku" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CHOSEIDENPYO_OUTPUT_KAMOKU,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_HacchuMishiyoKubun')">
                    発注未使用区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selHacchuMishiyoKubun" style="HEIGHT: 22px; WIDTH: 160px">
                    <option value="<% cwStr(P_CON_HACCHU_MISHIYO_KUBUN_SHIYO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_HACCHU_MISHIYO_KUBUN,0), P_CON_HACCHU_MISHIYO_KUBUN_SHIYO)) %>>発注関係で使用する</option>
                    <option value="<% cwStr(P_CON_HACCHU_MISHIYO_KUBUN_MISHIYO) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_HACCHU_MISHIYO_KUBUN,0), P_CON_HACCHU_MISHIYO_KUBUN_MISHIYO)) %>>発注関係で使用しない</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TenpoTankaKyoseiKubun')">
                    店舗単価強制自動反映区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" id="rdoTenpoTankaKyoseiKubun_<% cwStr(P_CON_TENPOTANKA_KYOSEI_KUBUN_OFF) %>" name="rdoTenpoTankaKyoseiKubun" 
                value="<% cwStr(P_CON_TENPOTANKA_KYOSEI_KUBUN_OFF) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_TENPOTANKA_KYOSEI_KUBUN,0), P_CON_TENPOTANKA_KYOSEI_KUBUN_OFF)) %>/>
                            <label for="rdoTenpoTankaKyoseiKubun_<% cwStr(P_CON_TENPOTANKA_KYOSEI_KUBUN_OFF) %>">強制自動反映しない</label>
                <input type="radio" id="rdoTenpoTankaKyoseiKubun_<% cwStr(P_CON_TENPOTANKA_KYOSEI_KUBUN_ON) %>"  name="rdoTenpoTankaKyoseiKubun" 
                value="<% cwStr(P_CON_TENPOTANKA_KYOSEI_KUBUN_ON) %>"  <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_TENPOTANKA_KYOSEI_KUBUN,0), P_CON_TENPOTANKA_KYOSEI_KUBUN_ON)) %>/>
                            <label for="rdoTenpoTankaKyoseiKubun_<% cwStr(P_CON_TENPOTANKA_KYOSEI_KUBUN_ON) %>">強制自動反映する</label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_DenpyoTankaControlKubun')">
                    伝票単価制御区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selDenpyoTankaControlKubun" style="HEIGHT: 22px; WIDTH: 170px">
                    <option value="<% cwStr(P_CON_DENPYO_TANKA_CONTROL_KUBUN_MISHONIN_TANKA_NG) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_DENPYO_TANKA_CONTROL_KUBUN,0), P_CON_DENPYO_TANKA_CONTROL_KUBUN_MISHONIN_TANKA_NG)) %>>未承認単価を許可しない</option>
                    <option value="<% cwStr(P_CON_DENPYO_TANKA_CONTROL_KUBUN_MISHONIN_TANKA_OK) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_DENPYO_TANKA_CONTROL_KUBUN,0), P_CON_DENPYO_TANKA_CONTROL_KUBUN_MISHONIN_TANKA_OK)) %>>未承認単価を許可する</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ShokuzaiJidoKirikaeKubun')">
                    食材自動切替区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selShokuzaiJidoKirikaeKubun" style="HEIGHT: 22px; WIDTH: 80px">
                    <option value="<% cwStr(P_CON_SHOKUZAI_JIDO_KIRIKAE_OFF) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_JIDO_KIRIKAE_KUBUN,0), P_CON_SHOKUZAI_JIDO_KIRIKAE_OFF)) %>>切替なし</option>
                    <option value="<% cwStr(P_CON_SHOKUZAI_JIDO_KIRIKAE_ON) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_JIDO_KIRIKAE_KUBUN,0), P_CON_SHOKUZAI_JIDO_KIRIKAE_ON)) %>>切替あり</option>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ShokuchiChikan')">
                    諸口置換
                </span>
            </td>
            <td class="cell_field" nowrap>
                <select id="selShokuchiToriatukaiKubun" style="HEIGHT: 22px; WIDTH: 80px" onchange="asShokuchiChikanKubunChange();">
                    <option value="<% cwStr(P_CON_SHOKUCHI_TORIATUKAI_KUBUN_OFF) %>" <% cwStr(cfCompareToSelected(xintShokuchiToriatukaiKubun, P_CON_SHOKUCHI_TORIATUKAI_KUBUN_OFF)) %>>しない</option>
                    <option value="<% cwStr(P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON) %>" <% cwStr(cfCompareToSelected(xintShokuchiToriatukaiKubun, P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON)) %>>する</option>
                </select>
                <span style="padding-left:10px;" id="strShokuzaiName_Shokuchi" ><% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOKUCHI_SHOKUZAI_NAME, 0)) %></span>
                <input type="hidden" id="strShokuzaiCode_Shokuchi" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOKUCHI_SHOKUZAI_CODE, 0)) %>" />
                <input type="hidden" id="hidShokuzaiCode_Shokuchi_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOKUCHI_SHOKUZAI_CODE, 0)) %>" />
                <input type="hidden" id="hidShokuzaiName_Shokuchi_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOKUCHI_SHOKUZAI_NAME, 0)) %>" />
                <img src="<% cwStr(G_CON_IMG_DISP_SYOKUZAI) %>" name="imgShokuzaiKensaku_Shokuchi" class="img_button right" alt="食材検索" title="食材検索" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ShiiresakiUseShokuzaiSettingKubun')">
                  仕入先使用食材設定可否区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" id="rdoShiiresakiUseShokuzaiSettingKubun_<% cwStr(P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_NG) %>" name="rdoShiiresakiUseShokuzaiSettingKubun" 
                 value="<% cwStr(P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_NG) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN,0), P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_NG)) %> />
                <label for="rdoShiiresakiUseShokuzaiSettingKubun_<% cwStr(P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_NG) %>">設定不可</label>
                <input type="radio" id="rdoShiiresakiUseShokuzaiSettingKubun_<% cwStr(P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_OK)  %>" name="rdoShiiresakiUseShokuzaiSettingKubun"
                value="<% cwStr(P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_OK) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN,0), P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_OK)) %> />
                <label for="rdoShiiresakiUseShokuzaiSettingKubun_<% cwStr(P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_OK) %>">設定可</label>                
            </td>
        </tr>
        <%' M_企業修正.食材承認ルート設定使用段階が0(:使用しない)以外の場合のみ以下表示 '%>
        <% If CDbl(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_SHONIN_ROUTE_USE_KIGYO,0)) <> 0 Then %>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ShokuzaiShoninRouteUseKubun')">
                  食材承認ルート使用有無区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" id="rdoShokuzaiShoninRouteUseKubun_<% cwStr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_OFF) %>" name="rdoShokuzaiShoninRouteUseKubun" onchange="asShokuzaiShoninRouteUseKubunChange(true);"
                 value="<% cwStr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_OFF) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN,0), P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_OFF)) %> />
                <label for="rdoShokuzaiShoninRouteUseKubun_<% cwStr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_OFF) %>" style="vertical-align:middle;">使用しない</label>
                <input type="radio" id="rdoShokuzaiShoninRouteUseKubun_<% cwStr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_ON)  %>" name="rdoShokuzaiShoninRouteUseKubun" onchange="asShokuzaiShoninRouteUseKubunChange(true);"
                 value="<% cwStr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_ON) %>"  <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN,0), P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_ON)) %> />
                <label for="rdoShokuzaiShoninRouteUseKubun_<% cwStr(P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_ON ) %>" style="vertical-align:middle;">使用する</label>
                <% If  apintKigyoShiiresakiExistFlg = 1 Then %>
                    <img src="<% cwStr(G_CON_IMG_BTN_SHOKUZAI_SHONIN_ROUTE_SETTING) %>" name="imgShokuzaiShoninRouteSetting" class="img_button right nodisp" alt="食材承認ルート設定画面へ" title="食材承認ルート設定画面へ" />
                <% End If %>
            </td>
        </tr>
            <% If  apintKigyoShiiresakiExistFlg = 1 Then %>
            <tr id="trShoninRouteAllUpdate">
                <td class="cell_header">
                    <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ShokuzaiShoninRouteAllUpdate')">
                      食材承認ルート一括更新
                    </span>
                </td>
                <td class="cell_field" nowrap>
                    <select id="selShokuzaiShoninRouteAllUpdate" style="HEIGHT: 22px; WIDTH: 160px" >
                        <% Call csMakeTblList2(apDBResult_ShoninRoute.RecordTbl,apDBResult_ShoninRoute.RecordCnt,P_CON_ROUTE_COL_ROUTE_CODE,P_CON_ROUTE_COL_ROUTE_NAME,aplngDefault_ShoninRouteCode,0) %>
                    </select>
                    <img src="<% cwStr(G_CON_IMG_BTN_SHONIN_ROUTE_ALL_UPDATE) %>" name="imgShoninRouteAllUpdate" class="img_button right" alt="食材承認ルート一括更新" title="食材承認ルート一括更新" />
                </td>
            </tr>
            <% End If %>
        <% End If %>
        <tr>
            <td class="cell_header" rowspan="2" nowrap>
                企業発行適格請求書情報
            </td>
        </tr>
        <tr>
            <td>
                <table style="width: 100.8%; margin: -1.5px -2px -2px -2px;">
                    <% Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_SHIIRESAKI_HACCHU_KUBUN, 0)) %>
                    <% Case P_CON_HACCHU_KUBUN_FAX , P_CON_HACCHU_KUBUN_MISANKA %>
                    <tr>
                        <td class="cell_field" colspan="2" nowrap></td>
                        <td class="cell_header" style="width:70px; height:35px;" nowrap>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_DateShinZigyosyaKubun')">
                               新事業者区分<br>開始日
                            </span>
                        </td>
                        <td class="cell_field" colspan="1" nowrap>
                            <select id="lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Y" class="dateZigyosyaStart" aspitdate="true">
                                <% Call csMakeNumberList(cfYear(apstrTekikakuSeikyuStartDate), cfYear(cfSetDatetime) + 1, 4, cfYear(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_SHIN_ZIGYOSYA_KUBUN, 0)), "") %>
                            </select>年
                            <select id="lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_M" class="dateZigyosyaStart" aspitdate="true">
                                <% Call csMakeNumberList(1, 12, 2, cfMonth(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_SHIN_ZIGYOSYA_KUBUN, 0)), "") %>
                            </select>月
                            <select id="lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_D" class="dateZigyosyaStart" aspitdate="true">
                                <% Call csMakeNumberList(1, 31, 2, cfDay(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_SHIN_ZIGYOSYA_KUBUN, 0)), "") %>
                            </select>日
                            <span id="lngKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_W" class="dateZigyosyaStart"></span>
                            <img id="imgKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Calender" name="imgKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                            <input type="hidden" id="hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateShinZigyosyaKubun" name="hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateShinZigyosyaKubun" value="1" />
                            <input type="hidden" id="hidShinZigyosyaKubunStartDate" value="<%=apstrTekikakuSeikyuStartDate%>" />
                            <input type="hidden" id="hidKigyoTekikakuSeikyusho_DateShinZigyosyaKubun_MaxYear" value="<%=cfYear(cfSetDatetime) + 1%>" />
                        </td>
                    </tr>
                    <tr>
                        <td class="cell_header" width="80px" nowrap>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_ZigyosyaKubun')">
                                事業者区分
                            </span>
                        </td>
                        <td class="cell_field" width="125px" nowrap>
                            <select id="selKigyoTekikakuSeikyusho_ZigyosyaKubun" class="selNum10">
                                <option value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON)) %>>未設定</option>
                                <option value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI)) %>>課税事業者</option>
                                <option value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI)) %>>免税事業者</option>
                            </select>
                            <input type="hidden" id="hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ZigyosyaKubun" name="hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ZigyosyaKubun" value="1" />
                        </td>
                        <td class="cell_header  cell_header_zigyosya_kubun_Base" nowrap>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_ShinZigyosyaKubun')">
                                新事業者区分
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <select id="selKigyoTekikakuSeikyusho_ShinZigyosyaKubun" class="selNum10">
                                <option value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_SHIN_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON)) %>>未設定</option>
                                <option value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_SHIN_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI)) %>>課税事業者</option>
                                <option value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI) %>" <% cwStr(cfCompareToSelected(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_SHIN_ZIGYOSYA_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI)) %>>免税事業者</option>
                            </select>
                            <input type="hidden" id="hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ShinZigyosyaKubun" name="hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ShinZigyosyaKubun" value="1" />
                        </td>
                    </tr>
                    <tr>
                        <td class="cell_header" nowrap>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_TaxSanteiKubun')">
                                税額算定区分
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <label for="intKigyoTekikakuSeikyusho_TaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL) %>">
                                    <input type="radio" name="intKigyoTekikakuSeikyusho_TaxSanteiKubun"
                                        id="intKigyoTekikakuSeikyusho_TaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL) %>"
                                        value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL) %>"
                                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_TAX_SANTEI_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL)) %>
                                        />一般課税
                            </label>
                            <label for="intKigyoTekikakuSeikyusho_TaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE) %>">
                                    <input type="radio" name="intKigyoTekikakuSeikyusho_TaxSanteiKubun"
                                        id="intKigyoTekikakuSeikyusho_TaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE) %>"
                                        value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE) %>"
                                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_TAX_SANTEI_KUBUN,0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE)) %>
                                        />簡易課税
                            </label>
                                <input type="hidden" id="hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_TaxSanteiKubun" name="hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_TaxSanteiKubun" value="1" />
                        </td>
                        <td class="cell_header" nowrap>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_ShinTaxSanteiKubun')">
                                新税額算定区分
                            </span>
                        </td>
                        <td class="cell_field" nowrap>
                            <label for="intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL) %>">
                                    <input type="radio" name="intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun"
                                        id="intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL) %>"
                                        value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL) %>"
                                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_SHIN_TAX_SANTEI_KUBUN, 0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL)) %>
                                        />一般課税
                            </label>
                            <label for="intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE) %>">
                                    <input type="radio" name="intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun"
                                        id="intKigyoTekikakuSeikyusho_ShinTaxSanteiKubun_<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE) %>"
                                        value="<% cwStr(P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE) %>"
                                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_SHIN_TAX_SANTEI_KUBUN, 0), P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE)) %>
                                        />簡易課税
                            </label>
                                <input type="hidden" id="hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_ShinTaxSanteiKubun" name="hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_ShinTaxSanteiKubun" value="1" />
                        </td>
                    </tr>
                    <tr>
                        <td class="cell_header" nowrap style="height:35px;">
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_DateZigyosyaNo')">
                            事業者登録番号<br>出力適用日
                        </td>
                        <td class="cell_field" colspan="3" nowrap>
                            <select id="lngKigyoTekikakuSeikyusho_DateZigyosyaNo_Y" aspitdate="true">
                                <% Call csMakeNumberList(cfYear(apstrTekikakuSeikyuStartDate), cfYear(cfSetDatetime) + 1, 4, cfYear(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_ZIGYOSYA_TOUROKU_NUM,0)), NULL) %>
                            </select>年
                            <select id="lngKigyoTekikakuSeikyusho_DateZigyosyaNo_M" aspitdate="true">
                                <% Call csMakeNumberList(1, 12, 2, cfMonth(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_ZIGYOSYA_TOUROKU_NUM,0)), NULL) %>
                            </select>月
                            <select id="lngKigyoTekikakuSeikyusho_DateZigyosyaNo_D" aspitdate="true">
                                <% Call csMakeNumberList(1, 31, 2, cfDay(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_DATE_ZIGYOSYA_TOUROKU_NUM,0)), NULL) %>
                            </select>日
                            <span id="lngKigyoTekikakuSeikyusho_DateZigyosyaNo_W"></span>
                            <img id="imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender" name="imgKigyoTekikakuSeikyusho_DateZigyosyaNo_Calender" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" />
                            <input type="hidden" id="hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateZigyosyaNo" name="hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateZigyosyaNo" value="1" />
                            <input type="hidden" id="hidTekikakuSeikyuStartDate" value="<%=apstrTekikakuSeikyuStartDate%>" />
                            <input type="hidden" id="hidKigyoTekikakuSeikyusho_DateZigyosyaNo_MaxYear" value="<%=cfYear(cfSetDatetime) + 1%>" />
                        </td>
                    </tr>
                    <tr>
                        <td class="cell_header" nowrap>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_ShiiresakiTourokuNumber')">
                               仕入先登録番号
                            </span>
                        </td>
                        <td class="cell_field" colspan="3" nowrap>
                            <span><% cwStr(G_CON_CHAR_REGISTRATION_NUMBER_INITIAL) %></span>
                            <input type="text" id="strKigyoTekikakuSeikyusho_ShiiresakiTourokuNumber" maxlength="13" style="width:117px;ime-mode: disabled;" onChange="asKigyoTekikakuSeikyushoShiiresakiTourokuNumberChange();"
                                value="<% cwStr(Replace(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_SHIIRESAKI_TOUROKU_NUMBER,0),G_CON_CHAR_REGISTRATION_NUMBER_INITIAL,"",1,1)) %>" />
                            <input type="hidden" id="hidTextBoxExistsFlg_KigyoTekikakuSeikyusho_ShiiresakiTourokuNumber" name="hidTextBoxExistsFlg_KigyoTekikakuSeikyusho_ShiiresakiTourokuNumber" value="1" />
                        </td>
                    </tr>
                    <% Case Else %>
                        <input type="hidden" id="hidTextBoxExistsFlg_KigyoTekikakuSeikyusho_ShiiresakiTourokuNumber" name="hidTextBoxExistsFlg_KigyoTekikakuSeikyusho_ShiiresakiTourokuNumber" value="0" />
                        <input type="hidden" id="hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ZigyosyaKubun"  value="0" />
                        <input type="hidden" id="hidSelecttBoxExistsFlg_KigyoTekikakuSeikyusho_ShinZigyosyaKubun"  value="0" />
                        <input type="hidden" id="hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_TaxSanteiKubun"  value="0" />
                        <input type="hidden" id="hidRadioBottunExistsFlg_KigyoTekikakuSeikyusho_ShinTaxSanteiKubun"  value="0" />
                        <input type="hidden" id="hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateZigyosyaNo"  value="0" />
                        <input type="hidden" id="hidSelectBoxExistsFlg_KigyoTekikakuSeikyusho_DateShinZigyosyaKubun"  value="0" />
                    <% End Select %>
                    <tr>
                        <%If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI Then %>
                        <td class="cell_header2" nowrap style="height:50px;">
                        <%Else %>
                        <td class="cell_header" nowrap style="height:50px;">
                        <%End If%>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyushoJigyoshaNumberOutputKubun')">
                                適格請求書発行<br>事業者登録番号<br>出力区分
                            </span>
                        </td>
                        <td class="cell_field" colspan="3" nowrap>
                            <%If CDbl(aparrRecordTbl_Setting(P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN,0)) = P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO Then%>
                            <%' 特定項目設定権限区分が企業の場合、ラジオボタンを表示 '%>
                            <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>">
                                <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                                    id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>"
                                    value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING) %>"
                                    <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING)) %>
                                    />出力しない
                            </label>
                            <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO) %>">
                                <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                                    id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO) %>"
                                    value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO) %>"
                                    <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO)) %>
                                    />請求書に出力
                            </label>
                            <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>">
                                <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                                    id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>"
                                    value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO) %>"
                                    <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO)) %>
                                    />支払通知書に出力
                            </label>
                            <label for="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>">
                                <input type="radio" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun"
                                    id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>"
                                    value="<% cwStr(G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO) %>"
                                    <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN,0), G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO)) %>
                                    />納品明細書に出力
                            </label>
                            <%Else%>
                            <%' 特定項目設定権限区分が仕入先の場合、ラベル表示 '%>
                            <input id="lngTekikakuSeikyushoJigyoshaNumberOutputKubun" type="hidden" name="lngTekikakuSeikyushoJigyoshaNumberOutputKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN, 0)) %>" />
                                <%Select Case CDbl(aparrRecordTbl_Setting(P_CON_COL_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN, 0)) %>
                                <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOTHING %><div>出力しない</div>
                                <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SEIKYUSHO %><div>請求書に出力</div>
                                <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_SHIHARAI_TUCHISHO %><div>支払通知書に出力</div>
                                <%Case G_CON_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN_NOHIN_MEISAISHO %><div>納品明細書に出力</div>
                                <%End Select %>
                            <%End If%>
                        </td>
                    </tr>
                    <tr>
                        <td class="cell_header" nowrap>
                            <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_TekikakuSeikyusho_Message')">
                                確認メッセージ
                            </span>
                        </td>
                        <td class="cell_field" colspan="3" nowrap>
                            <input type="text" id="strKigyoTekikakuSeikyusho_Message" maxlength="100" style="width:400px;" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_KIGYO_INVOICE_MESSAGE,0)) %>" />
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_ZenginFormatTesuryoKubun')">
                  全銀フォーマット手数料区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" id="rdoZenginFormatTesuryoKubun_<% cwStr(P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_TOHO) %>" name="rdoZenginFormatTesuryoKubun" 
                 value="<% cwStr(P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_TOHO) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_ZENGIN_FORMAT_TESURYO_KUBUN,0), P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_TOHO)) %> />
                <label for="rdoZenginFormatTesuryoKubun_<% cwStr(P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_TOHO) %>">当方負担</label>
                <input type="radio" id="rdoZenginFormatTesuryoKubun_<% cwStr(P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_SENPOU) %>" name="rdoZenginFormatTesuryoKubun"
                value="<% cwStr(P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_SENPOU) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_ZENGIN_FORMAT_TESURYO_KUBUN,0), P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_SENPOU)) %> />
                <label for="rdoZenginFormatTesuryoKubun_<% cwStr(P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_SENPOU) %>">先方負担</label>                
            </td>
        </tr>
        
    </table>
        
    <%'--------- 割戻設定タブ ---------- '%>
    <table width="100%" id="tbl_CenterFee" class="tbl_radius tbl_shadow tbl_border tbl_Tab nodisp">
        <tr>
            <td class="cell_header" width="215px">
                割戻設定使用区分
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" name="lngRebateSettingsUseKubun" id="lngRebateSettingsUseKubun_<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_OFF) %>"
                 value="<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_OFF) %>" onChange="asRebateSettingsUseKubunChange();" 
                 <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_SETTINGS_USE_KUBUN, 0), P_CON_REBATE_SETTINGS_USE_KUBUN_OFF)) %> />
                <label for="lngRebateSettingsUseKubun_<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_OFF) %>">使用しない</label>

                <input type="radio" name="lngRebateSettingsUseKubun" id="lngRebateSettingsUseKubun_<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_ON) %>"
                 value="<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_ON) %>" onChange="asRebateSettingsUseKubunChange();"
                 <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_SETTINGS_USE_KUBUN, 0), P_CON_REBATE_SETTINGS_USE_KUBUN_ON)) %> />
                <label for="lngRebateSettingsUseKubun_<% cwStr(P_CON_REBATE_SETTINGS_USE_KUBUN_ON) %>">使用する</label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                割戻金額税率区分
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" name="lngRebateKingakuTaxrateKubun" id="lngRebateKingakuTaxrateKubun_<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_STANDARD) %>"
                 value="<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_STANDARD) %>"  class="rebate-settings" 
                    <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_KINGAKU_TAXRATE_KUBUN, 0), P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_STANDARD)) %> />
                <label for="lngRebateKingakuTaxrateKubun_<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_STANDARD) %>">標準税率</label>

                <input type="radio" name="lngRebateKingakuTaxrateKubun" id="lngRebateKingakuTaxrateKubun_<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_ANNBUN) %>"
                 value="<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_ANNBUN) %>"  class="rebate-settings" 
                    <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_KINGAKU_TAXRATE_KUBUN, 0), P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_ANNBUN)) %> />
                <label for="lngRebateKingakuTaxrateKubun_<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_ANNBUN) %>">税率毎の請求額で按分</label>

                <input type="radio" name="lngRebateKingakuTaxrateKubun" id="lngRebateKingakuTaxrateKubun_<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_TORIHIKI_TAXRATE) %>"
                 value="<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_TORIHIKI_TAXRATE) %>" class="rebate-settings" 
                    <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_KINGAKU_TAXRATE_KUBUN, 0), P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_TORIHIKI_TAXRATE)) %> />
                <label for="lngRebateKingakuTaxrateKubun_<% cwStr(P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_TORIHIKI_TAXRATE) %>">取引税率に準拠</label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_RebateDenpyoCreateKubun')">
                    割戻伝票作成区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" name="lngRebateDenpyoCreateKubun" id="lngRebateDenpyoCreateKubun_<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_OFF) %>" class="rebate-settings"
                 value="<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_OFF) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_CREATE_KUBUN, 0), P_CON_REBATE_DENPYO_CREATE_KUBUN_OFF)) %> />
                <label for="lngRebateDenpyoCreateKubun_<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_OFF) %>">作成しない</label>

                <input type="radio" name="lngRebateDenpyoCreateKubun" id="lngRebateDenpyoCreateKubun_<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_ON) %>" class="rebate-settings"
                 value="<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_ON) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_CREATE_KUBUN, 0), P_CON_REBATE_DENPYO_CREATE_KUBUN_ON)) %> />
                <label for="lngRebateDenpyoCreateKubun_<% cwStr(P_CON_REBATE_DENPYO_CREATE_KUBUN_ON) %>">作成する</label>
                
                <input type="hidden" id="strKaikakeShimeMaxNengetsu" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_KAIKAKEJIME_MAX_NENGETSU, 0)) %>" />
                <input type="hidden" id="lngOldTaxRateDenpyoExistsFlg" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_OLD_TAXRATE_DENPYO_EXIST_FLG, 0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                <span class="spanDescriptionLink" onclick="cfShowDescriptionSecond(this, 'TMF400_RebateDenpyoOutputKubun')">
                    割戻伝票出力区分
                </span>
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" name="lngRebateDenpyoOutputKubun" id="lngRebateDenpyoOutputKubun_<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO) %>" class="rebate-settings" onChange="asRebateDenpyoOutputKubunChange();" 
                 value="<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_OUTPUT_KUBUN, 0), P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO)) %> />
                <label for="lngRebateDenpyoOutputKubun_<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO) %>">指定店舗</label>

                <input type="radio" name="lngRebateDenpyoOutputKubun" id="lngRebateDenpyoOutputKubun_<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_TENPO_BUMON) %>" class="rebate-settings" onChange="asRebateDenpyoOutputKubunChange();" 
                 value="<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_TENPO_BUMON) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_OUTPUT_KUBUN, 0), P_CON_REBATE_DENPYO_OUTPUT_KUBUN_TENPO_BUMON)) %> />
                <label for="lngRebateDenpyoOutputKubun_<% cwStr(P_CON_REBATE_DENPYO_OUTPUT_KUBUN_TENPO_BUMON) %>">店舗部門単位</label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                値引計上に使用する食材(標準税率)
            </td>
            <td class="cell_field" nowrap>
                <span id="strShokuzaiName_CenterFee_Normal" class="rebate-settings-span" style="line-height:22px;"><% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_NAME, 0)) %></span>
                <input type="hidden" id="hidShokuzaiCode_CenterFee_Normal_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_CODE, 0)) %>" />
                <input type="hidden" id="hidShokuzaiName_CenterFee_Normal_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_NAME, 0)) %>" />
                <img src="<% cwStr(G_CON_IMG_DISP_SYOKUZAI) %>" name="imgShokuzaiKensaku_CenterFee_Normal" class="img_button right rebate-settings-img" alt="食材検索" title="食材検索" />
                <input type="hidden" id="strShokuzaiCode_CenterFee_Normal" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_CODE, 0)) %>" />
                <input type="hidden" id="lngShokuzaiExistsFlg_Normal" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_EXISTS_FLG_NORMAL, 0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                値引計上に使用する食材(軽減税率)
            </td>
            <td class="cell_field" nowrap>
                <span id="strShokuzaiName_CenterFee_Keigen" class="rebate-settings-span" style="line-height:22px;"><% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_NAME_KEIGEN, 0)) %></span>
                <input type="hidden" id="hidShokuzaiCode_CenterFee_Keigen_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_CODE_KEIGEN, 0)) %>" />
                <input type="hidden" id="hidShokuzaiName_CenterFee_Keigen_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_NAME_KEIGEN, 0)) %>" />
                <img src="<% cwStr(G_CON_IMG_DISP_SYOKUZAI) %>" name="imgShokuzaiKensaku_CenterFee_Keigen" class="img_button right rebate-settings-img" alt="食材検索" title="食材検索" />
                <input type="hidden" id="strShokuzaiCode_CenterFee_Keigen" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_CODE_KEIGEN, 0)) %>" />
                <input type="hidden" id="lngShokuzaiExistsFlg_Keigen" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_EXISTS_FLG_KEIGEN, 0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                値引計上に使用する食材(非課税)
            </td>
            <td class="cell_field" nowrap>
                <span id="strShokuzaiName_CenterFee_Hikazei" class="rebate-settings-span" style="line-height:22px;"><% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_NAME_HIKAZEI, 0)) %></span>
                <input type="hidden" id="hidShokuzaiCode_CenterFee_Hikazei_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_CODE_HIKAZEI, 0)) %>" />
                <input type="hidden" id="hidShokuzaiName_CenterFee_Hikazei_InitValue" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_NAME_HIKAZEI, 0)) %>" />
                <img src="<% cwStr(G_CON_IMG_DISP_SYOKUZAI) %>" name="imgShokuzaiKensaku_CenterFee_Hikazei" class="img_button right rebate-settings-img" alt="食材検索" title="食材検索" />
                <input type="hidden" id="strShokuzaiCode_CenterFee_Hikazei" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_CENTER_FEE_SHOKUZAI_CODE_HIKAZEI, 0)) %>" />
                <input type="hidden" id="lngShokuzaiExistsFlg_Hikazei" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHOKUZAI_EXISTS_FLG_HIKAZEI, 0)) %>" />
            </td>
        </tr>
        <tr>
            <td id="idTenpoSearch" class="cell_header_search">
                割戻伝票出力店舗
                <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_GLASS) %>" name="imgTenpoSearch" class="rebate-settings-img" width="20px" height="20px" style="vertical-align: middle;">
                <input type="hidden" class="Id_SelectBox" value="lngTenpo" />
                <input type="hidden" class="LayerTop"  value="100" />
                <input type="hidden" class="LayerLeft" value="100" />
            </td>
            <td class="cell_field" nowrap>
                <select id="lngTenpo" class="sel_100per rebate-settings" disabled>
                </select>
                <input type="hidden" aspitignore="true" id="lngTenpo_InitValue"          value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_TENPO_INDEX,0)) %>">
                <input type="hidden" aspitignore="true" id="lngTenpo_FlagNoSelect"       value="1">
                <input type="hidden" aspitignore="true" id="lngTenpo_ValueType"          value="<% cwStr(G_CON_TENPO_SELECT_VALUE_TYPE_INDEX) %>">
                <input type="hidden" aspitignore="true" id="lngTenpo_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_BLANK) %>">

                <input type="hidden" id="hidTenpo" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_TENPO_INDEX,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                割戻伝票出力部門
            </td>
            <td class="cell_field" nowrap>
                <select id="lngBumon" class="sel_100per rebate-settings" disabled>
                </select>
                <input type="hidden" aspitignore="true" id="lngBumon_InitValue"             value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_BUMON_CODE,0)) %>">
                <input type="hidden" aspitignore="true" id="lngBumon_FlagNoSelect"          value="2">
                <input type="hidden" aspitignore="true" id="lngBumon_ValueType"             value="<% cwStr(G_CON_BUMON_SELECT_VALUE_TYPE_CODE) %>">
                <input type="hidden" aspitignore="true" id="lngBumon_NoSelectLabelType"     value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_BLANK) %>">
                <input type="hidden" aspitignore="true" id="lngBumon_BumonKitenDate"        value="<% cwStr(apstrBumonKitenDay) %>">
                <input type="hidden" aspitignore="true" id="lngBumon_IdTenpoSelect"         value="lngTenpo">

                <input type="hidden" id="hidBumon" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_REBATE_DENPYO_BUMON_CODE,0)) %>" />
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                割戻計算タイミング
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" name="lngRebateCalculateTiming" id="lngRebateCalculateTiming_<% cwStr(P_CON_REBATE_CALCULATE_TIMING_SHIME_ONLY) %>" class="rebate-settings"
                 value="<% cwStr(P_CON_REBATE_CALCULATE_TIMING_SHIME_ONLY) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_CALCULATE_TIMING, 0), P_CON_REBATE_CALCULATE_TIMING_SHIME_ONLY)) %> />
                <label for="lngRebateCalculateTiming_<% cwStr(P_CON_REBATE_CALCULATE_TIMING_SHIME_ONLY) %>">買掛締時に割戻計算を実行</label>

                <input type="radio" name="lngRebateCalculateTiming" id="lngRebateCalculateTiming_<% cwStr(P_CON_REBATE_CALCULATE_TIMING_SHIME_AND_KAKUNIN) %>" class="rebate-settings"
                 value="<% cwStr(P_CON_REBATE_CALCULATE_TIMING_SHIME_AND_KAKUNIN) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_CALCULATE_TIMING, 0), P_CON_REBATE_CALCULATE_TIMING_SHIME_AND_KAKUNIN)) %> />
                <label for="lngRebateCalculateTiming_<% cwStr(P_CON_REBATE_CALCULATE_TIMING_SHIME_AND_KAKUNIN) %>">買掛締と割戻確認で割戻計算を実行</label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                割戻単価桁数
            </td>
            <td class="cell_field" nowrap>
                <input type="radio" name="lngRebateTankaKetaSu" id="lngRebateTankaKetaSu_<% cwStr(P_CON_REBATE_TANKA_KETA_SHOSU_1) %>" class="rebate-settings"
                 value="<% cwStr(P_CON_REBATE_TANKA_KETA_SHOSU_1) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_TANKA_KETA_SU, 0), P_CON_REBATE_TANKA_KETA_SHOSU_1)) %> />
                <label for="lngRebateTankaKetaSu_<% cwStr(P_CON_REBATE_TANKA_KETA_SHOSU_1) %>">小数第1位</label>

                <input type="radio" name="lngRebateTankaKetaSu" id="lngRebateTankaKetaSu_<% cwStr(P_CON_REBATE_TANKA_KETA_SHOSU_2) %>" class="rebate-settings"
                 value="<% cwStr(P_CON_REBATE_TANKA_KETA_SHOSU_2) %>" <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_COL_REBATE_TANKA_KETA_SU, 0), P_CON_REBATE_TANKA_KETA_SHOSU_2)) %> />
                <label for="lngRebateTankaKetaSu_<% cwStr(P_CON_REBATE_TANKA_KETA_SHOSU_2) %>">小数第2位</label>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                割戻単価端数処理
            </td>
            <td class="cell_field" nowrap>
                <select id="lngRebateTankaHasuShori" class="sel_100per rebate-settings" style="HEIGHT: 22px; WIDTH: 80px">
                    <% Call csMakeTblList(apHasuShoriKubunList, UBound(apHasuShoriKubunList), 0, 1, aparrRecordTbl_Setting(P_CON_COL_REBATE_TANKA_HASU_SHORI, 0)) %>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                割戻金額計算単位
            </td>
            <td class="cell_field" nowrap>
                <select id="lngRebateKingakuCalculateTanni" class="sel_100per rebate-settings" style="HEIGHT: 22px; WIDTH: 80px">
                    <% Call csMakeTblList(apRebateKingakuCalcTanniList, UBound(apRebateKingakuCalcTanniList), 0, 1, aparrRecordTbl_Setting(P_CON_COL_REBATE_KINGAKU_CALC_TANNI, 0)) %>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                割戻金額端数処理
            </td>
            <td class="cell_field" nowrap>
                <select id="lngRebateKingakuHasuShori" class="sel_100per rebate-settings" style="HEIGHT: 22px; WIDTH: 80px">
                    <% Call csMakeTblList(apHasuShoriKubunList, UBound(apHasuShoriKubunList), 0, 1, aparrRecordTbl_Setting(P_CON_COL_REBATE_KINGAKU_HASU_SHORI, 0)) %>
                </select>
            </td>
        </tr>
        <tr>
            <td class="cell_header">
                自動出荷(ｾﾝﾀｰﾌｨｰ区分の伝票のみ)
            </td>
            <td class="cell_field" nowrap>
                <label for="intAutoSyukkaKubun_<% cwStr(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SHINAI) %>">
                    <input type="radio" name="intAutoSyukkaKubun"
                        id="intAutoSyukkaKubun_<% cwStr(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SHINAI) %>"
                        value="<% cwStr(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SHINAI) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_KUBUN, 0), P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SHINAI)) %>
                        />しない
                </label>
                <label for="intAutoSyukkaKubun_<% cwStr(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SURU) %>">
                    <input type="radio" name="intAutoSyukkaKubun"
                        id="intAutoSyukkaKubun_<% cwStr(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SURU) %>"
                        value="<% cwStr(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SURU) %>"
                        <% cwStr(cfCompareToChecked(aparrRecordTbl_Setting(P_CON_SHIIREDATA_UL_AUTO_SYUKKA_KUBUN, 0), P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SURU)) %>
                        />する
                </label>
            </td>
        </tr>
    </table>

    <div style="width: 100%">
        <% If apintKigyoShiiresakiExistFlg = 1 Then %>
            <img src="<% cwStr(G_CON_IMG_BTN_SUB_DELETE) %>" name="imgSetting_Delete" class="img_button right" style="margin: 10px 10px 0px 0px;"
                alt="削除" title="削除" />
        <% End If %>
        <img src="<% cwStr(G_CON_IMG_BTN_SUB_UPDATE) %>" name="imgSetting_Insert" class="img_button right" style="margin: 10px 10px 0px 0px;"
            alt="更新" title="更新" />
    </div>

    <input type="hidden" id="lngShiiresakiCode" value="<% cwStr(aplngShiiresakiCode) %>" />
    <input type="hidden" id="strWorkCreateDate" value="<% cwStr(CStr(Now())) %>" />
    <input type="hidden" id="hidMeisaiSearchResult_registLayer" value="<% cwStr(apintResultCode) %>" />
    <input type="hidden" id="intShiiresakiHacchuKubun" value="<% cwStr(aparrRecordTbl_Setting(P_CON_COL_SHIIRESAKI_HACCHU_KUBUN, 0)) %>" />

</form>

<form id="formPopupShoninRouteSettings" name="formPopupShoninRouteSettings" action="<%= LOAD_MAPPATH_2 %>/food/master/<% cwStr(P_CON_SHONIN_ROUTE_SETTINGS_PROGRAM_ID) %>" method="post" target="WindowShoninRouteSettings">
<!-- 引き継ぎ項目 -->
<input type="hidden" name="hidPopup" value="1">
<input type="hidden" name="hidShiiresakiCode" value="<% cwStr(aplngShiiresakiCode) %>">
<% 'セッションチェック用hidden項目
    Call csSessionCheck_hiddenHtml() %>
</form>
<%

'店舗セレクト、部門セレクト、科目セレクトを使用
'--割戻伝票出力
Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
Call csIncludeBumonSelectHeader_Param("lngBumon", agblnDebugMode)
'--調整伝票出力
Call csIncludeTenpoSelectHeader_Param("selChoseiDenpyoOutputTenpo", agblnDebugMode)
Call csIncludeBumonSelectHeader_Param("selChoseiDenpyoOutputBumon", agblnDebugMode)
Call csIncludeKamokuSelectHeader_Param("selChoseiDenpyoOutputKamoku", agblnDebugMode)

End Sub


Sub asOutputRowByArrIndex(vStrHeaderTitle,vColumnIdx)
'************************************************************************
'*  関数名      : Sub asOutputRowByArrIndex
'*  機能概要    : 企業仕入先設定レイヤのHTMLで、明細1行分(ラベル行)を出力する
'*  引数        : vStrHeaderTitle : 左のﾍｯﾀﾞ部分の文字列
'*              : vColumnIdx      : 右のﾌｨｰﾙﾄﾞ部分の値が入っている配列のカラム値
'*  備考        : 
'*  更新履歴    : Rev 15.7.13   新規作成 by 藤本
'************************************************************************
%>
    <tr>
        <td class="cell_header" width="215px" nowrap>
            <% cwStr(vStrHeaderTitle) %>
        </td>
        <td class="cell_field" colspan="4" nowrap>
            <% cwStr(aparrRecordTbl_Setting(vColumnIdx, 0)) %>
        </td>
    </tr>

<%
End Sub

Sub asMakeDateList(vintDefault)
'************************************************************************
'*	関数名			: Sub asMakeDateList
'*	版数			: 001
'*	機能概要		: 日付指定のリスト作成処理。1～27＆99の<option>を出力する。
'*	引数			: vstrDefault：デフォルト選択値
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 15.7.13 新規作成 by 藤本
'************************************************************************
Dim xIdx
Dim xText
	For xIdx = 1 To 27
		Response.Write "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">" & xIdx & "</option>" & vbCrLf
	Next
	Response.Write "<option value=""99"" " & cfCompareToSelected(99, vintDefault) & ">月末</option>" & vbCrLf
End Sub


Sub asMakeShiharaiSiteList(vintDefault)
'************************************************************************
'*	関数名			: Sub asMakeShiharaiSiteList
'*	版数			: 001
'*	機能概要		: 支払いサイトリスト指定のリスト作成処理。(当月～3ヶ月後まで)
'*	引数			: vstrDefault：デフォルト選択値
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 15.7.13 新規作成 by 藤本
'*	        		: Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
Dim xIdx
Dim xText
	For xIdx = 0 To 3
        Select Case xIdx
        Case P_CON_SHIHARAI_SITE_TOUGETSU
		    Response.Write "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">当月</option>" & vbCrLf
        Case P_CON_SHIHARAI_SITE_ONE_MONTH
		    Response.Write "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">翌月</option>" & vbCrLf
        Case P_CON_SHIHARAI_SITE_TWO_MONTHS
		    Response.Write "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">翌々月</option>" & vbCrLf
        Case Else
		    Response.Write "<option value=""" & xIdx & """ " & cfCompareToSelected(xIdx, vintDefault) & ">" & xIdx & "ヶ月後</option>" & vbCrLf
        End Select
	Next
End Sub


Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : Sub asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.7.13  新規作成 by 藤本
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult_registLayer" value="<% cwStr(apintResultCode) %>" />
<%  
End Sub

Sub asShowZigyosyaKubun(vZigyosyaKubun)
'************************************************************************
'*  関数名　　　: Sub asShowZigyosyaKubun
'*  機能概要　　: 事業者区分の表示制御
'*  引数　　　　: vZigyosyaKubun : 取得した事業者区分
'*  備考　　　　: 
'*  更新履歴　　: Rev 24.3.18  新規作成 by 伊藤
'************************************************************************

    Select Case CLng(vZigyosyaKubun)
        Case P_CON_ZIGYOSYA_KUBUN_KAZEI
            Response.Write "課税事業者"
        Case P_CON_ZIGYOSYA_KUBUN_MENZEI
            Response.Write "免税事業者"
    End Select 
End Sub

Sub asCheckTaxSanteiKubun(vTaxSanteiKubun, vZigyosyaCheck)
'************************************************************************
'*  関数名　　　: Sub asCheckTaxSanteiKubun
'*  機能概要　　: 税額算定区分の新旧判定制御
'*  引数　　　　: vTaxSanteiKubun : 取得した税額算定区分
'*             : vZigyosyaCheck  : 事業者区分新旧判定　0 → 事業者区分、1 → 新事業者区分
'*  備考　　　　: 
'*  更新履歴　　: Rev 24.3.18  新規作成 by 伊藤
'************************************************************************

    If CLng(aparrRecordTbl_Setting(P_CON_COL_ZIGYOSYA_KUBUN, 0)) = 1 And vZigyosyaCheck = 0 Then
        Call asShowTaxSanteiKubun(vTaxSanteiKubun)
    ElseIf CLng(aparrRecordTbl_Setting(P_CON_COL_SHINZIGYOSYA_KUBUN, 0)) = 1 And vZigyosyaCheck = 1 Then
        Call asShowTaxSanteiKubun(vTaxSanteiKubun)
    End If
End Sub

Sub asShowTaxSanteiKubun(vTaxSanteiKubun)
'************************************************************************
'*  関数名　　　: Sub asShowTaxSanteiKubun
'*  機能概要　　: 税額算定区分の表示制御
'*  引数　　　　: vTaxSanteiKubun : 取得した税額算定区分
'*  備考　　　　: 
'*  更新履歴　　: Rev 24.3.18  新規作成 by 伊藤
'************************************************************************
    Select Case CLng(vTaxSanteiKubun) 
        Case P_CON_TAX_SANTEI_KUBUN_GENERAL
            Response.Write "一般課税"
        Case P_CON_TAX_SANTEI_KUBUN_SIMPLE
            Response.Write "簡易課税"
        Case Else 
    End Select 
End Sub
    
Function afGetShiharaiSiteName(ByVal vShiaraiSiteValue)
'************************************************************************
'*  関数名      : Function afGetShiharaiSiteName()
'*  機能概要    : 支払サイトの文字列取得
'*  引数        : vShiaraiSiteValue：
'*  戻り値	    : 取得文字列
'*  備考        : 
'*  更新履歴    : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Select Case CInt(vShiaraiSiteValue)
    Case P_CON_SHIHARAI_SITE_TOUGETSU
        afGetShiharaiSiteName = "当月"
    Case P_CON_SHIHARAI_SITE_ONE_MONTH
        afGetShiharaiSiteName = "翌月"
    Case P_CON_SHIHARAI_SITE_TWO_MONTHS
        afGetShiharaiSiteName = "翌々月"
    Case P_CON_SHIHARAI_SITE_THREE_MONTHS
        afGetShiharaiSiteName = "3ヶ月後"
    Case Else
        afGetShiharaiSiteName = ""
    End Select
End Function

Function afGetShiharaiKubunName(ByVal vShiaraiKubunValue)
'************************************************************************
'*  関数名      : Function afGetShiharaiKubunName()
'*  機能概要    : 支払サイト区分の文字列取得
'*  引数        : vShiaraiSiteValue：
'*  戻り値      : 取得文字列
'*  備考        : 
'*  更新履歴    : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Select Case CInt(vShiaraiKubunValue)
    Case P_CON_SHIHARAI_KUBUN_BEFORE
        afGetShiharaiKubunName = "（土日祝祭日前）"
    Case P_CON_SHIHARAI_KUBUN_AFTER
        afGetShiharaiKubunName = "（土日祝祭日明け）"
    Case P_CON_SHIHARAI_KUBUN_UNRELATED
        afGetShiharaiKubunName = "（土日祝祭日考慮しない）"
    Case Else
        afGetShiharaiKubunName = ""
    End Select
End Function

Function afGetShiharaiHouhouName(ByVal vShiaraiHouhouValue)
'************************************************************************
'*  関数名      : Function afGetShiharaiHouhouName()
'*  機能概要    : 支払方法の文字列取得
'*  引数        : vShiaraiSiteValue：
'*  戻り値      : 取得文字列
'*  備考        : 
'*  更新履歴    : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************
    Select Case CInt(vShiaraiHouhouValue)
    Case P_CON_SHIHARAI_HOUHOU_FURIKOMI
        afGetShiharaiHouhouName = "振込"
    Case P_CON_SHIHARAI_HOUHOU_GENKIN
        afGetShiharaiHouhouName = "現金"
    Case P_CON_SHIHARAI_HOUHOU_KOGITTE
        afGetShiharaiHouhouName = "小切手"
    Case P_CON_SHIHARAI_HOUHOU_TEGATA
        afGetShiharaiHouhouName = "手形"
    Case P_CON_SHIHARAI_HOUHOU_SOUSAI
        afGetShiharaiHouhouName = "相殺"
    Case Else
        afGetShiharaiHouhouName = ""
    End Select
End Function
%>
