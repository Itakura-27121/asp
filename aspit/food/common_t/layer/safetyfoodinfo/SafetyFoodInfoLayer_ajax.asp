<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../safetyfoodinfo/SafetyFoodInfoLayer_js.asp"-->
<%

'【FDB登録区分】
Const P_CON_FDB_TOUROKU_KIGYO       = 0     '企業登録
Const P_CON_FDB_TOUROKU_GYOSHA      = 1     '業者登録
Const P_CON_FDB_TOUROKU_MAKER       = 2     'メーカー登録


'************************************************************************
'*  ファイル名  : SafetyFoodInfoLayer_ajax.asp
'*  機能概要    : 商品情報表示レイヤのajax処理
'*  備考        : 
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.5.19  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.20  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） アレルギー物質から「まつたけ」削除「マカダミアナッツ」追加 by 吉村
'************************************************************************
	'■変数宣言
    Dim apGetShokuNoAnshinErrorFlag     '食の安心情報取得処理エラーフラグ(True：異常終了、False：正常終了)
    Dim apShokuNoAnshinKanrendukeFlag   '食の安心関連付けフラグ(True：関連付け有り、False：関連付け無し)
    Dim apShokuNoAnshinData()           '食の安心情報データ
	Dim apImgSrc

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	'--------------------------------------------------
	' メイン処理
	'--------------------------------------------------
	Call asMain()
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
	
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Call csCreateHtml_SafetyFoodInfoLayer()
	
'************************************************************************
'*  関数名      : asMain()
'*  機能概要    : メイン
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'************************************************************************
Sub asMain()

    '食の安心情報データ取得
    asGetShokuNoAnshinData()

End Sub


'************************************************************************
'*  関数名      : asGetShokuNoAnshinData
'*  機能概要    : 食の安心情報データを取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.5.19  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.20  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） アレルギー物質から「まつたけ」削除「マカダミアナッツ」追加 by 吉村
'************************************************************************
Sub asGetShokuNoAnshinData()
    Dim xCnt
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTable()
    Dim xFDBTourokuKubun
	Dim xNbPbData()
	Dim xDataCnt
    Dim xDispFoodInfoData()              '商品情報表示項目データ
    Dim xblnConst_DebugMode
    xblnConst_DebugMode = False	
	Set xParameterList = New ParameterList

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & "      区分 "
    xSql = xSql & "    , 業者CD "
    xSql = xSql & "    , 企業CD "
    xSql = xSql & "    , 業者食材CD "
    xSql = xSql & "    , ﾒｰｶｰｺｰﾄﾞ "
    xSql = xSql & "    , ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ "
    xSql = xSql & "    , 共通商品ｺｰﾄﾞ "
    xSql = xSql & "    , FDBFLG "
    xSql = xSql & "    , TBLFLG  "
    If Request("intTenpoKbn") <> 3 Then
        xSql = xSql & "    , 非公開ﾌﾗｸﾞ  "
    End If
    xSql = xSql & "FROM "
    xSql = xSql & "    (  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              1       AS 区分 "
    xSql = xSql & "            , 業者CD "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 業者食材CD "
    xSql = xSql & "            , ﾒｰｶｰｺｰﾄﾞ "
    xSql = xSql & "            , ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ "
    xSql = xSql & "            , 共通商品ｺｰﾄﾞ "
    xSql = xSql & "            , FDBFLG "
    xSql = xSql & "            , TBLFLG  "
        '店舗区分が本部でない場合
    If Request("intTenpoKbn") <> 3 Then
        xSql = xSql & "        ,CASE WHEN EXISTS("
        xSql = xSql & "             SELECT * FROM M_FDB商品情報条件設定_非公開商品 ,M_FDB商品関連_企業"
        xSql = xSql & "                 WHERE M_FDB商品情報条件設定_非公開商品.企業CD = ?"
        xSql = xSql & "                 AND   FC区分 IN (9,?)"
        xSql = xSql & "                 AND   M_FDB商品関連_企業.業者食材CD = ?"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.業者CD = CASE WHEN FDBFLG = 0 THEN M_FDB商品関連_企業.業者CD ELSE M_FDB商品情報条件設定_非公開商品.業者CD END"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.メーカーコード = M_FDB商品関連_企業.ﾒｰｶｰｺｰﾄﾞ"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.メーカープライベートコード = M_FDB商品関連_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.共通商品コード = M_FDB商品関連_企業.共通商品ｺｰﾄﾞ)"
        xSql = xSql & "             THEN 1 ELSE 0 END AS 非公開ﾌﾗｸﾞ"
        Call xParameterList.AddNumeric(Request("intKigyoCD"),8,0)             '企業CD
        Call xParameterList.AddNumeric(Request("intFcKbn"),1,0)             'FC区分
        Call xParameterList.AddVarchar(Request("strGyoshaShokuzaiCD"),13)   '業者食材CD
    End If
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_FDB商品関連_企業  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD = ? "
    xSql = xSql & "            AND 業者CD = ? "
    xSql = xSql & "            AND 業者食材CD = ? "
	Call xParameterList.AddNumeric(Request("intKigyoCD"),8,0)             '企業CD
	Call xParameterList.AddNumeric(Request("lngShiiresakiCD"),8,0)      '仕入先CD
	Call xParameterList.AddVarchar(Request("strGyoshaShokuzaiCD"),13)   '業者食材CD

    xSql = xSql & "        UNION ALL  "
    xSql = xSql & "        SELECT "
    xSql = xSql & "              2       AS 区分 "
    xSql = xSql & "            , 業者CD "
    xSql = xSql & "            , 企業CD "
    xSql = xSql & "            , 業者食材CD "
    xSql = xSql & "            , ﾒｰｶｰｺｰﾄﾞ "
    xSql = xSql & "            , ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ "
    xSql = xSql & "            , 共通商品ｺｰﾄﾞ "
    xSql = xSql & "            , FDBFLG "
    xSql = xSql & "            , 0       AS TBLFLG  "
        '店舗区分が本部でない場合
    If Request("intTenpoKbn") <> 3 Then
        xSql = xSql & "        ,CASE WHEN EXISTS("
        xSql = xSql & "             SELECT * FROM M_FDB商品情報条件設定_非公開商品 ,M_FDB商品関連"
        xSql = xSql & "                 WHERE M_FDB商品情報条件設定_非公開商品.企業CD = ?"
        xSql = xSql & "                 AND   FC区分 IN (9,?)"
        xSql = xSql & "                 AND   企業登録フラグ = 0"
        xSql = xSql & "                 AND   M_FDB商品関連.業者食材CD = ?"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.業者CD = CASE WHEN FDBFLG = 0 THEN M_FDB商品関連.業者CD ELSE M_FDB商品情報条件設定_非公開商品.業者CD END"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.メーカーコード = M_FDB商品関連.ﾒｰｶｰｺｰﾄﾞ"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.メーカープライベートコード = M_FDB商品関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
        xSql = xSql & "                 AND   M_FDB商品情報条件設定_非公開商品.共通商品コード = M_FDB商品関連.共通商品ｺｰﾄﾞ)"
        xSql = xSql & "             THEN 1 ELSE 0 END AS 非公開ﾌﾗｸﾞ"
        Call xParameterList.AddNumeric(Request("intKigyoCD"),8,0)             '企業CD
        Call xParameterList.AddNumeric(Request("intFcKbn"),1,0)             'FC区分
        Call xParameterList.AddVarchar(Request("strGyoshaShokuzaiCD"),13)   '業者食材CD
    End If
    xSql = xSql & "        FROM "
    xSql = xSql & "            M_FDB商品関連  "
    xSql = xSql & "        WHERE "
    xSql = xSql & "            企業CD IN (0,?)  "
    xSql = xSql & "            AND 業者CD = ? "
    xSql = xSql & "            AND 業者食材CD = ? "
	Call xParameterList.AddNumeric(Request("intKigyoCD"),8,0)             '企業CD
	Call xParameterList.AddNumeric(Request("lngShiiresakiCD"),8,0)      '仕入先CD
	Call xParameterList.AddVarchar(Request("strGyoshaShokuzaiCD"),13)   '業者食材CD
    xSql = xSql & "    ) 商品関連付け  "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "    区分 , 企業CD DESC"


	Select Case cfMkArraySearchData_Param(xSql, xParameterList,xTempCnt, xTempTable, "asGetShokuNoAnshinData(meisai_layer_Shokuzai.asp)", SESSION("PROCID"), xblnConst_DebugMode)
	Case SQL_NG
        apGetShokuNoAnshinErrorFlag = True
        Exit Sub
	Case SQL_DATA_NONE
        apShokuNoAnshinKanrendukeFlag = False
        apGetShokuNoAnshinErrorFlag = False
        Exit Sub
	Case Else
		'SQL_SUCCESS
        xParameterList.Clear()
		apGetShokuNoAnshinErrorFlag = False
		'非公開情報かどうかをチェック
		If Request("intTenpoKbn") <> 3 Then
	        If xTempTable(9,0) = 1 Then
                apShokuNoAnshinKanrendukeFlag = False
	            Exit Sub
	        End If
		End If
        'PB/NB分類ｺｰﾄﾞを取得
        xSql = ""
        xSql = xSql & " SELECT "
        xSql = xSql & " TMP_商品基本他.[PB/NB分類ｺｰﾄﾞ]"
        xSql = xSql & " FROM "
        xFDBTourokuKubun = afGetFDBTourokuKubun(CInt(xTempTable(0,0)),CInt(xTempTable(7,0)),CInt(xTempTable(8,0)))
        Select Case xFDBTourokuKubun
        Case P_CON_FDB_TOUROKU_KIGYO
            xSql = xSql & "    M_FDB商品情報_商品基本他_企業 AS TMP_商品基本他  "
            xSql = xSql & " WHERE "
            xSql = xSql & "    TMP_商品基本他.企業CD = ? "
	        Call xParameterList.AddNumeric(xTempTable(2,0),8,0) '企業CD
        Case P_CON_FDB_TOUROKU_GYOSHA
            xSql = xSql & "    M_FDB商品情報_商品基本他 AS TMP_商品基本他  "
            xSql = xSql & " WHERE "
            xSql = xSql & "    TMP_商品基本他.業者CD = ? "
            Call xParameterList.AddNumeric(xTempTable(1,0),8,0) '業者CD
        Case P_CON_FDB_TOUROKU_MAKER
            xSql = xSql & "    M_FDB商品情報_商品基本他 AS TMP_商品基本他  "
            xSql = xSql & " WHERE "
            xSql = xSql & "    TMP_商品基本他.業者CD = 0 "
        End Select

        xSql = xSql & "    AND TMP_商品基本他.ﾒｰｶｰｺｰﾄﾞ = ? "
        xSql = xSql & "    AND TMP_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = ? "
        xSql = xSql & "    AND TMP_商品基本他.共通商品ｺｰﾄﾞ = ? "
        Call xParameterList.AddVarchar(xTempTable(4,0), 10)    'メーカーコード
        Call xParameterList.AddVarchar(xTempTable(5,0), 13)   'メーカープライベートコード
        Call xParameterList.AddVarchar(xTempTable(6,0), 13)   '共通商品コード
        
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList,xTempCnt, xNbPbData, "asGetShokuNoAnshinData(meisai_layer_Shokuzai.asp)", SESSION("PROCID"), xblnConst_DebugMode)
	    Case SQL_NG
            apGetShokuNoAnshinErrorFlag = True
            Exit Sub
	    Case SQL_DATA_NONE
            apShokuNoAnshinKanrendukeFlag = False
            Exit Sub
	    Case SQL_SUCCESS
            apShokuNoAnshinKanrendukeFlag = True
            xParameterList.Clear()
        End Select
        xDataCnt = 33
        '配列に項目名を定義
        ReDim xDispFoodInfoData(xDataCnt)
        xDispFoodInfoData(0)   = ("メーカー名（正式メーカー名）" )
        xDispFoodInfoData(1)   = ("メーカー正式商品名" )
        xDispFoodInfoData(2)   = ("原産国" )
        xDispFoodInfoData(3)   = ("表示栄養成分：エネルギー" )
        xDispFoodInfoData(4)   = ("アレルギー物質：えび" )
        xDispFoodInfoData(5)   = ("アレルギー物質：かに" )
        xDispFoodInfoData(6)   = ("アレルギー物質：小麦" )
        xDispFoodInfoData(7)   = ("アレルギー物質：そば" )
        xDispFoodInfoData(8)   = ("アレルギー物質：卵" )
        xDispFoodInfoData(9)   = ("アレルギー物質：乳" )
        xDispFoodInfoData(10)  = ("アレルギー物質：落花生" )
        xDispFoodInfoData(11)  = ("アレルギー物質：あわび" )
        xDispFoodInfoData(12)  = ("アレルギー物質：いか" )
        xDispFoodInfoData(13)  = ("アレルギー物質：いくら" )
        xDispFoodInfoData(14)  = ("アレルギー物質：オレンジ" )
        xDispFoodInfoData(15)  = ("アレルギー物質：カシューナッツ" )
        xDispFoodInfoData(16)  = ("アレルギー物質：キウイフルーツ" )
        xDispFoodInfoData(17)  = ("アレルギー物質：牛肉" )
        xDispFoodInfoData(18)  = ("アレルギー物質：くるみ" )
        xDispFoodInfoData(19)  = ("アレルギー物質：ごま" )
        xDispFoodInfoData(20)  = ("アレルギー物質：さけ" )
        xDispFoodInfoData(21)  = ("アレルギー物質：さば" ) 
        xDispFoodInfoData(22)  = ("アレルギー物質：大豆" )
        xDispFoodInfoData(23)  = ("アレルギー物質：鶏肉" )
        xDispFoodInfoData(24)  = ("アレルギー物質：バナナ" )
        xDispFoodInfoData(25)  = ("アレルギー物質：豚肉" )
        xDispFoodInfoData(26)  = ("アレルギー物質：マカダミアナッツ" )
        xDispFoodInfoData(27)  = ("アレルギー物質：もも" )
        xDispFoodInfoData(28)  = ("アレルギー物質：やまいも" )
        xDispFoodInfoData(29)  = ("アレルギー物質：りんご" )
        xDispFoodInfoData(30)  = ("アレルギー物質：ゼラチン" )
        xDispFoodInfoData(31)  = ("アレルギー物質：魚介類" )
        xDispFoodInfoData(32)  = ("製造工場のアレルゲンコンタミ注意喚起")  
        xDispFoodInfoData(33)  = ("アレルギー物質：ｱｰﾓﾝﾄﾞ")  
                        
                            
        'データ有りの場合、取得値に応じて食の安心情報を取得
        xSql = ""
        xSql = xSql & "SELECT "
        For xCnt = 0 To xDataCnt 
            If xCnt <> 0 Then
                xSql = xSql & ","
            End If
            If Request("intTenpoKbn") <> 3 Then
                xSql = xSql & "  CASE WHEN EXISTS( "
                xSql = xSql & "             SELECT * "
                xSql = xSql & "             FROM M_FDBﾏｽﾀ項目名管理 "
                xSql = xSql & "                 LEFT JOIN M_FDB商品情報条件設定_非公開項目 "
                xSql = xSql & "                 ON  M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = M_FDB商品情報条件設定_非公開項目.ﾏｽﾀ識別CD "
                xSql = xSql & "                 AND M_FDBﾏｽﾀ項目名管理.項目連番 = M_FDB商品情報条件設定_非公開項目.項目連番 "
                xSql = xSql & "             WHERE "
                xSql = xSql & "                 M_FDB商品情報条件設定_非公開項目.企業CD = ?"
                xSql = xSql & "                 AND M_FDB商品情報条件設定_非公開項目.FC区分 IN (9, ?)"
                xSql = xSql & "                 AND M_FDB商品情報条件設定_非公開項目.[PB/NB分類ｺｰﾄﾞ] IN (9, ?)"
                xSql = xSql & "                 AND M_FDB商品情報条件設定_非公開項目.ﾏｽﾀ識別CD = 0"
                xSql = xSql & "                 AND M_FDBﾏｽﾀ項目名管理.項目名 = ?"
                xSql = xSql & "                  )"
                xSql = xSql & "       THEN "
                Call xParameterList.AddNumeric(xTempTable(2,0),8,0) '企業CD
                Call xParameterList.AddNumeric(Request("intFcKbn"),1,0)             'FC区分
                Call xParameterList.AddNumeric(xNbPbData(0,0),1,0)             'NB/PB分類ｺｰﾄﾞ
                Call xParameterList.AddVarchar(xDispFoodInfoData(xCnt),70)
                If Instr(xDispFoodInfoData(xCnt) , "アレルギー物質：") <> 0 Then
                    xSql = xSql & "         '非' "
                    xSql = xSql & "       ELSE "
                    xSql = xSql & "         CASE [" & xDispFoodInfoData(xCnt) & "] " 
                    xSql = xSql & "         WHEN '0' THEN '－' WHEN '1' THEN '○' WHEN '2' THEN '×' WHEN '*' THEN '＊' ELSE '－' END  " 
                    xSql = xSql & "       END  "
                Else 
                    xSql = xSql & "         '非公開' "                
                    xSql = xSql & "       ELSE "
                    xSql = xSql & " [" & xDispFoodInfoData(xCnt) & "] " 
                    xSql = xSql & "       END "
                End If
            Else
                If Instr(xDispFoodInfoData(xCnt) , "アレルギー物質：") <> 0 Then
                    xSql = xSql & "     CASE [" & xDispFoodInfoData(xCnt) & "] " 
                    xSql = xSql & "     WHEN '0' THEN '－' WHEN '1' THEN '○' WHEN '2' THEN '×' WHEN '*' THEN '＊' ELSE '－' END  "
                Else 
                    xSql = xSql & " [" & xDispFoodInfoData(xCnt) & "] " 
                End If                
            End If
        
        Next 
        xSql = xSql & " FROM "
        
        xFDBTourokuKubun = afGetFDBTourokuKubun(CInt(xTempTable(0,0)),CInt(xTempTable(7,0)),CInt(xTempTable(8,0)))
        Select Case xFDBTourokuKubun
        Case P_CON_FDB_TOUROKU_KIGYO
            xSql = xSql & "    M_FDB商品情報_商品基本他_企業 AS TMP_商品基本他 "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_表示1_企業 AS TMP_表示1  "
            xSql = xSql & "        ON TMP_表示1.企業CD = TMP_商品基本他.企業CD  "
            xSql = xSql & "        AND TMP_表示1.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_表示1.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_表示1.共通商品コード = TMP_商品基本他.共通商品コード  "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_表示用栄養成分_企業 AS TMP_表示用栄養成分  "
            xSql = xSql & "        ON TMP_表示用栄養成分.企業CD = TMP_商品基本他.企業CD  "
            xSql = xSql & "        AND TMP_表示用栄養成分.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_表示用栄養成分.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_表示用栄養成分.共通商品コード = TMP_商品基本他.共通商品コード  "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 AS TMP_ｱﾚﾙｹﾞﾝ他  "
            xSql = xSql & "        ON TMP_ｱﾚﾙｹﾞﾝ他.企業CD = TMP_商品基本他.企業CD  "
            xSql = xSql & "        AND TMP_ｱﾚﾙｹﾞﾝ他.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_ｱﾚﾙｹﾞﾝ他.共通商品コード = TMP_商品基本他.共通商品コード  "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_品質詳細_企業 AS TMP_品質詳細  "
            xSql = xSql & "        ON TMP_品質詳細.企業CD = TMP_商品基本他.企業CD  "
            xSql = xSql & "        AND TMP_品質詳細.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_品質詳細.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_品質詳細.共通商品コード = TMP_商品基本他.共通商品コード "
            xSql = xSql & "WHERE "
            xSql = xSql & "    TMP_商品基本他.企業CD = ? "
            Call xParameterList.AddNumeric(xTempTable(2,0),8,0) '企業CD
        Case P_CON_FDB_TOUROKU_GYOSHA,P_CON_FDB_TOUROKU_MAKER
            xSql = xSql & "    M_FDB商品情報_商品基本他 AS TMP_商品基本他  "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_表示1 AS TMP_表示1  "
            xSql = xSql & "        ON TMP_表示1.業者CD = TMP_商品基本他.業者CD  "
            xSql = xSql & "        AND TMP_表示1.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_表示1.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_表示1.共通商品コード = TMP_商品基本他.共通商品コード  "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_表示用栄養成分 AS TMP_表示用栄養成分  "
            xSql = xSql & "        ON TMP_表示用栄養成分.業者CD = TMP_商品基本他.業者CD  "
            xSql = xSql & "        AND TMP_表示用栄養成分.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_表示用栄養成分.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_表示用栄養成分.共通商品コード = TMP_商品基本他.共通商品コード  "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 AS TMP_ｱﾚﾙｹﾞﾝ他  "
            xSql = xSql & "        ON TMP_ｱﾚﾙｹﾞﾝ他.業者CD = TMP_商品基本他.業者CD  "
            xSql = xSql & "        AND TMP_ｱﾚﾙｹﾞﾝ他.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_ｱﾚﾙｹﾞﾝ他.共通商品コード = TMP_商品基本他.共通商品コード  "
            xSql = xSql & "    LEFT JOIN M_FDB商品情報_品質詳細 AS TMP_品質詳細  "
            xSql = xSql & "        ON TMP_品質詳細.業者CD = TMP_商品基本他.業者CD  "
            xSql = xSql & "        AND TMP_品質詳細.メーカーコード = TMP_商品基本他.メーカーコード  "
            xSql = xSql & "        AND TMP_品質詳細.メーカープライベートコード = TMP_商品基本他.メーカープライベートコード  "
            xSql = xSql & "        AND TMP_品質詳細.共通商品コード = TMP_商品基本他.共通商品コード "
            xSql = xSql & "WHERE "
            If xFDBTourokuKubun = P_CON_FDB_TOUROKU_GYOSHA Then
                xSql = xSql & "    TMP_商品基本他.業者CD = ? "
                Call xParameterList.AddNumeric(xTempTable(1,0),8,0) '業者CD
            Else
                xSql = xSql & "    TMP_商品基本他.業者CD = 0 "
            End If
        End Select            
            
        xSql = xSql & "    AND TMP_商品基本他.ﾒｰｶｰｺｰﾄﾞ = ? "
        xSql = xSql & "    AND TMP_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = ? "
        xSql = xSql & "    AND TMP_商品基本他.共通商品ｺｰﾄﾞ = ? "
        Call xParameterList.AddVarchar(xTempTable(4,0), 10)    'メーカーコード
        Call xParameterList.AddVarchar(xTempTable(5,0), 13)   'メーカープライベートコード
        Call xParameterList.AddVarchar(xTempTable(6,0), 13)   '共通商品コード
        
	    Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, apShokuNoAnshinData, "asGetShokuNoAnshinData(meisai_layer_Shokuzai.asp)", SESSION("PROCID"), xblnConst_DebugMode)
	    Case SQL_NG
            apGetShokuNoAnshinErrorFlag = True
            Exit Sub
	    Case SQL_DATA_NONE
            apShokuNoAnshinKanrendukeFlag = False
            Exit Sub
	    Case SQL_SUCCESS
            apShokuNoAnshinKanrendukeFlag = True
            xParameterList.Clear()
            
            '画像の取得
            xSql = ""
            xSql = xSql & "SELECT "
            xSql = xSql & "      'X' "
            xSql = xSql & "FROM "
            Select Case afGetFDBTourokuKubun(CInt(xTempTable(0,0)),CInt(xTempTable(7,0)),CInt(xTempTable(8,0)))
            Case P_CON_FDB_TOUROKU_KIGYO
                xSql = xSql & "    M_FDB画像情報_企業 AS G  "
                xSql = xSql & "WHERE "
                xSql = xSql & "    G.企業CD = ? "
                Call xParameterList.AddNumeric(xTempTable(2,0), 8, 0)     '企業CD
            Case P_CON_FDB_TOUROKU_GYOSHA,P_CON_FDB_TOUROKU_MAKER
                xSql = xSql & "    M_FDB画像情報 AS G  "
                xSql = xSql & "WHERE "
                If xFDBTourokuKubun = P_CON_FDB_TOUROKU_GYOSHA Then
                    xSql = xSql & "    G.業者CD = ? "
                    Call xParameterList.AddNumeric(xTempTable(1,0), 8, 0) '業者CD
                Else
                    xSql = xSql & "    G.業者CD = 0 "                     '業者CD
                End If
            End Select
            xSql = xSql & "    AND G.ﾒｰｶｰｺｰﾄﾞ = ? "
            xSql = xSql & "    AND G.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = ? "
            xSql = xSql & "    AND G.共通商品ｺｰﾄﾞ = ? "
            xSql = xSql & "    AND G.画像区分 = 'G01' "
            xSql = xSql & "    AND G.画像ファイル Is Not Null"
            Call xParameterList.AddVarchar(xTempTable(4,0), 10)    'メーカーコード
            Call xParameterList.AddVarchar(xTempTable(5,0), 13)   'メーカープライベートコード
            Call xParameterList.AddVarchar(xTempTable(6,0), 13)   '共通商品コード

            Select Case cfIsExistData_Param(xSql,xParameterList,"asGetShokuNoAnshinData(meisai_layer_Shokuzai.asp)", SESSION("PROCID"), xblnConst_DebugMode)
	        Case SQL_NG
                apGetShokuNoAnshinErrorFlag = True
            Case SQL_DATA_NONE
                apImgSrc = ""
	        Case SQL_SUCCESS
                '画像表示用のsrcを生成
                apImgSrc = "../../../food/common_t/layer/safetyfoodinfo/SafetyFoodInfoLayer_getImage.asp?reqValue="
                apImgSrc = apImgSrc & afGetFDBTourokuKubun(CInt(xTempTable(0,0)),CInt(xTempTable(7,0)),CInt(xTempTable(8,0)))   'FDBデータの登録元
                If xFDBTourokuKubun = P_CON_FDB_TOUROKU_GYOSHA Then
                    apImgSrc = apImgSrc & "," & xTempTable(1,0) '業者CD
                Else
                    apImgSrc = apImgSrc & ",0 "                 '業者CD
                End If
                apImgSrc = apImgSrc & "," & xTempTable(2,0)     '企業CD
                apImgSrc = apImgSrc & "," & xTempTable(4,0)     'メーカーコード
                apImgSrc = apImgSrc & "," & xTempTable(5,0)     'メーカープライベートコード
                apImgSrc = apImgSrc & "," & xTempTable(6,0)     '共通商品コード
            End Select
	    End Select

	End Select
	Set xParameterList = Nothing

End Sub


'************************************************************************
'*	関数名	    : csCreateHtml_SafetyFoodInfoLayer
'*	機能概要    : HTMLを生成
'*	引数	    : 無し
'*	備考	    :
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.5.19  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.20  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） アレルギー物質から「まつたけ」削除「マカダミアナッツ」追加 by 吉村
'************************************************************************
Sub csCreateHtml_SafetyFoodInfoLayer()
    Dim xIdx
    'Javascript定義呼出
    Call csIncludeSafetyFoodInfoLayer(False)
'レイヤ内HTMLを作成%>
<div>
【商品情報】
    <%If Not apGetShokuNoAnshinErrorFlag Then%>
        <%If apShokuNoAnshinKanrendukeFlag Then%>
            <%If cfGetDeviceTypeWithoutOS() <> G_CON_DEVICE_SMARTPHONE Then%>
                <!--PC・タブレット-->
                <table class="tbl_radius tbl_shadow" style="width:100%">
                    <colgroup>
	                    <col width="11.66%">
	                    <col width="5%">
	                    <col width="11.66%">
	                    <col width="5%">
	                    <col width="11.66%">
	                    <col width="5%">
	                    <col width="11.66%">
	                    <col width="5%">
	                    <col width="11.66%">
	                    <col width="5%">
	                    <col width="11.66%">
	                    <col width="5%">
                    </colgroup>
                    <tr>
                        <td class="sub_cell_header cell_center" height="28" colspan=4>
                            外観画像
                        </td>
                        <td class="sub_cell_header cell_center" colspan=9>
                            メーカー名
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_field cell_center" rowspan = 5 colspan=4>
                            <%If Len(apImgSrc) Then %>
                                <img src="<%=apImgSrc%>" id="idSafetyFoodInfoLayer_Image" alt="外観画像" style="width:200px;">
                            <%Else %>
                                <!--表示する画像はありません-->
                                <%=MSG_INF026%>
                            <%End If %>
                        </td>
                        <td class="sub_cell_field" style="height:45;" colspan=9>
                            <%=apShokuNoAnshinData(0,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center" style="height:28;" colspan=9>
                            メーカー正式商品名
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_field" style="height:45;" colspan=9>
                            <%=apShokuNoAnshinData(1,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center" colspan=3>
                            原産国
                        </td>
                        <td class="sub_cell_header cell_center" colspan=6>
                            カロリー
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_field" colspan=3>
                            <%=apShokuNoAnshinData(2,0) %>
                        </td>
                        <td class="sub_cell_field" colspan=6>
                            <%=apShokuNoAnshinData(3,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center" colspan=12>
                            アレルゲン情報
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            えび
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(4,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            かに
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(5,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            くるみ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(18,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            小麦
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(6,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            そば
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(7,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            卵
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(8,0)%>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            乳成分
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(9,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            落花生
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(10,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ｱｰﾓﾝﾄﾞ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(33,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            あわび
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(11,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            いか
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(12,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            いくら
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(13,0)%>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            オレンジ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(14,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ｶｼｭｰﾅｯﾂ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(15,0)%>
                        </td>                        
                        <td class="sub_cell_header cell_center">
                            ｷｳｲﾌﾙｰﾂ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(16,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            牛肉
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(17,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ごま
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(19,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            さけ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(20,0)%>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            さば
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(21,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            大豆
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(22,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            鶏肉
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(23,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            バナナ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(24,0)%>
                        </td>                    
                        <td class="sub_cell_header cell_center">
                            豚肉
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(25,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ﾏｶﾀﾞﾐｱﾅｯﾂ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(26,0)%>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            もも
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(27,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            やまいも
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(28,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            りんご
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(29,0)%>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ゼラチン
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(30,0)%>
                        </td>                    
                        <td class="sub_cell_header cell_center">
                            魚介類
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(31,0)%>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_field cell_left" colspan=12>
                            ※ ○：含む　　×：含まない　　－：未入力　　非：非公開情報　　＊：後日登録
                        </td>                    
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center" colspan=12>
                            アレルゲンコンタミ注意喚起
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_field cell_left" colspan=12>
                            <%=apShokuNoAnshinData(32,0)%>
                        </td>
                    </tr>
                </table>
            <%Else%>
                <!--スマホ-->
                <table class="tbl_radius tbl_shadow">
                    <colgroup>
	                    <col width="40%">
	                    <col width="10%">
                    </colgroup>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            外観画像
                        </td>
                        <td class="sub_cell_field cell_center" colspan=3>
                            <%If Len(apImgSrc) Then %>
                                <img src="<%=apImgSrc%>" id="idSafetyFoodInfoLayer_Image" alt="外観画像" style="width:100%;">
                            <%Else %>
                                <!--表示する画像はありません-->
                                <%=MSG_INF026%>
                            <%End If %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            メーカー名
                        </td>
                        <td class="sub_cell_field" colspan=3>
                            <%=apShokuNoAnshinData(0,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            メーカー正式商品名
                        </td>
                        <td class="sub_cell_field" colspan=3>
                            <%=apShokuNoAnshinData(1,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            原産国
                        </td>
                        <td class="sub_cell_field" colspan=3>
                            <%=apShokuNoAnshinData(2,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            カロリー
                        </td>
                        <td class="sub_cell_field" colspan=3>
                            <%=apShokuNoAnshinData(3,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center" colspan=4>
                            アレルゲン情報
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            えび
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(4,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            かに
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(5,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            くるみ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(18,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            小麦
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(6,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            そば
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(7,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            卵
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(8,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            乳成分
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(9,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            落花生
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(10,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            ｱｰﾓﾝﾄﾞ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(33,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            あわび
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(11,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            いか
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(12,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            いくら
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(13,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            オレンジ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(14,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ｶｼｭｰﾅｯﾂ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(15,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            ｷｳｲﾌﾙｰﾂ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(16,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            牛肉
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(17,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            ごま
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(19,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            さけ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(20,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            さば
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(21,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            大豆
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(22,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            鶏肉
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(23,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            バナナ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(24,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            豚肉
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(25,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ﾏｶﾀﾞﾐｱﾅｯﾂ
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(26,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            もも
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(27,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            やまいも
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(28,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            りんご
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(29,0) %>
                        </td>
                        <td class="sub_cell_header cell_center">
                            ゼラチン
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(30,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center">
                            魚介類
                        </td>
                        <td class="sub_cell_field cell_center">
                            <%=apShokuNoAnshinData(31,0) %>
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_field cell_center" colspan=4>
                            ※○:含む ×:含まない －:未入力 非:非公開情報 ＊:後日登録
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_header cell_center" colspan=4>
                            アレルゲンコンタミ注意喚起
                        </td>
                    </tr>
                    <tr>
                        <td class="sub_cell_field cell_left" colspan=4>
                            <%=apShokuNoAnshinData(32,0) %>　
                        </td>
                    </tr>
                </table>
            <%End If%>
        <%Else%>
            <br />
            <br />
            <div class="BoldRed DispCenter"><%=MSG_INF025%></div>
            <br />
        <%End If%>
    <%Else %>
        <br />
        <br />
        <div class="BoldRed DispCenter"><%=MSG_ERR001%></div>
        <br />
    <%End If %>
    <input type = "hidden" id = "hidSafetyFoodInfoLayer_ImgSrc" value = "<%=apImgSrc %>" />
</div>

<%End Sub

'************************************************************************
'*  関数名      : afGetFDBTourokuKubun
'*  機能概要    : FDBデータの登録元を返す
'*  引数        : vKubun    : (M_FDB商品関連)店舗区分
'*              : vFDBFLG   : (M_FDB商品関連)FDBフラグ
'*              : vTBLFLG   : (M_FDB商品関連)テーブルフラグ
'*  戻り値      : P_CON_FDB_TOUROKU_KIGYO ：企業登録
'*              : P_CON_FDB_TOUROKU_GYOSHA：業者登録
'*              : P_CON_FDB_TOUROKU_MAKER ：メーカー登録
'*  備考        :
'*  更新履歴    : Rev 14.8.29 新規作成 by 末永
'************************************************************************
Function afGetFDBTourokuKubun(ByVal vKubun,ByVal vFDBFLG,ByVal vTBLFLG)
    If vKubun = 1 And vFDBFLG = 0 And vTBLFLG = 1 Then
        afGetFDBTourokuKubun = P_CON_FDB_TOUROKU_KIGYO
    ElseIf vKubun = 1 And vFDBFLG = 0 And vTBLFLG = 0 Then
        afGetFDBTourokuKubun = P_CON_FDB_TOUROKU_GYOSHA
    ElseIf vKubun = 1 And vFDBFLG = 1 And vTBLFLG = 0 Then
        afGetFDBTourokuKubun = P_CON_FDB_TOUROKU_MAKER
    ElseIf vKubun = 2 And vFDBFLG = 0 Then
        afGetFDBTourokuKubun = P_CON_FDB_TOUROKU_GYOSHA
    ElseIf vKubun = 2 And vFDBFLG = 1 Then
        afGetFDBTourokuKubun = P_CON_FDB_TOUROKU_MAKER
    End If
End Function
%>
