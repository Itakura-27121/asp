<!-- vbs_vbscript_sub.asp -->
<%
'************************************************************************
'* モジュール名  : vbScript汎用関数
'* 機能概要      : ﾒﾆｭｰ廃棄・振替入力・棚卸入力処理共通
'* 備考          : 
'* 更新履歴      : Rev 13.10.7  新規作成 by 福岡
'*               : Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'*               : Rev 14.01.7  G_出庫F存在チェック条件の不具合修正 by 福岡
'*               : Rev 14.11.12 G_自動生産F_振替への項目追加対応 by 鈴木
'*               : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>

<%
'**************************************************************
'インクルード
'**************************************************************
%>
<!--#INCLUDE FILE="../common/vbs_vbscript.asp"-->
<%
'**************************************************************
'共通定数定義
'**************************************************************
'■■■ PG定義 ■■■
Const G_CON_PG_FILENM =  "vbs_vbscript_sub.asp"	'PGファイル名

'■■■ 更新テーブル区分 ■■■
Const G_CON_UPDTBL_S_NYU =  1	'G_生産入庫F
Const G_CON_UPDTBL_SYUKO =  2	'G_出庫F
Const G_CON_UPDTBL_ZAIKO =  3	'G_在庫F

'■■■ 年月 ■■■
Const G_CON_MONTH_THIS = 0  '当月
Const G_CON_MONTH_NEXT = 1  '翌月
%>

<%
'**************************************************************
'共通変数定義
'**************************************************************
'■■■ 共通 ■■■
Dim agstrP_UpdDate
Dim agblnP_LogFlg
Dim agintP_KigyoCd
Dim agintP_TenpoCd
Dim agintP_BumonCd
Dim agstrP_KeyCd
Dim agstrP_SyoriSu
Dim agstrP_TargetDate
Dim agstrP_TargetYM
Dim agstrP_ZaikoYM
Dim agintP_MonthFlg
Dim agstrP_MonthDateF
Dim agstrP_MonthDateT

'■■■ ﾒﾆｭｰ廃棄用 ■■■
Dim agintP_MenuKbn
Dim agintP_RiyuCd

'■■■ 振替入力用 ■■■
Dim agintP_TenpoCdSaki
Dim agintP_BumonCdSaki
Dim agintP_KamokuCd
Dim agintP_KanriNo
Dim agintP_DenNo
Dim agintP_GyoNo
Dim agintP_EdaNo
%>

<%
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'　自動生産専用共通モジュール
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
%>

<%

Sub csP_SetParameter(   ByVal vUpdDate,     ByVal vLogFlg,      ByVal vKigyoCd,     _
                        ByVal vTenpoCd,     ByVal vBumonCd,     ByVal vKeyCd,       _
                        ByVal vSyoriSu,     ByVal vTargetDate,  ByVal vTargetYM,    _
                        ByVal vZaikoYM,     ByVal vMonthFlg,    ByVal vMonthDateF,  _
                        ByVal vMonthDateT)
'************************************************************************
'*  関数名　　: Function csP_SetParameter() 
'*  版数　　　: 001
'*  機能概要　: 処理に必要なパラメータをセットする
'*  引数　　　: vUpdDate          ：更新日
'*            : vLogFlg           ：デバッグログ出力フラグ
'*            : vKigyoCd          ：企業CD
'*            : vTenpoCd          ：店舗CD
'*            : vBumonCd          ：部門CD
'*            : vKeyCd            ：ﾒﾆｭｰCD/企業食材CD
'*            : vSyoriSu          ：処理数
'*            : vTargetDate       ：処理日
'*            : vTargetYM         ：処理年月
'*            : vZaikoYM          ：在庫年月
'*            : vMonthFlg         ：当月・翌月フラグ
'*            : vMonthDateF       ：対象月度開始日
'*            : vMonthDateT       ：対象月度終了日
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
    ' 共通変数にセット
    agstrP_UpdDate          = vUpdDate
    agblnP_LogFlg           = vLogFlg
    agintP_KigyoCd          = vKigyoCd
    agintP_TenpoCd          = vTenpoCd
    agintP_BumonCd          = vBumonCd
    agstrP_KeyCd            = vKeyCd
    agstrP_SyoriSu          = vSyoriSu
    agstrP_TargetDate       = vTargetDate
    agstrP_TargetYM         = vTargetYM
    agstrP_ZaikoYM          = vZaikoYM
    agintP_MonthFlg         = vMonthFlg
    agstrP_MonthDateF       = vMonthDateF
    agstrP_MonthDateT       = vMonthDateT
End Sub
%>

<%
Sub csP_SetParameterHaiki(ByVal vMenuKbn, ByVal vRiyuCd)
'************************************************************************
'*  関数名　　: Function csP_SetParameterHaiki() 
'*  機能概要　: ﾒﾆｭｰ廃棄処理に必要なパラメータをセットする
'*  引数　　　: vMenuKbn ： ﾒﾆｭｰ区分
'*            : vMenuCd  ： 廃棄理由CD
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
    ' 共通変数にセット
    agintP_MenuKbn = vMenuKbn
    agintP_RiyuCd  = vRiyuCd
End Sub
%>

<%
Sub csP_SetParameterHuri(ByVal vTenpoCdSaki, ByVal vBumonCdSaki, ByVal vKamokuCd, ByVal vKanriNo, ByVal vDenNo, ByVal vGyoNo, ByVal vEdaNo)
'************************************************************************
'*  関数名    : Function asSetParameter() 
'*  機能概要  : 振替入力処理に必要なパラメータをセットする
'*  引数      : vTenpoCdSaki ：振替先店舗CD
'*            : vBumonCdSaki ：振替先部門CD
'*            : vKamokuCd    ：科目CD
'*            : vKanriNo     ：管理番号
'*            : vDenNo       ：伝票番号
'*            : vGyoNo       ：行番号
'*            : vEdaNo       ：枝番号
'*  備考      :
'*  更新履歴  : Rev 13.10.7  新規作成 by 福岡
'*            : Rev 14.11.12 引数追加 by 鈴木
'************************************************************************
    ' 共通変数にセット
    agintP_TenpoCdSaki = vTenpoCdSaki
    agintP_BumonCdSaki = vBumonCdSaki
    agintP_KamokuCd    = vKamokuCd
    agintP_KanriNo     = vKanriNo
    agintP_DenNo       = vDenNo
    agintP_GyoNo       = vGyoNo
    agintP_EdaNo       = vEdaNo
End Sub
%>

<%
Function cfP_UpdateSeisanNyuukoF_Param(ByVal vExecKbn, ByVal vPlusMinus, ByVal vSyokuCd)
'************************************************************************
'*  関数名　　: Function cfP_UpdateSeisanNyuukoF_Param() 
'*  機能概要　: G_生産入庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm

	Dim xSql
	Dim xSqlJoin
	Dim xSqlWhere
	
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode

	cfP_UpdateSeisanNyuukoF_Param = False

	xModuleNm = "cfP_UpdateSeisanNyuukoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	' ■ G_生産入庫Fの更新
	xSql = ""
	xSql = xSql & "UPDATE G_生産入庫F "
	xSql = xSql & "SET " 
	xSql = xSql & "  入庫数量 = 入庫数量 " & vPlusMinus & " JIDOU.数量 "
	xSql = xSql & ", 入庫金額 = 入庫金額 " & vPlusMinus & " JIDOU.金額 "  
	xSql = xSql & ", ﾕｰｻﾞID   = ? "
	xSql = xSql & ", 更新日付 = ? "

	Call xParameterList.AddVarchar(Session("LogonID"), 8)   '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)	    '-- 更新日付…Varchar(19)

	xSql = xSql & "FROM "
	xSql = xSql & "  G_生産入庫F MAIN "

    ' G_自動生産FとのJOIN句作成
    Call csP_MakeSqlJoinJidou(vExecKbn, G_CON_UPDTBL_S_NYU, xSqlJoin)

    xSql = xSql & xSqlJoin

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
   	Call xParameterList.AddNumeric(G_CON_INOUT_NYUK, 1, 0)	'-- 入出庫区分…Numeric(1, 0)

    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If
    
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_UpdateSeisanNyuukoF_Param = True

End Function
%>

<%
Function cfP_UpdateSyukkoF_Param(ByVal vExecKbn, ByVal vPlusMinus, ByVal vSyokuCd)
'************************************************************************
'*  関数名　　: Function cfUpdateSyukkoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm

	Dim xSql
	Dim xSqlJoin
    Dim xSqlWhere
    	
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode

	cfP_UpdateSyukkoF_Param = False

	xModuleNm = "cfP_UpdateSyukkoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	' ■ G_出庫Fの更新
	xSql = ""
	xSql = xSql & "UPDATE G_出庫F "
	xSql = xSql & "SET " 
	xSql = xSql & "  出庫数量 = 出庫数量 " & vPlusMinus & " JIDOU.数量 "
	xSql = xSql & ", 出庫金額 = 出庫金額 " & vPlusMinus & " JIDOU.金額 "  
	xSql = xSql & ", ﾕｰｻﾞID   = ? "
	xSql = xSql & ", 更新日付 = ? "

	Call xParameterList.AddVarchar(Session("LogonID"), 8)   '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)	    '-- 更新日付…Varchar(19)

	xSql = xSql & "FROM "
	xSql = xSql & "  G_出庫F MAIN "

    ' G_自動生産FとのJOIN句作成
    Call csP_MakeSqlJoinJidou(vExecKbn, G_CON_UPDTBL_SYUKO, xSqlJoin)

    xSql = xSql & xSqlJoin

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere

    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
   	Call xParameterList.AddNumeric(G_CON_INOUT_SYUK, 1, 0)	'-- 入出庫区分…Numeric(1, 0)

    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If
	
	xSql = xSql & "  AND MAIN.出庫区分   = 2 "	' 2(生産出庫)
	xSql = xSql & "  AND MAIN.メニューCD = '' "	' 空文字

	'SQL実行		
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_UpdateSyukkoF_Param = True

End Function
%>

<%
Function cfP_UpdateZaikoF_Param(ByVal vExecKbn, ByVal vPlusMinus,   ByVal vSyokuCd, _
                                ByVal vInOutKbn)
'************************************************************************
'*  関数名　　: Function cfP_UpdateZaikoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vSyokuCd         ： 企業食材CD
'*      　　　: vInOutKbn        ： 入出庫区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm

	Dim xSql
	Dim xSqlJoin
	Dim xSqlWhere
	
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode

	Dim xTargetMonth		'当月 / 翌月
	Dim xDateNm				'日付名
	Dim xPlusMinusGenTana	'Plus(+) / Minus(-)現在庫/棚卸出庫
	Dim xPlusMinusSeisan	'Plus(+) / Minus(-)生産入庫/出庫

    Dim xLastTanaDay
    Dim xMonthLastTanaDay

    Dim xKigyoSyokuzaiCd

	cfP_UpdateZaikoF_Param = False

	xModuleNm = "cfP_UpdateZaikoF_Param(" & G_CON_PG_FILENM & ")"

	If vSyokuCd <> "" Then
	    xKigyoSyokuzaiCd = vSyokuCd
	Else
	    xKigyoSyokuzaiCd = agstrP_KeyCd
	End If

    '最新棚卸日の取得
    If cfGetLastTanaDay(agintP_KigyoCd, agintP_TenpoCd, agintP_BumonCd, xKigyoSyokuzaiCd, xLastTanaDay, agblnP_LogFlg) = False Then Exit Function
                   
    '処理対象月最新棚卸日の取得
    If cfGetMonthLastTanaDay(agintP_KigyoCd, agintP_TenpoCd, agintP_BumonCd, xKigyoSyokuzaiCd, agstrP_MonthDateF, agstrP_MonthDateT, xMonthLastTanaDay, agblnP_LogFlg) = False Then Exit Function

	Set xParameterList = New ParameterList

	' 更新と消し込みの判断
	If vPlusMinus = "+" Then
		xPlusMinusGenTana	= "-"
		xPlusMinusSeisan	= "+"
	Else
		xPlusMinusGenTana	= "+"
		xPlusMinusSeisan	= "-"
	End If

	' G_在庫Fの更新時に使用する対象月
	If agintP_MonthFlg = G_CON_MONTH_THIS Then
		xTargetMonth = "当月"
	Else
		xTargetMonth = "翌月"
	End If

	' ■ G_在庫Fの更新
	xSql = ""
	xSql = xSql & "UPDATE G_在庫F "
	xSql = xSql & "SET " 

	xSql = xSql & "  "	& xTargetMonth	& "生産出庫数   = " & xTargetMonth & "生産出庫数   " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 0 ELSE 数量 END)"
	xSql = xSql & ", "	& xTargetMonth	& "生産出庫金額 = " & xTargetMonth & "生産出庫金額 " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 0 ELSE 金額 END)"
	xSql = xSql & ", "	& xTargetMonth	& "生産入庫数   = " & xTargetMonth & "生産入庫数   " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 数量 ELSE 0 END)"
	xSql = xSql & ", "	& xTargetMonth	& "生産入庫金額 = " & xTargetMonth & "生産入庫金額 " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 金額 ELSE 0 END)"	

    If agstrP_TargetDate > xLastTanaDay Then
	    xSql = xSql & ",                       現在庫数     =                     現在庫数     " & xPlusMinusGenTana	& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量)"	
	    xSql = xSql & ",                       現在庫金額   =                     現在庫金額   " & xPlusMinusGenTana	& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額)"
    End If

    If agstrP_TargetDate <= xMonthLastTanaDay And agintP_MonthFlg = G_CON_MONTH_THIS Then
	    xSql = xSql & ",                   当月棚卸出庫数   =                 当月棚卸出庫数   " & xPlusMinusGenTana	& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量)"
	    xSql = xSql & ",                   当月棚卸出庫金額 =                 当月棚卸出庫金額 " & xPlusMinusGenTana	& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額)"
    End If

    If (agstrP_TargetDate <= xLastTanaDay) And ((agintP_MonthFlg = G_CON_MONTH_NEXT) Or (xMonthLastTanaDay = "0000/00/00" And agintP_MonthFlg = G_CON_MONTH_THIS)) Then
	    xSql = xSql & ",                   翌月棚卸出庫数   =                 翌月棚卸出庫数   " & xPlusMinusGenTana	& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量)"
	    xSql = xSql & ",                   翌月棚卸出庫金額 =                 翌月棚卸出庫金額 " & xPlusMinusGenTana	& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額)"
    End If

	If vPlusMinus = "+" Then
		xSql = xSql & ", " & xTargetMonth & "末最終仕入日       = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL("  & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN " & cfGetJidouDateNm(vExecKbn) & " ELSE " & xTargetMonth & "末最終仕入日       END) ELSE " & xTargetMonth & "末最終仕入日       END) "
		xSql = xSql & ", " & xTargetMonth & "末最終仕入単価     = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL("  & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN JIDOU.単価                         ELSE " & xTargetMonth & "末最終仕入単価     END) ELSE " & xTargetMonth & "末最終仕入単価     END) "
		xSql = xSql & ", " & xTargetMonth & "末本部最終仕入単価 = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL("  & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN JIDOU.本部単価                     ELSE " & xTargetMonth & "末本部最終仕入単価 END) ELSE " & xTargetMonth & "末本部最終仕入単価 END) "
	End If
	xSql = xSql & ", ﾕｰｻﾞID   = ? "
	xSql = xSql & ", 更新日付 = ? "

	Call xParameterList.AddVarchar(Session("LogonID"), 8)   '-- ﾕｰｻﾞID…Varchar(8)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)	    '-- 更新日付…Varchar(19)

	xSql = xSql & "FROM "
	xSql = xSql & "      G_在庫F MAIN "

    ' G_自動生産FとのJOIN句作成
    Call csP_MakeSqlJoinJidou(vExecKbn, G_CON_UPDTBL_ZAIKO, xSqlJoin)

    xSql = xSql & xSqlJoin

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere

    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
   	Call xParameterList.AddNumeric(vInOutKbn, 1, 0)	        '-- 入出庫区分…Numeric(1, 0)

    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If
	
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing
	
	cfP_UpdateZaikoF_Param = True

End Function
%>

<%
Function cfP_DeleteJidouSeisanF_Param(ByVal vExecKbn)
'************************************************************************
'*  関数名　　: Function cfP_DeleteJidouSeisanF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの消し込み
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xSqlWhere
	Dim xParameterList

	Dim xRecCnt
    Dim xResultCode

    cfP_DeleteJidouSeisanF_Param = False

	xModuleNm = "cfGetLastTanaDay(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	' ■ G_自動生産Fの削除
	xSql = ""
	xSql = xSql & "DELETE FROM JIDOU FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere

    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_DeleteJidouSeisanF_Param = True

End Function
%>


<%
Sub csP_MakeSqlJoinJidou(ByVal vExecKbn, ByVal vUpdTblKbn, ByRef rSqlJoin)
'************************************************************************
'*  関数名　　: Function csP_MakeSqlJoinJidou() 
'*  版数　　　: 001
'*  機能概要　: 自動生産FとのJOIN句を作成する
'*  引数　　　: vExecKbn         ： 実行区分
'*            : vUpdTblKbn       ： 更新のためJOINするメインテーブル
'*            : rSqlJoin         ： 自動生産FとのJOIN句
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
    Dim xSql
    Dim xDateColmnName

    xSql = ""

	Select Case vUpdTblKbn
	Case G_CON_UPDTBL_S_NYU
	    xDateColmnName = "生産日"
	Case G_CON_UPDTBL_SYUKO
	    xDateColmnName = "出庫日"
	End Select
    
	Select Case vExecKbn
	'ﾒﾆｭｰ廃棄
	Case G_CON_EXEC_HAIK
    	xSql = xSql & "LEFT JOIN G_自動生産F_廃棄 JIDOU "
	    xSql = xSql & "   ON MAIN.企業CD     = JIDOU.企業CD "  
	    xSql = xSql & "  AND MAIN.店舗CD     = JIDOU.店舗CD "  
	    xSql = xSql & "  AND MAIN.部門CD     = JIDOU.部門CD "  
	    xSql = xSql & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "
	    If vUpdTblKbn <> G_CON_UPDTBL_ZAIKO Then
    	    xSql = xSql & "  AND MAIN." & xDateColmnName & " = JIDOU.廃棄日 "
        End If
	'振替入力
	Case G_CON_EXEC_HURI
    	xSql = xSql & "LEFT JOIN G_自動生産F_振替 JIDOU "
	    xSql = xSql & "   ON MAIN.企業CD     = JIDOU.企業CD "  
	    xSql = xSql & "  AND MAIN.店舗CD     = JIDOU.振替元店舗CD "  
	    xSql = xSql & "  AND MAIN.部門CD     = JIDOU.振替元部門CD "  
	    xSql = xSql & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "  
	    If vUpdTblKbn <> G_CON_UPDTBL_ZAIKO Then
        	xSql = xSql & "  AND MAIN." & xDateColmnName & " = JIDOU.振替日 "
        End If
	'棚卸入力
	Case G_CON_EXEC_TANA
    	xSql = xSql & "LEFT JOIN G_自動生産F_棚卸 JIDOU "
	    xSql = xSql & "   ON MAIN.企業CD     = JIDOU.企業CD "  
	    xSql = xSql & "  AND MAIN.店舗CD     = JIDOU.店舗CD "  
	    xSql = xSql & "  AND MAIN.部門CD     = JIDOU.部門CD "  
	    xSql = xSql & "  AND MAIN.企業食材CD = JIDOU.企業食材CD "  
	    If vUpdTblKbn <> G_CON_UPDTBL_ZAIKO Then
        	xSql = xSql & "  AND MAIN." & xDateColmnName & " = JIDOU.棚卸日 "
        End If
	End Select
	
	rSqlJoin = xSql
End Sub
%>

<%
Sub csP_MakeSqlWhereJidou(ByVal vExecKbn, ByRef rSqlWhere, ByRef rParameterList)
'************************************************************************
'*  関数名    : Function csP_MakeSqlWhereJidou() 
'*  機能概要  : 自動生産FとのWHERE句を作成する
'*  引数      : vExecKbn         ： 実行区分
'*            : rSqlWhere        ： 自動生産FとのWHERE句
'*            : rParameterList   ： パラメータリスト
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 14.11.12 G_自動生産F_振替への項目追加対応 by 鈴木
'************************************************************************
    Dim xSql

    xSql = ""
    
	Select Case vExecKbn
	'食材廃棄
	Case G_CON_EXEC_SHAI
    	xSql = xSql & "WHERE JIDOU.企業CD     = ? "
	    xSql = xSql & "  AND JIDOU.店舗CD     = ? "
	    xSql = xSql & "  AND JIDOU.部門CD     = ? "
	    xSql = xSql & "  AND JIDOU.廃棄日     = ? "
	    xSql = xSql & "  AND JIDOU.廃棄区分   = ? "
	    xSql = xSql & "  AND JIDOU.ﾒﾆｭｰ区分   = ? "
	    xSql = xSql & "  AND JIDOU.ﾒﾆｭｰCD     = ? "
	    xSql = xSql & "  AND JIDOU.廃棄理由CD = ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)	'-- 廃棄日…Varchar(10)
    	Call rParameterList.AddNumeric(0, 1, 0)	                '-- 廃棄区分…Numeric(1, 0)
    	Call rParameterList.AddNumeric(agintP_MenuKbn, 1, 0)	'-- ﾒﾆｭｰ区分…Numeric(1, 0)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
	    Call rParameterList.AddNumeric(agintP_RiyuCd, 2, 0)	    '-- 廃棄理由CD…Numeric(2, 0)
	'ﾒﾆｭｰ廃棄
	Case G_CON_EXEC_HAIK
    	xSql = xSql & "WHERE JIDOU.企業CD     = ? "
	    xSql = xSql & "  AND JIDOU.店舗CD     = ? "
	    xSql = xSql & "  AND JIDOU.部門CD     = ? "
	    xSql = xSql & "  AND JIDOU.廃棄日     = ? "
	    xSql = xSql & "  AND JIDOU.ﾒﾆｭｰ区分   = ? "
	    xSql = xSql & "  AND JIDOU.ﾒﾆｭｰCD     = ? "
	    xSql = xSql & "  AND JIDOU.廃棄理由CD = ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)	'-- 廃棄日…Varchar(10)
    	Call rParameterList.AddNumeric(agintP_MenuKbn, 1, 0)	'-- ﾒﾆｭｰ区分…Numeric(1, 0)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
	    Call rParameterList.AddNumeric(agintP_RiyuCd, 2, 0)	    '-- 廃棄理由CD…Numeric(2, 0)
	'振替入力
	Case G_CON_EXEC_HURI
	    xSql = xSql & "WHERE JIDOU.企業CD           = ? "
	    xSql = xSql & "  AND JIDOU.振替元店舗CD     = ? "
	    xSql = xSql & "  AND JIDOU.振替元部門CD     = ? "
	    xSql = xSql & "  AND JIDOU.振替先店舗CD     = ? "
	    xSql = xSql & "  AND JIDOU.振替先部門CD     = ? "
	    xSql = xSql & "  AND JIDOU.振替日           = ? "
	    xSql = xSql & "  AND JIDOU.科目CD           = ? "
	    xSql = xSql & "  AND JIDOU.管理番号         = ? "
	    xSql = xSql & "  AND JIDOU.振替伝票番号     = ? "
	    xSql = xSql & "  AND JIDOU.行番号           = ? "
	    xSql = xSql & "  AND JIDOU.枝番号           = ? "
	    xSql = xSql & "  AND JIDOU.半製品企業食材CD = ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)      '-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)      '-- 振替元店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)      '-- 振替元部門CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCdSaki, 4, 0)  '-- 振替先店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCdSaki, 4, 0)  '-- 振替先部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)     '-- 振替日…Varchar(10)
	    Call rParameterList.AddNumeric(agintP_KamokuCd, 4, 0)     '-- 科目CD…Numeric(4, 0)
    	Call rParameterList.AddVarchar(agintP_KanriNo, 10)        '-- 管理番号…Varchar(10)
    	Call rParameterList.AddNumeric(agintP_DenNo, 8, 0)        '-- 振替伝票番号番号…Numeric(4, 0)
    	Call rParameterList.AddNumeric(agintP_GyoNo, 2, 0)        '-- 行番号…Numeric(4, 0)
    	Call rParameterList.AddNumeric(agintP_EdaNo, 2, 0)        '-- 枝番号…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 13)          '-- 半製品企業食材CD…Varchar(13)
	'棚卸入力
	Case G_CON_EXEC_TANA
	    xSql = xSql & "WHERE JIDOU.企業CD           = ? "
	    xSql = xSql & "  AND JIDOU.店舗CD           = ? "
	    xSql = xSql & "  AND JIDOU.部門CD           = ? "
	    xSql = xSql & "  AND JIDOU.棚卸日           = ? "
	    xSql = xSql & "  AND JIDOU.半製品企業食材CD = ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)	    '-- 部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)	        '-- 棚卸日…Varchar(10)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 13)	        '-- 半製品企業食材CD…Varchar(13)
	End Select
	
	rSqlWhere = xSql
End Sub
%>

<%
Function cfP_CreateJidouSeisanF_Param(	ByVal vExecKbn,			ByVal vMenuHanKbn,	ByVal vInOutKbn,	_
                                        ByVal vKigyoSyokuzaiCd, ByVal vSyokuCnt,	ByVal vKaisou,      _
                                        ByVal vJouiCd_1,		ByVal vJouiCd_2)
'************************************************************************
'*  関数名　　: Function cfP_CreateJidouSeisanF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  　　　　　: vKaisou          ： 階層番号
'*  　　　　　: vJouiCd_1        ： 上位半製品CD1
'*  　　　　　: vJouiCd_2        ： 上位半製品CD2
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*          　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList

	Dim xYusenTanka			'0 (マスタ単価優先)  / 1 (在庫単価優先)

	Dim xRecCnt
    Dim xResultCode
	
	Dim xSqlInsertInto
	Dim xSqlInsertSelect

    cfP_CreateJidouSeisanF_Param = False

'	xModuleNm = "cfP_CreateJidouSeisanF_Param(" & P_CON_PG_FILENM & ")"
	xModuleNm = "cfP_CreateJidouSeisanF_Param(" & G_CON_PG_FILENM & ")"
	
	xYusenTanka = 1	'優先単価 在庫優先(固定)

	Set xParameterList = New ParameterList
	   
	' ■ G_自動生産Fに登録
	xSql = ""

	Call csP_MakeSqlInsertIntoJidou(vExecKbn, xSqlInsertInto)	

	xSql = xSql & "INSERT INTO " & xSqlInsertInto

    Call csP_MakeSqlInsertSelectJidou(vExecKbn, vInOutKbn, vKigyoSyokuzaiCd, xSqlInsertSelect, xParameterList)

	xSql = xSql & "SELECT " & xSqlInsertSelect 

	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ", ? "
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
	Else
'		xSql = xSql & ", ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 4) "
		xSql = xSql & ", ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3) "
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
	End If
'	xSql = xSql & ",ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) * CAST(? AS DECIMAL(19,9)), 0)"
'    Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money

	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ",    ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) * CAST(? AS DECIMAL(19,9)), 2) "
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
	Else
		xSql = xSql & ",    ROUND((SUM(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(? AS DECIMAL(19,9))) * ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3), 2) "
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
	End If

	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ",    ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量), 2) "
	Else
		xSql = xSql & ",    ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(? AS DECIMAL(19,9)), 2) "
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
	End If
	If vExecKbn <> G_CON_EXEC_SHAI Then
		If vKigyoSyokuzaiCd = "" Then
			xSql = xSql & ",ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 0)	& " AS DECIMAL(19,9)) * MAIN.食材利用量), 2) "
		Else
			xSql = xSql & ",ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, xYusenTanka, 0)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST(? AS DECIMAL(19,9)), 2) "
            Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
		End If
	End If
	xSql = xSql & ", ? "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	xSql = xSql & "FROM "
	xSql = xSql & "  " & cfGetRecipeTableNm(vMenuHanKbn) & " MAIN "
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & " (SELECT (CASE WHEN ? <=年月 "
	Call xParameterList.AddVarchar(agstrP_TargetYM, 7)	    '-- 処理年月…Varchar(7)
'	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE NULL END) END) as 本部単価"
	xSql = xSql & ",(CASE WHEN ? <=年月 "
	Call xParameterList.AddVarchar(agstrP_TargetYM, 7)	    '-- 処理年月…Varchar(7)
'	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE NULL END) END) as 店舗単価"
	xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	xSql = xSql & " WHERE 部門CD = ?) as WK"
	Call xParameterList.AddNumeric(agintP_BumonCd, 4, 0)    '-- 部門CD…Numeric(4, 0)
	xSql = xSql & "  ON  MAIN.企業CD     = WK.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = WK.店舗CD "
	xSql = xSql & "  AND MAIN.企業食材CD = WK.企業食材CD "  
	xSql = xSql & "LEFT JOIN " &   afGetSyokuzaiSqlSubQuery(agintP_KigyoCd, agintP_TenpoCd, agstrP_TargetDate) & " SYOKUZAI "
'	xSql = xSql & "LEFT JOIN " &   cfGetSqlSyokuzai(agintP_KigyoCd, agintP_TenpoCd, agstrP_TargetDate) & " SYOKUZAI "
	xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "  
	xSql = xSql & "WHERE MAIN.企業CD                                   = ? "
	xSql = xSql & "  AND MAIN.店舗CD                                   = ? "
	xSql = xSql & "  AND MAIN." & cfGetRecipeColmnNm (vMenuHanKbn) & " = ? "
	xSql = xSql & "  AND MAIN.開始日                                  <= ? "
	xSql = xSql & "  AND MAIN.終了日                                  >  ? "
	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(agstrP_KeyCd, 20)	    '-- 企業食材CD/ﾒﾆｭｰCD…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_TargetDate, 10)	'-- 処理日…Varchar(10)
	Call xParameterList.AddVarchar(agstrP_TargetDate, 10)	'-- 処理日…Varchar(10)

	If vKigyoSyokuzaiCd <> "" Then
		xSql = xSql & "  AND MAIN.上位配送部門設定区分 = ? "	' 0(上位に配送設定半製品無し)
		xSql = xSql & "  AND (MAIN.配送部門設定区分    = ? "	' 1(設定有り)
		xSql = xSql & "   OR MAIN.半製品区分           = ? "	' 0(食材)
		xSql = xSql & "   OR MAIN.階層番号             = ?) "	' 4(最下層)
    	Call xParameterList.AddNumeric(0, 1, 0)	                '-- 上位配送部門設定区分…Numeric(1, 0)
    	Call xParameterList.AddNumeric(1, 1, 0)	                '-- 配送部門設定区分…Numeric(1, 0)
    	Call xParameterList.AddNumeric(0, 1, 0)	                '-- 半製品区分…Numeric(1, 0)
    	Call xParameterList.AddNumeric(4, 1, 0)	                '-- 階層番号…Numeric(1, 0)

		' [連動自動生産食材]の階層番号が"1"の場合
		If CInt(vKaisou) = 1 Then
			xSql = xSql & "  AND MAIN.上位半製品CD1 = ? "	        '企業食材CD
			xSql = xSql & "  AND   MAIN.階層番号   >= ? "           '階層番号 >= 2
    	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)	    '-- 企業食材CD…Varchar(13)
    	Call xParameterList.AddNumeric(2, 1, 0)	                    '-- 階層番号…Numeric(1, 0)
		End If
		' [連動自動生産食材]の階層番号が"2"の場合
		If CInt(vKaisou) = 2 Then
			xSql = xSql & "  AND MAIN.上位半製品CD1 = ? "	        '上位半製品CD1
			xSql = xSql & "  AND MAIN.上位半製品CD2 = ? "	        '企業食材CD
			xSql = xSql & "  AND   MAIN.階層番号   >= ? "           '階層番号 >= 3
    	    Call xParameterList.AddVarchar(vJouiCd_1, 13)	        '-- 上位半製品CD1…Varchar(13)
    	    Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)	'-- 企業食材CD…Varchar(13)
    	    Call xParameterList.AddNumeric(3, 1, 0)	                '-- 階層番号…Numeric(1, 0)
		End If
		' [連動自動生産食材]の階層番号が"3"の場合
		If CInt(vKaisou) = 3 Then
			xSql = xSql & "  AND MAIN.上位半製品CD1 = ? "	        '上位半製品CD1
			xSql = xSql & "  AND MAIN.上位半製品CD2 = ? "	        '上位半製品CD2
			xSql = xSql & "  AND MAIN.上位半製品CD3 = ? "	        '企業食材CD
			xSql = xSql & "  AND MAIN.階層番号      = ? "           '階層番号 = 4
    	    Call xParameterList.AddVarchar(vJouiCd_1, 13)	        '-- 上位半製品CD1…Varchar(13)
    	    Call xParameterList.AddVarchar(vJouiCd_2, 13)	        '-- 上位半製品CD2…Varchar(13)
    	    Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)	'-- 企業食材CD…Varchar(13)
    	    Call xParameterList.AddNumeric(4, 1, 0)	                '-- 階層番号…Numeric(1, 0)
		End If
	Else
'    	If vExecKbn <> G_CON_EXEC_SHAI Then
'	    	xSql = xSql & "  AND MAIN.上位配送部門設定区分 = ? "	' 0(上位に配送設定半製品無し)
'		    xSql = xSql & "  AND (MAIN.配送部門設定区分    = ? "	' 1(設定有り)
'		    xSql = xSql & "   OR MAIN.半製品区分           = ? "	' 0(食材)
'		    xSql = xSql & "   OR MAIN.階層番号             = ?) "	' 4(最下層)
'    	    Call xParameterList.AddNumeric(0, 1, 0)	                '-- 上位配送部門設定区分…Numeric(1, 0)
'    	    Call xParameterList.AddNumeric(1, 1, 0)	                '-- 配送部門設定区分…Numeric(1, 0)
'    	    Call xParameterList.AddNumeric(0, 1, 0)	                '-- 半製品区分…Numeric(1, 0)
'    	    Call xParameterList.AddNumeric(4, 1, 0)	                '-- 階層番号…Numeric(1, 0)
'        Else
'            xSql = xSql & "  AND MAIN.出庫対象フラグ = ? "
'    	    Call xParameterList.AddNumeric(1, 1, 0)	                '-- 出庫対象フラグ…Numeric(1, 0)
'        End If
		xSql = xSql & "  AND MAIN.上位配送部門設定区分 = ? "	' 0(上位に配送設定半製品無し)
		xSql = xSql & "  AND (MAIN.配送部門設定区分    = ? "	' 1(設定有り)
		xSql = xSql & "   OR MAIN.半製品区分           = ? "	' 0(食材)
		xSql = xSql & "   OR MAIN.階層番号             = ?) "	' 4(最下層)
    	Call xParameterList.AddNumeric(0, 1, 0)	                '-- 上位配送部門設定区分…Numeric(1, 0)
    	Call xParameterList.AddNumeric(1, 1, 0)	                '-- 配送部門設定区分…Numeric(1, 0)
    	Call xParameterList.AddNumeric(0, 1, 0)	                '-- 半製品区分…Numeric(1, 0)
    	Call xParameterList.AddNumeric(4, 1, 0)	                '-- 階層番号…Numeric(1, 0)
	End If

	xSql = xSql & "GROUP BY "
	xSql = xSql & "  MAIN.企業CD "

	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing
	
	cfP_CreateJidouSeisanF_Param = True

End Function
%>

<%
Function cfP_CreateJidouSeisanFFromZaiko_Param(	ByVal vExecKbn, ByVal vInOutKbn,    ByVal vKigyoSyokuzaiCd,	_
										        ByVal vSyokuCnt)
'************************************************************************
'*  関数名　　: Function cfP_CreateJidouSeisanFFromZaiko_Param() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録(G_在庫Fより)
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*          　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode
	
	Dim xSqlInsertInto
	Dim xSqlInsertSelect

    cfP_CreateJidouSeisanFFromZaiko_Param = False

	xModuleNm = "cfP_CreateJidouSeisanFFromZaiko_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
		
	' ■ G_自動生産Fに登録
	xSql = ""

	Call csP_MakeSqlInsertIntoJidou(vExecKbn, xSqlInsertInto)	

	xSql = xSql & "INSERT INTO " & xSqlInsertInto

    Call csP_MakeSqlInsertSelectJidou(vExecKbn, vInOutKbn, vKigyoSyokuzaiCd, xSqlInsertSelect, xParameterList)

	xSql = xSql & "SELECT " & xSqlInsertSelect 
	
	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ", ? "
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
	Else
'		xSql = xSql & ", ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 4) "
		xSql = xSql & ", ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3) "
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
	End If
	
	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 0) "
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
	Else
'		xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 0) "
		xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3), 0) "
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
	End If
	xSql = xSql & ",     ROUND(WK.店舗単価, 2) "
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", ROUND(WK.本部単価, 2) "
	End If
	xSql = xSql & ", ? "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	xSql = xSql & "FROM "
	xSql = xSql & " (SELECT (CASE WHEN ? <=年月 "
	Call xParameterList.AddVarchar(agstrP_TargetYM, 7)	    '-- 処理年月…Varchar(7)
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	xSql = xSql & ",(CASE WHEN ? <=年月 "
	Call xParameterList.AddVarchar(agstrP_TargetYM, 7)	    '-- 処理年月…Varchar(7)
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	xSql = xSql & " WHERE 部門CD=?) as WK"
	Call xParameterList.AddNumeric(agintP_BumonCd, 4, 0)    '-- 部門CD…Numeric(4, 0)
	xSql = xSql & " WHERE WK.企業CD = ? "
	xSql = xSql & "   AND WK.店舗CD = ? "
	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	If vKigyoSyokuzaiCd <> "" Then
		xSql = xSql & "   AND WK.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)	'-- 企業食材CD…Varchar(13)
	Else
		xSql = xSql & "   AND WK.企業食材CD = ? "
	    Call xParameterList.AddVarchar(agstrP_KeyCd, 20)	    '-- 企業食材CD/ﾒﾆｭｰCD…Varchar(20)
	End If

	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing
	
	cfP_CreateJidouSeisanFFromZaiko_Param = True

End Function
%>

<%
Function cfP_CreateJidouSeisanFZaikoOrMaster_Param(	ByVal vExecKbn,     ByVal vInOutKbn,    ByVal vKigyoSyokuzaiCd, _
                                                    ByVal vSyokuCnt,    ByVal vHaisou)
'************************************************************************
'*  関数名　　: Function cfP_CreateJidouSeisanFZaikoOrMaster_Param() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録(在庫単価 Or マスタ単価より)
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  　　　　　: vHaisou          ： 配送部門設定
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*  更新履歴　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode
	
	Dim xSqlInsertInto
	Dim xSqlInsertSelect

    cfP_CreateJidouSeisanFZaikoOrMaster_Param = False

	xModuleNm = "cfP_CreateJidouSeisanFZaikoOrMaster_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
		
	' ■ G_自動生産Fに登録
	xSql = ""

	Call csP_MakeSqlInsertIntoJidou(vExecKbn, xSqlInsertInto)	

	xSql = xSql & "INSERT INTO " & xSqlInsertInto

    Call csP_MakeSqlInsertSelectJidou(vExecKbn, vInOutKbn, vKigyoSyokuzaiCd, xSqlInsertSelect, xParameterList)

	xSql = xSql & "SELECT " & xSqlInsertSelect 

'	xSql = xSql & ", ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 4) "
	xSql = xSql & ", ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3) "
    Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
    Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
'	xSql = xSql & ", ROUND(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 1)	& " AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 0)"
	xSql = xSql & ", ROUND(CAST("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 1)	& " AS DECIMAL(19,9)) * ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3), 0)"
	xSql = xSql & ",      ROUND("	& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 1)	& ", 2) "
    Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
    Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ",ROUND("		& cfGetSqlJidousesanMasterTanka(agstrP_TargetDate, 1, 0)	& ", 2) "
	End If
	xSql = xSql & ", ? "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	xSql = xSql & "FROM "
	xSql = xSql & "      (SELECT "
	xSql = xSql & "         ? AS 企業CD "
	xSql = xSql & "       , ? AS 店舗CD "
	xSql = xSql & "       , ? AS 企業食材CD "
	xSql = xSql & "       , ? AS 配送部門設定区分 "
	xSql = xSql & "       ) MAIN "
	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)	'-- 企業食材CD…Varchar(13)
    Call xParameterList.AddNumeric(vHaisou, 1, 0)	        '-- 配送部門設定区分…Numeric(1, 0)
	xSql = xSql & "LEFT JOIN " &   afGetSyokuzaiSqlSubQuery(agintP_KigyoCd, agintP_TenpoCd, agstrP_TargetDate) & " SYOKUZAI "
'	xSql = xSql & "LEFT JOIN " &   cfGetSqlSyokuzai(agintP_KigyoCd, agintP_TenpoCd, agstrP_TargetDate) & " SYOKUZAI "
	xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "
	xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "  
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & " (SELECT (CASE WHEN ? <= 年月 "
	Call xParameterList.AddVarchar(agstrP_TargetYM, 7)	    '-- 処理年月…Varchar(7)
'	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE NULL END) END) as 本部単価"
	xSql = xSql & ",(CASE WHEN ? <= 年月 "
	Call xParameterList.AddVarchar(agstrP_TargetYM, 7)	    '-- 処理年月…Varchar(7)
'	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE NULL END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE NULL END) END) as 店舗単価"
	xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	xSql = xSql & " WHERE 部門CD = ?) as WK"
	Call xParameterList.AddNumeric(agintP_BumonCd, 4, 0)    '-- 部門CD…Numeric(4, 0)
	xSql = xSql & "  ON  SYOKUZAI.企業CD     = WK.企業CD "  
	xSql = xSql & "  AND SYOKUZAI.店舗CD     = WK.店舗CD "
	xSql = xSql & "  AND SYOKUZAI.企業食材CD = WK.企業食材CD "  
	xSql = xSql & " WHERE SYOKUZAI.企業CD     = ? "
	xSql = xSql & "   AND SYOKUZAI.店舗CD     = ? "
	xSql = xSql & "   AND SYOKUZAI.企業食材CD = ? "
	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)	'-- 企業食材CD…Varchar(13)

	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_CreateJidouSeisanFZaikoOrMaster_Param = True

End Function
%>

<%
Function cfP_CreateSeisanNyuukoF_Param(ByVal vExecKbn, ByVal vSyokuCd)
'************************************************************************
'*  関数名　　: Function cfP_CreateSeisanNyuukoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xSqlWhere
	
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode

    cfP_CreateSeisanNyuukoF_Param = False

	xModuleNm = "cfP_CreateSeisanNyuukoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	' ■ G_生産入庫Fの登録
	xSql = ""
	xSql = xSql & "INSERT INTO G_生産入庫Ｆ ( "
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", 店舗CD " 
	xSql = xSql & ", 部門CD "
	xSql = xSql & ", 生産日 "
	xSql = xSql & ", 生産区分 "
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 入庫数量 "
	xSql = xSql & ", 入庫金額 "
	xSql = xSql & ", 入庫単価 "
	xSql = xSql & ", 入庫本部単価 "
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & ") " 
	xSql = xSql & "SELECT " 
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", " & cfGetJidouTenpoCdNm(vExecKbn)
	xSql = xSql & ", " & cfGetJidouBumonCdNm(vExecKbn)
	xSql = xSql & ", " & cfGetJidouDateNm(vExecKbn)
	xSql = xSql & ", 0 "	'0(自動)
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 数量 " 
	xSql = xSql & ", 金額 "
	xSql = xSql & ", 単価 "
	xSql = xSql & ", 本部単価 "
	xSql = xSql & ", ? "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
    Call xParameterList.AddNumeric(1, 1, 0)	                '-- 入出庫区分…Numeric(1, 0)
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If

	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_CreateSeisanNyuukoF_Param = True

End Function
%>

<%
Function cfP_CreateSyukkoF_Param(ByVal vExecKbn, ByVal vSyokuCd)
'************************************************************************
'*  関数名　　: Function cfP_CreateSyukkoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vSyokuCd         ： 企業食材CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xSqlWhere
	
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode

    cfP_CreateSyukkoF_Param = False

	xModuleNm = "cfP_CreateSyukkoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	' ■ G_出庫Fの登録
	xSql = ""
	xSql = xSql & "INSERT INTO G_出庫F ( "
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", 店舗CD " 
	xSql = xSql & ", 部門CD "
	xSql = xSql & ", 出庫日 "
	xSql = xSql & ", 出庫区分 "
	xSql = xSql & ", メニューCD "
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 出庫数量 "
	xSql = xSql & ", 出庫金額 "
	xSql = xSql & ", 出庫単価 "
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & ") " 
	xSql = xSql & "SELECT " 
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", " & cfGetJidouTenpoCdNm(vExecKbn)
	xSql = xSql & ", " & cfGetJidouBumonCdNm(vExecKbn)
	xSql = xSql & ", " & cfGetJidouDateNm(vExecKbn)
	xSql = xSql & ", ? "	'2(生産出庫)
	xSql = xSql & ", ? "	'空文字
    Call xParameterList.AddNumeric(2, 1, 0)	    '-- 入出庫区分…Numeric(1, 0)
	Call xParameterList.AddVarchar("", 20)	    '-- メニューCD…Varchar(20)
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 数量 " 
	xSql = xSql & ", 金額 "
	xSql = xSql & ", 単価 "
	xSql = xSql & ", ? "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
    Call xParameterList.AddNumeric(2, 1, 0)	                '-- 入出庫区分…Numeric(1, 0)
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If

	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_CreateSyukkoF_Param = True

End Function
%>

<%
Function cfP_CreateZaikoF_Param(ByVal vExecKbn, ByVal vSyokuCd, ByVal vInOutKbn)
'************************************************************************
'*  関数名　　: Function cfP_CreateZaikoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vSyokuCd         ： 企業食材CD
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫 / 2:出庫)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xSqlWhere
	
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode
	Dim xTargetMonth		'当月 / 翌月

    cfP_CreateZaikoF_Param = False

	xModuleNm = "cfP_CreateZaikoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	' G_在庫Fの登録時に使用する対象月
	If agintP_MonthFlg = 0 Then
		xTargetMonth = "当月"
	Else
		xTargetMonth = "翌月"
	End If

	' ■ G_在庫Fの登録
	xSql = ""
	xSql = xSql & "INSERT INTO G_在庫F ( "
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", 店舗CD " 
	xSql = xSql & ", 部門CD "
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 年月 "
	xSql = xSql & ", 現在庫数 "
	xSql = xSql & ", 現在庫金額 "
	xSql = xSql & ", 現移動平均単価 "
	If CInt(vInOutKbn) = G_CON_INOUT_NYUK Then
		xSql = xSql & ", " & xTargetMonth & "末最終仕入日 "
	End If
	xSql = xSql & ", 当月末最終仕入単価 "
	xSql = xSql & ", 当月末本部最終仕入単価 "
	xSql = xSql & ", 翌月末最終仕入単価 "
	xSql = xSql & ", 翌月末本部最終仕入単価 "
	If CInt(vInOutKbn) = G_CON_INOUT_NYUK Then
		xSql = xSql & ", " & xTargetMonth & "生産入庫数 "
		xSql = xSql & ", " & xTargetMonth & "生産入庫金額 "
	Else
		xSql = xSql & ", " & xTargetMonth & "生産出庫数 "
		xSql = xSql & ", " & xTargetMonth & "生産出庫金額 "
	End If
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & ") " 
	xSql = xSql & "SELECT " 
	xSql = xSql & "  企業CD " 
	xSql = xSql & ", " & cfGetJidouTenpoCdNm(vExecKbn)
	xSql = xSql & ", " & cfGetJidouBumonCdNm(vExecKbn)
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(agstrP_ZaikoYM, 7)      '-- 在庫年月 …Varchar(7)
	xSql = xSql & ", 数量 " 
	If CInt(vInOutKbn) = G_CON_INOUT_SYUK Then
		xSql = xSql & " * -1 "
	End If
	xSql = xSql & ", 金額 "
	If CInt(vInOutKbn) = G_CON_INOUT_SYUK Then
		xSql = xSql & " * -1 "
	End If
	xSql = xSql & ", 単価 "
	If CInt(vInOutKbn) = G_CON_INOUT_NYUK Then
		xSql = xSql & ", " & cfGetJidouDateNm(vExecKbn)
	End If
	xSql = xSql & ", 単価 "
	xSql = xSql & ", 本部単価 "
	xSql = xSql & ", 単価 "
	xSql = xSql & ", 本部単価 "
	xSql = xSql & ", 数量 " 
	xSql = xSql & ", 金額 "
	xSql = xSql & ", ? "
	xSql = xSql & ", ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
    Call xParameterList.AddNumeric(vInOutKbn, 1, 0)	                '-- 入出庫区分…Numeric(1, 0)
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If

	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_CreateZaikoF_Param = True

End Function
%>

<%
Function cfP_UpdateJidouSeisanF_Param(ByVal vExecKbn, ByVal vInOutKbn, ByVal vSyokuCd, ByVal vSyokuCnt)
'************************************************************************
'*  関数名　　: Function cfP_UpdateJidouSeisanF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの更新
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn    	 ： 入出庫区分
'*  　　　　　: vSyokuCd         ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*  更新履歴　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xSqlWhere
	
	Dim xParameterList
	
	Dim xRecCnt
    Dim xResultCode

    cfP_UpdateJidouSeisanF_Param = False

	xModuleNm = "cfP_UpdateJidouSeisanF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
		

	' ■ G_自動生産Fを更新
	xSql = ""
	xSql = xSql & "UPDATE JIDOU "
	xSql = xSql & "SET "
	If CInt(vExecKbn) <> G_CON_EXEC_SHAI Then
'		xSql = xSql & "  JIDOU.数量     = CAST(JIDOU.数量 AS DECIMAL(19,9)) + ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 4) "
		xSql = xSql & "  JIDOU.数量     = CAST(JIDOU.数量 AS DECIMAL(19,9)) + ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3) "
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
'		xSql = xSql & ", JIDOU.金額     = CAST(JIDOU.金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.単価 AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 0) "
		xSql = xSql & ", JIDOU.金額     = CAST(JIDOU.金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.単価 AS DECIMAL(19,9)) * ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3), 0) "
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
	Else
'		xSql = xSql & "  JIDOU.廃棄数量     = CAST(JIDOU.廃棄数量 AS DECIMAL(19,9)) + ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 4) "
		xSql = xSql & "  JIDOU.廃棄数量     = CAST(JIDOU.廃棄数量 AS DECIMAL(19,9)) + ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3) "
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
'		xSql = xSql & ", JIDOU.廃棄金額     = CAST(JIDOU.廃棄金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.廃棄単価 AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 0) "
		xSql = xSql & ", JIDOU.廃棄金額     = CAST(JIDOU.廃棄金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.廃棄単価 AS DECIMAL(19,9)) * ROUND(CAST(? AS DECIMAL(19,9)) * CAST(? AS DECIMAL(19,9)), 3), 0) "
        Call xParameterList.AddVarchar(vSyokuCnt, 20)	    '-- 食材使用量…Money
        Call xParameterList.AddVarchar(agstrP_SyoriSu, 20)	'-- 数量…Money
	End If
	xSql = xSql & ", ﾕｰｻﾞID   = ? "
	xSql = xSql & ", 更新日付 = ? "
	Call xParameterList.AddVarchar(Session("LogonID"), 20)	'-- SESSIONID…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_UpdDate, 19)      '-- 作成日時 …Varchar(19)
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    If vInOutKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
   	    Call xParameterList.AddNumeric(vInOutKbn, 1, 0)	        '-- 入出庫区分…Numeric(1, 0)
    End If
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If
    
	'SQL実行		 
    xResultCode = cfExecuteSql_CPT(xSql, xParameterList, xRecCnt, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
		Set xParameterList = Nothing  
		Exit Function
    End If

  	Set xParameterList = Nothing

	cfP_UpdateJidouSeisanF_Param = True

End Function
%>

<%
Sub csP_MakeSqlInsertIntoJidou(ByVal vExecKbn, ByRef rSqlInsertInto)
'************************************************************************
'*  関数名    : Function csP_MakeSqlInsertIntoJidou() 
'*  機能概要  : 自動生産FへのINSERT SELECT句(INSERT部)を作成する
'*  引数      : vExecKbn         ： 実行区分
'*            : rSqlInsertInto   ： 自動生産FへのINSERT INTO句
'*  戻り値    : なし
'*  備考      :
'*  更新履歴  : 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 14.11.12 G_自動生産F_振替への項目追加対応 by 鈴木
'************************************************************************
    Dim xSql
    Dim xDateColmnName

    xSql = ""

	Select Case CInt(vExecKbn)
	Case G_CON_EXEC_SHAI
	    xSql = xSql & "  G_食材廃棄F ( "
	    xSql = xSql & "  企業CD "
	    xSql = xSql & ", 店舗CD " 
	    xSql = xSql & ", 部門CD "
	    xSql = xSql & ", 廃棄日 "
	    xSql = xSql & ", 廃棄区分 "
	    xSql = xSql & ", ﾒﾆｭｰ区分 "
	    xSql = xSql & ", ﾒﾆｭｰCD "
	    xSql = xSql & ", 企業食材CD "
	    xSql = xSql & ", 廃棄理由CD "
		xSql = xSql & ", 廃棄数量 "
		xSql = xSql & ", 廃棄金額 "
		xSql = xSql & ", 廃棄単価 "
    	xSql = xSql & ", ﾕｰｻﾞID "
	    xSql = xSql & ", 更新日付 "
	    xSql = xSql & ") " 
	Case G_CON_EXEC_HAIK
	    xSql = xSql & "  G_自動生産F_廃棄 ( "
	    xSql = xSql & "  企業CD "
    	xSql = xSql & ", 店舗CD " 
    	xSql = xSql & ", 部門CD "
    	xSql = xSql & ", 廃棄日 "
	    xSql = xSql & ", ﾒﾆｭｰ区分 "
    	xSql = xSql & ", ﾒﾆｭｰCD "
		xSql = xSql & ", 入出庫区分 "
	    xSql = xSql & ", 企業食材CD "
	    xSql = xSql & ", 廃棄理由CD "
		xSql = xSql & ", 数量 "
		xSql = xSql & ", 金額 "
		xSql = xSql & ", 単価 "
		xSql = xSql & ", 本部単価 "
    	xSql = xSql & ", ﾕｰｻﾞID "
	    xSql = xSql & ", 更新日付 "
	    xSql = xSql & ") " 
	Case G_CON_EXEC_HURI
	    xSql = xSql & "  G_自動生産F_振替 ( "
	    xSql = xSql & "  企業CD "
	    xSql = xSql & ", 振替元店舗CD " 
	    xSql = xSql & ", 振替元部門CD "
	    xSql = xSql & ", 振替先店舗CD "
	    xSql = xSql & ", 振替先部門CD "
	    xSql = xSql & ", 振替日 "
	    xSql = xSql & ", 科目CD "
	    xSql = xSql & ", 管理番号 "
	    xSql = xSql & ", 振替伝票番号 "
	    xSql = xSql & ", 行番号 "
	    xSql = xSql & ", 枝番号 "
	    xSql = xSql & ", 半製品企業食材CD "
		xSql = xSql & ", 入出庫区分 "
	    xSql = xSql & ", 企業食材CD "
		xSql = xSql & ", 数量 "
		xSql = xSql & ", 金額 "
		xSql = xSql & ", 単価 "
		xSql = xSql & ", 本部単価 "
    	xSql = xSql & ", ﾕｰｻﾞID "
	    xSql = xSql & ", 更新日付 "
	    xSql = xSql & ") " 
	Case G_CON_EXEC_TANA
	    xSql = xSql & "  G_自動生産F_棚卸 ( "
	    xSql = xSql & "  企業CD "
		xSql = xSql & ", 店舗CD " 
		xSql = xSql & ", 部門CD "
		xSql = xSql & ", 棚卸日 "
		xSql = xSql & ", 半製品企業食材CD "
		xSql = xSql & ", 入出庫区分 "
	    xSql = xSql & ", 企業食材CD "
		xSql = xSql & ", 数量 "
		xSql = xSql & ", 金額 "
		xSql = xSql & ", 単価 "
		xSql = xSql & ", 本部単価 "
    	xSql = xSql & ", ﾕｰｻﾞID "
	    xSql = xSql & ", 更新日付 "
	    xSql = xSql & ") " 
	End Select
	
	rSqlInsertInto = xSql
End Sub
%>


<%
Sub csP_MakeSqlInsertSelectJidou(   ByVal vExecKbn,         ByVal vInOutKbn, ByVal vSyokuCd,   _
                                    ByRef rSqlInsertSelect, ByRef rParameterList)
'************************************************************************
'*  関数名　　: Function csP_MakeSqlInsertIntoJidou() 
'*  版数　　　: 001
'*  機能概要　: 自動生産FへのINSERT SELECT句(SELECT部)を作成する
'*  引数　　　: vExecKbn         ： 実行区分
'*            : rSqlInsertSelect ： 入出庫区分
'*            : vSyokuCd         ： 企業食材CD
'*            : rSqlInsertSelect ： 自動生産FへのINSERT SELECT句
'*            : rParameterList   ： パラメータリスト
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'************************************************************************
    Dim xSql
    Dim xDateColmnName

    xSql = ""

	Select Case CInt(vExecKbn)
	Case G_CON_EXEC_SHAI
	    xSql = xSql & "  ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)	'-- 廃棄日…Varchar(10)
    	Call rParameterList.AddNumeric(0, 1, 0)	                '-- 廃棄区分…Numeric(1, 0)
    	Call rParameterList.AddNumeric(agintP_MenuKbn, 1, 0)	'-- ﾒﾆｭｰ区分…Numeric(1, 0)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
	    If vSyokuCd <> "" Then
	        Call rParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
        Else
	        Call rParameterList.AddVarchar(agstrP_KeyCd, 13)	'-- 企業食材CD…Varchar(13)        
	    End If
	    Call rParameterList.AddNumeric(agintP_RiyuCd, 2, 0)	    '-- 廃棄理由CD…Numeric(2, 0)
	Case G_CON_EXEC_HAIK
	    xSql = xSql & "  ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)	'-- 廃棄日…Varchar(10)
    	Call rParameterList.AddNumeric(agintP_MenuKbn, 1, 0)	'-- ﾒﾆｭｰ区分…Numeric(1, 0)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 20)	    '-- ﾒﾆｭｰCD…Varchar(20)
    	Call rParameterList.AddNumeric(vInOutKbn, 1, 0)	        '-- 入出庫区分…Numeric(1, 0)
	    If vSyokuCd <> "" Then
	        Call rParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
        Else
	        Call rParameterList.AddVarchar(agstrP_KeyCd, 13)	'-- 企業食材CD…Varchar(13)        
	    End If
	    Call rParameterList.AddNumeric(agintP_RiyuCd, 2, 0)	    '-- 廃棄理由CD…Numeric(2, 0)
	Case G_CON_EXEC_HURI
	    xSql = xSql & "  ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 振替元店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)	    '-- 振替元部門CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCdSaki, 4, 0)	'-- 振替先店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCdSaki, 4, 0)	'-- 振替先部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)	    '-- 振替日…Varchar(10)
	    Call rParameterList.AddNumeric(agintP_KamokuCd, 4, 0)	    '-- 科目CD…Numeric(4, 0)
    	Call rParameterList.AddVarchar(agintP_KanriNo, 10)	        '-- 管理番号…Varchar(10)
    	Call rParameterList.AddNumeric(agintP_DenNo, 8, 0)          '-- 伝票番号…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_GyoNo, 2, 0)          '-- 行番号…Numeric(2, 0)
	    Call rParameterList.AddNumeric(agintP_EdaNo, 2, 0)          '-- 枝番号…Numeric(2, 0)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 13)	        '-- 半製品企業食材CD…Varchar(13)
    	Call rParameterList.AddNumeric(vInOutKbn, 1, 0)	            '-- 入出庫区分…Numeric(1, 0)
	    If vSyokuCd <> "" Then
	        Call rParameterList.AddVarchar(vSyokuCd, 13)	        '-- 企業食材CD…Varchar(13)
        Else
	        Call rParameterList.AddVarchar(agstrP_KeyCd, 13)	    '-- 企業食材CD…Varchar(13)        
	    End If
	Case G_CON_EXEC_TANA
	    xSql = xSql & "  ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    xSql = xSql & ", ? "
	    Call rParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	    Call rParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
	    Call rParameterList.AddNumeric(agintP_BumonCd, 4, 0)	    '-- 部門CD…Numeric(4, 0)
	    Call rParameterList.AddVarchar(agstrP_TargetDate, 10)	    '-- 棚卸日…Varchar(10)
	    Call rParameterList.AddVarchar(agstrP_KeyCd, 13)	        '-- 半製品企業食材CD…Varchar(13)
    	Call rParameterList.AddNumeric(vInOutKbn, 1, 0)	            '-- 入出庫区分…Numeric(1, 0)
	    If vSyokuCd <> "" Then
	        Call rParameterList.AddVarchar(vSyokuCd, 13)	        '-- 企業食材CD…Varchar(13)
        Else
	        Call rParameterList.AddVarchar(agstrP_KeyCd, 13)	    '-- 企業食材CD…Varchar(13)        
	    End If
	End Select
	
	rSqlInsertSelect = xSql
End Sub
%>


<%
Function cfP_GetTmpRecipe_Param(ByVal vMenuHanKbn,  ByVal vJidouInOutKbn, ByRef rCnt,   _
                				ByRef rData)
'************************************************************************
'*  関数名　　: Function cfP_GetTmpRecipe_Param() 
'*  版数　　　: 001
'*  機能概要　: TMP_レシピ展開_メニュー・TMP_レシピ展開_半製品の取得
'*  引数　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  　　　　　: vJidouInOutKbn   ： (自動)入出庫区分(1:自動生産入庫/2:自動生産出庫/3:出庫/4:自動生産入庫+出庫)
'*  　　　　　: rCnt             ： データ件数
'*  　　　　　: rData            ： データ(配列)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    
    cfP_GetTmpRecipe_Param = False

	xModuleNm = "cfP_GetTmpRecipe_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	xSql = xSql & "SELECT "
	xSql = xSql & "  企業食材CD "
	xSql = xSql & ", 半製品区分 "
	xSql = xSql & ", ロス管理区分 "
	xSql = xSql & ", 配送部門設定区分 "
	xSql = xSql & ", SUM(食材利用量) "
	xSql = xSql & ", 階層番号 "
	xSql = xSql & ", 上位半製品CD1 "
	xSql = xSql & ", 上位半製品CD2 "
	xSql = xSql & "FROM "
	xSql = xSql & "  " & cfGetRecipeTableNm(vMenuHanKbn) & " "
	xSql = xSql & "WHERE 企業CD                                  = ? "
	xSql = xSql & "  AND 店舗CD                                  = ? "
	xSql = xSql & "  AND " & cfGetRecipeColmnNm(vMenuHanKbn) & " = ? "
	xSql = xSql & "  AND 開始日                                 <= ? "
	xSql = xSql & "  AND 終了日                                 >  ? "
	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(agstrP_KeyCd, 20)	        '-- ﾒﾆｭｰCD/企業食材CD…Varchar(20)
	Call xParameterList.AddVarchar(agstrP_TargetDate, 10)	        '-- 処理日…Varchar(10)
	Call xParameterList.AddVarchar(agstrP_TargetDate, 10)	        '-- 処理日…Varchar(10)

	Select Case CInt(vJidouInOutKbn)
	Case G_CON_INOUT_NYUK
		xSql = xSql & "  AND 自動生産入庫対象ﾌﾗｸﾞ                = ? "
    	Call xParameterList.AddNumeric(1, 1, 0)                 '-- 自動生産入庫対象ﾌﾗｸﾞ…Numeric(1, 0)
	Case G_CON_INOUT_SYUK
		xSql = xSql & "  AND 自動生産出庫対象ﾌﾗｸﾞ                = ? "
    	Call xParameterList.AddNumeric(1, 1, 0)                 '-- 自動生産出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
	Case G_CON_SYUKO
		xSql = xSql & "  AND 出庫対象ﾌﾗｸﾞ                        = ? "
    	Call xParameterList.AddNumeric(1, 1, 0)                 '-- 出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
	Case G_CON_SYUKO_SYUK
		xSql = xSql & "  AND (自動生産出庫対象ﾌﾗｸﾞ               = ? "
		xSql = xSql & "   OR  出庫対象ﾌﾗｸﾞ                       = ?) "	
    	Call xParameterList.AddNumeric(1, 1, 0)                 '-- 自動生産出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
    	Call xParameterList.AddNumeric(1, 1, 0)                 '-- 出庫対象ﾌﾗｸﾞ…Numeric(1, 0)
	End Select
	xSql = xSql & "GROUP BY "
	xSql = xSql & "  企業食材CD "
	xSql = xSql & ", 半製品区分 "
	xSql = xSql & ", ロス管理区分 "
	xSql = xSql & ", 配送部門設定区分 "
	xSql = xSql & ", 階層番号 "
	xSql = xSql & ", 上位半製品CD1 "
	xSql = xSql & ", 上位半製品CD2 "

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rCnt, rData, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select

  	Set xParameterList = Nothing

	cfP_GetTmpRecipe_Param = True

End Function
%>

<%
Function cfP_ChkJidouSeisanF_Param(ByVal vExecKbn, ByVal vInOutKbn, ByVal vSyokuCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfP_ChkJidouSeisanF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの存在チェック
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn	     ： 入出庫区分
'*  　　　　　: vSyokuCd	     ： 企業食材CD
'*  　　　　　: rData            ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xSqlWhere
	
	Dim xParameterList
    Dim xResultCode
    
    cfP_ChkJidouSeisanF_Param = False

	xModuleNm = "cfP_ChkJidouSeisanF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT JIDOU.企業CD "
	xSql = xSql & "FROM "	& cfGetJidouTableNm(vExecKbn) & " JIDOU "

    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    If vInOutKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
   	    Call xParameterList.AddNumeric(vInOutKbn, 1, 0)	        '-- 入出庫区分…Numeric(1, 0)
    End If
    
    If vSyokuCd <> "" Then
        xSql = xSql & " AND JIDOU.企業食材CD = ? "
   	    Call xParameterList.AddVarchar(vSyokuCd, 13)	    '-- 企業食材CD…Varchar(13)
    End If

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rData, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select

  	Set xParameterList = Nothing

	cfP_ChkJidouSeisanF_Param = True

End Function
%>

<%
Function cfP_ChkSeisanNyuukoF_Param(ByVal vKigyoSyokuzaiCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfP_ChkSeisanNyuukoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの存在チェック
'*  引数　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    
    cfP_ChkSeisanNyuukoF_Param = False

	xModuleNm = "cfP_ChkSeisanNyuukoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_生産入庫F "
	xSql = xSql & "WHERE 企業CD     = ? "
	xSql = xSql & "  AND 店舗CD     = ? "
	xSql = xSql & "  AND 部門CD     = ? "
	xSql = xSql & "  AND 生産日     = ? "
	xSql = xSql & "  AND 企業食材CD = ? "	' 企業食材CD
	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(agintP_BumonCd, 4, 0)	    '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(agstrP_TargetDate, 10)	    '-- 処理日…Varchar(10)
	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)        '-- 企業食材CD…Varchar(13)
	
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rData, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select


  	Set xParameterList = Nothing

	cfP_ChkSeisanNyuukoF_Param = True

End Function
%>

<%
Function cfP_ChkSyukkooF_Param(ByVal vKigyoSyokuzaiCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfP_ChkSyukkooF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの存在チェック
'*  引数　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*          　: 2014/01/07 Rev 14.01.7 存在チェック条件の不具合修正 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    
    cfP_ChkSyukkooF_Param = False

	xModuleNm = "cfP_ChkSyukkooF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_出庫F "
	xSql = xSql & "WHERE 企業CD     = ? "
	xSql = xSql & "  AND 店舗CD     = ? "
	xSql = xSql & "  AND 部門CD     = ? "
	xSql = xSql & "  AND 出庫日     = ? "
	xSql = xSql & "  AND 出庫区分   = ? "	' 2(生産出庫)
	xSql = xSql & "  AND 企業食材CD = ? "	' 企業食材CD
	' Add -S- Rev 14.01.7
	xSql = xSql & "  AND ﾒﾆｭｰCD     = '' "  ' 空文字
	' Add -E- Rev 14.01.7

	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(agintP_BumonCd, 4, 0)	    '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(agstrP_TargetDate, 10)	        '-- 処理日…Varchar(10)
	Call xParameterList.AddNumeric(2, 1, 0)	                    '-- 出庫区分…Numeric(1, 0)
	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)        '-- 企業食材CD…Varchar(13)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rData, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select

  	Set xParameterList = Nothing

	cfP_ChkSyukkooF_Param = True

End Function
%>

<%
Function cfP_ChkZaikoF_Param(ByVal vKigyoSyokuzaiCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfP_ChkZaikoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの存在チェック
'*  引数　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    
    cfP_ChkZaikoF_Param = False

	xModuleNm = "cfP_ChkZaikoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_在庫F "
	xSql = xSql & "WHERE 企業CD     = ? "
	xSql = xSql & "  AND 店舗CD     = ? "
	xSql = xSql & "  AND 部門CD     = ? "
	xSql = xSql & "  AND 企業食材CD = ? "	' 企業食材CD
	Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(agintP_BumonCd, 4, 0)	    '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)        '-- 企業食材CD…Varchar(13)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rData, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select

  	Set xParameterList = Nothing

	cfP_ChkZaikoF_Param = True

End Function
%>

<%
Function cfP_SelectJidouSeisanF_Param(ByVal vExecKbn, ByVal vInOutKbn, ByVal vHaikiKbn, ByRef rData, ByRef rCnt)
'************************************************************************
'*  関数名　　: Function cfP_SelectJidouSeisanF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn	     ： 入出庫区分
'*  　　　　　: vHaikiKbn	     ： 廃棄区分
'*  　　　　　: rData            ： 企業食材CD
'*  　　　　　: rCnt             ： 企業食材CD件数
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xSqlWhere
	
	Dim xParameterList
    Dim xResultCode
    
    cfP_SelectJidouSeisanF_Param = False

	xModuleNm = "cfP_SelectJidouSeisanF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT JIDOU.企業食材CD "
	xSql = xSql & "FROM "	& cfGetJidouTableNm(vExecKbn) & " JIDOU "
    ' G_自動生産FとWHERE句作成
    Call csP_MakeSqlWhereJidou(vExecKbn, xSqlWhere, xParameterList)

    xSql = xSql & xSqlWhere
    
    ' その他条件
    If vInOutKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.入出庫区分 = ? "
   	    Call xParameterList.AddNumeric(vInOutKbn, 1, 0)	        '-- 入出庫区分…Numeric(1, 0)
    End If

    If vHaikiKbn <> 9 Then
        xSql = xSql & "     AND JIDOU.廃棄区分 = ? "
   	    Call xParameterList.AddNumeric(vHaikiKbn, 1, 0)	        '-- 廃棄区分…Numeric(1, 0)
    End If

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, rCnt, rData, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select


  	Set xParameterList = Nothing

	cfP_SelectJidouSeisanF_Param = True

End Function
%>

<%
Function cfP_ChkTankaSetZaikoF_Param(ByVal vSyokuCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfP_ChkTankaSetZaikoF_Param() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの存在チェック(最終仕入単価設定済)
'*  引数　　　: vSyokuCd                 ： 企業食材CD
'*      　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode
    
    cfP_ChkTankaSetZaikoF_Param = False

	xModuleNm = "cfP_ChkTankaSetZaikoF_Param(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_在庫F "
	xSql = xSql & "WHERE 企業CD     = ? "
	xSql = xSql & "  AND 店舗CD     = ? "
	xSql = xSql & "  AND 部門CD     = ? "
	xSql = xSql & "  AND 企業食材CD = ? "
	xSql = xSql & "  AND (CASE WHEN ? <=年月"
	xSql = xSql & "       THEN ISNULL(当月末最終仕入日, '') ELSE ISNULL(翌月末最終仕入日, '') END) <> '' "
    Call xParameterList.AddNumeric(agintP_KigyoCd, 8, 0)	    '-- 企業CD…Numeric(8, 0)
    Call xParameterList.AddNumeric(agintP_TenpoCd, 4, 0)	    '-- 店舗CD…Numeric(4, 0)
    Call xParameterList.AddNumeric(agintP_BumonCd, 4, 0)	    '-- 部門CD…Numeric(4, 0)
    Call xParameterList.AddVarchar(vSyokuCd, 13)	            '-- 企業食材CD…Varchar(13)
'    Call xParameterList.AddVarchar(agstrP_TargetDate, 10)	    '-- 棚卸日…Varchar(10)
    Call xParameterList.AddVarchar(agstrP_TargetYM, 10)	        '-- 処理年月…Varchar(7)

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rData, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rData = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select

  	Set xParameterList = Nothing

	cfP_ChkTankaSetZaikoF_Param = True

End Function
%>

<%
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
'　共通モジュール
'◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
%>

<%
Function cfGetLastTanaDay(  ByVal vKigyoCd, ByVal vTenpoCd,     ByVal vBumonCd, _
                            ByVal vSyokuCd, ByRef rLastTanaDay, ByVal vblnLogFlg)
'************************************************************************
'*  関数名　　: Function cfGetLastTanaDay() 
'*  版数　　　: 001
'*  機能概要　: 最新棚卸日の取得
'*  引数　　　: vKigyoCd           :  企業CD
'*      　　　: vTenpoCd           :  店舗CD
'*      　　　: vBumonCd           :  部門CD
'*      　　　: vSyokuCd           :  企業食材CD
'*      　　　: rLastTanaDay       :  最新棚卸日
'*      　　　: vblnLogFlg         :  ログ出力フラグ
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode

    cfGetLastTanaDay = False

	xModuleNm = "cfGetLastTanaDay(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList

    ' G_棚卸Fより最新棚卸日を取得
 	xSql = ""
    xSql = xSql & "SELECT ISNULL(MAX(年月日),'0000/00/00') "
    xSql = xSql & "  FROM G_棚卸F "
    xSql = xSql & "WHERE 企業CD     = ? "
    xSql = xSql & "  AND 店舗CD     = ? "
    xSql = xSql & "  AND 部門CD     = ? "
    xSql = xSql & "  AND 企業食材CD = ? "
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vSyokuCd, 13)	'-- 企業食材CD…Varchar(13)
	
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rLastTanaDay, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select

  	Set xParameterList = Nothing

    '正常終了
    cfGetLastTanaDay = True	
	
End Function
%>

<%
Function cfGetMonthLastTanaDay( ByVal vKigyoCd,             ByVal vTenpoCd,     ByVal vBumonCd, _
                                ByVal vSyokuCd,             ByVal vMonthDateF,  ByVal vMonthDateT,  _
                                ByRef rMonthLastTanaDay,    ByVal vblnLogFlg)
'************************************************************************
'*  関数名　　: Function cfGetMonthLastTanaDay() 
'*  版数　　　: 001
'*  機能概要　: 対象月最新棚卸日の取得
'*  引数　　　: vKigyoCd           :  企業CD
'*      　　　: vTenpoCd           :  店舗CD
'*      　　　: vBumonCd           :  部門CD
'*      　　　: vSyokuCd           :  企業食材CD
'*      　　　: vMonthDateF        :  対象月度開始日
'*      　　　: vMonthDateT        :  対象月度終了日
'*      　　　: rMonthLastTanaDay  :  対象月最新棚卸日
'*      　　　: vblnLogFlg         :  ログ出力フラグ
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/10/07 Rev 13.10.7 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xModuleNm
	
	Dim xSql
	Dim xParameterList
    Dim xResultCode

    cfGetMonthLastTanaDay = False

'	xModuleNm = "cfGetMonthLastTanaDay(" & P_CON_PG_FILENM & ")"
	xModuleNm = "cfGetMonthLastTanaDay(" & G_CON_PG_FILENM & ")"

	Set xParameterList = New ParameterList
	
    ' G_棚卸Fより対象月最新棚卸日を取得
 	xSql = ""
    xSql = xSql & "SELECT ISNULL(MAX(年月日),'0000/00/00') "
    xSql = xSql & "  FROM G_棚卸F "
    xSql = xSql & "WHERE 企業CD     = ? "
    xSql = xSql & "  AND 店舗CD     = ? "
    xSql = xSql & "  AND 部門CD     = ? "
    xSql = xSql & "  AND 企業食材CD = ? "
    xSql = xSql & "  AND 年月日 BETWEEN ? AND ? "
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)	'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)	'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vBumonCd, 4, 0)	'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vSyokuCd, 13)	'-- 企業食材CD…Varchar(13)
	Call xParameterList.AddVarchar(vMonthDateF, 10) '-- 年月日From…Varchar(10)
	Call xParameterList.AddVarchar(vMonthDateT, 10)	'-- 年月日To…Varchar(10)
	
    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rMonthLastTanaDay, xModuleNm, SESSION("PROCID"), agblnP_LogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
      	Set xParameterList = Nothing
        Exit Function
    End Select

  	Set xParameterList = Nothing

    '正常終了
    cfGetMonthLastTanaDay = True	
	
End Function
%>

