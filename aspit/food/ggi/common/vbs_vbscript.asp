<!-- vbs_vbscript.asp -->
<%
'************************************************************************
'*  モジュール名	: vbScript汎用関数
'*  機能概要		: 在庫処理共通
'*  備考			: 
'*  更新履歴		: Rev 13.6.19 新規作成 by 福岡
'*                　: Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'*                　: Rev 14.01.7 G_出庫F存在チェック条件の不具合修正 by 福岡
'************************************************************************
%>

<%
'**************************************************************
'共通定数定義
'**************************************************************
'■■■ 実行区分 ■■■
Const G_CON_EXEC_HURI =  1	'振替
Const G_CON_EXEC_HAIK =  2	'廃棄
Const G_CON_EXEC_TANA =  3	'棚卸

Const G_CON_EXEC_NYUK = 11	'G_生産入庫F
Const G_CON_EXEC_SYUK = 12	'G_出庫F

Const G_CON_EXEC_SHAI = 21	'G_食材廃棄F

'■■■ レシピ展開区分 ■■■
Const G_CON_RECIPE_HANS = 1	'半製品
Const G_CON_RECIPE_MENU = 2	'メニュー

'■■■ 半製品区分 ■■■
Const G_CON_HAN_SYOK = 0	'食材
Const G_CON_HAN_HANS = 1	'半製品

'■■■ 入出庫区分 ■■■
Const G_CON_INOUT_NYUK =  1	'入庫 or 自動生産入庫対象
Const G_CON_INOUT_SYUK =  2	'出庫 or 自動生産出庫対象

Const G_CON_SYUKO      =  3 '        出庫対象
Const G_CON_SYUKO_SYUK =  4 '        自動生産出庫対象+出庫対象

'■■■ レシピ展開データ ■■■
Const G_CON_RECDATA_SYKZCD = 0	'企業食材CD
Const G_CON_RECDATA_HANKBN = 1	'半製品区分
Const G_CON_RECDATA_LOSKBN = 2	'ロス管理区分
Const G_CON_RECDATA_HAISOU = 3	'配送部門設定区分
Const G_CON_RECDATA_SYKCNT = 4	'SUM(食材利用量)
Const G_CON_RECDATA_KAISOU = 5	'階層番号
Const G_CON_RECDATA_JOUI_1 = 6	'上位半製品CD1
Const G_CON_RECDATA_JOUI_2 = 7	'上位半製品CD2

%>

<%
Function cfGetSqlMasterTanka(ByVal vHuriKbn, ByVal vTenpoKbn, ByVal vTankaKbn, ByVal vHurikaebi)
'************************************************************************
'*  関数名　　: Function cfGetSqlMasterTanka() 
'*  版数　　　: 001
'*  機能概要　: マスタ単価取得取得
'*  引数　　　: vHuriKbn   ： 0 (本部振替)    / 1 (店舗振替)
'*  　　　　　: vTenpoKbn  ： 0 (本部)        / 1 (店舗)
'*  　　　　　: vTankaKbn  ： 0 (マスタ単価)  / 1 (振替単価)
'*  　　　　　: vHurikaebi ： 振替日
'*  戻り値　　: マスタ単価取得取得SQL (SELECT部)
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xHonbuTenpo			'"本部"/"店舗"
	
	If CInt(vTenpoKbn) = 0 Then
		xHonbuTenpo = "本部"
	Else
		xHonbuTenpo = "店舗"
	End If

	xSql = ""

	'店舗/本部 単価
	If vHuriKbn = 0 Then	'本部振替時
'		xSql = xSql & "(CASE WHEN VM_店舗使用食材一覧.配送部門CD = 0 AND "
'		xSql = xSql & "            VM_店舗使用食材一覧.配送区分 = 0 THEN "
		xSql = xSql & "(CASE WHEN VM_店舗使用食材一覧.配送部門CD = 0 THEN "
	Else
		xSql = xSql & ""
	End If
	xSql = xSql & "    (CASE WHEN VM_店舗使用食材一覧.半製品区分 = 1 THEN "
	xSql = xSql & "      (CASE WHEN ISNULL(WK." & xHonbuTenpo & "単価, 0) = 0 THEN "
	xSql = xSql & "        (CASE WHEN VM_店舗使用食材一覧.新半製品開始日>'" & vHurikaebi & "'" 
	xSql = xSql & "                    THEN VM_店舗使用食材一覧.半製品原価 ELSE VM_店舗使用食材一覧.新半製品原価 END)"
	xSql = xSql & "       ELSE WK." & xHonbuTenpo & "単価 END) "
	xSql = xSql & "     ELSE "
	If vTankaKbn = 1 Then	'振替の場合→G_在庫Fの最終仕入単価優先
'		xSql = xSql & "      (CASE WHEN WK." & xHonbuTenpo & "単価 IS NULL THEN "
		xSql = xSql & "      (CASE WHEN ISNULL(WK." & xHonbuTenpo & "単価, 0) = 0 THEN "
	End If
	xSql = xSql & "              (CASE WHEN VM_店舗使用食材一覧.新単価開始日>'" & vHurikaebi & "'" 
	xSql = xSql & "                    THEN VM_店舗使用食材一覧." & xHonbuTenpo & "旧売価 ELSE VM_店舗使用食材一覧." & xHonbuTenpo & "新売価 END)"
	If vTankaKbn = 1 Then	'振替の場合→G_在庫Fの最終仕入単価優先
		xSql = xSql & "       ELSE WK." & xHonbuTenpo & "単価 END) "
	End If
	If vHuriKbn <> 0 Then	'本部振替時以外
		xSql = xSql & " END)"
	Else 	'本部振替時
		xSql = xSql & " END) "
		xSql = xSql & " ELSE "
		'半製品
		xSql = xSql & "(CASE WHEN VM_店舗使用食材一覧.半製品区分 = 1 THEN "
		xSql = xSql & " (CASE "			'振替単価適用区分による振替単価算出
		xSql = xSql & "   (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "         THEN VM_店舗使用食材一覧.振替単価適用区分 "
		xSql = xSql & "         ELSE VM_店舗使用食材一覧.新振替単価適用区分 END) "
		xSql = xSql & "  WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
		xSql = xSql & "   ROUND( "		'小数3位で丸め
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新半製品開始日>'" & vHurikaebi & "'" 
		xSql = xSql & "             THEN VM_店舗使用食材一覧.半製品原価 ELSE VM_店舗使用食材一覧.新半製品原価 END)"
		xSql = xSql & "     * (100 + "
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "             THEN VM_店舗使用食材一覧.振替単価 "
		xSql = xSql & "             ELSE VM_店舗使用食材一覧.新振替単価 END) "
		xSql = xSql & "    )/ 100,3) "
		xSql = xSql & "  WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
		xSql = xSql & "   ROUND( "		'小数3位で丸め
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新半製品開始日>'" & vHurikaebi & "'" 
		xSql = xSql & "             THEN VM_店舗使用食材一覧.半製品原価 ELSE VM_店舗使用食材一覧.新半製品原価 END)"
		xSql = xSql & "     + "
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "             THEN VM_店舗使用食材一覧.振替単価 "
		xSql = xSql & "             ELSE VM_店舗使用食材一覧.新振替単価 END) "
		xSql = xSql & "    ,3) "
		xSql = xSql & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "             THEN VM_店舗使用食材一覧.振替単価 "
		xSql = xSql & "             ELSE VM_店舗使用食材一覧.新振替単価 END) "
		xSql = xSql & "  END) "
		'食材 ・・・(新/旧)売価は店舗(新/旧)売価を使用する
		'　●VM_店舗使用食材一覧
		'　　店舗売価を使用する場合・・・店舗(新/旧)売価に店舗(新/旧)売価がセットされる
		'　　本部売価を使用する場合・・・店舗(新/旧)売価に本部(新/旧)売価がセットされる
		xSql = xSql & " ELSE "
		xSql = xSql & " (CASE "			'振替単価適用区分による振替単価算出
		xSql = xSql & "   (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "         THEN VM_店舗使用食材一覧.振替単価適用区分 "
		xSql = xSql & "         ELSE VM_店舗使用食材一覧.新振替単価適用区分 END) "
		xSql = xSql & "  WHEN 0 THEN "	'0：UP率 ⇒ 店舗単価×振替単価(率)
		xSql = xSql & "   ROUND( "		'小数3位で丸め
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新単価開始日>'" & vHurikaebi & "'" 
		xSql = xSql & "             THEN VM_店舗使用食材一覧.店舗旧売価 ELSE VM_店舗使用食材一覧.店舗新売価 END)"
		xSql = xSql & "     * (100 + "
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "             THEN VM_店舗使用食材一覧.振替単価 "
		xSql = xSql & "             ELSE VM_店舗使用食材一覧.新振替単価 END) "
		xSql = xSql & "    )/ 100,3) "
		xSql = xSql & "  WHEN 1 THEN "	'1：UP額 ⇒ 店舗単価＋振替単価(額)
		xSql = xSql & "   ROUND( "		'小数3位で丸め
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新単価開始日>'" & vHurikaebi & "'" 
		xSql = xSql & "             THEN VM_店舗使用食材一覧.店舗旧売価 ELSE VM_店舗使用食材一覧.店舗新売価 END)"
		xSql = xSql & "     + "
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "             THEN VM_店舗使用食材一覧.振替単価 "
		xSql = xSql & "             ELSE VM_店舗使用食材一覧.新振替単価 END) "
		xSql = xSql & "    ,3) "
		xSql = xSql & "  WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
		xSql = xSql & "       (CASE WHEN VM_店舗使用食材一覧.新振替単価開始日>'" & vHurikaebi & "' "
		xSql = xSql & "             THEN VM_店舗使用食材一覧.振替単価 "
		xSql = xSql & "             ELSE VM_店舗使用食材一覧.新振替単価 END) "
		xSql = xSql & "  END) "
		xSql = xSql & " END) "
		xSql = xSql & "END)"
	End If
	
	cfGetSqlMasterTanka = xSql
End Function
%>

<%
Function cfGetSqlJidousesanMasterTanka(ByVal vDate, ByVal vYusenTanka, ByVal vTenpoKbn)
'************************************************************************
'*  関数名　　: Function cfGetSqlMasterTanka() 
'*  版数　　　: 001
'*  機能概要　: 自動生産時マスタ単価取得取得
'*  引数　　　: vDate      ： 処理日
'*  　　　　　: vYusenTanka： 0 (マスタ単価優先)  / 1 (在庫単価優先)
'*  　　　　　: vTenpoKbn  ： 0 (本部)            / 1 (店舗)
'*  戻り値　　: マスタ単価取得取得SQL (SELECT部)
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*          　: 2014/02/05 Rev 14.2.5 単価なしの場合0を設定 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xHonbuTenpo			'"本部"/"店舗"
	
	If CInt(vTenpoKbn) = 0 Then
		xHonbuTenpo = "本部"
	Else
		xHonbuTenpo = "店舗"
	End If

	xSql = ""

' Add -S- Rev 14.2.5
    xSql = xSql & " ISNULL("
' Add -E- Rev 14.2.5

	If vYusenTanka = 1 Then	'在庫優先の場合→G_在庫Fの最終仕入単価優先
		xSql = xSql & " (CASE WHEN ISNULL(WK." & xHonbuTenpo & "単価, 0) = 0 THEN "
	End If
	'店舗/本部 単価
'	xSql = xSql & "       (CASE WHEN SYOKUZAI.配送部門CD = 0 AND "
'	xSql = xSql & "                  SYOKUZAI.配送区分   = 0 THEN "
	xSql = xSql & "       (CASE WHEN MAIN.配送部門設定区分 = 0 THEN "
	xSql = xSql & "         (CASE WHEN SYOKUZAI.半製品区分 = 1 THEN "
	xSql = xSql & "           (CASE WHEN SYOKUZAI.新半製品開始日>'" & vDate & "'" 
	xSql = xSql & "                    THEN SYOKUZAI.半製品原価 ELSE SYOKUZAI.新半製品原価 END)"
	xSql = xSql & "          ELSE "
	xSql = xSql & "           (CASE WHEN SYOKUZAI.新単価開始日>'" & vDate & "'" 
'	xSql = xSql & "                    THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "                    THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "        END) "
	xSql = xSql & "      ELSE "
	'半製品
	xSql = xSql & "        (CASE WHEN SYOKUZAI.半製品区分 = 1 THEN "
	xSql = xSql & "          (CASE "			'振替単価適用区分による振替単価算出
	xSql = xSql & "            (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "               THEN SYOKUZAI.振替単価適用区分 "
	xSql = xSql & "               ELSE SYOKUZAI.新振替単価適用区分 END) "
	xSql = xSql & "             WHEN 0 THEN "	'0：UP率 ⇒ 本部単価×振替単価(率)
	xSql = xSql & "               ROUND( "		'小数3位で丸め
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新半製品開始日>'" & vDate & "'" 
	xSql = xSql & "                    THEN SYOKUZAI.半製品原価 ELSE SYOKUZAI.新半製品原価 END)"
	xSql = xSql & "                  * (100 + "
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                    THEN SYOKUZAI.振替単価 "
	xSql = xSql & "                    ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "                 )/ 100,3) "
	xSql = xSql & "             WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
	xSql = xSql & "               ROUND( "		'小数3位で丸め
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新半製品開始日>'" & vDate & "'" 
	xSql = xSql & "                    THEN SYOKUZAI.半製品原価 ELSE SYOKUZAI.新半製品原価 END)"
	xSql = xSql & "                  + "
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                    THEN SYOKUZAI.振替単価 "
	xSql = xSql & "                    ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "                 ,3) "
	xSql = xSql & "             WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                    THEN SYOKUZAI.振替単価 "
	xSql = xSql & "                    ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "          END) "
	'食材 ・・・(新/旧)売価は店舗(新/旧)売価を使用する
	'　●VM_店舗使用食材一覧
	'　　店舗売価を使用する場合・・・店舗(新/旧)売価に店舗(新/旧)売価がセットされる
	'　　本部売価を使用する場合・・・店舗(新/旧)売価に本部(新/旧)売価がセットされる
	xSql = xSql & "        ELSE "
	xSql = xSql & "         (CASE "			'振替単価適用区分による振替単価算出
	xSql = xSql & "           (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "              THEN SYOKUZAI.振替単価適用区分 "
	xSql = xSql & "              ELSE SYOKUZAI.新振替単価適用区分 END) "
	xSql = xSql & "             WHEN 0 THEN "	'0：UP率 ⇒ 店舗単価×振替単価(率)
	xSql = xSql & "               ROUND( "		'小数3位で丸め
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新単価開始日>'" & vDate & "'" 
'	xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "                  * (100 + "
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                 THEN SYOKUZAI.振替単価 "
	xSql = xSql & "                 ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "                )/ 100,3) "
	xSql = xSql & "             WHEN 1 THEN "	'1：UP額 ⇒ 店舗単価＋振替単価(額)
	xSql = xSql & "               ROUND( "		'小数3位で丸め
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新単価開始日>'" & vDate & "'" 
'	xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "                + "
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                   THEN SYOKUZAI.振替単価 "
	xSql = xSql & "                   ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "               ,3) "
	xSql = xSql & "            WHEN 2 THEN "	'2：固定額 ⇒ 振替単価(額) or 新振替単価(額)
	xSql = xSql & "              (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                 THEN SYOKUZAI.振替単価 "
	xSql = xSql & "               ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "        END) "
	xSql = xSql & "     END) "
	xSql = xSql & "  END)"
	If vYusenTanka = 1 Then	'在庫優先の場合→G_在庫Fの最終仕入単価優先
		xSql = xSql & " ELSE WK." & xHonbuTenpo & "単価 END) "
	End If

' Add -S- Rev 14.2.5
    xSql = xSql & ", 0) "
' Add -E- Rev 14.2.5

	cfGetSqlJidousesanMasterTanka = xSql
End Function
%>

<%
Function cfEsecExpandRecipe(ByVal vKbn,		ByVal vCreateDate,	ByVal vKigyoCd, _
						ByVal vTenpoCd, ByVal vGyotaiCd,	ByVal vSyokuzaiMenuCd)
'************************************************************************
'*  関数名　　: Function cfEsecExpandRecipe() 
'*  版数　　　: 001
'*  機能概要　: 半製品レシピ展開処理
'*  引数　　　: vKbn              ： 1:半製品 / 2:メニュー
'*  　　　　　: vCreateDate       ： 作成日
'*  　　　　　: vKigyoCd          ： 企業CD
'*  　　　　　: vTenpoCd	      ： 店舗CD
'*  　　　　　: vGyotaiCd	      ： 業態CD (メニュー時のみセット)
'*  　　　　　: vSyokuzaiMenuCd   ： 企業食材CD(半製品時)/メニューCD(メニュー時)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*          　: 2014/03/04 Rev 14.3.4 オブジェクト解放処理追加 by 福岡
'************************************************************************
	Dim	xResult
	Dim obj
	Dim xMessage

'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
' ローカル用
'	cfEsecExpandRecipe = True
'	Exit Function
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
	
	On Error Resume Next

	cfEsecExpandRecipe = False
	
	If CInt(vKbn) = 1 Then
		' ■ 半製品のレシピ展開処理を実行
		Set obj = Server.CreateObject(P_CON_COM_NAME_RECIPE)

		Call obj.Initialize(DB_CONNECTSTRING_MSSQL)

		xMessage = "obj.ExpandRecipe_Hanseihin(""" & Session.SessionID & """, """ & vCreateDate & """, " & vKigyoCd & ", " & vTenpoCd & ", """ & vSyokuzaiMenuCd & """)"

		xResult = obj.ExpandRecipe_Hanseihin(Session.SessionID, vCreateDate, vKigyoCd, vTenpoCd, vSyokuzaiMenuCd)
	Else
		' ■ メニューのレシピ展開処理を実行
		Set obj = Server.CreateObject(P_CON_COM_NAME_RECIPE)

		Call obj.Initialize(DB_CONNECTSTRING_MSSQL)

		xMessage = "obj.ExpandRecipe_Menu(""" & Session.SessionID & """, """ & vCreateDate & """, " & vKigyoCd & ", " & vGyotaiCd & ", " & vTenpoCd & ", """ & vSyokuzaiMenuCd & """)"

		xResult = obj.ExpandRecipe_Menu(Session.SessionID, vCreateDate, vKigyoCd, vGyotaiCd, vTenpoCd, vSyokuzaiMenuCd)
	End If

    ' Add -S- Rev 14.3.4
    Set obj = Nothing
    ' Add -E- Rev 14.3.4

	If err <> 0 Then
		Call csOutputLogTxt(err.number, "cfEsecExpandRecipe(vbs_vbscript.asp):" & err.Description & "【DLL】" & xMessage, "Error", SESSION("PROCID"))
		Exit Function
	End If
			
	cfEsecExpandRecipe = True

End Function
%>

<%
Function cfLockRecipe(ByVal vKbn, ByVal vKigyoCd, ByVal vTenpoCd, ByVal vSyokuzaiMenuCd, ByVal vDate)
'************************************************************************
'*  関数名　　: Function cfLockRecipe() 
'*  版数　　　: 001
'*  機能概要　: 半製品レシピ展開処理
'*  引数　　　: vKbn              ： 1:半製品 / 2:メニュー
'*  　　　　　: vKigyoCd          ： 企業CD
'*  　　　　　: vTenpoCd	      ： 店舗CD
'*  　　　　　: vSyokuzaiMenuCd   ： 企業食材CD(半製品時)/メニューCD(メニュー時)
'*  　　　　　: vDate	          ： 処理日
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
Dim	xSql
Dim	xTableNm
Dim xColmnNm
	On Error Resume Next

	cfLockRecipe = False

	If vKbn = G_CON_RECIPE_HANS Then
		xTableNm = "TMP_レシピ展開_半製品"
		xColmnNm = "半製品企業食材CD"
	Else
		xTableNm = "TMP_レシピ展開_メニュー"
		xColmnNm = "メニューCD"
	End If
	xSql = ""
	xSql = xSql & "SELECT * "
	xSql = xSql & "FROM " & xTableNm & " WITH(ROWLOCK) "
	xSql = xSql & "WHERE 企業CD           = "	& vKigyoCd
	xSql = xSql & "  AND 店舗CD           = "	& vTenpoCd
	xSql = xSql & "  AND " & xColmnNm & " = '"	& vSyokuzaiMenuCd & "'"
	xSql = xSql & "  AND 開始日          <= '"	& vDate & "'"
	xSql = xSql & "  AND 終了日          >  '"	& vDate & "'"

	'実行
	objConn.EXECUTE xSql
	'エラー
	If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "cfLockRecipe(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit function
	End if

	cfLockRecipe = True

End Function
%>
<%
Function cfGetTenkaiTanka(	ByVal vHuriKbn,	ByVal vDate,	ByVal vMonth,			ByVal vKigyoCd, _
							ByVal vTenpoCd,	ByVal vBumonCd,	ByVal vKigyoSyokuzaiCd,	ByRef rTenkaiTanka)
'************************************************************************
'*  関数名　　: Function cfGetTenkaiTanka() 
'*  版数　　　: 001
'*  機能概要　: 半製品レシピ展開単価取得取得
'*  引数　　　: vHuriKbn         ： 0 (本部振替)    / 1 (店舗振替)
'*  　　　　　: vDate            ： 日付
'*  　　　　　: vMonth	         ： 対象年月
'*  　　　　　: vKigyoCd         ： 企業CD
'*  　　　　　: vTenpoCd         ： 店舗CD
'*  　　　　　: vBumonCd         ： 部門CD
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: rTenkaiTanka     ： レシピ展開単価
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xRecipeData()		'レシピ展開データ
	Dim xRecipeCnt			'レシピ展開データ件数

	On Error Resume Next

	cfGetTenkaiTanka = False
	
	' ■ ≪対象食材≫のレシピ展開処理を実行
	If cfEsecExpandRecipe(1, cfSetDatetime(), vKigyoCd, vTenpoCd, 0, vKigyoSyokuzaiCd) = False Then Exit Function
			
	xSql = "" 
	xSql = xSql & "SELECT " 
'	xSql = xSql & " SUM(" & cfGetSqlMasterTanka(vHuriKbn, 1, 1, vDate) & " * MAIN.食材利用量) "
	xSql = xSql & " ROUND(SUM(CAST(" & cfGetSqlJidousesanMasterTanka(vDate, 1, 1) & " AS DECIMAL(19,9)) * MAIN.食材利用量), 2) "
	xSql = xSql & "FROM "
	xSql = xSql & "  TMP_レシピ展開_半製品 MAIN "
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & " (SELECT (CASE WHEN '" & vMonth & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	xSql = xSql & ",(CASE WHEN '" & vMonth & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	xSql = xSql & " WHERE 部門CD=" & vBumonCd & ") as WK"
	xSql = xSql & "  ON  MAIN.企業CD     = WK.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = WK.店舗CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = WK.企業食材CD "  
	xSql = xSql & "LEFT JOIN " &   cfGetSqlSyokuzai(vKigyoCd, vTenpoCd, vDate) & " SYOKUZAI "
	xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "  
	xSql = xSql & "WHERE MAIN.企業CD     = "		& vKigyoCd
	xSql = xSql & "  AND MAIN.店舗CD     = "		& vTenpoCd
	xSql = xSql & "  AND MAIN.半製品企業食材CD = '"	& vKigyoSyokuzaiCd & "'"
	xSql = xSql & "  AND MAIN.開始日          <= '"	& vDate & "'"
	xSql = xSql & "  AND MAIN.終了日          >  '"	& vDate & "'"
	xSql = xSql & "  AND (MAIN.半製品区分 = 0 "
	xSql = xSql & "   OR  MAIN.階層番号   = 4) "
	xSql = xSql & "GROUP BY "
	xSql = xSql & "  MAIN.企業CD "
	Select Case cfMkArraySearchData(xSql,xRecipeCnt,xRecipeData,true)
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(Err.Number, "cfGetTenkaiTanka(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		exit function		
	case SQL_SUCCESS
		rTenkaiTanka = xRecipeData(0,0)
	end select

	cfGetTenkaiTanka = True

End Function
%>

<%
Function cfGetTenpoKbn(ByVal vKigyoCd, ByVal vTenpoCd, ByRef rTenpoKbn) 
'************************************************************************
'* 関数名　　: cfGetTenpoKbn
'* 機能概要　: M_店舗より店舗区分を取得する
'* 引数　　　: vKigyoCd  : 企業CD
'*     　　　: vTenpoCd  : 店舗CD
'*     　　　: rTenpoKbn : 店舗区分
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xSql  
Dim xCnt
Dim xTemp 

cfGetTenpoKbn = False

On Error resume next

    '店舗区分の取得
    
	xSql = ""
    xSql = xSql & "SELECT M_店舗.店舗区分"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " WHERE M_店舗.企業CD = " & vKigyoCd
    xSql = xSql & "   AND M_店舗.店舗CD = " & vTenpoCd
    select case cfGetSearchData(xSql,rTenpoKbn,False)
    case SQL_DATA_NONE
    '検索データ無し
		Call csOutputLogTxt(Err.Number, "cfGetTenpoKbn(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(Err.Number, "cfGetTenpoKbn(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    end select
    
cfGetTenpoKbn = True

End function
%>

<%
Function cfChkExecJidouSeisan(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vKigyoSyokuzaiCd, ByRef rExecFlg) 
'************************************************************************
'* 関数名　　: cfChkExecJidouSeisan
'* 機能概要　: M_企業食材より自動生産の実行要否を判断する
'* 引数　　　: vKigyoCd  : 企業CD
'*     　　　: vTenpoCd  : 店舗CD
'*     　　　: vTenpoCd  : 店舗CD
'*     　　　: rExecFlg  : 0:実行しない / 1:実行する
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xSql  
Dim xKeyCd 
Dim xTenpoKbn 

cfChkExecJidouSeisan = False

On Error Resume Next

	'店舗区分を取得
    If cfGetTenpoKbn(vKigyoCd, vTenpoCd, xTenpoKbn) = False Then Exit Function

	xSql = ""
	xSql = xSql & "SELECT 企業食材CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  M_企業食材 "
	xSql = xSql & "WHERE 企業CD           = "	& vKigyoCd
	xSql = xSql & "  AND 企業食材CD       = '"	& vKigyoSyokuzaiCd & "'"
	xSql = xSql & "  AND 半製品区分       = 1"
	xSql = xSql & "  AND ロス管理対象区分 = 2"
	If xTenpoKbn <> "2" Then
		xSql = xSql & "  AND 配送部門CD   = 0"
		xSql = xSql & "  AND 配送区分     = 0"
	End If
    select case cfGetSearchData(xSql, xKeyCd, False)
    case SQL_DATA_NONE
    '検索データ無し
		xKeyCd = ""
    case SQL_NG
    'エラー
		Call csOutputLogTxt(Err.Number, "cfChkExecJidouSeisan(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    end select
    
    If xKeyCd <> "" Then
		rExecFlg = 1
	Else
		rExecFlg = 0
	End If
    
cfChkExecJidouSeisan = True

End function
%>
<%
Function cfGetJidouTableNm(ByVal vExecKbn)
'************************************************************************
'*  関数名　　: Function cfGetJidouTableNm() 
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産対象テーブル名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Select Case CInt(vExecKbn)
	Case G_CON_EXEC_HURI
		cfGetJidouTableNm = "G_自動生産F_振替"
	Case G_CON_EXEC_HAIK
		cfGetJidouTableNm = "G_自動生産F_廃棄"
	Case G_CON_EXEC_TANA
		cfGetJidouTableNm = "G_自動生産F_棚卸"
		
	Case G_CON_EXEC_SHAI
		cfGetJidouTableNm = "G_食材廃棄F"	
	End Select
End Function
%>

<%
Function cfGetJidouDateNm(ByVal vExecKbn)
'************************************************************************
'*  関数名　　: Function cfGetJidouDateNm() 
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産【対象日付】項目名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Select Case CInt(vExecKbn)
	Case G_CON_EXEC_HURI
		cfGetJidouDateNm = "振替日"
	Case G_CON_EXEC_HAIK
		cfGetJidouDateNm = "廃棄日"
	Case G_CON_EXEC_TANA
		cfGetJidouDateNm = "棚卸日"

	Case G_CON_EXEC_NYUK
		cfGetJidouDateNm = "生産日"
	Case G_CON_EXEC_SYUK
		cfGetJidouDateNm = "出庫日"

	End Select
End Function
%>

<%
Function cfGetJidouTenpoCdNm(ByVal vExecKbn)
'************************************************************************
'*  関数名　　: Function cfGetJidouDateNm() 
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産【店舗CD】項目名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Select Case CInt(vExecKbn)
	Case G_CON_EXEC_HURI
		cfGetJidouTenpoCdNm = "振替元店舗CD"
	Case G_CON_EXEC_HAIK
		cfGetJidouTenpoCdNm = "店舗CD"
	Case G_CON_EXEC_TANA
		cfGetJidouTenpoCdNm = "店舗CD"
	End Select
	
End Function
%>

<%
Function cfGetJidouBumonCdNm(ByVal vExecKbn)
'************************************************************************
'*  関数名　　: Function cfGetJidouDateNm() 
'*  版数　　　: 001
'*  機能概要　: 実行区分より自動生産【部門CD】項目名を取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  戻り値　　: 日付名
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Select Case CInt(vExecKbn)
	Case G_CON_EXEC_HURI
		cfGetJidouBumonCdNm = "振替元部門CD"
	Case G_CON_EXEC_HAIK
		cfGetJidouBumonCdNm = "部門CD"
	Case G_CON_EXEC_TANA
		cfGetJidouBumonCdNm = "部門CD"
	End Select
	
End Function
%>

<%
Function cfGetRecipeTableNm(ByVal vMenuHanKbn)
'************************************************************************
'*  関数名　　: Function cfGetRecipeTableNm() 
'*  版数　　　: 001
'*  機能概要　: 実行区分よりレシピ展開テーブル名を取得
'*  引数　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  戻り値　　: レシピ展開テーブル名
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************

	If CInt(vMenuHanKbn) = G_CON_RECIPE_HANS Then
		cfGetRecipeTableNm = "TMP_レシピ展開_半製品"
	Else
		cfGetRecipeTableNm = "TMP_レシピ展開_メニュー"
	End If

End Function
%>

<%
Function cfGetRecipeColmnNm(ByVal vMenuHanKbn)
'************************************************************************
'*  関数名　　: Function cfGetRecipeColmnNm() 
'*  版数　　　: 001
'*  機能概要　: 実行区分よりレシピ展開項目名を取得
'*  引数　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  戻り値　　: レシピ展開テーブル名
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************

	If vMenuHanKbn = G_CON_RECIPE_HANS Then
		cfGetRecipeColmnNm = "半製品企業食材CD"
	Else
		cfGetRecipeColmnNm = "メニューCD"
	End If

End Function
%>

<%
Function cfCreateSeisanNyuukoF(ByVal vExecKbn, ByVal vUpdDate, ByVal vSqlWhereMain, ByVal vSqlWhereSub)
'************************************************************************
'*  関数名　　: Function cfCreateSeisanNyuukoF() 
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlWhereMain	 ： SQL WHERE句 MAIN
'*  　　　　　: vSqlWhereSub     ： SQL WHERE句 SUB
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfCreateSeisanNyuukoF = False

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
	xSql = xSql & ", '" & Session("LogonID") & "' "
	xSql = xSql & ", '" & vUpdDate & "' "
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "WHERE "			& vSqlWhereMain
	If vSqlWhereSub <> "" Then
		xSql = xSql & " AND "		& vSqlWhereSub
	End If

	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfCreateSeisanNyuukoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	    exit function
	end if

	cfCreateSeisanNyuukoF = True

End Function
%>

<%
Function cfUpdateSeisanNyuukoF(ByVal vExecKbn, ByVal vPlusMinus, ByVal vUpdDate, ByVal vSqlOn, ByVal vSqlWhereMain, ByVal vSqlWhereSub)
'************************************************************************
'*  関数名　　: Function cfUpdateSeisanNyuukoF() 
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlOn           ： SQL LEFT JOIN ON
'*  　　　　　: vSqlWhereMain	 ： SQL WHERE句 MAIN
'*  　　　　　: vSqlWhereSub     ： SQL WHERE句 SUB
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfUpdateSeisanNyuukoF = False

	' ■ G_生産入庫Fの更新
	xSql = ""
	xSql = xSql & "UPDATE G_生産入庫F "
	xSql = xSql & "SET " 
	xSql = xSql & "  入庫数量 = 入庫数量 " & vPlusMinus & " JIDOU.数量 "
	xSql = xSql & ", 入庫金額 = 入庫金額 " & vPlusMinus & " JIDOU.金額 "  
	xSql = xSql & ", ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & ", 更新日付 = '" & vUpdDate & "' "
	xSql = xSql & "FROM "
	xSql = xSql & "      G_生産入庫F MAIN "
	xSql = xSql & "LEFT JOIN "		& cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "     ON "		& vSqlOn
	xSql = xSql & "    AND MAIN."	& cfGetJidouDateNm(G_CON_EXEC_NYUK) & " = JIDOU." & cfGetJidouDateNm(vExecKbn) & " "
	xSql = xSql & "WHERE "			& vSqlWhereMain
	If vSqlWhereSub <> "" Then
		xSql = xSql & " AND "		& vSqlWhereSub
	End If
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfUpdateSeisanNyuukoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	    exit function
	end if

	cfUpdateSeisanNyuukoF = True

End Function
%>

<%
Function cfCreateSyukkoF(ByVal vExecKbn, ByVal vUpdDate, ByVal vSqlWhereMain, ByVal vSqlWhereSub)
'************************************************************************
'*  関数名　　: Function cfCreateSyukkoF() 
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlWhereMain	 ： SQL WHERE句 MAIN
'*  　　　　　: vSqlWhereSub     ： SQL WHERE句 SUB
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfCreateSyukkoF = False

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
	xSql = xSql & ", 2 "	'2(生産出庫)
	xSql = xSql & ", '' "	'空文字
	xSql = xSql & ", 企業食材CD "
	xSql = xSql & ", 数量 " 
	xSql = xSql & ", 金額 "
	xSql = xSql & ", 単価 "
	xSql = xSql & ", '" & Session("LogonID") & "' "
	xSql = xSql & ", '" & vUpdDate & "' "
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "WHERE "			& vSqlWhereMain
	If vSqlWhereSub <> "" Then
		xSql = xSql & " AND "		& vSqlWhereSub
	End If

	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfCreateSyukkoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	    exit function
	end if

	cfCreateSyukkoF = True

End Function
%>
<%
Function cfUpdateSyukkoF(ByVal vExecKbn, ByVal vPlusMinus, ByVal vUpdDate, ByVal vSqlOn, ByVal vSqlWhereMain, ByVal vSqlWhereSub)
'************************************************************************
'*  関数名　　: Function cfUpdateSyukkoF() 
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlOn           ： SQL LEFT JOIN ON
'*  　　　　　: vSqlWhereMain	 ： SQL WHERE句 MAIN
'*  　　　　　: vSqlWhereSub     ： SQL WHERE句 SUB
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfUpdateSyukkoF = False

	' ■ G_出庫Fの更新
	xSql = ""
	xSql = xSql & "UPDATE G_出庫F "
	xSql = xSql & "SET " 
	xSql = xSql & "  出庫数量 = 出庫数量 " & vPlusMinus & " JIDOU.数量 "
	xSql = xSql & ", 出庫金額 = 出庫金額 " & vPlusMinus & " JIDOU.金額 "  
	xSql = xSql & ", ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & ", 更新日付 = '" & vUpdDate & "' "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_出庫F MAIN "
	xSql = xSql & "LEFT JOIN "		& cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "     ON "		& vSqlOn
	xSql = xSql & "    AND MAIN."	& cfGetJidouDateNm(G_CON_EXEC_SYUK) & " = JIDOU." & cfGetJidouDateNm(vExecKbn) & " "
	xSql = xSql & "WHERE "			& vSqlWhereMain
	If vSqlWhereSub <> "" Then
		xSql = xSql & " AND "		& vSqlWhereSub
	End If
	xSql = xSql & "  AND MAIN.出庫区分   = 2 "	' 2(生産出庫)
	xSql = xSql & "  AND MAIN.メニューCD = '' "	' 空文字
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfUpdateSyukkoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	    exit function
	end if

	cfUpdateSyukkoF = True

End Function
%>

<%
Function cfCreateZaikoF(ByVal vExecKbn,		ByVal vUpdDate,			ByVal vSqlWhereMain,	_
						ByVal vSqlWhereSub, ByVal vZaikoNengetsu,	ByVal vMonthKbn,		_
						ByVal vInOutKbn)
'************************************************************************
'*  関数名　　: Function cfCreateZaikoF() 
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlWhereMain	 ： SQL WHERE句 MAIN
'*  　　　　　: vSqlWhereSub     ： SQL WHERE句 SUB
'*  　　　　　: vZaikoNengetsu   ： 在庫締年月
'*  　　　　　: vMonthKbn        ： 月区分(0:当月 / 1:翌月)
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫 / 2:出庫)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xTargetMonth		'当月 / 翌月

	On Error Resume Next

	cfCreateZaikoF = False

	' G_在庫Fの登録時に使用する対象月
	If vMonthKbn = 0 Then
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
	xSql = xSql & ", '" & vZaikoNengetsu & "'"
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
	xSql = xSql & ", '" & Session("LogonID") & "' "
	xSql = xSql & ", '" & vUpdDate & "' "
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "WHERE "			& vSqlWhereMain
	If vSqlWhereSub <> "" Then
		xSql = xSql & " AND "		& vSqlWhereSub
	End If

	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfCreateZaikoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	    exit function
	end if

	cfCreateZaikoF = True

End Function
%>

<%
Function cfUpdateZaikoF(ByVal vExecKbn,	ByVal vPlusMinus ,		ByVal vUpdDate,		_
						ByVal vSqlOn, 	ByVal vSqlWhereMain,	ByVal vSqlWhereSub, _
						ByVal vKigyoCd, ByVal vTenpoCd,			ByVal vBumonCd,		_
						ByVal vMonthKbn)
'************************************************************************
'*  関数名　　: Function cfUpdateZaikoF() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの更新(Minus(-)指定時は消し込み)
'*  引数　　　: vExecKbn         ： 実行区分
'*      　　　: vPlusMinus       ： Plus(+) / Minus(-)
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlOn           ： SQL LEFT JOIN ON
'*  　　　　　: vSqlWhereMain	 ： SQL WHERE句 MAIN
'*  　　　　　: vSqlWhereSub     ： SQL WHERE句 SUB
'*  　　　　　: vKigyoCd         ： 企業CD
'*  　　　　　: vTenpoCd         ： 店舗CD
'*  　　　　　: vBumonCd         ： 部門CD
'*  　　　　　: vMonthKbn        ： 月区分(0:当月 / 1:翌月)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xTargetMonth		'当月 / 翌月
	Dim xDateNm				'日付名
	Dim xPlusMinusGenTana	'Plus(+) / Minus(-)現在庫/棚卸出庫
	Dim xPlusMinusSeisan	'Plus(+) / Minus(-)生産入庫/出庫

	On Error Resume Next

	cfUpdateZaikoF = False

	' 更新と消し込みの判断
	If vPlusMinus = "+" Then
		xPlusMinusGenTana	= "-"
		xPlusMinusSeisan	= "+"
	Else
		xPlusMinusGenTana	= "+"
		xPlusMinusSeisan	= "-"
	End If

	' G_在庫Fの更新時に使用する対象月
	If vMonthKbn = 0 Then
		xTargetMonth = "当月"
	Else
		xTargetMonth = "翌月"
	End If

	' ■ G_在庫Fの更新
	xSql = ""
	xSql = xSql & "UPDATE G_在庫F "
	xSql = xSql & "SET " 
	xSql = xSql & "  "	& xTargetMonth	& "棚卸出庫数   = " & xTargetMonth & "棚卸出庫数   " & xPlusMinusGenTana	& " (CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') >= JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN  CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量 ELSE 0 END)"
	xSql = xSql & ", "	& xTargetMonth	& "棚卸出庫金額 = " & xTargetMonth & "棚卸出庫金額 " & xPlusMinusGenTana	& " (CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') >= JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN  CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額 ELSE 0 END)"
	xSql = xSql & ",                       現在庫数     =                     現在庫数     " & xPlusMinusGenTana	& " (CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') <  JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN  CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 数量 ELSE 0 END)"	
	xSql = xSql & ",                       現在庫金額   =                     現在庫金額   " & xPlusMinusGenTana	& " (CASE WHEN ISNULL(TANA.棚卸最大年月日, '0000/00/00') <  JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN  CASE WHEN JIDOU.入出庫区分 = 1 THEN -1 ELSE 1 END * 金額 ELSE 0 END)"
	If vPlusMinus = "+" Then
		If vExecKbn <> G_CON_EXEC_SHAI Then
			xSql = xSql & ", " & xTargetMonth & "末最終仕入日       = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL("  & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN " & cfGetJidouDateNm(vExecKbn) & " ELSE " & xTargetMonth & "末最終仕入日       END) ELSE " & xTargetMonth & "末最終仕入日       END) "
			xSql = xSql & ", " & xTargetMonth & "末最終仕入単価     = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL("  & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN JIDOU.単価                         ELSE " & xTargetMonth & "末最終仕入単価     END) ELSE " & xTargetMonth & "末最終仕入単価     END) "
			xSql = xSql & ", " & xTargetMonth & "末本部最終仕入単価 = (CASE WHEN JIDOU.入出庫区分 = 1 THEN (CASE WHEN ISNULL("  & xTargetMonth & "末最終仕入日, '0000/00/00') < JIDOU." & cfGetJidouDateNm(vExecKbn) & " THEN JIDOU.本部単価                     ELSE " & xTargetMonth & "末本部最終仕入単価 END) ELSE " & xTargetMonth & "末本部最終仕入単価 END) "
		End If
	End If
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", "	& xTargetMonth	& "生産出庫数   = " & xTargetMonth & "生産出庫数   " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 0 ELSE 数量 END)"
		xSql = xSql & ", "	& xTargetMonth	& "生産出庫金額 = " & xTargetMonth & "生産出庫金額 " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 0 ELSE 金額 END)"
		xSql = xSql & ", "	& xTargetMonth	& "生産入庫数   = " & xTargetMonth & "生産入庫数   " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 数量 ELSE 0 END)"
		xSql = xSql & ", "	& xTargetMonth	& "生産入庫金額 = " & xTargetMonth & "生産入庫金額 " & xPlusMinusSeisan		& " (CASE WHEN JIDOU.入出庫区分 = 1 THEN 金額 ELSE 0 END)"	
	Else
		xSql = xSql & ", " & xTargetMonth	& "ﾒﾆｭｰ廃棄数   = "  & xTargetMonth & "ﾒﾆｭｰ廃棄数    " & xPlusMinusSeisan	& " JIDOU.廃棄数量 "
		xSql = xSql & ", " & xTargetMonth	& "ﾒﾆｭｰ廃棄金額 = "  & xTargetMonth & "ﾒﾆｭｰ廃棄金額  " & xPlusMinusSeisan	& " JIDOU.廃棄金額 "
	End If
	xSql = xSql & ", ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & ", 更新日付 = '" & vUpdDate & "' "
	xSql = xSql & "FROM "
	xSql = xSql & "      G_在庫F MAIN "
	xSql = xSql & "LEFT JOIN "		& cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "     ON "		& vSqlOn
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & "( SELECT"
	xSql = xSql & "    企業CD"
	xSql = xSql & "  , 店舗CD"
	xSql = xSql & "  , 部門CD"
	xSql = xSql & "  , 企業食材CD"
	xSql = xSql & "  , MAX(年月日) AS 棚卸最大年月日"
	xSql = xSql & "  FROM"
	xSql = xSql & "    G_棚卸F	"
	xSql = xSql & "  WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "    AND 店舗CD = " & vTenpoCd
	xSql = xSql & "    AND 部門CD = " & vBumonCd
	xSql = xSql & "  GROUP BY"
	xSql = xSql & "    企業CD"
	xSql = xSql & "  , 店舗CD"
	xSql = xSql & "  , 部門CD"
	xSql = xSql & "  , 企業食材CD"
	xSql = xSql & ") TANA"
	xSql = xSql & "  ON  MAIN.企業CD     = TANA.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = TANA.店舗CD "  
	xSql = xSql & "  AND MAIN.部門CD     = TANA.部門CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = TANA.企業食材CD "  
	xSql = xSql & "WHERE "			& vSqlWhereMain
	If vSqlWhereSub <> "" Then
		xSql = xSql & " AND "		& vSqlWhereSub
	End If
	
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfUpdateZaikoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   exit function
	end if
	
	cfUpdateZaikoF = True

End Function
%>

<%
Function cfDeleteJidouSeisanF(ByVal vExecKbn, ByVal vSqlWhereMain)
'************************************************************************
'*  関数名　　: Function cfDeleteJidouSeisanF() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの消し込み
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vSqlWhereMain	 ： SQL WHERE句 MAIN
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfDeleteJidouSeisanF = False

	' ■ G_自動生産Fの削除
	xSql = ""
	xSql = xSql & "DELETE FROM JIDOU FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "WHERE "	& vSqlWhereMain
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfDeleteJidouSeisanF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	    exit function
	end if

	cfDeleteJidouSeisanF = True

End Function
%>

<%
Function cfCreateJidouSeisanF(	ByVal vExecKbn,			ByVal vMenuHanKbn,		ByVal vInOutKbn,	_
								ByVal vUpdDate,			ByVal vSqlInto,			ByVal vSqlSelect,	_
								ByVal vShimeYM,			ByVal vCnt,				ByVal vKigyoCd,		_
								ByVal vTenpoCd, 		ByVal vBumonCd,			ByVal vDate,		_
								ByVal vMenuSyokuzaiCd, 	ByVal vKigyoSyokuzaiCd, ByVal vSyokuCnt,	_
								ByVal vKaisou,			ByVal vJouiCd_1,		ByVal vJouiCd_2)
'************************************************************************
'*  関数名　　: Function cfCreateJidouSeisanF() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlInto         ： SQL INTO
'*  　　　　　: vSqlSelect	     ： SQL SELECT
'*  　　　　　: vShimeYM         ： 締年月
'*  　　　　　: vCnt             ： 数量
'*  　　　　　: vKigyoCd         ： 企業CD
'*  　　　　　: vTenpoCd         ： 店舗CD
'*  　　　　　: vBumonCd         ： 部門CD
'*  　　　　　: vDate            ： 対象日
'*  　　　　　: vMenuSyokuzaiCd  ： メニューCD/半製品企業食材CD
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  　　　　　: vKaisou          ： 階層番号
'*  　　　　　: vJouiCd_1        ： 上位半製品CD1
'*  　　　　　: vJouiCd_2        ： 上位半製品CD2
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*  更新履歴　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xYusenTanka			'0 (マスタ単価優先)  / 1 (在庫単価優先)
	
	On Error Resume Next

	cfCreateJidouSeisanF = False

	vSqlInto = vSqlInto  & ", 企業食材CD "

	If vKigyoSyokuzaiCd <> "" Then
		vSqlSelect = vSqlSelect & ",'"	& vKigyoSyokuzaiCd & "'"
	Else
		vSqlSelect = vSqlSelect & ",'"	& vMenuSyokuzaiCd & "'"
	End If
	
	xYusenTanka = 1	'優先単価 在庫優先(固定)
	
	' ■ G_自動生産Fに登録
	xSql = ""
	xSql = xSql & "INSERT INTO " & cfGetJidouTableNm(vExecKbn) & " ( "
	xSql = xSql & "  企業CD "
	xSql = xSql & vSqlInto
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", 入出庫区分 "
		xSql = xSql & ", 数量 "
		xSql = xSql & ", 金額 "
		xSql = xSql & ", 単価 "
		xSql = xSql & ", 本部単価 "
	Else
		xSql = xSql & ", 廃棄数量 "
		xSql = xSql & ", 廃棄金額 "
		xSql = xSql & ", 廃棄単価 "
	End If
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & ") " 
	xSql = xSql & "SELECT " 
	xSql = xSql & "  MAIN.企業CD " 
	xSql = xSql & vSqlSelect
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", " & vInOutKbn	'1(入庫)/2(出庫)
	End If

	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ", "	& vCnt
	Else
'		xSql = xSql & ", ROUND(CAST("	& vCnt & " AS DECIMAL(19,9)) * CAST("	& vSyokuCnt & " AS DECIMAL(19,9)), 4) "
		xSql = xSql & ", ROUND(CAST("	& vCnt & " AS DECIMAL(19,9)) * CAST("	& vSyokuCnt & " AS DECIMAL(19,9)), 3) "
	End If
'	xSql = xSql & ",ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) * CAST(" & vCnt & " AS DECIMAL(19,9)), 0)"
	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ",    ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) * CAST(" & vCnt & " AS DECIMAL(19,9)), 2) "
	Else
		xSql = xSql & ",    ROUND((SUM(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST("	& vSyokuCnt & " AS DECIMAL(19,9))) * ROUND(CAST("	& vCnt & " AS DECIMAL(19,9)) * CAST("	& vSyokuCnt & " AS DECIMAL(19,9)), 3), 2) "
	End If

	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ",    ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量), 2) "
	Else
		xSql = xSql & ",    ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, xYusenTanka, 1)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST("	& vSyokuCnt & " AS DECIMAL(19,9)), 2) "
	End If
	If vExecKbn <> G_CON_EXEC_SHAI Then
		If vKigyoSyokuzaiCd = "" Then
			xSql = xSql & ",ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, xYusenTanka, 0)	& " AS DECIMAL(19,9)) * MAIN.食材利用量), 2) "
		Else
			xSql = xSql & ",ROUND(SUM(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, xYusenTanka, 0)	& " AS DECIMAL(19,9)) * MAIN.食材利用量) / CAST("	& vSyokuCnt & " AS DECIMAL(19,9)), 2) "
		End If
	End If
	xSql = xSql & ", '" & Session("LogonID") & "' "
	xSql = xSql & ", '" & vUpdDate & "' "
	xSql = xSql & "FROM "
	xSql = xSql & "  " & cfGetRecipeTableNm(vMenuHanKbn) & " MAIN "
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & " (SELECT (CASE WHEN '" & vShimeYM & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	xSql = xSql & ",(CASE WHEN '" & vShimeYM & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	xSql = xSql & " WHERE 部門CD=" & vBumonCd & ") as WK"
	xSql = xSql & "  ON  MAIN.企業CD     = WK.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = WK.店舗CD "
	xSql = xSql & "  AND MAIN.企業食材CD = WK.企業食材CD "  
	xSql = xSql & "LEFT JOIN " &   cfGetSqlSyokuzai(vKigyoCd, vTenpoCd, vDate) & " SYOKUZAI "
	xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "  
	xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "  
	xSql = xSql & "WHERE MAIN.企業CD                                   = "	& vKigyoCd
	xSql = xSql & "  AND MAIN.店舗CD                                   = "	& vTenpoCd
	xSql = xSql & "  AND MAIN." & cfGetRecipeColmnNm (vMenuHanKbn) & " = '"	& vMenuSyokuzaiCd & "'"
	xSql = xSql & "  AND MAIN.開始日                                  <= '"	& vDate & "'"
	xSql = xSql & "  AND MAIN.終了日                                  >  '"	& vDate & "'"

	If vKigyoSyokuzaiCd <> "" Then
		xSql = xSql & "  AND MAIN.上位配送部門設定区分 = 0 "	' 0(上位に配送設定半製品無し)
		xSql = xSql & "  AND (MAIN.配送部門設定区分    = 1 "	' 1(設定有り)
		xSql = xSql & "   OR MAIN.半製品区分           = 0 "	' 0(食材)
		xSql = xSql & "   OR MAIN.階層番号             = 4) "	' 4(最下層)

		' [連動自動生産食材]の階層番号が"1"の場合
		If CInt(vKaisou) = 1 Then
			xSql = xSql & "  AND MAIN.上位半製品CD1 = '"	& vKigyoSyokuzaiCd & "'"	'企業食材CD
			xSql = xSql & "  AND   MAIN.階層番号   >= 2 "
		End If
		' [連動自動生産食材]の階層番号が"2"の場合
		If CInt(vKaisou) = 2 Then
			xSql = xSql & "  AND MAIN.上位半製品CD1 = '"	& vJouiCd_1 & "'"	'上位半製品CD1
			xSql = xSql & "  AND MAIN.上位半製品CD2 = '"	& vKigyoSyokuzaiCd & "'"	'企業食材CD
			xSql = xSql & "  AND   MAIN.階層番号   >= 3 "
		End If
		' [連動自動生産食材]の階層番号が"3"の場合
		If CInt(vKaisou) = 3 Then
			xSql = xSql & "  AND MAIN.上位半製品CD1 = '"	& vJouiCd_1 & "'"	'上位半製品CD1
			xSql = xSql & "  AND MAIN.上位半製品CD2 = '"	& vJouiCd_2 & "'"	'上位半製品CD2
			xSql = xSql & "  AND MAIN.上位半製品CD3 = '"	& vKigyoSyokuzaiCd & "'"	'企業食材CD
			xSql = xSql & "  AND MAIN.階層番号      = 4 "
		End If
	Else
		xSql = xSql & "  AND MAIN.上位配送部門設定区分 = 0 "	' 0(上位に配送設定半製品無し)
		xSql = xSql & "  AND (MAIN.配送部門設定区分    = 1 "	' 1(設定有り)
		xSql = xSql & "   OR MAIN.半製品区分           = 0 "	' 0(食材)
		xSql = xSql & "   OR MAIN.階層番号             = 4) "	' 4(最下層)
	End If
	xSql = xSql & "GROUP BY "
	xSql = xSql & "  MAIN.企業CD "
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfCreateJidouSeisanF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   exit function
	end if
	
	cfCreateJidouSeisanF = True

End Function
%>

<%
Function cfCreateJidouSeisanFFromZaiko(	ByVal vExecKbn,	ByVal vInOutKbn,		ByVal vUpdDate,	_
										ByVal vSqlInto,	ByVal vSqlSelect,		ByVal vShimeYM,	_
										ByVal vCnt,		ByVal vKigyoCd,			ByVal vTenpoCd,	_
										ByVal vBumonCd,	ByVal vMenuSyokuzaiCd,	ByVal vKigyoSyokuzaiCd,	_
										ByVal vSyokuCnt)
'************************************************************************
'*  関数名　　: Function cfCreateJidouSeisanFFromZaiko() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録(G_在庫Fより)
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlInto         ： SQL INTO
'*  　　　　　: vSqlSelect	     ： SQL SELECT
'*  　　　　　: vShimeYM         ： 締年月
'*  　　　　　: vCnt             ： 数量
'*  　　　　　: vKigyoCd         ： 企業CD
'*  　　　　　: vTenpoCd         ： 店舗CD
'*  　　　　　: vBumonCd         ： 部門CD
'*  　　　　　: vMenuSyokuzaiCd  ： メニューCD/半製品企業食材CD
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*  更新履歴　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	cfCreateJidouSeisanFFromZaiko = False

	vSqlInto = vSqlInto  & ", 企業食材CD "

	If vKigyoSyokuzaiCd <> "" Then
		vSqlSelect = vSqlSelect & ",'"	& vKigyoSyokuzaiCd & "'"
	Else
		vSqlSelect = vSqlSelect & ",'"	& vMenuSyokuzaiCd & "'"
	End If
		
	' ■ G_自動生産Fに登録
	xSql = ""
	xSql = xSql & "INSERT INTO " & cfGetJidouTableNm(vExecKbn) & " ( "
	xSql = xSql & "  企業CD "
	xSql = xSql & vSqlInto
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", 入出庫区分 "
		xSql = xSql & ", 数量 "
		xSql = xSql & ", 金額 "
		xSql = xSql & ", 単価 "
		xSql = xSql & ", 本部単価 "
	Else
		xSql = xSql & ", 廃棄数量 "
		xSql = xSql & ", 廃棄金額 "
		xSql = xSql & ", 廃棄単価 "
	End If
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & ") " 
	xSql = xSql & "SELECT " 
	xSql = xSql & "  WK.企業CD " 
	xSql = xSql & vSqlSelect
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", " & vInOutKbn	'1(入庫)/2(出庫)
	End If
	
	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ", "	& vCnt
	Else
'		xSql = xSql & ", ROUND(CAST("	& vCnt & " AS DECIMAL(19,9)) * CAST("	& vSyokuCnt& " AS DECIMAL(19,9)), 4) "
		xSql = xSql & ", ROUND(CAST("	& vCnt & " AS DECIMAL(19,9)) * CAST("	& vSyokuCnt& " AS DECIMAL(19,9)), 3) "
	End If
	
	If vKigyoSyokuzaiCd = "" Then
		xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * CAST(" & vCnt & " AS DECIMAL(19,9)), 0) "
	Else
'		xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * CAST(" & vCnt & " AS DECIMAL(19,9)) * CAST("	& vSyokuCnt & " AS DECIMAL(19,9)), 0) "
		xSql = xSql & ", ROUND(CAST(WK.店舗単価 AS DECIMAL(19,9)) * ROUND(CAST(" & vCnt & " AS DECIMAL(19,9)) * CAST("	& vSyokuCnt & " AS DECIMAL(19,9)), 3), 0) "
	End If
	xSql = xSql & ",     ROUND(WK.店舗単価, 2) "
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", ROUND(WK.本部単価, 2) "
	End If
	xSql = xSql & ", '" & Session("LogonID") & "' "
	xSql = xSql & ", '" & vUpdDate & "' "
	xSql = xSql & "FROM "
	xSql = xSql & " (SELECT (CASE WHEN '" & vShimeYM & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	xSql = xSql & ",(CASE WHEN '" & vShimeYM & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	xSql = xSql & " WHERE 部門CD=" & vBumonCd & ") as WK"
	xSql = xSql & " WHERE WK.企業CD     = "		& vKigyoCd
	xSql = xSql & "   AND WK.店舗CD     = "		& vTenpoCd
	If vKigyoSyokuzaiCd <> "" Then
		xSql = xSql & "   AND WK.企業食材CD = '"	& vKigyoSyokuzaiCd & "'"
	Else
		xSql = xSql & "   AND WK.企業食材CD = '"	& vMenuSyokuzaiCd & "'"
	End If
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfCreateJidouSeisanFFromZaiko(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   exit function
	end if

	cfCreateJidouSeisanFFromZaiko = True

End Function
%>

<%
Function cfCreateJidouSeisanFZaikoOrMaster(	ByVal vExecKbn,			ByVal vInOutKbn,	ByVal vUpdDate,			_
											ByVal vSqlInto,			ByVal vSqlSelect,	ByVal vShimeYM,			_
											ByVal vDate,			ByVal vCnt,			ByVal vKigyoCd,			_
											ByVal vTenpoCd,			ByVal vBumonCd,		ByVal vMenuSyokuzaiCd,	_
											ByVal vKigyoSyokuzaiCd, ByVal vSyokuCnt,	ByVal vHaisou)
'************************************************************************
'*  関数名　　: Function cfCreateJidouSeisanFZaikoOrMaster() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの登録(在庫単価 Or マスタ単価より)
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vInOutKbn        ： 入出庫区分(1:入庫/2:出庫)
'*      　　　: vUpdDate         ： 更新日付
'*  　　　　　: vSqlInto         ： SQL INTO
'*  　　　　　: vSqlSelect	     ： SQL SELECT
'*  　　　　　: vShimeYM         ： 締年月
'*  　　　　　: vDate            ： 処理日
'*  　　　　　: vCnt             ： 数量
'*  　　　　　: vKigyoCd         ： 企業CD
'*  　　　　　: vTenpoCd         ： 店舗CD
'*  　　　　　: vBumonCd         ： 部門CD
'*  　　　　　: vMenuSyokuzaiCd  ： メニューCD/半製品企業食材CD
'*  　　　　　: vKigyoSyokuzaiCd ： 企業食材CD
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  　　　　　: vHaisou          ： 配送部門設定
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*  更新履歴　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	cfCreateJidouSeisanFZaikoOrMaster = False

	vSqlInto = vSqlInto  & ", 企業食材CD "

	vSqlSelect = vSqlSelect & ",'"	& vKigyoSyokuzaiCd & "'"
		
	' ■ G_自動生産Fに登録
	xSql = ""
	xSql = xSql & "INSERT INTO " & cfGetJidouTableNm(vExecKbn) & " ( "
	xSql = xSql & "  企業CD "
	xSql = xSql & vSqlInto
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", 入出庫区分 "
		xSql = xSql & ", 数量 "
		xSql = xSql & ", 金額 "
		xSql = xSql & ", 単価 "
		xSql = xSql & ", 本部単価 "
	Else
		xSql = xSql & ", 廃棄数量 "
		xSql = xSql & ", 廃棄金額 "
		xSql = xSql & ", 廃棄単価 "
	End If
	xSql = xSql & ", ﾕｰｻﾞID "
	xSql = xSql & ", 更新日付 "
	xSql = xSql & ") " 
	xSql = xSql & "SELECT " 
	xSql = xSql & "  MAIN.企業CD " 
	xSql = xSql & vSqlSelect
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ", " & vInOutKbn	'1(入庫)/2(出庫)
	End If
'	xSql = xSql & ", ROUND(CAST("	& vCnt & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 4) "
	xSql = xSql & ", ROUND(CAST("	& vCnt & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3) "
'	xSql = xSql & ",ROUND(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, 1, 1)	& " AS DECIMAL(19,9)) * CAST(" & vCnt & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 0)"
	xSql = xSql & ",ROUND(CAST("	& cfGetSqlJidousesanMasterTanka(vDate, 1, 1)	& " AS DECIMAL(19,9)) * ROUND(CAST(" & vCnt & " AS DECIMAL(19,9)) * CAST(" & vSyokuCnt & " AS DECIMAL(19,9)), 3), 0)"
	xSql = xSql & ",      ROUND("	& cfGetSqlJidousesanMasterTanka(vDate, 1, 1)	& ", 2) "
	If vExecKbn <> G_CON_EXEC_SHAI Then
		xSql = xSql & ",ROUND("		& cfGetSqlJidousesanMasterTanka(vDate, 1, 0)	& ", 2) "
	End If
	xSql = xSql & ", '" & Session("LogonID") & "' "
	xSql = xSql & ", '" & vUpdDate & "' "
	xSql = xSql & "FROM "
	xSql = xSql & "      (SELECT "
	xSql = xSql & "          "	& vKigyoCd			& "  AS 企業CD "
	xSql = xSql & "       ,  "	& vTenpoCd			& "  AS 店舗CD "
	xSql = xSql & "       , '"	& vKigyoSyokuzaiCd	& "' AS 企業食材CD "
	xSql = xSql & "       ,  "	& vHaisou			& "  AS 配送部門設定区分 "
	xSql = xSql & "       ) MAIN "
	xSql = xSql & "LEFT JOIN " &   cfGetSqlSyokuzai(vKigyoCd, vTenpoCd, vDate) & " SYOKUZAI "
	xSql = xSql & "  ON  MAIN.企業CD     = SYOKUZAI.企業CD "  
	xSql = xSql & "  AND MAIN.店舗CD     = SYOKUZAI.店舗CD "
	xSql = xSql & "  AND MAIN.企業食材CD = SYOKUZAI.企業食材CD "  
	xSql = xSql & "LEFT JOIN"
	xSql = xSql & " (SELECT (CASE WHEN '" & vShimeYM & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末本部最終仕入単価 ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末本部最終仕入単価 ELSE 0 END) END) as 本部単価"
	xSql = xSql & ",(CASE WHEN '" & vShimeYM & "'<=年月 "
	xSql = xSql & " THEN (CASE WHEN ISNULL(当月末最終仕入日, '') <> '' THEN 当月末最終仕入単価     ELSE 0 END) ELSE (CASE WHEN ISNULL(翌月末最終仕入日, '') <> '' THEN 翌月末最終仕入単価     ELSE 0 END) END) as 店舗単価"
	xSql = xSql & ", 企業CD,店舗CD,企業食材CD FROM G_在庫F"
	xSql = xSql & " WHERE 部門CD=" & vBumonCd & ") as WK"
	xSql = xSql & "  ON  SYOKUZAI.企業CD     = WK.企業CD "  
	xSql = xSql & "  AND SYOKUZAI.店舗CD     = WK.店舗CD "
	xSql = xSql & "  AND SYOKUZAI.企業食材CD = WK.企業食材CD "  
	xSql = xSql & " WHERE SYOKUZAI.企業CD     = "	& vKigyoCd
	xSql = xSql & "   AND SYOKUZAI.店舗CD     = "	& vTenpoCd
	xSql = xSql & "   AND SYOKUZAI.企業食材CD = '"	& vKigyoSyokuzaiCd & "'"
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfCreateJidouSeisanFZaikoOrMaster(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   exit function
	end if

	cfCreateJidouSeisanFZaikoOrMaster = True

End Function
%>

<%
Function cfGetTmpRecipe(ByVal vMenuHanKbn,		ByVal vJidouInOutKbn,	ByVal vKigyoCd,			_
						ByVal vTenpoCd,			ByVal vDate,			ByVal vMenuSyokuzaiCd,	_
						ByRef rCnt,				ByRef rData)
'************************************************************************
'*  関数名　　: Function cfGetTmpRecipe() 
'*  版数　　　: 001
'*  機能概要　: TMP_レシピ展開_メニュー・TMP_レシピ展開_半製品の取得
'*  引数　　　: vMenuHanKbn      ： メニュー・半製品区分(1:半製品/2:メニュー)
'*  　　　　　: vJidouInOutKbn   ： (自動)入出庫区分(1:自動生産入庫/2:自動生産出庫/3:出庫/4:自動生産入庫+出庫)
'*  　　　　　: vKigyoCd         ： 企業CD
'*  　　　　　: vTenpoCd         ： 店舗CD
'*  　　　　　: vBumonCd         ： 部門CD
'*  　　　　　: vDate            ： 対象日
'*  　　　　　: vMenuSyokuzaiCd  ： メニューCD/半製品企業食材CD
'*  　　　　　: rCnt             ： データ件数
'*  　　　　　: rData            ： データ(配列)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfGetTmpRecipe = False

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
	xSql = xSql & "WHERE 企業CD                                  = "	& vKigyoCd
	xSql = xSql & "  AND 店舗CD                                  = "	& vTenpoCd
	xSql = xSql & "  AND " & cfGetRecipeColmnNm(vMenuHanKbn) & " = '"	& vMenuSyokuzaiCd & "'"
	xSql = xSql & "  AND 開始日                                 <= '"	& vDate & "'"
	xSql = xSql & "  AND 終了日                                 >  '"	& vDate & "'"
	Select Case CInt(vJidouInOutKbn)
	Case G_CON_INOUT_NYUK
		xSql = xSql & "  AND 自動生産入庫対象ﾌﾗｸﾞ                = 1 "
	Case G_CON_INOUT_SYUK
		xSql = xSql & "  AND 自動生産出庫対象ﾌﾗｸﾞ                = 1 "
	Case G_CON_SYUKO
		xSql = xSql & "  AND 出庫対象ﾌﾗｸﾞ                        = 1 "
	Case G_CON_SYUKO_SYUK
		xSql = xSql & "  AND (自動生産出庫対象ﾌﾗｸﾞ               = 1 "
		xSql = xSql & "   OR  出庫対象ﾌﾗｸﾞ                       = 1) "	
	End Select
	xSql = xSql & "GROUP BY "
	xSql = xSql & "  企業食材CD "
	xSql = xSql & ", 半製品区分 "
	xSql = xSql & ", ロス管理区分 "
	xSql = xSql & ", 配送部門設定区分 "
	xSql = xSql & ", 階層番号 "
	xSql = xSql & ", 上位半製品CD1 "
	xSql = xSql & ", 上位半製品CD2 "
	Select Case cfMkArraySearchData(xSql, rCnt, rData, False)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "cfGetTmpRecipe(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	    Exit Function
	End Select

	cfGetTmpRecipe = True

End Function
%>

<%
Function cfChkJidouSeisanF(ByVal vExecKbn, ByVal vSqlWhereMain, ByVal vSqlWhereSub, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfChkJidouSeisanF() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの存在チェック
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vSqlWhereMain	 ： SQL SELECT
'*  　　　　　: vSqlWhereSub	 ： SQL SELECT
'*  　　　　　: rData            ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfChkJidouSeisanF = False
	xSql = ""
	xSql = xSql & "SELECT JIDOU.企業CD "
	xSql = xSql & "FROM "	& cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "WHERE "	& vSqlWhereMain
	xSql = xSql & "  AND "	& vSqlWhereSub

	select case cfGetSearchData(xSql,rData,False)
	case SQL_DATA_NONE
	'検索データ無し
		rData = ""
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "cfChkJidouSeisanF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		exit function
	end select

	cfChkJidouSeisanF = True

End Function
%>

<%
Function cfSelectJidouSeisanF(ByVal vExecKbn, ByVal vSqlWhereMain, ByVal vSqlWhereSub, ByRef rData, ByRef rCnt)
'************************************************************************
'*  関数名　　: Function cfSelectJidouSeisanF() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの取得
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vSqlWhereMain	 ： SQL SELECT
'*  　　　　　: vSqlWhereSub	 ： SQL SELECT
'*  　　　　　: rData            ： 企業食材CD
'*  　　　　　: rCnt             ： 企業食材CD件数
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列

	On Error Resume Next

	cfSelectJidouSeisanF = False
	xSql = ""
	xSql = xSql & "SELECT JIDOU.企業食材CD "
	xSql = xSql & "FROM "	& cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "WHERE "	& vSqlWhereMain
	xSql = xSql & "  AND "	& vSqlWhereSub

	Select Case cfMkArraySearchData(xSql, rCnt, rData, False)
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "cfSelectJidouSeisanF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End Select

	cfSelectJidouSeisanF = True

End Function
%>

<%
Function cfUpdateJidouSeisanF(ByVal vExecKbn, ByVal vUpdDate, ByVal vSqlWhereMain, ByVal vSqlWhereSub, ByVal vSyokuCnt, ByVal vCnt)
'************************************************************************
'*  関数名　　: Function cfUpdateJidouSeisanF() 
'*  版数　　　: 001
'*  機能概要　: G_自動生産Fの更新
'*  引数　　　: vExecKbn         ： 実行区分
'*  　　　　　: vUpdDate         ： 更新日時
'*  　　　　　: vSqlWhereMain	 ： SQL SELECT
'*  　　　　　: vSqlWhereSub	 ： SQL SELECT
'*  　　　　　: vSyokuCnt        ： 食材使用量
'*  　　　　　: vCnt             ： 数量
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*  更新履歴　: 2013/12/26 Rev 13.12.26 数量の有効桁数3桁対応 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	cfUpdateJidouSeisanF = False

	' ■ G_自動生産Fに登録
	xSql = ""
	xSql = xSql & "UPDATE JIDOU "
	xSql = xSql & "SET "
	If CInt(vExecKbn) <> G_CON_EXEC_SHAI Then
'		xSql = xSql & "  JIDOU.数量     = CAST(JIDOU.数量 AS DECIMAL(19,9)) + ROUND(CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 4) "
		xSql = xSql & "  JIDOU.数量     = CAST(JIDOU.数量 AS DECIMAL(19,9)) + ROUND(CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 3) "
'		xSql = xSql & ", JIDOU.金額     = CAST(JIDOU.金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.単価 AS DECIMAL(19,9)) * CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 0) "
		xSql = xSql & ", JIDOU.金額     = CAST(JIDOU.金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.単価 AS DECIMAL(19,9)) * ROUND(CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 3), 0) "
	Else
'		xSql = xSql & "  JIDOU.廃棄数量     = CAST(JIDOU.廃棄数量 AS DECIMAL(19,9)) + ROUND(CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 3) "
		xSql = xSql & "  JIDOU.廃棄数量     = CAST(JIDOU.廃棄数量 AS DECIMAL(19,9)) + ROUND(CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 4) "
'		xSql = xSql & ", JIDOU.廃棄金額     = CAST(JIDOU.廃棄金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.廃棄単価 AS DECIMAL(19,9)) * CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 0) "
		xSql = xSql & ", JIDOU.廃棄金額     = CAST(JIDOU.廃棄金額 AS DECIMAL(19,9)) + ROUND(CAST(JIDOU.廃棄単価 AS DECIMAL(19,9)) * ROUND(CAST("	& vSyokuCnt & " AS DECIMAL(19,9)) * CAST(" &  vCnt & " AS DECIMAL(19,9)), 3), 0) "
	End If
	xSql = xSql & ", ﾕｰｻﾞID   = '" & Session("LogonID") & "' "
	xSql = xSql & ", 更新日付 = '" & vUpdDate & "' "
	xSql = xSql & "FROM " & cfGetJidouTableNm(vExecKbn) & " JIDOU "
	xSql = xSql & "WHERE "	& vSqlWhereMain
	xSql = xSql & "  AND "	& vSqlWhereSub
	'実行
	objConn.EXECUTE xSql
	'エラー
	if err<>0 then
		Call csOutputLogTxt(Err.Number, "cfUpdateJidouSeisanF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
	   exit function
	end if

	cfUpdateJidouSeisanF = True

End Function
%>

<%
Function cfChkZaikoF(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vBumonCd, ByVal vKigyoSyokuzaiCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfChkZaikoF() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの存在チェック
'*  引数　　　: vKigyoCd                 ： 企業CD
'*  　　　　　: vTenpoCd	             ： 店舗CD
'*  　　　　　: vBumonCd	             ： 部門CD
'*  　　　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	cfChkZaikoF = False
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_在庫F "
	xSql = xSql & "WHERE 企業CD     = "		& vKigyoCd
	xSql = xSql & "  AND 店舗CD     = "		& vTenpoCd
	xSql = xSql & "  AND 部門CD     = "		& vBumonCd
	xSql = xSql & "  AND 企業食材CD = '"	& vKigyoSyokuzaiCd & "'"
    select case cfGetSearchData(xSql,rData,False)
    case SQL_DATA_NONE
    '検索データ無し
		rData = ""
    case SQL_NG
    'エラー
		Call csOutputLogTxt(Err.Number, "cfSelectZaikoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    end select

	cfChkZaikoF = True

End Function
%>

<%
Function cfChkTankaSetZaikoF(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vBumonCd, ByVal vKigyoSyokuzaiCd, ByVal vShimeYM, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfChkTankaSetZaikoF() 
'*  版数　　　: 001
'*  機能概要　: G_在庫Fの存在チェック(最終仕入単価設定済)
'*  引数　　　: vKigyoCd                 ： 企業CD
'*  　　　　　: vTenpoCd	             ： 店舗CD
'*  　　　　　: vBumonCd	             ： 部門CD
'*  　　　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: vShimeYM                 ： 締年月
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	cfChkTankaSetZaikoF = False
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_在庫F "
	xSql = xSql & "WHERE 企業CD     = "		& vKigyoCd
	xSql = xSql & "  AND 店舗CD     = "		& vTenpoCd
	xSql = xSql & "  AND 部門CD     = "		& vBumonCd
	xSql = xSql & "  AND 企業食材CD = '"	& vKigyoSyokuzaiCd & "'"
	xSql = xSql & "  AND (CASE WHEN '" & vShimeYM & "'<=年月"
	xSql = xSql & "       THEN ISNULL(当月末最終仕入日, '') ELSE ISNULL(翌月末最終仕入日, '') END) <> '' "
    select case cfGetSearchData(xSql,rData,False)
    case SQL_DATA_NONE
    '検索データ無し
		rData = ""
    case SQL_NG
    'エラー
		Call csOutputLogTxt(Err.Number, "cfSelectZaikoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    end select

	cfChkTankaSetZaikoF = True

End Function
%>

<%
Function cfChkSeisanNyuukoF(ByVal vKigyoCd, ByVal vTenpoCd,			ByVal vBumonCd, _
							ByVal vDate,	ByVal vKigyoSyokuzaiCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfChkSeisanNyuukoF() 
'*  版数　　　: 001
'*  機能概要　: G_生産入庫Fの存在チェック
'*  引数　　　: vKigyoCd                 ： 企業CD
'*  　　　　　: vTenpoCd	             ： 店舗CD
'*  　　　　　: vBumonCd	             ： 部門CD
'*  　　　　　: vDate                    ： 生産日
'*  　　　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	cfChkSeisanNyuukoF = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_生産入庫F "
	xSql = xSql & "WHERE 企業CD     = "	& vKigyoCd
	xSql = xSql & "  AND 店舗CD     = "	& vTenpoCd
	xSql = xSql & "  AND 部門CD     = "	& vBumonCd
	xSql = xSql & "  AND 生産日     ='"	& vDate & "'"
	xSql = xSql & "  AND 企業食材CD ='"	& vKigyoSyokuzaiCd & "'"	' 企業食材CD
    select case cfGetSearchData(xSql,rData,False)
    case SQL_DATA_NONE
    '検索データ無し
		rKigyoCd = ""
    case SQL_NG
    'エラー
		Call csOutputLogTxt(Err.Number, "cfChkSeisanNyuukoF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    end select

	cfChkSeisanNyuukoF = True

End Function
%>

<%
Function cfChkSyukkooF(	ByVal vKigyoCd, ByVal vTenpoCd,			ByVal vBumonCd, _
						ByVal vDate,	ByVal vKigyoSyokuzaiCd, ByRef rData)
'************************************************************************
'*  関数名　　: Function cfChkSyukkooF() 
'*  版数　　　: 001
'*  機能概要　: G_出庫Fの存在チェック
'*  引数　　　: vKigyoCd                 ： 企業CD
'*  　　　　　: vTenpoCd	             ： 店舗CD
'*  　　　　　: vBumonCd	             ： 部門CD
'*  　　　　　: vDate                    ： 生産日
'*  　　　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rData                    ： 企業CD
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*  更新履歴　: 2014/01/07 Rev 14.01.7 G_出庫F存在チェック条件の不具合修正 by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	
	On Error Resume Next

	cfChkSyukkooF = False
	
	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_出庫F "
	xSql = xSql & "WHERE 企業CD     = "	& vKigyoCd
	xSql = xSql & "  AND 店舗CD     = "	& vTenpoCd
	xSql = xSql & "  AND 部門CD     = "	& vBumonCd
	xSql = xSql & "  AND 出庫日     ='"	& vDate & "'"
	xSql = xSql & "  AND 出庫区分   = 2 "	' 2(生産出庫)
	xSql = xSql & "  AND 企業食材CD ='"	& vKigyoSyokuzaiCd & "'"	' 企業食材CD
	' Add -S- Rev 14.01.7
	xSql = xSql & "  AND ﾒﾆｭｰCD     = '' "  ' 空文字
	' Add -E- Rev 14.01.7
    select case cfGetSearchData(xSql,rData,False)
    case SQL_DATA_NONE
    '検索データ無し
		rKigyoCd = ""
    case SQL_NG
    'エラー
		Call csOutputLogTxt(Err.Number, "cfChkSyukkooF(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        exit function
    end select

	cfChkSyukkooF = True

End Function
%>

<%
function cfGetTaisyoNengetsu(ByVal vDate, ByRef vMonth)
'************************************************************************
'*  関数名　　: function afGetTaisyoNengetsu() 
'*  版数　　　: 001
'*  機能概要　: 対象年月取得
'*  引数　　　: vDate  : 対象日付
'*  　　　　　: vMonth : 対象年月
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2013/07/09 Ver 001 版数を001とする  by 福岡
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xKensu				'件数
	Dim xData()				'決算ﾃﾞｰﾀ
	Dim xKessanD			'決算日
	Dim xKessanM			'決算月
	Dim xNendoFlg			'年度ﾌﾗｸﾞ
	Dim xGetudoFlg			'月度ﾌﾗｸﾞ

	On Error Resume Next
	
	cfGetTaisyoNengetsu = False
	
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & Session("wk_ComCD")

	Select Case cfMkArraySearchData(xSql,xKensu,xData,False)
	Case SQL_SUCCESS
	Case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "cfGetTaisyoNengetsu(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
	'検索データ無し
		Exit Function
	End Select
		
	xKessanD = right("00" & xData(1,0),2)	'決算日
	xKessanM = right("00" & xData(0,0),2)	'決算月
	xNendoFlg = xData(2,0)					'年度ﾌﾗｸﾞ
	xGetudoFlg = xData(3,0)					'月度ﾌﾗｸﾞ
	
	'対象月度を求める
	Call csGetGetudo(vDate,xKessanD,xGetudoFlg,vMonth)
	
	cfGetTaisyoNengetsu = Frue

End Function
%>

<%
Function cfGetSqlSyokuzai(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vDate) 
'************************************************************************
'* 関数名　　: cfGetSqlSyokuzai
'* 機能概要　: VM_店舗使用食材一覧+M_企業食材のSQL取得
'* 引数　　　: vKigyoCd  : 企業CD
'*     　　　: vTenpoCd  : 店舗CD
'*     　　　: vDate     : 処理日付
'* 戻り値　　: True 成功  false 失敗
'* 備考　　　:
'* 更新履歴　: Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'************************************************************************
Dim xSql  

	xSql = xSql & "      (SELECT "
	xSql = xSql & "          企業CD             AS 企業CD "
	xSql = xSql & "       ,  店舗CD             AS 店舗CD "
	xSql = xSql & "       ,  企業食材CD         AS 企業食材CD "
	xSql = xSql & "       ,  配送部門CD         AS 配送部門CD "
	xSql = xSql & "       ,  配送区分           AS 配送区分 "
	xSql = xSql & "       ,  半製品区分         AS 半製品区分 "
	xSql = xSql & "       ,  新半製品開始日     AS 新半製品開始日 "
	xSql = xSql & "       ,    半製品原価       AS   半製品原価 "
	xSql = xSql & "       ,  新半製品原価       AS 新半製品原価 "
	xSql = xSql & "       ,  新単価開始日       AS 新単価開始日 "
	xSql = xSql & "       ,  店舗旧売価         AS 店舗旧売価 "
	xSql = xSql & "       ,  店舗新売価         AS 店舗新売価 "
	xSql = xSql & "       ,  本部旧売価         AS 本部旧売価 "
	xSql = xSql & "       ,  本部新売価         AS 本部新売価 "
	xSql = xSql & "       ,  新振替単価開始日   AS 新振替単価開始日 "
	xSql = xSql & "       ,    振替単価適用区分 AS   振替単価適用区分"
	xSql = xSql & "       ,  新振替単価適用区分 AS 新振替単価適用区分"
	xSql = xSql & "       ,    振替単価         AS   振替単価 "
	xSql = xSql & "       ,  新振替単価         AS 新振替単価 "
	xSql = xSql & "        FROM VM_店舗使用食材一覧 "
	xSql = xSql & "       WHERE 企業CD  =  "	& vKigyoCd
	xSql = xSql & "          AND 店舗CD  =  "	& vTenpoCd
	xSql = xSql & "          AND 開始日 <= '"	& vDate & "'"
	xSql = xSql & "          AND 終了日 >  '"	& vDate & "'"
	xSql = xSql & "          AND 半製品区分 = 0 "
	xSql = xSql & "     UNION "
	xSql = xSql & "       SELECT "
	xSql = xSql & "          企業CD             AS 企業CD "
	xSql = xSql & "       ,  " & vTenpoCd & "   AS 店舗CD "
	xSql = xSql & "       ,  企業食材CD         AS 企業食材CD "
	xSql = xSql & "       ,  配送部門CD         AS 配送部門CD "
	xSql = xSql & "       ,  配送区分           AS 配送区分 "
	xSql = xSql & "       ,  半製品区分         AS 半製品区分 "
	xSql = xSql & "       ,  新半製品開始日     AS 新半製品開始日 "
	xSql = xSql & "       ,    半製品原価       AS   半製品原価 "
	xSql = xSql & "       ,  新半製品原価       AS 新半製品原価 "
	xSql = xSql & "       ,  NULL               AS 新単価開始日 "
	xSql = xSql & "       ,  0                  AS 店舗旧売価 "
	xSql = xSql & "       ,  0                  AS 店舗新売価 "
	xSql = xSql & "       ,  0                  AS 本部旧売価 "
	xSql = xSql & "       ,  0                  AS 本部新売価 "
	xSql = xSql & "       ,  新振替単価開始日   AS 新振替単価開始日 "
	xSql = xSql & "       ,    振替単価適用区分 AS   振替単価適用区分"
	xSql = xSql & "       ,  新振替単価適用区分 AS 新振替単価適用区分"
	xSql = xSql & "       ,    振替単価         AS   振替単価 "
	xSql = xSql & "       ,  新振替単価         AS 新振替単価 "
	xSql = xSql & "        FROM M_企業食材 "
	xSql = xSql & "       WHERE 企業CD  =  "	& vKigyoCd
	xSql = xSql & "          AND 半製品区分 = 1 "
	xSql = xSql & "       ) "
    
	cfGetSqlSyokuzai = xSql

End function
%>

<%
function cfGetKKZKeijoKbn(ByVal vKigyoCd, ByRef rKKZKeijoKbn)
'************************************************************************
'*  関数名　　: function cfGetKKZKeijoKbn() 
'*  版数　　　: 001
'*  機能概要　: 経費科目在庫計上区分の取得
'*  引数　　　: vKigyoCd     : 企業CD
'*      　　　: rKKZKeijoKbn : 経費科目在庫計上区分
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2013/07/16 Ver 001 版数を001とする  by 福岡
'************************************************************************
Dim xSql	'SQL文

	cfGetKKZKeijoKbn = False
	
	'M_在庫ｺﾝﾄﾛｰﾙから経費科目在庫計上区分取得
	xSql = ""
	xSql = xSql & " SELECT 経費科目在庫計上区分 "
	xSql = xSql & "   FROM M_在庫ｺﾝﾄﾛｰﾙ "
	xSql = xSql & "  WHERE 企業CD=" & vKigyoCd

    select case cfGetSearchData(xSql,rKKZKeijoKbn,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		Exit Function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "cfGetKKZKeijoKbn(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	end select
	
	cfGetKKZKeijoKbn = True
	
End function
%>

<%
function cfGetKeihiKbn(ByVal vKigyoCd, ByVal vKamkouCd, ByRef rKeihiKbn)
'************************************************************************
'*  関数名　　: function cfGetKeihiKbn() 
'*  版数　　　: 001
'*  機能概要　: 経費区分の取得
'*  引数　　　: vKigyoCd     : 企業CD
'*      　　　: vKamkouCd    : 科目CD
'*      　　　: rKeihiKbn    : 経費区分
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2013/07/16 Ver 001 版数を001とする  by 福岡
'************************************************************************
Dim xSql	'SQL文

	cfGetKeihiKbn = False
	
	'M_科目から経費区分取得
	xSql = ""
	xSql = xSql & " SELECT 経費区分 "
	xSql = xSql & "   FROM M_科目 "
	xSql = xSql & "  WHERE 企業CD=" & vKigyoCd
	xSql = xSql & "    AND 科目CD=" & vKamkouCd

    select case cfGetSearchData(xSql,rKeihiKbn,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		Exit Function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(Err.Number, "cfGetKeihiKbn(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	end select
	
	cfGetKeihiKbn = True
	
End function
%>