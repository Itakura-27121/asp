<!-- vbs_vbscript.asp -->
<%
'************************************************************************
'*  モジュール名	: vbScript汎用関数
'*  機能概要		: 在庫処理共通
'*  備考			: ggi/common/vbs_vbscriptを配置(2013/08/06)
'*  更新履歴		: Rev 13.6.19 新規作成 by 福岡
'*  				: Rev 13.7.24 Param化（修正、追加）など
'*  				: 	- cfChkSyukkooF_Param、cfChkJidoSeisanF_Seisan_Param、cfChkZaikoF_Param by 高木
'*  				: Rev 13.10.7 メニュー廃棄・振替入力・棚卸入力で使用する
'*  				:             関数をParam化し、vbs_vbscript_subへ移動
'*                　: 2014/05/21 Rev 14.5.21 レシピ展開DLLオブジェクト作成処理変更 by 福岡
'*  				: Rev 14.12.16 レシピＤＬ利用に切り戻し by 鈴木
'*  				: Rev 15.2.19 在庫締処理中チェックの追加 by 末永
'*                  : Rev 15.10.22 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*			    	: Rev 22.4.22   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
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
    Const G_CON_RECDATA_JOUI_3 = 8	'上位半製品CD3

'**************************************************************
'共通変数定義
'**************************************************************
    Dim apblnOutputLmailFlg         'L_ﾒｰﾙF登録済フラグ(L_ﾒｰﾙF登録は1処理1回)
	Dim apobjRecipeDll              'レシピ展開DLL用オブジェクト
    Dim apblnCreateRecipeDllFlg     'レシピ展開DLL用オブジェクト作成済フラグ
    Dim apblnRetryPossible_tg       'SQLリトライ可能フラグ

'**************************************************************
'共通変数初期化
'**************************************************************    
    apblnOutputLmailFlg = False
    apblnCreateRecipeDllFlg = False
    apblnRetryPossible_tg = False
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
'		xSql = xSql & " (CASE WHEN ISNULL(WK." & xHonbuTenpo & "単価, 0) = 0 THEN "
		xSql = xSql & " (CASE WHEN WK." & xHonbuTenpo & "単価 IS NULL THEN "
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
Function cfGetSqlJissekiTanka(ByVal vDate, ByVal vYusenTanka, ByVal vTenpoKbn)
'************************************************************************
'*  関数名　　: Function cfGetSqlMasterTanka() 
'*  版数　　　: 001
'*  機能概要　: 自動生産時マスタ単価取得取得
'*  引数　　　: vDate      ： 処理日
'*  　　　　　: vYusenTanka： 0 (マスタ単価優先)  / 1 (在庫単価優先)
'*  　　　　　: vTenpoKbn  ： 0 (本部)            / 1 (店舗)
'*  戻り値　　: マスタ単価取得取得SQL (SELECT部)
'*  備考　　　:
'*  更新履歴　: 2014/01/24 Rev 14.1.24 新規作成 by 山村
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xHonbuTenpo			'"本部"/"店舗"
	
	If CInt(vTenpoKbn) = 0 Then
		xHonbuTenpo = "本部"
	Else
		xHonbuTenpo = "店舗"
	End If

	xSql = ""

	If vYusenTanka = 1 Then	'在庫優先の場合→G_在庫Fの最終仕入単価優先
'		xSql = xSql & " (CASE WHEN ISNULL(WK." & xHonbuTenpo & "単価, 0) = 0 THEN "
		xSql = xSql & " (CASE WHEN WK." & xHonbuTenpo & "単価 IS NULL THEN "
	End If
	'店舗/本部 単価
'	xSql = xSql & "       (CASE WHEN SYOKUZAI.配送部門CD = 0 AND "
'	xSql = xSql & "                  SYOKUZAI.配送区分   = 0 THEN "
	xSql = xSql & "       (CASE WHEN SYOKUZAI.発注配送部門CD = 0 AND  SYOKUZAI.配送区分 = 0 THEN "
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
	xSql = xSql & "                 )/ 100,2) "
	xSql = xSql & "             WHEN 1 THEN "	'1：UP額 ⇒ 本部単価＋振替単価(額)
	xSql = xSql & "               ROUND( "		'小数3位で丸め
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新半製品開始日>'" & vDate & "'" 
	xSql = xSql & "                    THEN SYOKUZAI.半製品原価 ELSE SYOKUZAI.新半製品原価 END)"
	xSql = xSql & "                  + "
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                    THEN SYOKUZAI.振替単価 "
	xSql = xSql & "                    ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "                 ,2) "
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
	xSql = xSql & "                )/ 100,2) "
	xSql = xSql & "             WHEN 1 THEN "	'1：UP額 ⇒ 店舗単価＋振替単価(額)
	xSql = xSql & "               ROUND( "		'小数3位で丸め
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新単価開始日>'" & vDate & "'" 
'	xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "                   THEN SYOKUZAI." & xHonbuTenpo & "旧売価 ELSE SYOKUZAI." & xHonbuTenpo & "新売価 END)"
	xSql = xSql & "                + "
	xSql = xSql & "                 (CASE WHEN SYOKUZAI.新振替単価開始日>'" & vDate & "' "
	xSql = xSql & "                   THEN SYOKUZAI.振替単価 "
	xSql = xSql & "                   ELSE SYOKUZAI.新振替単価 END) "
	xSql = xSql & "               ,2) "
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
	
	cfGetSqlJissekiTanka = xSql
End Function
%>

<%
Function cfGetSqlJissekiTankaTenpoKakaku(ByVal vDate, ByVal vYusenTanka)
'************************************************************************
'*  関数名　　: Function cfGetSqlJissekiTankaTenpoKakaku 
'*  版数　　　: 001
'*  機能概要　: 単価取得(店舗価格マスタの値を反映)
'*  引数　　　: vDate      ： 処理日
'*  　　　　　: vYusenTanka： 0 (マスタ単価優先)  / 1 (在庫単価優先)
'*  戻り値　　: 単価取得SQL (SELECT部)
'*  備考　　　:
'*  更新履歴　: Rev 22.4.21 新規作成 by 横尾
'************************************************************************
	Dim xSql				'SQL文字列
	
	If vYusenTanka = 1 Then	'在庫優先の場合→G_在庫Fの最終仕入単価優先
		xSql = xSql & " (CASE WHEN WK.店舗単価 IS NULL THEN "
	End If
       xSql = xSql & "ISNULL(CASE SYOKUZAI.[半製品区分]"
        xSql = xSql & " WHEN 0"
        xSql = xSql & " THEN"
        xSql = xSql & "  CASE WHEN SYOKUZAI.[発注配送部門CD] = 0 AND SYOKUZAI.[配送区分] = 0 THEN "
    	xSql = xSql & "         (CASE WHEN SYOKUZAI.[半製品区分] = 1 THEN "
	    xSql = xSql & "           (CASE WHEN SYOKUZAI.[新半製品開始日]>'" & vDate & "'" 
	    xSql = xSql & "                    THEN SYOKUZAI.[半製品原価] ELSE SYOKUZAI.[新半製品原価] END)"
	    xSql = xSql & "          ELSE "
	    xSql = xSql & "           (CASE WHEN SYOKUZAI.[新単価開始日]>'" & vDate & "'" 
	    xSql = xSql & "                    THEN SYOKUZAI.[店舗売価] END)"
	    xSql = xSql & "        END) "
        xSql = xSql & "  ELSE"
        xSql = xSql & "   CASE WHEN SYOKUZAI.[新振替単価開始日] <= '" & vDate & "'"
        xSql = xSql & "   THEN"
        xSql = xSql & "    CASE SYOKUZAI.[新振替単価適用区分]"
        xSql = xSql & "    WHEN 0 THEN ROUND(SYOKUZAI.[店舗売価] * (1 + SYOKUZAI.[新振替単価] * 0.01), 2)"
        xSql = xSql & "    WHEN 1 THEN SYOKUZAI.[店舗売価] + SYOKUZAI.[新振替単価]"
        xSql = xSql & "    WHEN 2 THEN SYOKUZAI.[新振替単価]"
        xSql = xSql & "    END"
        xSql = xSql & "   ELSE"
        xSql = xSql & "    CASE SYOKUZAI.[振替単価適用区分]"
        xSql = xSql & "    WHEN 0 THEN ROUND(SYOKUZAI.[店舗売価] * (1 + SYOKUZAI.[振替単価] * 0.01), 2)"
        xSql = xSql & "    WHEN 1 THEN SYOKUZAI.[店舗売価] + SYOKUZAI.[振替単価]"
        xSql = xSql & "    WHEN 2 THEN SYOKUZAI.[振替単価]"
        xSql = xSql & "    END"
        xSql = xSql & "   END"
        xSql = xSql & "  END"
        xSql = xSql & " WHEN 1"
        xSql = xSql & " THEN"
        xSql = xSql & "  CASE WHEN SYOKUZAI.[新半製品開始日] <= '" & vDate & "'"
        xSql = xSql & "  THEN"
        xSql = xSql & "   CASE WHEN SYOKUZAI.[配送部門CD] = 0"
        xSql = xSql & "   THEN SYOKUZAI.[新半製品原価]"
        xSql = xSql & "   ELSE"
        xSql = xSql & "    CASE WHEN SYOKUZAI.[新振替単価開始日] <= '" & vDate & "'"
        xSql = xSql & "    THEN"
        xSql = xSql & "     CASE SYOKUZAI.[新振替単価適用区分]"
        xSql = xSql & "     WHEN 0 THEN ROUND(SYOKUZAI.[新半製品原価] * (1 + SYOKUZAI.[新振替単価] * 0.01), 2)"
        xSql = xSql & "     WHEN 1 THEN SYOKUZAI.[新半製品原価] + SYOKUZAI.[新振替単価]"
        xSql = xSql & "     WHEN 2 THEN SYOKUZAI.[新振替単価]"
        xSql = xSql & "     END"
        xSql = xSql & "    ELSE"
        xSql = xSql & "     CASE SYOKUZAI.[振替単価適用区分]"
        xSql = xSql & "     WHEN 0 THEN ROUND(SYOKUZAI.[新半製品原価] * (1 + SYOKUZAI.[振替単価] * 0.01), 2)"
        xSql = xSql & "     WHEN 1 THEN SYOKUZAI.[新半製品原価] + SYOKUZAI.[振替単価]"
        xSql = xSql & "     WHEN 2 THEN SYOKUZAI.[振替単価]"
        xSql = xSql & "     END"
        xSql = xSql & "    END"
        xSql = xSql & "   END"
        xSql = xSql & "  ELSE"
        xSql = xSql & "   CASE WHEN SYOKUZAI.[配送部門CD] = 0"
        xSql = xSql & "   THEN SYOKUZAI.[半製品原価]"
        xSql = xSql & "   ELSE"
        xSql = xSql & "    CASE WHEN SYOKUZAI.[新振替単価開始日] <= '" & vDate & "'"
        xSql = xSql & "    THEN"
        xSql = xSql & "     CASE SYOKUZAI.[新振替単価適用区分]"
        xSql = xSql & "     WHEN 0 THEN ROUND(SYOKUZAI.[半製品原価] * (1 + SYOKUZAI.[新振替単価] * 0.01), 2)"
        xSql = xSql & "     WHEN 1 THEN SYOKUZAI.[半製品原価] + SYOKUZAI.[新振替単価]"
        xSql = xSql & "     WHEN 2 THEN SYOKUZAI.[新振替単価]"
        xSql = xSql & "     END"
        xSql = xSql & "    ELSE"
        xSql = xSql & "     CASE SYOKUZAI.[振替単価適用区分]"
        xSql = xSql & "     WHEN 0 THEN ROUND(SYOKUZAI.[半製品原価] * (1 + SYOKUZAI.[振替単価] * 0.01), 2)"
        xSql = xSql & "     WHEN 1 THEN SYOKUZAI.[半製品原価] + SYOKUZAI.[振替単価]"
        xSql = xSql & "     WHEN 2 THEN SYOKUZAI.[振替単価]"
        xSql = xSql & "     END"
        xSql = xSql & "    END"
        xSql = xSql & "   END"
        xSql = xSql & "  END"
        xSql = xSql & " END, 0)"

	If vYusenTanka = 1 Then	'在庫優先の場合→G_在庫Fの最終仕入単価優先
		xSql = xSql & " ELSE WK.店舗単価 END) "
	End If
	
	cfGetSqlJissekiTankaTenpoKakaku = xSql
End Function
%>

<%
Function cfCreateObjRecipeDll()
'************************************************************************
'*  関数名　　: Function cfCreateObjRecipeDll() 
'*  版数　　　: 001
'*  機能概要　: レシピ展開DLLオブジェクト作成処理
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2014/05/21 Rev 14.5.21 新規作成 by 福岡
'************************************************************************
    Dim xErrNo
    Dim xErrDescription	

	On Error Resume Next
	
	cfCreateObjRecipeDll = False

    If apblnCreateRecipeDllFlg = True Then
    	cfCreateObjRecipeDll = True
        Exit Function
    End If
    
    'オブジェクト作成
   Set apobjRecipeDll = Server.CreateObject(P_CON_COM_NAME_RECIPE) 
	If err <> 0 Then
	    xErrNo = err.number
	    xErrDescription = err.Description
	    
        If apblnOutputLmailFlg = False Then
	        Call asInsErrLog(1,"cfCreateObjRecipeDll CreateObject(vbs_vbscript.asp):" & xErrDescription, cfSetDatetime(), cfSetDatetime())
            apblnOutputLmailFlg = True
        End If
		Call csOutputLogTxt(xErrNo, "cfCreateObjRecipeDll CreateObject(vbs_vbscript.asp):" & xErrDescription, "Error", SESSION("PROCID"))
		Exit Function
	else
		Call csOutputLogTxt(0, "cfCreateObjRecipeDll CreateObject(vbs_vbscript.asp):オブジェクト作成(" & SESSION("PROCID") & ")", "Error", "RecipeDLL")
	End If

    '初期化
    Call apobjRecipeDll.Initialize(DB_CONNECTSTRING_MSSQL)	

	If err <> 0 Then
	    xErrNo = err.number
	    xErrDescription = err.Description

        If apblnOutputLmailFlg = False Then
	        Call asInsErrLog(1,"cfCreateObjRecipeDll Initialize(vbs_vbscript.asp):" & xErrDescription, cfSetDatetime(), cfSetDatetime())
            apblnOutputLmailFlg = True
        End If
		Call csOutputLogTxt(xErrNo, "cfCreateObjRecipeDll Initialize(vbs_vbscript.asp):" & xErrDescription, "Error", SESSION("PROCID"))
		Exit Function
	End If

    apblnCreateRecipeDllFlg = True

	cfCreateObjRecipeDll = True

End Function
%>

<%
Sub csDisposeObjRecipeDll()
'************************************************************************
'*  関数名　　: Sub csDisposeObjRecipeDll() 
'*  版数　　　: 001
'*  機能概要　: レシピ展開DLLオブジェクト破棄処理
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2014/05/21 Rev 14.5.21 新規作成 by 福岡
'************************************************************************
    If apblnCreateRecipeDllFlg = False Then Exit Sub
    Set apobjRecipeDll = Nothing
	Call csOutputLogTxt(0, "csDisposeObjRecipeDll CreateObject(vbs_vbscript.asp):オブジェクト破棄(" & SESSION("PROCID") & ")", "Error", "RecipeDLL")

End Sub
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
'*          　: 2014/03/04 Rev 14.3.4  オブジェクト解放処理追加 by 福岡
'*          　: 2014/05/20 Rev 14.5.20 レシピ展開有無チェック追加 by 原田
'*          　: 2014/05/20 Rev 14.5.20 L_メールFへの登録処理追加 by 原田
'************************************************************************
	Dim	xResult
	Dim xMessage
	Dim xStartTime
	Dim xEndTime
    Dim xErrNo
    Dim xErrDescription	
    Dim xIsExistRecipe

'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
' ローカル用
'	cfEsecExpandRecipe = True
'	Exit Function
'!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
	
	On Error Resume Next

	cfEsecExpandRecipe = False
	
	'開始時間取得
	xStartTime = cfSetDatetime()		
	If CInt(vKbn) = 1 Then	    				
		' ■ レシピ展開有無チェック（半製品)	
		If afRecipeCheck_h(vKigyoCd, vTenpoCd, vSyokuzaiMenuCd) Then 
		    cfEsecExpandRecipe = True
		    Exit Function
		End If

        '未作成の場合レシピ展開DLLのオブジェクト作成
		If apblnCreateRecipeDllFlg = False Then
            If cfCreateObjRecipeDll() = False Then Exit Function
        End If

   	    ' ■ 半製品のレシピ展開処理を実行
   		xMessage = "apobjRecipeDll.ExpandRecipe_Hanseihin(""" & Session.SessionID & """, """ & vCreateDate & """, " & vKigyoCd & ", " & vTenpoCd & ", """ & vSyokuzaiMenuCd & """)"

    	xResult = apobjRecipeDll.ExpandRecipe_Hanseihin(Session.SessionID, vCreateDate, vKigyoCd, vTenpoCd, vSyokuzaiMenuCd)
	Else
		' ■ レシピ展開有無チェック
		If afRecipeCheck(vKigyoCd, vGyotaiCd, vTenpoCd, vSyokuzaiMenuCd) Then		    
		    cfEsecExpandRecipe = true
		    Exit Function
		End If
		
        '未作成の場合レシピ展開DLLのオブジェクト作成
		If apblnCreateRecipeDllFlg = False Then
            If cfCreateObjRecipeDll() = False Then Exit Function
        End If
	
        ' ■ メニューのレシピ展開処理を実行
		xMessage = "apobjRecipeDll.ExpandRecipe_Menu(""" & Session.SessionID & """, """ & vCreateDate & """, " & vKigyoCd & ", " & vGyotaiCd & ", " & vTenpoCd & ", """ & vSyokuzaiMenuCd & """)"

		xResult = apobjRecipeDll.ExpandRecipe_Menu(Session.SessionID, vCreateDate, vKigyoCd, vGyotaiCd, vTenpoCd, vSyokuzaiMenuCd)
	End If
    
    '終了時間取得
    xEndTime = cfSetDatetime()
    
	If err = 0 Then
		xMessage = xMessage & "Result=[" & xResult & "]"
	End If	

	If err <> 0 or xResult <> 0 Then
	    xErrNo = err.number
	    xErrDescription = err.Description
	    
        If apblnOutputLmailFlg = False Then
	        Call asInsErrLog(1,"cfEsecExpandRecipe(vbs_vbscript.asp):" & xErrDescription & "【DLL】" & xMessage, xStartTime, xEndTime)
            apblnOutputLmailFlg = True
        End If
		Call csOutputLogTxt(xErrNo, "cfEsecExpandRecipe(vbs_vbscript.asp):" & xErrDescription & "【DLL】" & xMessage, "Error", SESSION("PROCID"))
		Exit Function
	End If
			
	cfEsecExpandRecipe = True

End Function
%>

<%
function afRecipeCheck(ByVal vKigyoCd, ByVal vGyotaiCd, ByVal vTenpoCd, ByVal vSyokuzaiMenuCd)
'************************************************************************
'*  関数名　　: function afRecipeCheck() 
'*  版数　　　: 001
'*  機能概要　: レシピ展開有無チェック
'*  引数　　　: vKigyoCd        : 企業CD
'*            : vGyotaiCd       : 業態CD
'*      　　　: vTenpoCd        : 店舗CD
'*      　　　: vSyokuzaiMenuCd : ﾒﾆｭｰCD
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2014/05/20 Ver 001 版数を001とする  by 原田
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xSql	'SQL文
Dim xResultCode
	afRecipeCheck = False
	
	'TMP_レシピ展開_メニューから展開済みレコードを取得
	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	xSql = xSql & "   FROM TMP_レシピ展開_メニュー "
	xSql = xSql & "  WHERE 企業CD=" & vKigyoCd
	xSql = xSql & "    AND 業態CD=" & vGyotaiCd
	xSql = xSql & "    AND 店舗CD=" & vTenpoCd
	xSql = xSql & "    AND ﾒﾆｭｰCD='" & vSyokuzaiMenuCd & "'"

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, vKigyoCd, "afRecipeCheck(vbs_vbscript.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
	    afRecipeCheck = True
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        Exit Function
    End Select

End function
%>

<%
function afRecipeCheck_h(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vH_SyokuzaiCd)
'************************************************************************
'*  関数名　　: function afRecipeCheck_h() 
'*  版数　　　: 001
'*  機能概要　: レシピ展開有無チェック（半製品）
'*  引数　　　: vKigyoCd        : 企業CD
'*      　　　: vTenpoCd        : 店舗CD
'*      　　　: vH_SyokuzaiCd   : 半製品企業食材CD
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2014/05/20 Ver 001 版数を001とする  by 原田
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xSql	'SQL文
Dim xResultCode
	afRecipeCheck_h = False
	
	'TMP_レシピ展開_半製品から展開済みレコードを取得
	xSql = ""
	xSql = xSql & " SELECT 企業CD "
	xSql = xSql & "   FROM TMP_レシピ展開_半製品 "
	xSql = xSql & "  WHERE 企業CD=" & vKigyoCd	
	xSql = xSql & "    AND 店舗CD=" & vTenpoCd
	xSql = xSql & "    AND 半製品企業食材CD='" & vH_SyokuzaiCd & "'"

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, vKigyoCd, "afRecipeCheck_h(vbs_vbscript.asp)", SESSION("PROCID"), false)
    Select Case xResultCode
    Case SQL_SUCCESS
	    afRecipeCheck_h = True
    Case SQL_DATA_NONE
		Exit Function
    Case Else
        'SQL_NG
        Exit Function
    End Select
	
	afRecipeCheck_h = True
	
End function
%>

<%
Sub asInsErrLog(pFlg,pErrMsg,vStartTime,vEndTime)
'*******************************************************************************************************************
'*  関数名      : function asInsErrLog()
'*  版数        : 001
'*  機能概要    : ログを書き込む
'*  引数        : pFlg 1:レポート 2:ＳＱＬ   pErrMsg :SQL文,ｴﾗｰﾒｯｾｰｼﾞ等
'*  戻り値      : なし
'*  備考        :
'*  更新履歴    : 2014/05/20 Ver 001 版数を001とする  by 原田
'*******************************************************************************************************************
Dim xSql
Dim errConnect		'Connectionオブジェクト
Dim errRs			'RecordSetオブジェクト	
Dim WshNetwork
Dim xIdx
Dim xLine
Dim xMsg(5)

Const CON_TITLE=0
Const CON_MSG1=1
Const CON_MSG2=2
Const CON_MSG3=3
Const CON_MSG4=4
Const CON_MSG5=5

	on error resume next

	pErrMsg=replace(replace(pErrMsg,"'",""),"""","")
	'DB接続
	select case Session("DB_TYPE")
	case "SQLserver"
	'SQLServer用
		Set errConnect = CreateObject("ADODB.Connection")

		errConnect.Provider = "SQLOLEDB"
		errConnect.ConnectionString = Session("DB_CONNECTSTRING_MSSQL")
		errConnect.Open

		Set errRs=server.CreateObject ("ADODB.Recordset")
	end select

	Set WshNetwork = CreateObject("WScript.Network")
		
	xMsg(CON_TITLE)="～レシピ展開_異常終了～"
	xMsg(CON_MSG1) ="【メッセージ】：データ更新処理で以下のエラーが発生しました"
	xMsg(CON_MSG2) ="【エラー内容】：" & leftb(pErrMsg,2000)
	xMsg(CON_MSG3) ="【処理開始時間】：" & vStartTime
	xMsg(CON_MSG4) ="【処理終了時間】：" & vEndTime
    xMsg(CON_MSG5) ="【メッセージ】：データ更新処理は、上記エラーの為失敗しました。"
    
	Set WshNetwork = Nothing
	
	for xIdx=0 to ubound(xMsg) 
		if xIdx=ubound(xMsg) then
			xLine=99999
		else
			xLine=xIdx
		end if	
		'システム管理者（企業名）をはずすと携帯メール（送信区分=2）へのメール送信が可能
		xSql = "Insert into L_ﾒｰﾙF(ﾒｰﾙｱﾄﾞﾚｽ,ProgramID,ﾌｧｲﾙ名,行番号,企業名,営業所名,ﾒｯｾｰｼﾞ) "
		xSql = xSql & "select ASP担当ﾒｰﾙｱﾄﾞﾚｽ,'" & Session("PROCID") & "',''," & xLine & ",'',''"
		xSql = xSql & ",'" & xMsg(xIdx) & "' FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	
		errConnect.execute(xSql)
    next

	'DB接続解除
	Set errRs = Nothing
	errConnect.Close
	Set errConnect = Nothing

	on error goto 0
	
End Sub 
%>

<%
Function cfLockRecipe(ByVal vKbn, ByVal vKigyoCd, ByVal vTenpoCd, ByVal vSyokuzaiMenuCd, ByVal vDate, ByRef rDataCnt)
'************************************************************************
'*  関数名　　: Function cfLockRecipe() 
'*  版数　　　: 001
'*  機能概要　: 半製品レシピ展開処理
'*  引数　　　: vKbn              ： 1:半製品 / 2:メニュー
'*  　　　　　: vKigyoCd          ： 企業CD
'*  　　　　　: vTenpoCd	      ： 店舗CD
'*  　　　　　: vSyokuzaiMenuCd   ： 企業食材CD(半製品時)/メニューCD(メニュー時)
'*  　　　　　: vDate	          ： 処理日
'*  　　　　　: rDataCnt          ： 処理ﾃﾞｰﾀ件数(OUT)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim	xSql
Dim	xTableNm
Dim xColmnNm
Dim xResultCode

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
    xResultCode = cfExecuteSql_CPT(xSql, Nothing, rDataCnt, "cfLockRecipe(vbs_vbscript.asp)", SESSION("PROCID"), False)
    If xResultCode <> SQL_SUCCESS Then
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Exit Function
    End If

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
'*  更新履歴　: 2013/10/07 Rev 13.10.7 afGetSyokuzaiSqlSubQueryを使用するよう変更
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xRecipeData()		'レシピ展開データ
	Dim xRecipeCnt			'レシピ展開データ件数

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
' Upd -S- Rev 13.10.7
'	xSql = xSql & "LEFT JOIN " &   cfGetSqlSyokuzai(vKigyoCd, vTenpoCd, vDate) & " SYOKUZAI "
	xSql = xSql & "LEFT JOIN " &   afGetSyokuzaiSqlSubQuery(vKigyoCd, vTenpoCd, vDate) & " SYOKUZAI "
' Upd -E- Rev 13.10.7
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
'*           : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xSql  
Dim xCnt
Dim xTemp
Dim xResultCode 

cfGetTenpoKbn = False

    '店舗区分の取得
    
	xSql = ""
    xSql = xSql & "SELECT M_店舗.店舗区分"
    xSql = xSql & "  FROM M_店舗"
    xSql = xSql & " WHERE M_店舗.企業CD = " & vKigyoCd
    xSql = xSql & "   AND M_店舗.店舗CD = " & vTenpoCd

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, rTenpoKbn, "cfGetTenpoKbn(vbs_vbscript.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
        cfGetTenpoKbn = True
    Case SQL_DATA_NONE
        Call csOutputLogTxt(Err.Number, "cfGetTenpoKbn(vbs_vbscript.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
        apblnRetryPossible_tg = False
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
    End Select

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
'*           : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
Dim xSql  
Dim xKeyCd 
Dim xTenpoKbn
Dim xResultCode

cfChkExecJidouSeisan = False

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

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, xKeyCd, "cfChkExecJidouSeisan(vbs_vbscript.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    '検索データ無し
		xKeyCd = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Exit Function
    End Select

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
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
    Dim xResultCode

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
	xSql = xSql & ", 上位半製品CD3 "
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
	xSql = xSql & ", 上位半製品CD3 "

    xResultCode = cfSelectArrayData_CPT(xSql, Nothing, rCnt, rData, "cfGetTmpRecipe(vbs_vbscript.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Exit Function
    End Select

	cfGetTmpRecipe = True

End Function
%>

<%
Function cfChkZaikoF_Param(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vBumonCd, ByVal vKigyoSyokuzaiCd, ByRef rRecCnt, ByVal vblnLogFlg)
'************************************************************************
'*  関数名　　: Function cfChkZaikoF_Param() 
'*  機能概要　: G_在庫Fの存在チェック
'*  引数　　　: vKigyoCd                 ： 企業CD
'*  　　　　　: vTenpoCd	             ： 店舗CD
'*  　　　　　: vBumonCd	             ： 部門CD
'*  　　　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rRecCnt                  ： 取得データ件数(OUT)
'*            : ByVal vblnLogFlg         ： デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*  		  : Rev 13.7.24 Param化 by 高木
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xResultCode

	cfChkZaikoF_Param = False

	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_在庫F "
	xSql = xSql & "WHERE 企業CD     = ?"
	xSql = xSql & "  AND 店舗CD     = ?"
	xSql = xSql & "  AND 部門CD     = ?"
	xSql = xSql & "  AND 企業食材CD = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)			'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vBumonCd, 4, 0)			'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)	'-- 企業食材CD…Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfChkZaikoF_Param(vbs_vbscript.asp)", SESSION("PROCID"), vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Set xParameterList = Nothing
        Exit Function
    End Select

	rRecCnt = xTempCnt

	Set xParameterList = Nothing

	cfChkZaikoF_Param = True

End Function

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
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xResultCode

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

    xResultCode = cfSelectFirstData_CPT(xSql, Nothing, rData, "cfChkSeisanNyuukoF(vbs_vbscript.asp)", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    '検索データ無し
		rKigyoCd = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Exit Function
    End Select

	cfChkSeisanNyuukoF = True

End Function

Function cfChkSyukkooF_Param(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vBumonCd, ByVal vDate, _
								ByVal vOutKbn,ByVal vMenuCd, ByVal vKigyoSyokuzaiCd, ByRef rRecCnt, ByVal vblnLogFlg)
'************************************************************************
'*  関数名　　: Function cfChkSyukkooF_Param() 
'*  機能概要　: G_出庫Fの存在チェック
'*  引数　　　: vKigyoCd                 ： 企業CD
'*  　　　　　: vTenpoCd	             ： 店舗CD
'*  　　　　　: vBumonCd	             ： 部門CD
'*  　　　　　: vDate                    ： 生産日
'*  　　　　　: vOutKbn                  ： 出庫区分
'*  　　　　　: vMenuCd                  ：  ﾒﾆｭｰCD
'*  　　　　　: vKigyoSyokuzaiCd         ： 企業食材CD
'*  　　　　　: rRecCnt                  ： 取得データ件数(OUT)
'*            : ByVal vblnLogFlg         ： デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: 2013/06/19 Rev 13.6.19 新規作成 by 福岡
'*  		  : Rev 13.7.24 引数「出庫区分」を追加＋Param化など by 高木
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode

	cfChkSyukkooF_Param = False
	
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_出庫F "
	xSql = xSql & "WHERE 企業CD     = ?"
	xSql = xSql & "  AND 店舗CD     = ?"
	xSql = xSql & "  AND 部門CD     = ?"
	xSql = xSql & "  AND 出庫日     = ?"
	xSql = xSql & "  AND 出庫区分   = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)		    '-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)		    '-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vBumonCd, 4, 0)		    '-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vDate, 10)			    '-- 生産日…Varchar(10)
	Call xParameterList.AddNumeric(vOutKbn, 1, 0)			'-- 出庫区分…Numeric(1, 0)
	If vMenuCd <> "" Then
	    xSql = xSql & "  AND ﾒﾆｭｰCD = ?"
	    Call xParameterList.AddVarchar(vMenuCd, 20)         '-- 企業食材CD…Varchar(13)
    End If	
	xSql = xSql & "  AND 企業食材CD = ?"
	Call xParameterList.AddVarchar(vKigyoSyokuzaiCd, 13)    '-- 企業食材CD…Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfChkSyukkooF_Param(vbs_vbscript.asp)", SESSION("PROCID"), vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Set xParameterList = Nothing
        Exit Function
    End Select

	rRecCnt = xTempCnt

	Set xParameterList = Nothing

	cfChkSyukkooF_Param = True

End Function

Function cfChkJidoSeisanF_Seisan_Param(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vBumonCd, ByVal vDate, _
								ByVal vHanSyokuzaiCd, ByVal vInOutKbn, ByVal vSyokuzaiCd, ByRef rRecCnt, _
								ByVal vblnLogFlg)
'************************************************************************
'*  関数名　　: Function cfChkJidoSeisanF_Seisan_Param() 
'*  機能概要　: G_自動生産F_生産の存在チェック
'*  引数　　　: vKigyoCd                ： 企業CD
'*  　　　　　: vTenpoCd	            ： 店舗CD
'*  　　　　　: vBumonCd	            ： 部門CD
'*  　　　　　: vDate                   ： 生産日
'*  　　　　　: vHanSyokuzaiCd			： 半製品企業食材CD
'*            : vInOutKbn				： 入出庫区分（1:入庫 2:出庫）
'*  　　　　　: vSyokuzaiCd         	： 企業食材CD
'*  　　　　　: rRecCnt                 ： 取得データ件数(OUT)
'*            : ByVal vblnLogFlg        ： デバッグログ出力フラグ(True時のみデバッグログ出力)(IN)
'*  戻り値　　: True : 正常 False : 異常
'*  備考　　　:
'*  更新履歴　: Rev 13.7.24 新規作成 by 高木
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql				'SQL文字列
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
    Dim xResultCode

	cfChkJidoSeisanF_Seisan_Param = False
	
	Set xParameterList = New ParameterList

	xSql = ""
	xSql = xSql & "SELECT 企業CD "
	xSql = xSql & "FROM "
	xSql = xSql & "  G_自動生産F_生産 "
	xSql = xSql & "WHERE 企業CD     = ?"
	xSql = xSql & "  AND 店舗CD     = ?"
	xSql = xSql & "  AND 部門CD     = ?"
	xSql = xSql & "  AND 生産日     = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0)			'-- 企業CD…Numeric(8, 0)
	Call xParameterList.AddNumeric(vTenpoCd, 4, 0)			'-- 店舗CD…Numeric(4, 0)
	Call xParameterList.AddNumeric(vBumonCd, 4, 0)			'-- 部門CD…Numeric(4, 0)
	Call xParameterList.AddVarchar(vDate, 10)				'-- 生産日…Varchar(10)

	If vHanSyokuzaiCd <> "" Then
		xSql = xSql & "  AND 半製品企業食材CD = ?"
		Call xParameterList.AddVarchar(vHanSyokuzaiCd, 13)	'-- 半製品企業食材CD…Varchar(13)
	End If

	xSql = xSql & "  AND 入出庫区分 = ?"
	xSql = xSql & "  AND 企業食材CD = ?"
	Call xParameterList.AddNumeric(vInOutKbn, 1, 0)			'-- 入出庫区分…Numeric(1, 0)
	Call xParameterList.AddVarchar(vSyokuzaiCd, 13)			'-- 企業食材CD…Varchar(13)

    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xTempCnt, xTempTbl, "cfChkJidoSeisanF_Seisan_Param(vbs_vbscript.asp)", SESSION("PROCID"), vblnLogFlg)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Set xParameterList = Nothing
        Exit Function
    End Select

	rRecCnt = xTempCnt
	
	Set xParameterList = Nothing

	cfChkJidoSeisanF_Seisan_Param = True

End Function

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

Function afGetSyokuzaiSqlSubQuery(ByVal vKigyoCd, ByVal vTenpoCd, ByVal vDate) 
'************************************************************************
'* 関数名		: afGetSyokuzaiSqlSubQuery
'* 機能概要		: 店舗使用食材一覧+M_企業食材のSQL取得
'* 引数			: vKigyoCd  : 企業CD
'*				: vTenpoCd  : 店舗CD
'*				: vDate     : 処理日付
'* 戻り値		: True 成功  false 失敗
'* 備考　　　	: cfGetSqlSyokuzai関数複写（VM_店舗使用食材一覧をASPの共通関数に変更）
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*				: Rev 14.12.2 On error Resume Nextの追加 by 末永
'*              : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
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
	xSql = xSql & "        FROM (" & cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai()
''	xSql = xSql & "        FROM (" & cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Default()
	xSql = xSql & "				) 店舗使用食材一覧"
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
    
	afGetSyokuzaiSqlSubQuery = xSql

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

Function cfGetZaikoShimeShoriChuGatsudo(ByVal vKigyoCd, ByRef rZaikoShimeShoriChuGatsudo)
'************************************************************************
'*  関数名　　: Function cfGetZaikoShimeShoriChuGatsudo() 
'*  機能概要　: 在庫締処理中の月度を取得
'*  引数　　　: vKigyoCd ： 対象企業CD
'*  　　　　　: rZaikoShimeShoriChuGatsudo ： 在庫締処理中月度(yyyy/mm)
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　: 在庫締処理中ではない場合、rZaikoShimeShoriChuGatsudoは空文字を返す
'*            : tgf200に同様の処理が存在します
'*  更新履歴　: Rev 15.2.19 新規作成 by 末永
'*            : Rev 15.10.21 No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
	Dim xSql
	Dim xParameterList
    Dim xResultCode
	
	cfGetZaikoShimeShoriChuGatsudo = False
	
	Set xParameterList = New ParameterList
	
	'G_在庫締管理Fから在庫締処理中月度を取得
	xSql = ""
	xSql = xSql & " SELECT MAX(締年月) "
	xSql = xSql & " FROM G_在庫締管理F "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(vKigyoCd, 8, 0) '企業CD…Numeric(8, 0)
	xSql = xSql & " AND 処理ｽﾃｰﾀｽ = 1"

    xResultCode = cfSelectFirstData_CPT(xSql, xParameterList, rZaikoShimeShoriChuGatsudo, "cfGetZaikoShimeShoriChuGatsudo(vbs_vbscript.asp):", SESSION("PROCID"), False)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        rZaikoShimeShoriChuGatsudo = ""
    Case Else
        'SQL_NG
        apblnRetryPossible_tg = cfSystemRetryPossible(xResultCode)
        Set xParameterList = Nothing
        Exit Function
    End Select

	Set xParameterList = Nothing
	
	cfGetZaikoShimeShoriChuGatsudo = True
	
End Function
%>