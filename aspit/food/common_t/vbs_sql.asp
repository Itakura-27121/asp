<!-- Rev 22.11.19 vbs_sql.asp -->
<%
'************************************************************************
'*  モジュール名    : 共通SQL関数
'*  機能概要        : 
'*  備考            : 
'*  更新履歴        : 2011/06/09 Ver 001 版数を001とする by 鈴木
'*                  : Rev 13.7.24 VIEW⇒ASP対応
'*                  :   - cfGetTenpoShiyoSyokuzaiSqlSubQuery()
'*                  :   - cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Default()
'*                  :   - cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai() by 高木
'*                  : Rev 14.2.21 cfGetGyotaiHacchuSqlSubQuery 追加
'*                  :             cfGetTenpoHacchuSqlSubQuery  追加 by 原田
'*                  : Rev 15.1.28 以下の関数を削除(個別処理化) by 福岡
'*                  :   - cfGetGyotaiHacchuSqlSubQuery()
'*                  :   - cfGetTenpoHacchuSqlSubQuery()
'*                  : Rev 15.2.5  「取扱終了日_在庫」項目追加 by 末永
'*                  : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*                  : Rev 22.11.19  V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************

Function cfGetTenpoShiyoSyokuzaiSqlSubQuery()
'************************************************************************
'*  関数名      : Function cfGetTenpoShiyoSyokuzaiSqlSubQuery()
'*  機能概要    : 店舗使用食材のサブクエリを生成
'*  引数        : なし
'*  戻り値      : SQL文字列
'*  備考        : VM_店舗使用食材を共通関数化（「ロス管理対象区分、新半製品開始日」項目追加）
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 15.2.5  「取扱終了日_在庫」項目追加 by 末永
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************
	Dim xSql
	
	xSql = ""
	xSql = xSql & " SELECT VM_企業店舗食材WK.企業CD "
	xSql = xSql & "      , VM_企業店舗食材WK.企業名称 "
	xSql = xSql & "      , VM_企業店舗食材WK.店舗CD "
	xSql = xSql & "      , VM_企業店舗食材WK.店舗名称 "
	xSql = xSql & "      , VM_企業店舗食材WK.FAX番号 "
	xSql = xSql & "      , VM_企業店舗食材WK.企業食材CD "
	xSql = xSql & "      , VM_企業店舗食材WK.企業食材名称 "
	xSql = xSql & "      , VM_企業店舗食材WK.企業食材ｶﾅ名称 "
	xSql = xSql & "      , VM_企業店舗食材WK.半製品区分 "
	xSql = xSql & "      , VM_企業店舗食材WK.新仕入先開始日 "
	xSql = xSql & "      , M_業者企業食材.業者CD AS 仕入先CD "
	xSql = xSql & "      , M_業者企業食材.業者食材CD "
	xSql = xSql & "      , M_業者企業食材.業者食材名称 "
	xSql = xSql & "      , M_業者企業食材.業者食材ｶﾅ名称 "
	xSql = xSql & "      , M_業者企業食材.規格 "
	xSql = xSql & "      , M_業者企業食材.規格ｶﾅ名称 "
	xSql = xSql & "      , M_業者企業食材.取扱開始日 "
	xSql = xSql & "      , " & cfGetMinVarchar3("VM_企業店舗食材WK.取扱終了日_発注仕入", "M_業者企業食材.取扱終了日", "M_業者企業食材.取引終了日", "'9999/99/99'") & " AS 取扱終了日 "
	xSql = xSql & "      , M_業者企業食材.新単価開始日 "
	xSql = xSql & "      , M_業者企業食材.本部旧売価 "
	xSql = xSql & "      , M_業者企業食材.本部新売価 "
	xSql = xSql & "      , M_業者企業食材.店舗旧単価適用区分 "
	xSql = xSql & "      , M_業者企業食材.店舗新単価適用区分 "
	xSql = xSql & "      , CASE WHEN (FC区分 = 1 AND VM_企業店舗食材WK.配送部門CD = 0) OR (配送FC = 1 AND VM_企業店舗食材WK.配送部門CD <> 0) "
	xSql = xSql & "             THEN CASE M_業者企業食材.店舗旧単価適用区分 "
	xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
	xSql = xSql & "                       ELSE M_業者企業食材.店舗旧売価 END "
	xSql = xSql & "             ELSE M_業者企業食材.本部旧売価 "
	xSql = xSql & "         END AS 店舗旧売価 "
	xSql = xSql & "      , CASE WHEN (FC区分 = 1 AND VM_企業店舗食材WK.配送部門CD = 0) OR (配送FC = 1 AND VM_企業店舗食材WK.配送部門CD <> 0) "
	xSql = xSql & "             THEN CASE M_業者企業食材.店舗新単価適用区分  "
	xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
	xSql = xSql & "                       ELSE M_業者企業食材.店舗新売価 END "
	xSql = xSql & "             ELSE M_業者企業食材.本部新売価 "
	xSql = xSql & "         END 店舗新売価 "
	xSql = xSql & "      , M_業者企業食材.前回本部旧売価 "
	xSql = xSql & "      , M_業者企業食材.前回本部新売価 "
	xSql = xSql & "      , M_業者企業食材.前回店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.前回店舗新売価 "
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
	xSql = xSql & "      , M_業者企業食材.単価単位 "
	xSql = xSql & "      , M_業者企業食材.発注入数 "
	xSql = xSql & "      , M_業者企業食材.発注単位 "
	xSql = xSql & "      , M_業者企業食材.消費税区分 "
	xSql = xSql & "      , M_業者企業食材.発注区分 "
	xSql = xSql & "      , M_業者企業食材.諸口区分 "
	xSql = xSql & "      , M_業者企業食材.相場品区分 "
	xSql = xSql & "      , M_業者企業食材.新二次店開始日 "
	xSql = xSql & "      , M_業者企業食材.二次店仕入先CD "
	xSql = xSql & "      , M_業者企業食材.新二次店仕入先CD AS 二次店新仕入先CD "
	xSql = xSql & "      , M_業者企業食材.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , M_業者企業食材.自動検品区分 "
	xSql = xSql & "      , 新M_業者企業食材.業者CD AS 新仕入先CD "
	xSql = xSql & "      , 新M_業者企業食材.業者食材CD AS 新業者食材CD "
	xSql = xSql & "      , 新M_業者企業食材.業者食材名称 新業者食材名称  "
	xSql = xSql & "      , 新M_業者企業食材.業者食材ｶﾅ名称 新業者食材ｶﾅ名称 "
	xSql = xSql & "      , 新M_業者企業食材.規格	新規格 "
	xSql = xSql & "      , 新M_業者企業食材.規格ｶﾅ名称 新規格ｶﾅ名称 "
	xSql = xSql & "      , 新M_業者企業食材.取扱開始日 新取扱開始日 "
	xSql = xSql & "      , " & cfGetMinVarchar3("VM_企業店舗食材WK.取扱終了日_発注仕入", "新M_業者企業食材.取扱終了日", "新M_業者企業食材.取引終了日", "'9999/99/99'") & " AS 新取扱終了日 "
	xSql = xSql & "      , 新M_業者企業食材.新単価開始日 新新単価開始日 "
	xSql = xSql & "      , 新M_業者企業食材.本部旧売価 新本部旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.本部新売価 新本部新売価 "
	xSql = xSql & "      , 新M_業者企業食材.店舗旧単価適用区分 新店舗旧単価適用区分 "
	xSql = xSql & "      , 新M_業者企業食材.店舗新単価適用区分 新店舗新単価適用区分 "
	xSql = xSql & "      , CASE WHEN (FC区分 = 1 AND VM_企業店舗食材WK.配送部門CD = 0) OR (配送FC = 1 AND VM_企業店舗食材WK.配送部門CD <> 0) "
	xSql = xSql & "             THEN CASE 新M_業者企業食材.店舗旧単価適用区分  "
	xSql = xSql & "                       WHEN 0 THEN ROUND(新M_業者企業食材.本部旧売価*(1+新M_業者企業食材.店舗旧売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN 新M_業者企業食材.店舗旧売価+新M_業者企業食材.本部旧売価 "
	xSql = xSql & "                       ELSE 新M_業者企業食材.店舗旧売価 END "
	xSql = xSql & "             ELSE 新M_業者企業食材.本部旧売価 "
	xSql = xSql & "         END 新店舗旧売価 "
	xSql = xSql & "      , CASE WHEN (FC区分 = 1 AND VM_企業店舗食材WK.配送部門CD = 0) OR (配送FC = 1 AND VM_企業店舗食材WK.配送部門CD <> 0) "
	xSql = xSql & "             THEN CASE 新M_業者企業食材.店舗新単価適用区分 "
	xSql = xSql & "                       WHEN 0 THEN ROUND(新M_業者企業食材.本部新売価*(1+新M_業者企業食材.店舗新売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN 新M_業者企業食材.店舗新売価+新M_業者企業食材.本部新売価 "
	xSql = xSql & "                       ELSE 新M_業者企業食材.店舗新売価 END "
	xSql = xSql & "             ELSE 新M_業者企業食材.本部新売価 "
	xSql = xSql & "         END 新店舗新売価 "
	xSql = xSql & "      , 新M_業者企業食材.前回本部旧売価 新前回本部旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.前回本部新売価 新前回本部新売価 "
	xSql = xSql & "      , 新M_業者企業食材.前回店舗旧売価 新前回店舗旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.前回店舗新売価 新前回店舗新売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者本部旧売価 新業者本部旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者本部新売価 新業者本部新売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者店舗旧売価 新業者店舗旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者店舗新売価 新業者店舗新売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者前回本部旧売価 新業者前回本部旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者前回本部新売価 新業者前回本部新売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者前回店舗旧売価 新業者前回店舗旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者前回店舗新売価 新業者前回店舗新売価 "
	xSql = xSql & "      , 新M_業者企業食材.業者店舗旧単価適用区分 新業者店舗旧単価適用区分 "
	xSql = xSql & "      , 新M_業者企業食材.業者店舗新単価適用区分 新業者店舗新単価適用区分 "
	xSql = xSql & "      , 新M_業者企業食材.単価単位 新単価単位 "
	xSql = xSql & "      , 新M_業者企業食材.発注入数 新発注入数 "
	xSql = xSql & "      , 新M_業者企業食材.発注単位 新発注単位 "
	xSql = xSql & "      , 新M_業者企業食材.消費税区分 新消費税区分 "
	xSql = xSql & "      , 新M_業者企業食材.発注区分 新発注区分 "
	xSql = xSql & "      , 新M_業者企業食材.諸口区分 新諸口区分 "
	xSql = xSql & "      , 新M_業者企業食材.相場品区分 新相場品区分 "
	xSql = xSql & "      , 新M_業者企業食材.新二次店開始日 新新二次店開始日 "
	xSql = xSql & "      , 新M_業者企業食材.二次店仕入先CD 新二次店仕入先CD "
	xSql = xSql & "      , 新M_業者企業食材.新二次店仕入先CD 新二次店新仕入先CD "
	xSql = xSql & "      , 新M_業者企業食材.配送ﾊﾟﾀｰﾝCD 新配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , 新M_業者企業食材.自動検品区分 新自動検品区分 "
	xSql = xSql & "      , VM_企業店舗食材WK.大分類CD "
	xSql = xSql & "      , VM_企業店舗食材WK.中分類CD "
	xSql = xSql & "      , VM_企業店舗食材WK.配送区分 "
	xSql = xSql & "      , CASE WHEN VM_企業店舗食材WK.配送部門CD = VM_企業店舗食材WK.店舗CD THEN 0 ELSE VM_企業店舗食材WK.配送部門CD END AS 配送部門CD "
	xSql = xSql & "      , VM_企業店舗食材WK.調理単位CD "
	xSql = xSql & "      , VM_企業店舗食材WK.廃棄率 "
	xSql = xSql & "      , VM_企業店舗食材WK.仕入区分 "
	xSql = xSql & "      , VM_企業店舗食材WK.経費区分 "
	xSql = xSql & "      , VM_企業店舗食材WK.棚番CD "
	xSql = xSql & "      , VM_企業店舗食材WK.本部在庫単位 "
	xSql = xSql & "      , VM_企業店舗食材WK.本部発注単位 "
	xSql = xSql & "      , VM_企業店舗食材WK.本部入数 "
	xSql = xSql & "      , VM_企業店舗食材WK.振替単価 "
	xSql = xSql & "      , VM_企業店舗食材WK.振替単価適用区分 "
	xSql = xSql & "      , VM_企業店舗食材WK.新振替単価 "
	xSql = xSql & "      , VM_企業店舗食材WK.新振替単価適用区分 "
	xSql = xSql & "      , VM_企業店舗食材WK.新振替単価開始日 "
	xSql = xSql & "      , VM_企業店舗食材WK.半製品原価 "
	xSql = xSql & "      , VM_企業店舗食材WK.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , VM_企業店舗食材WK.更新日付 "
	xSql = xSql & "      , M_業者企業食材.店舗旧売価 元店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.店舗新売価 元店舗新売価 "
	xSql = xSql & "      , 新M_業者企業食材.店舗旧売価 新元店舗旧売価 "
	xSql = xSql & "      , 新M_業者企業食材.店舗新売価 新元店舗新売価 "
	xSql = xSql & "      , VM_企業店舗食材WK.調理倍率 "
	xSql = xSql & "      , CASE WHEN (FC区分=1 AND VM_企業店舗食材WK.配送部門CD=0) OR (配送FC=1 AND VM_企業店舗食材WK.配送部門CD<>0) THEN 1 ELSE 0 END AS 店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "      , VM_企業店舗食材WK.ロス管理対象区分 "
	xSql = xSql & "      , VM_企業店舗食材WK.新半製品開始日 "
	xSql = xSql & "      , VM_企業店舗食材WK.取扱終了日_在庫 "
	xSql = xSql & "   FROM (SELECT M_店舗.企業CD "
	xSql = xSql & "              , M_企業.企業名称 "
	xSql = xSql & "              , M_店舗.店舗CD "
	xSql = xSql & "              , M_店舗.店舗名称 "
	xSql = xSql & "              , M_店舗.業態CD "
	xSql = xSql & "              , M_店舗.FC区分 "
	xSql = xSql & "              , M_店舗.FAX番号 "
	xSql = xSql & "              , M_企業食材.企業食材CD "
	xSql = xSql & "              , M_企業食材.企業食材名称 "
	xSql = xSql & "              , M_企業食材.企業食材ｶﾅ名称 "
	xSql = xSql & "              , M_企業食材.半製品区分 "
	xSql = xSql & "              , IsNull(M_食材店舗単価.新仕入先開始日, IsNull(M_食材地区単価.新仕入先開始日, M_企業食材.新仕入先開始日)) AS 新仕入先開始日 "
	xSql = xSql & "              , IsNull(M_食材店舗単価.旧食材ID, IsNull(M_食材地区単価.旧食材ID, M_企業食材.旧食材ID)) AS 旧食材ID "
	xSql = xSql & "              , IsNull(M_食材店舗単価.新食材ID, IsNull(M_食材地区単価.新食材ID, M_企業食材.新食材ID)) AS 新食材ID "
	xSql = xSql & "              , M_企業食材.大分類CD "
	xSql = xSql & "              , M_企業食材.中分類CD "
	xSql = xSql & "              , M_企業食材.配送区分 "
	xSql = xSql & "              , CASE WHEN M_企業食材.配送区分=1 THEN IsNull(M_配送店舗設定.配送部門CD,0) ELSE M_企業食材.配送部門CD END 配送部門CD "
	xSql = xSql & "              , M_企業食材.調理単位CD "
	xSql = xSql & "              , M_企業食材.廃棄率 "
	xSql = xSql & "              , M_企業食材.仕入区分 "
	xSql = xSql & "              , M_企業食材.経費区分 "
	xSql = xSql & "              , M_企業食材.棚番CD "
	xSql = xSql & "              , M_企業食材.本部在庫単位 "
	xSql = xSql & "              , M_企業食材.本部発注単位 "
	xSql = xSql & "              , M_企業食材.本部入数 "
	xSql = xSql & "              , M_企業食材.振替単価 "
	xSql = xSql & "              , M_企業食材.振替単価適用区分 "
	xSql = xSql & "              , M_企業食材.新振替単価 "
	xSql = xSql & "              , M_企業食材.新振替単価適用区分 "
	xSql = xSql & "              , M_企業食材.新振替単価開始日 "
	xSql = xSql & "              , M_企業食材.半製品原価 "
	xSql = xSql & "              , M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "              , M_企業食材.調理倍率 "
	xSql = xSql & "              , M_企業食材.ロス管理対象区分 "
	xSql = xSql & "              , M_企業食材.新半製品開始日 "
	xSql = xSql & "              , M_企業食材.更新日付 "
	xSql = xSql & "              , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_業態別食材終了日設定.取扱終了日_発注仕入", "'9999/99/99'") & " 取扱終了日_発注仕入 "
	xSql = xSql & "              , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_在庫", "M_業態別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " 取扱終了日_在庫 "
	xSql = xSql & "           FROM M_企業 WITH (NOLOCK)"
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗 WITH (NOLOCK)"
	xSql = xSql & "             ON M_企業.企業CD = M_店舗.企業CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_配送店舗設定 WITH (NOLOCK)"
	xSql = xSql & "             ON M_企業.企業CD = M_配送店舗設定.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD = M_配送店舗設定.店舗CD "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_企業食材 WITH (NOLOCK)"
	xSql = xSql & "             ON M_企業.企業CD = M_企業食材.企業CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_食材地区単価 WITH (NOLOCK)"
	xSql = xSql & "             ON M_企業.企業CD = M_食材地区単価.企業CD "
	xSql = xSql & "            AND M_店舗.地区CD = M_食材地区単価.地区CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD = M_食材地区単価.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_食材店舗単価 WITH (NOLOCK)"
	xSql = xSql & "             ON M_企業.企業CD=M_食材店舗単価.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD=M_食材店舗単価.店舗CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD=M_食材店舗単価.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_店舗別食材終了日設定 WITH (NOLOCK)"
	xSql = xSql & "             ON M_企業.企業CD = M_店舗別食材終了日設定.企業CD "
	xSql = xSql & "            AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD "
	xSql = xSql & "            AND M_企業食材.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_業態別食材終了日設定 WITH (NOLOCK)"
	xSql = xSql & "             ON M_業態別食材終了日設定.企業CD = M_店舗.企業CD "
	xSql = xSql & "            AND M_業態別食材終了日設定.業態CD = M_店舗.業態CD "
	xSql = xSql & "            AND M_業態別食材終了日設定.企業食材CD = M_企業食材.企業食材CD "
	xSql = xSql & "        ) AS VM_企業店舗食材WK "
	xSql = xSql & "   LEFT JOIN  "
	xSql = xSql & "        (SELECT M_業者企業食材.* "
	xSql = xSql & "              , M_店舗仕入先選択.店舗CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
	xSql = xSql & "           FROM M_業者企業食材 WITH (NOLOCK)"
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 WITH (NOLOCK)"
	xSql = xSql & "             ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "            AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        ) M_業者企業食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = M_業者企業食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.旧食材ID  = M_業者企業食材.食材ID "
	xSql = xSql & "    AND CASE WHEN VM_企業店舗食材WK.配送部門CD <> 0 "
	xSql = xSql & "             THEN VM_企業店舗食材WK.配送部門CD "
	xSql = xSql & "             ELSE VM_企業店舗食材WK.店舗CD "
	xSql = xSql & "         END = M_業者企業食材.店舗CD "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT M_業者企業食材.* "
	xSql = xSql & "              , M_店舗仕入先選択.店舗CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , IsNull(M_店舗仕入先選択.取引終了日, '9999/99/99') AS 取引終了日 "
	xSql = xSql & "           FROM M_業者企業食材 WITH (NOLOCK)"
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 WITH (NOLOCK)"
	xSql = xSql & "             ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD  "
	xSql = xSql & "            AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "        ) 新M_業者企業食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = 新M_業者企業食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.新食材ID = 新M_業者企業食材.食材ID "
	xSql = xSql & "    AND CASE WHEN VM_企業店舗食材WK.配送部門CD <> 0 "
	xSql = xSql & "             THEN VM_企業店舗食材WK.配送部門CD "
	xSql = xSql & "             ELSE VM_企業店舗食材WK.店舗CD "
	xSql = xSql & "         END = 新M_業者企業食材.店舗CD "
	xSql = xSql & "    AND IsNull(VM_企業店舗食材WK.新食材ID, 0) <> 0 "
	xSql = xSql & "   LEFT JOIN  "
	xSql = xSql & "        (SELECT 企業CD,店舗CD,FC区分 配送FC FROM M_店舗 WITH (NOLOCK) WHERE 店舗区分=2) WK_配送 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = WK_配送.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.配送部門CD = WK_配送.店舗CD "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=0) WK_業態食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = WK_業態食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.業態CD = WK_業態食材.KeyCD "
	xSql = xSql & "    AND VM_企業店舗食材WK.企業食材CD = WK_業態食材.企業食材CD "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=1) WK_店舗食材 "
	xSql = xSql & "     ON VM_企業店舗食材WK.企業CD = WK_店舗食材.企業CD "
	xSql = xSql & "    AND VM_企業店舗食材WK.店舗CD = WK_店舗食材.KeyCD "
	xSql = xSql & "    AND VM_企業店舗食材WK.企業食材CD = WK_店舗食材.企業食材CD "
	xSql = xSql & "  WHERE (   (VM_企業店舗食材WK.半製品区分=0 AND NOT(M_業者企業食材.業者CD IS NULL AND 新M_業者企業食材.業者CD IS NULL))  "
	xSql = xSql & "         OR VM_企業店舗食材WK.半製品区分=1 "
	xSql = xSql & "        ) "
	xSql = xSql & "    AND WK_業態食材.企業食材CD IS NULL "
	xSql = xSql & "    AND WK_店舗食材.企業食材CD IS NULL "
	
	'生成SQLを返却
	cfGetTenpoShiyoSyokuzaiSqlSubQuery = xSql
	
End Function

Function cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Default()
'************************************************************************
'*  関数名      : Function cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Default()
'*  機能概要    : 店舗使用食材一覧のサブクエリを生成(通常)
'*  引数        : 
'*  戻り値      : SQL文字列
'*  備考        : VM_店舗使用食材一覧を共通関数化（VIEWのまま）
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************
	Dim xSql

	xSql = ""
	xSql = xSql & " SELECT WK_企業店舗食材.企業CD "
	xSql = xSql & "      , M_企業.企業名称 "
	xSql = xSql & "      , WK_企業店舗食材.店舗CD "
	xSql = xSql & "      , M_店舗.店舗名称 "
	xSql = xSql & "      , M_店舗.業態CD "
	xSql = xSql & "      , M_店舗.FC区分 "
	xSql = xSql & "      , M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "      , M_店舗.FAX番号 "
	xSql = xSql & "      , WK_企業店舗食材.開始日 "
	xSql = xSql & "      , WK_企業店舗食材.終了日 "
	xSql = xSql & "      , WK_企業店舗食材.食材ID "
	xSql = xSql & "      , WK_企業店舗食材.仕入先CD "
	xSql = xSql & "      , WK_企業店舗食材.自動検品区分 "
	xSql = xSql & "      , M_業者企業食材.取扱開始日 "
	xSql = xSql & "      , " & cfGetMinVarchar2("WK_企業店舗食材.取扱終了日", "M_業者企業食材.取扱終了日", "'9999/99/99'") & " AS 取扱終了日 "
	xSql = xSql & "      , WK_企業店舗食材.取扱終了日_在庫 "
	xSql = xSql & "      , WK_企業店舗食材.配送区分 "
	xSql = xSql & "      , CASE WHEN WK_企業店舗食材.配送部門CD = WK_企業店舗食材.店舗CD THEN 0 ELSE WK_企業店舗食材.配送部門CD END AS 配送部門CD "
	xSql = xSql & "      , M_企業食材.調理単位CD "
	xSql = xSql & "      , M_企業食材.調理倍率 "
	xSql = xSql & "      , M_企業食材.企業食材CD "
	xSql = xSql & "      , M_企業食材.企業食材名称 "
	xSql = xSql & "      , M_企業食材.企業食材ｶﾅ名称 "
	xSql = xSql & "      , M_企業食材.半製品区分 "
	xSql = xSql & "      , M_企業食材.大分類CD "
	xSql = xSql & "      , M_企業食材.中分類CD "
	xSql = xSql & "      , M_企業食材.本部入数 "
	xSql = xSql & "      , M_企業食材.本部在庫単位 "
	xSql = xSql & "      , M_企業食材.本部発注単位 "
	xSql = xSql & "      , M_企業食材.新振替単価開始日 "
	xSql = xSql & "      , M_企業食材.振替単価 "
	xSql = xSql & "      , M_企業食材.振替単価適用区分 "
	xSql = xSql & "      , M_企業食材.新振替単価 "
	xSql = xSql & "      , M_企業食材.新振替単価適用区分 "
	xSql = xSql & "      , M_企業食材.新半製品開始日 "
	xSql = xSql & "      , M_企業食材.半製品原価 "
	xSql = xSql & "      , M_企業食材.新半製品原価 "
	xSql = xSql & "      , M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , M_企業食材.ロス管理対象区分 "
	xSql = xSql & "      , M_業者企業食材.業者食材CD "
	xSql = xSql & "      , M_業者企業食材.業者食材名称 "
	xSql = xSql & "      , M_業者企業食材.業者食材ｶﾅ名称 "
	xSql = xSql & "      , M_業者企業食材.規格 "
	xSql = xSql & "      , M_業者企業食材.規格ｶﾅ名称 "
	xSql = xSql & "      , M_業者企業食材.本部旧売価 "
	xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
	xSql = xSql & "             THEN CASE M_業者企業食材.店舗旧単価適用区分 "
	xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
	xSql = xSql & "                              ELSE M_業者企業食材.店舗旧売価 "
	xSql = xSql & "                   END  "
	xSql = xSql & "             ELSE M_業者企業食材.本部旧売価 "
	xSql = xSql & "         END AS 店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.店舗旧単価適用区分 "
	xSql = xSql & "      , M_業者企業食材.店舗旧売価 元店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.新単価開始日 "
	xSql = xSql & "      , M_業者企業食材.本部新売価 "
	xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
	xSql = xSql & "             THEN CASE M_業者企業食材.店舗新単価適用区分  "
	xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
	xSql = xSql & "                              ELSE M_業者企業食材.店舗新売価 "
	xSql = xSql & "                   END  "
	xSql = xSql & "             ELSE M_業者企業食材.本部新売価 "
	xSql = xSql & "         END AS 店舗新売価 "
	xSql = xSql & "      , M_業者企業食材.店舗新単価適用区分 "
	xSql = xSql & "      , M_業者企業食材.店舗新売価 元店舗新売価 "
	xSql = xSql & "      , M_業者企業食材.前回本部旧売価 "
	xSql = xSql & "      , M_業者企業食材.前回本部新売価 "
	xSql = xSql & "      , M_業者企業食材.前回店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.前回店舗新売価 "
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
	xSql = xSql & "      , M_業者企業食材.単価単位 "
	xSql = xSql & "      , M_業者企業食材.発注入数 "
	xSql = xSql & "      , M_業者企業食材.発注単位 "
	xSql = xSql & "      , M_業者企業食材.消費税区分 "
	xSql = xSql & "      , M_業者企業食材.発注区分 "
	xSql = xSql & "      , M_業者企業食材.諸口区分 "
	xSql = xSql & "      , M_業者企業食材.相場品区分 "
	xSql = xSql & "      , M_業者企業食材.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END AS 店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "   FROM (SELECT WK_食材単価.企業CD "
	xSql = xSql & "              , WK_食材単価.店舗CD "
	xSql = xSql & "              , WK_食材単価.企業食材CD "
	xSql = xSql & "              , WK_食材単価.開始日 "
	xSql = xSql & "              , WK_食材単価.終了日 "
	xSql = xSql & "              , WK_食材単価.食材ID "
	xSql = xSql & "              , M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , " & cfGetMinVarchar3("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_業態別食材終了日設定.取扱終了日_発注仕入", "M_店舗仕入先選択.取引終了日", "'9999/99/99'") & " AS 取扱終了日 "
	xSql = xSql & "              , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_在庫", "M_業態別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " AS 取扱終了日_在庫 "
	xSql = xSql & "              , WK_食材単価.配送区分 "
	xSql = xSql & "              , CASE WHEN WK_食材単価.配送区分=1 THEN IsNull(M_配送店舗設定.配送部門CD, 0) ELSE WK_食材単価.配送部門CD END 配送部門CD "
	xSql = xSql & "           FROM (SELECT DISTINCT "
	xSql = xSql & "                        M_店舗.企業CD "
	xSql = xSql & "                      , M_店舗.店舗CD "
	xSql = xSql & "                      , M_店舗.業態CD "
	xSql = xSql & "                      , M_食材企業単価一覧.企業食材CD "
	xSql = xSql & "                      , M_食材企業単価一覧.配送区分 "
	xSql = xSql & "                      , M_食材企業単価一覧.配送部門CD "
	xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.開始日 "
	xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.開始日 "
	xSql = xSql & "                             ELSE M_食材企業単価一覧.開始日 "
	xSql = xSql & "                         END AS 開始日 "
	xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.終了日 "
	xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.終了日 "
	xSql = xSql & "                             ELSE M_食材企業単価一覧.終了日 "
	xSql = xSql & "                         END AS 終了日 "
	xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID "
	xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID "
	xSql = xSql & "                             ELSE M_食材企業単価一覧.食材ID "
	xSql = xSql & "                         END AS 食材ID "
	xSql = xSql & "                   FROM M_店舗 WITH (NOLOCK)"
	xSql = xSql & "                   LEFT JOIN "
	xSql = xSql & "                        M_食材企業単価一覧 WITH (NOLOCK)"
	xSql = xSql & "                     ON M_店舗.企業CD = M_食材企業単価一覧.企業CD "
	xSql = xSql & "                   LEFT JOIN "
	xSql = xSql & "                        M_食材地区単価一覧 WITH (NOLOCK)"
	xSql = xSql & "                     ON M_店舗.企業CD = M_食材地区単価一覧.企業CD "
	xSql = xSql & "                    AND M_店舗.地区CD = M_食材地区単価一覧.地区CD "
	xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材地区単価一覧.企業食材CD "
	xSql = xSql & "                   LEFT JOIN "
	xSql = xSql & "                        M_食材店舗単価一覧 WITH (NOLOCK)"
	xSql = xSql & "                     ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD "
	xSql = xSql & "                    AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD "
	xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材店舗単価一覧.企業食材CD "
	xSql = xSql & "                ) WK_食材単価 "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_配送店舗設定 WITH (NOLOCK)"
	xSql = xSql & "             ON WK_食材単価.企業CD = M_配送店舗設定.企業CD "
	xSql = xSql & "            AND WK_食材単価.店舗CD = M_配送店舗設定.店舗CD "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 WITH (NOLOCK)"
	xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "            AND CASE WHEN WK_食材単価.配送区分 = 1 AND IsNull(M_配送店舗設定.配送部門CD, 0) <> 0 THEN M_配送店舗設定.配送部門CD "
	xSql = xSql & "                     WHEN WK_食材単価.配送区分 <> 1 AND WK_食材単価.配送部門CD <> 0 THEN WK_食材単価.配送部門CD "
	xSql = xSql & "                     ELSE WK_食材単価.店舗CD "
	xSql = xSql & "                 END = M_店舗仕入先選択.店舗CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_店舗別食材終了日設定 WITH (NOLOCK)"
	xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗別食材終了日設定.企業CD "
	xSql = xSql & "            AND WK_食材単価.店舗CD = M_店舗別食材終了日設定.店舗CD "
	xSql = xSql & "            AND WK_食材単価.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_業態別食材終了日設定 WITH (NOLOCK)"
	xSql = xSql & "             ON M_業態別食材終了日設定.企業CD = WK_食材単価.企業CD "
	xSql = xSql & "            AND M_業態別食材終了日設定.業態CD = WK_食材単価.業態CD "
	xSql = xSql & "            AND M_業態別食材終了日設定.企業食材CD = WK_食材単価.企業食材CD "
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
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT 企業CD "
	xSql = xSql & "              , 店舗CD "
	xSql = xSql & "              , FC区分 配送FC "
	xSql = xSql & "           FROM M_店舗 WITH (NOLOCK)"
	xSql = xSql & "          WHERE 店舗区分=2 "
	xSql = xSql & "        ) WK_配送 "
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_配送.企業CD "
	xSql = xSql & "    AND WK_企業店舗食材.配送部門CD = WK_配送.店舗CD "
	xSql = xSql & "  INNER JOIN "
	xSql = xSql & "        M_企業 WITH (NOLOCK)"
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業.企業CD "
	xSql = xSql & "  INNER JOIN "
	xSql = xSql & "        M_店舗 WITH (NOLOCK)"
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_店舗.企業CD "
	xSql = xSql & "    AND WK_企業店舗食材.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=0) WK_業態食材 "
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_業態食材.企業CD "
	xSql = xSql & "    AND M_店舗.業態CD = WK_業態食材.KeyCD "
	xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_業態食材.企業食材CD "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=1) WK_店舗食材 "
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_店舗食材.企業CD "
	xSql = xSql & "    AND WK_企業店舗食材.店舗CD = WK_店舗食材.KeyCD "
	xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_店舗食材.企業食材CD "
	xSql = xSql & "  WHERE WK_業態食材.企業食材CD IS NULL "
	xSql = xSql & "    AND WK_店舗食材.企業食材CD IS NULL "
	xSql = xSql & "    AND (   (M_企業食材.半製品区分 = 0 AND M_業者企業食材.食材ID Is Not Null) "
	xSql = xSql & "         OR M_企業食材.半製品区分 = 1 "
	xSql = xSql & "        ) "
	
	'生成SQLを返却
	cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Default = xSql
	
End Function


Function cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai()
'************************************************************************
'*  関数名      : Function cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai()
'*  機能概要    : 店舗使用食材一覧のサブクエリを生成(食材のみ)
'*  引数        : 
'*  戻り値      : SQL文字列
'*  備考        : VM_店舗使用食材一覧を共通関数化
'*              : 食材のみ（半製品対象外）
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************
	Dim xSql

	xSql = ""
	xSql = xSql & " SELECT WK_企業店舗食材.企業CD "
	xSql = xSql & "      , M_企業.企業名称 "
	xSql = xSql & "      , WK_企業店舗食材.店舗CD "
	xSql = xSql & "      , M_店舗.店舗名称 "
	xSql = xSql & "      , M_店舗.業態CD "
	xSql = xSql & "      , M_店舗.FC区分 "
	xSql = xSql & "      , M_店舗.FCｵｰﾅｰ企業CD "
	xSql = xSql & "      , M_店舗.FAX番号 "
	xSql = xSql & "      , WK_企業店舗食材.開始日 "
	xSql = xSql & "      , WK_企業店舗食材.終了日 "
	xSql = xSql & "      , WK_企業店舗食材.食材ID "
	xSql = xSql & "      , WK_企業店舗食材.仕入先CD "
	xSql = xSql & "      , WK_企業店舗食材.自動検品区分 "
	xSql = xSql & "      , M_業者企業食材.取扱開始日 "
	xSql = xSql & "      , " & cfGetMinVarchar2("WK_企業店舗食材.取扱終了日", "M_業者企業食材.取扱終了日", "'9999/99/99'") & " AS 取扱終了日 "
	xSql = xSql & "      , WK_企業店舗食材.取扱終了日_在庫 "
	xSql = xSql & "      , WK_企業店舗食材.配送区分 "
	xSql = xSql & "      , CASE WHEN WK_企業店舗食材.配送部門CD = WK_企業店舗食材.店舗CD THEN 0 ELSE WK_企業店舗食材.配送部門CD END AS 配送部門CD "
	xSql = xSql & "      , M_企業食材.調理単位CD "
	xSql = xSql & "      , M_企業食材.調理倍率 "
	xSql = xSql & "      , M_企業食材.企業食材CD "
	xSql = xSql & "      , M_企業食材.企業食材名称 "
	xSql = xSql & "      , M_企業食材.企業食材ｶﾅ名称 "
	xSql = xSql & "      , M_企業食材.半製品区分 "
	xSql = xSql & "      , M_企業食材.大分類CD "
	xSql = xSql & "      , M_企業食材.中分類CD "
	xSql = xSql & "      , M_企業食材.本部入数 "
	xSql = xSql & "      , M_企業食材.本部在庫単位 "
	xSql = xSql & "      , M_企業食材.本部発注単位 "
	xSql = xSql & "      , M_企業食材.新振替単価開始日 "
	xSql = xSql & "      , M_企業食材.振替単価 "
	xSql = xSql & "      , M_企業食材.振替単価適用区分 "
	xSql = xSql & "      , M_企業食材.新振替単価 "
	xSql = xSql & "      , M_企業食材.新振替単価適用区分 "
	xSql = xSql & "      , M_企業食材.新半製品開始日 "
	xSql = xSql & "      , M_企業食材.半製品原価 "
	xSql = xSql & "      , M_企業食材.新半製品原価 "
	xSql = xSql & "      , M_企業食材.本部配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , M_企業食材.ロス管理対象区分 "
	xSql = xSql & "      , M_業者企業食材.業者食材CD "
	xSql = xSql & "      , M_業者企業食材.業者食材名称 "
	xSql = xSql & "      , M_業者企業食材.業者食材ｶﾅ名称 "
	xSql = xSql & "      , M_業者企業食材.規格 "
	xSql = xSql & "      , M_業者企業食材.規格ｶﾅ名称 "
	xSql = xSql & "      , M_業者企業食材.本部旧売価 "
	xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
	xSql = xSql & "             THEN CASE M_業者企業食材.店舗旧単価適用区分 "
	xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部旧売価*(1+M_業者企業食材.店舗旧売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗旧売価+M_業者企業食材.本部旧売価 "
	xSql = xSql & "                              ELSE M_業者企業食材.店舗旧売価 "
	xSql = xSql & "                   END  "
	xSql = xSql & "             ELSE M_業者企業食材.本部旧売価 "
	xSql = xSql & "         END AS 店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.店舗旧単価適用区分 "
	xSql = xSql & "      , M_業者企業食材.店舗旧売価 元店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.新単価開始日 "
	xSql = xSql & "      , M_業者企業食材.本部新売価 "
	xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) "
	xSql = xSql & "             THEN CASE M_業者企業食材.店舗新単価適用区分  "
	xSql = xSql & "                       WHEN 0 THEN ROUND(M_業者企業食材.本部新売価*(1+M_業者企業食材.店舗新売価/100)*100,0)/100 "
	xSql = xSql & "                       WHEN 1 THEN M_業者企業食材.店舗新売価+M_業者企業食材.本部新売価 "
	xSql = xSql & "                              ELSE M_業者企業食材.店舗新売価 "
	xSql = xSql & "                   END  "
	xSql = xSql & "             ELSE M_業者企業食材.本部新売価 "
	xSql = xSql & "         END AS 店舗新売価 "
	xSql = xSql & "      , M_業者企業食材.店舗新単価適用区分 "
	xSql = xSql & "      , M_業者企業食材.店舗新売価 元店舗新売価 "
	xSql = xSql & "      , M_業者企業食材.前回本部旧売価 "
	xSql = xSql & "      , M_業者企業食材.前回本部新売価 "
	xSql = xSql & "      , M_業者企業食材.前回店舗旧売価 "
	xSql = xSql & "      , M_業者企業食材.前回店舗新売価 "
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
	xSql = xSql & "      , M_業者企業食材.単価単位 "
	xSql = xSql & "      , M_業者企業食材.発注入数 "
	xSql = xSql & "      , M_業者企業食材.発注単位 "
	xSql = xSql & "      , M_業者企業食材.消費税区分 "
	xSql = xSql & "      , M_業者企業食材.発注区分 "
	xSql = xSql & "      , M_業者企業食材.諸口区分 "
	xSql = xSql & "      , M_業者企業食材.相場品区分 "
	xSql = xSql & "      , M_業者企業食材.配送ﾊﾟﾀｰﾝCD "
	xSql = xSql & "      , CASE WHEN (M_店舗.FC区分=1 AND WK_企業店舗食材.配送部門CD=0) OR (WK_配送.配送FC=1 AND WK_企業店舗食材.配送部門CD<>0) THEN 1 ELSE 0 END AS 店舗単価適用ﾌﾗｸﾞ "
	xSql = xSql & "   FROM (SELECT WK_食材単価.企業CD "
	xSql = xSql & "              , WK_食材単価.店舗CD "
	xSql = xSql & "              , WK_食材単価.企業食材CD "
	xSql = xSql & "              , WK_食材単価.開始日 "
	xSql = xSql & "              , WK_食材単価.終了日 "
	xSql = xSql & "              , WK_食材単価.食材ID "
	xSql = xSql & "              , M_店舗仕入先選択.仕入先CD "
	xSql = xSql & "              , M_店舗仕入先選択.自動検品区分 "
	xSql = xSql & "              , " & cfGetMinVarchar3("M_店舗別食材終了日設定.取扱終了日_発注仕入", "M_業態別食材終了日設定.取扱終了日_発注仕入", "M_店舗仕入先選択.取引終了日", "'9999/99/99'") & " AS 取扱終了日 "
	xSql = xSql & "              , " & cfGetMinVarchar2("M_店舗別食材終了日設定.取扱終了日_在庫", "M_業態別食材終了日設定.取扱終了日_在庫", "'9999/99/99'") & " AS 取扱終了日_在庫 "
	xSql = xSql & "              , WK_食材単価.配送区分 "
	xSql = xSql & "              , CASE WHEN WK_食材単価.配送区分=1 THEN IsNull(M_配送店舗設定.配送部門CD, 0) ELSE WK_食材単価.配送部門CD END 配送部門CD "
	xSql = xSql & "           FROM (SELECT DISTINCT "
	xSql = xSql & "                        M_店舗.企業CD "
	xSql = xSql & "                      , M_店舗.店舗CD "
	xSql = xSql & "                      , M_店舗.業態CD "
	xSql = xSql & "                      , M_食材企業単価一覧.企業食材CD "
	xSql = xSql & "                      , M_食材企業単価一覧.配送区分 "
	xSql = xSql & "                      , M_食材企業単価一覧.配送部門CD "
	xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.開始日 "
	xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.開始日 "
	xSql = xSql & "                             ELSE M_食材企業単価一覧.開始日 "
	xSql = xSql & "                         END AS 開始日 "
	xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.終了日 "
	xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.終了日 "
	xSql = xSql & "                             ELSE M_食材企業単価一覧.終了日 "
	xSql = xSql & "                         END AS 終了日 "
	xSql = xSql & "                      , CASE WHEN M_食材店舗単価一覧.企業CD Is Not Null THEN M_食材店舗単価一覧.食材ID "
	xSql = xSql & "                             WHEN M_食材地区単価一覧.企業CD Is Not Null THEN M_食材地区単価一覧.食材ID "
	xSql = xSql & "                             ELSE M_食材企業単価一覧.食材ID "
	xSql = xSql & "                         END AS 食材ID "
	xSql = xSql & "                   FROM M_店舗 WITH (NOLOCK)"
	xSql = xSql & "                   LEFT JOIN "
	xSql = xSql & "                        M_食材企業単価一覧 WITH (NOLOCK)"
	xSql = xSql & "                     ON M_店舗.企業CD = M_食材企業単価一覧.企業CD "
	xSql = xSql & "                   LEFT JOIN "
	xSql = xSql & "                        M_食材地区単価一覧 WITH (NOLOCK)"
	xSql = xSql & "                     ON M_店舗.企業CD = M_食材地区単価一覧.企業CD "
	xSql = xSql & "                    AND M_店舗.地区CD = M_食材地区単価一覧.地区CD "
	xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材地区単価一覧.企業食材CD "
	xSql = xSql & "                   LEFT JOIN "
	xSql = xSql & "                        M_食材店舗単価一覧 WITH (NOLOCK)"
	xSql = xSql & "                     ON M_店舗.企業CD = M_食材店舗単価一覧.企業CD "
	xSql = xSql & "                    AND M_店舗.店舗CD = M_食材店舗単価一覧.店舗CD "
	xSql = xSql & "                    AND M_食材企業単価一覧.企業食材CD = M_食材店舗単価一覧.企業食材CD "
	xSql = xSql & "                ) WK_食材単価 "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_配送店舗設定 WITH (NOLOCK)"
	xSql = xSql & "             ON WK_食材単価.企業CD = M_配送店舗設定.企業CD "
	xSql = xSql & "            AND WK_食材単価.店舗CD = M_配送店舗設定.店舗CD "
	xSql = xSql & "          INNER JOIN "
	xSql = xSql & "                M_店舗仕入先選択 WITH (NOLOCK)"
	xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗仕入先選択.企業CD "
	xSql = xSql & "            AND CASE WHEN WK_食材単価.配送区分 = 1 AND IsNull(M_配送店舗設定.配送部門CD, 0) <> 0 THEN M_配送店舗設定.配送部門CD "
	xSql = xSql & "                     WHEN WK_食材単価.配送区分 <> 1 AND WK_食材単価.配送部門CD <> 0 THEN WK_食材単価.配送部門CD "
	xSql = xSql & "                     ELSE WK_食材単価.店舗CD "
	xSql = xSql & "                 END = M_店舗仕入先選択.店舗CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_店舗別食材終了日設定 WITH (NOLOCK)"
	xSql = xSql & "             ON WK_食材単価.企業CD = M_店舗別食材終了日設定.企業CD "
	xSql = xSql & "            AND WK_食材単価.店舗CD = M_店舗別食材終了日設定.店舗CD "
	xSql = xSql & "            AND WK_食材単価.企業食材CD = M_店舗別食材終了日設定.企業食材CD "
	xSql = xSql & "           LEFT JOIN "
	xSql = xSql & "                M_業態別食材終了日設定 WITH (NOLOCK)"
	xSql = xSql & "             ON M_業態別食材終了日設定.企業CD = WK_食材単価.企業CD "
	xSql = xSql & "            AND M_業態別食材終了日設定.業態CD = WK_食材単価.業態CD "
	xSql = xSql & "            AND M_業態別食材終了日設定.企業食材CD = WK_食材単価.企業食材CD "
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
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT 企業CD "
	xSql = xSql & "              , 店舗CD "
	xSql = xSql & "              , FC区分 配送FC "
	xSql = xSql & "           FROM M_店舗 WITH (NOLOCK)"
	xSql = xSql & "          WHERE 店舗区分=2 "
	xSql = xSql & "        ) WK_配送 "
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_配送.企業CD "
	xSql = xSql & "    AND WK_企業店舗食材.配送部門CD = WK_配送.店舗CD "
	xSql = xSql & "  INNER JOIN "
	xSql = xSql & "        M_企業 WITH (NOLOCK)"
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_企業.企業CD "
	xSql = xSql & "  INNER JOIN "
	xSql = xSql & "        M_店舗 WITH (NOLOCK)"
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = M_店舗.企業CD "
	xSql = xSql & "    AND WK_企業店舗食材.店舗CD = M_店舗.店舗CD "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=0) WK_業態食材 "
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_業態食材.企業CD "
	xSql = xSql & "    AND M_店舗.業態CD = WK_業態食材.KeyCD "
	xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_業態食材.企業食材CD "
	xSql = xSql & "   LEFT JOIN "
	xSql = xSql & "        (SELECT * FROM M_使用食材選択 WITH (NOLOCK) WHERE 区分=1) WK_店舗食材 "
	xSql = xSql & "     ON WK_企業店舗食材.企業CD = WK_店舗食材.企業CD "
	xSql = xSql & "    AND WK_企業店舗食材.店舗CD = WK_店舗食材.KeyCD "
	xSql = xSql & "    AND WK_企業店舗食材.企業食材CD = WK_店舗食材.企業食材CD "
	xSql = xSql & "  WHERE WK_業態食材.企業食材CD IS NULL "
	xSql = xSql & "    AND WK_店舗食材.企業食材CD IS NULL "
	xSql = xSql & "    AND M_企業食材.半製品区分 = 0 "	
	xSql = xSql & "    AND (M_企業食材.半製品区分 = 0 AND M_業者企業食材.食材ID Is Not Null) "  '-- 食材のみ
	
	'生成SQLを返却
	cfGetTenpoShiyoSyokuzaiListSqlSubQuery_Syokuzai = xSql
	
End Function

%>

<%
Function cfGetSelectedTenpoSql(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex)
'************************************************************************
'*  関数名		: Sub cfGetSelectedTenpoSql()
'*  版数		: 001
'*  機能概要	: 表示対象店舗セレクトのサブクエリを生成(廃止予定:cfGetTenpoSelectSqlSubQueryで代替)
'*  引数		: xintMode	             : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd       : ログオン企業CD
'*				: xstrLogonUserId        : ログオンユーザID
'*      　　　	: xintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrSelectedKigyoCd    : 選択企業CD
'*      　　　	: xstrSelectedTenpoIndex : 選択店舗表示順(カンマ区切り)
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: 2011/06/09 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	
	xSql = xSql & "SELECT 表示企業CD AS 企業CD"
	xSql = xSql & "     , 表示店舗CD AS 店舗CD"
	xSql = xSql & "     , 表示名称   AS 表示名称"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(xintMode)
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If CStr(xintMode) = "3" Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	Select Case CStr(xintTenpoKbn)
		Case "0" '店舗
			xSql = xSql & "   AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "   AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "   AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "   AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "   AND 表示店舗区分 = 2"
	End Select
	If CStr(xstrSelectedKigyoCd) <> "0" Then
		xSql = xSql & "   AND 表示企業CD = " & xstrSelectedKigyoCd
	End If
	If InStr("," & Trim(CStr(xstrSelectedTenpoIndex)) & ",", ",0,") = 0 Then
		xSql = xSql & "   AND 表示順 IN (" & xstrSelectedTenpoIndex & ")"
	End If
	
	'生成SQLを返却
	cfGetSelectedTenpoSql = xSql
	
End Function
%>

<%
Function cfGetSelectedTenpoExistsSql(xintMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex, xstrJoinTableName)
'************************************************************************
'*  関数名		: Sub cfGetSelectedTenpoExistsSql()
'*  版数		: 001
'*  機能概要	: 表示対象店舗セレクトの抽出EXISTS句を生成
'*  引数		: xintMode	             : 0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR
'*				: xstrLogonKigyoCd       : ログオン企業CD
'*				: xstrLogonUserId        : ログオンユーザID
'*      　　　	: xintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*      　　　	: xstrSelectedKigyoCd    : 選択企業CD
'*      　　　	: xstrSelectedTenpoIndex : 選択店舗表示順(カンマ区切り)
'*      　　　	: xstrJoinTableName      : JOIN対象テーブル名
'*  戻り値		: SQL文字列
'*  備考		: 
'*  更新履歴	: 2011/06/09 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	
	xSql = xSql & "SELECT ''"
	xSql = xSql & "  FROM " & cfGetTargetMasterTableName(xintMode) & " WK_店舗"
	xSql = xSql & " WHERE ﾛｸﾞｵﾝ企業CD = " & xstrLogonKigyoCd
	If CStr(xintMode) = "3" Then
		xSql = xSql & "   AND ﾛｸﾞｵﾝﾕｰｻﾞID = '" & xstrLogonUserId & "'"
	End If
	Select Case CStr(xintTenpoKbn)
		Case "0" '店舗
			xSql = xSql & "   AND 表示店舗区分 = 0"
		Case "1" '店舗+本部
			xSql = xSql & "   AND 表示店舗区分 IN (0, 1)"
		Case "2" '店舗+配送
			xSql = xSql & "   AND 表示店舗区分 IN (0, 2)"
		Case "3" '本部+配送
			xSql = xSql & "   AND 表示店舗区分 IN (1, 2)"
		Case "4" '配送
			xSql = xSql & "   AND 表示店舗区分 = 2"
	End Select
	If CStr(xstrSelectedKigyoCd) <> "0" Then
		xSql = xSql & "   AND 表示企業CD = " & xstrSelectedKigyoCd
	End If
	If InStr("," & Trim(CStr(xstrSelectedTenpoIndex)) & ",", ",0,") = 0 Then
		xSql = xSql & "   AND 表示順 IN (" & xstrSelectedTenpoIndex & ")"
	End If
	xSql = xSql & "   AND " & xstrJoinTableName & ".企業CD = WK_店舗.表示企業CD"
	xSql = xSql & "   AND " & xstrJoinTableName & ".店舗CD = WK_店舗.表示店舗CD"
	
	'生成SQLを返却
	cfGetSelectedTenpoExistsSql = xSql
	
End Function
%>

<%
Function cfGetJissekiDataSubQuery(xstrTableName, xstrTargetFrom, xstrTargetTo, xintFcMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex, xstrSqlWhere, xblnFlgDbAccess)
'************************************************************************
'*  関数名		: Function cfGetJissekiDataSubQuery()
'*  版数		: 001
'*  機能概要	: 指定テーブルのサブクエリを返却する
'*  引数		: xTableName             : テーブル名
'*              : xstrTargetDataFrom     : 取得開始日(YYYY/MM/DD or YYYY/MM or YYYY)
'*              : xstrTargetDataTo       : 取得終了日(YYYY/MM/DD or YYYY/MM or YYYY)
'*              : xintFcMode             : FCﾓｰﾄﾞ(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR本部)
'*              : xstrLogonKigyoCd       : ﾛｸﾞｵﾝ企業CD
'*              : xstrLogonUserId        : ﾛｸﾞｵﾝﾕｰｻﾞID
'*      　　　	: xintTenpoKbn           : 0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て
'*              : xstrSelectedKigyoCd    : 選択企業CD
'*              : xstrSelectedTenpoIndex : 選択店舗indexのCSV
'*              : xstrSqlWhere           : SQLのWHERE文(企業店舗以外で絞込みを行いたい場合ここに記載)
'*              : xblnFlgDbAccess        : DBアクセスフラグ
'*  戻値		: サブクエリSQL
'*  備考		: 
'*  更新履歴	: 2011/05/11 Ver 001 版数を001とする by 鈴木
'*              : Rev 22.11.19  V2A9-405 レスポンス向上対応 第1フェーズ with(nolock)追加対応 By 白水
'************************************************************************
	Dim xIdx
	Dim xSql
	Dim xTemp
	Dim xSubQuery
	Dim xKanriCnt
	Dim xKanriTbl()
	Dim xKigyoCnt
	Dim xKigyoTbl()
	
	cfGetJissekiDataSubQuery = ""
	
	'------------------------------------------------------
	' 『M_ﾃｰﾌﾞﾙ保存期間管理』から設定値を取得
	'------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT ﾃｰﾌﾞﾙID"
	xSql = xSql & "     , 保存区分"
	xSql = xSql & "     , 保存期間"
	xSql = xSql & "     , 削除項目区分"
	xSql = xSql & "     , 削除判断項目"
	xSql = xSql & "     , CASE WHEN IsNull(M_ﾃｰﾌﾞﾙ保存期間管理.BKﾃｰﾌﾞﾙ名, '') <> ''"
	xSql = xSql & "            THEN M_ﾃｰﾌﾞﾙ保存期間管理.BKﾃｰﾌﾞﾙ名"
	'xSql = xSql & "            ELSE 'BK' + Substring(M_ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名, 2, 100)"
	xSql = xSql & "            ELSE 'BK_' + M_ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名"
	xSql = xSql & "        END "
	xSql = xSql & "  FROM M_ﾃｰﾌﾞﾙ保存期間管理"
	xSql = xSql & " WHERE M_ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名 = '" & xstrTableName & "'"
	Select Case cfMkArraySearchData(xSql, xKanriCnt, xKanriTbl, xblnFlgDbAccess)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			cfGetJissekiDataSubQuery = xstrTableName & " WITH(NOLOCK) "
			Exit Function
	End Select
	
	'------------------------------------------------------
	' 『M_ﾃｰﾌﾞﾙ保存企業別期間管理』から設定値を取得
	'------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       WK_対象店舗.企業CD"
	xSql = xSql & "     , M_企業.決算月"
	xSql = xSql & "     , M_企業.決算日"
	xSql = xSql & "     , M_企業.年度ﾌﾗｸﾞ"
	xSql = xSql & "     , M_企業.月度ﾌﾗｸﾞ"
	xSql = xSql & "     , CASE WHEN M_ﾃｰﾌﾞﾙ保存企業別期間管理.ﾃｰﾌﾞﾙID Is Null"
	xSql = xSql & "            THEN 0 ELSE 1 END AS 企業別設定有無ﾌﾗｸﾞ"
	xSql = xSql & "     , M_ﾃｰﾌﾞﾙ保存企業別期間管理.保存区分"
	xSql = xSql & "     , M_ﾃｰﾌﾞﾙ保存企業別期間管理.保存期間"
	xSql = xSql & "  FROM (" & cfGetSelectedTenpoSql(xintFcMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex)
	xSql = xSql & "       ) WK_対象店舗"
	xSql = xSql & "  LEFT JOIN M_企業"
	xSql = xSql & "    ON WK_対象店舗.企業CD = M_企業.企業CD"
	xSql = xSql & "  LEFT JOIN M_ﾃｰﾌﾞﾙ保存企業別期間管理"
	xSql = xSql & "    ON WK_対象店舗.企業CD = M_ﾃｰﾌﾞﾙ保存企業別期間管理.企業CD"
	xSql = xSql & "   AND M_ﾃｰﾌﾞﾙ保存企業別期間管理.ﾃｰﾌﾞﾙID = " & xKanriTbl(0, 0)
	Select Case cfMkArraySearchData(xSql, xKigyoCnt, xKigyoTbl, xblnFlgDbAccess)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select
	
	'------------------------------------------------------
	' 企業別に対象テーブルの判定を行う
	'------------------------------------------------------
	Dim xFlgJissekiTbl
	Dim xFlgBukupTbl
	xFlgJissekiTbl = False
	xFlgBukupTbl = False
	For xIdx = 0 To UBound(xKigyoTbl, 2)
		Dim xSaveKbn
		Dim xSaveSpan
		If xKigyoTbl(5, xIdx) = "1" Then
			xSaveKbn  = CInt(Trim(CStr(xKigyoTbl(6, xIdx))))
			xSaveSpan = -1 * CLng(Trim(CStr(xKigyoTbl(7, xIdx))))
		Else
			xSaveKbn  = CInt(Trim(CStr(xKanriTbl(1, 0))))
			xSaveSpan = -1 * CLng(Trim(CStr(xKanriTbl(2, 0))))
		End If
		'保存区分別にテーブル判断用日付を取得
		'  バックアップ日はバッチ実行タイミングを考慮して1日ずらす
		Dim xTargetDateFrom
		Dim xTargetDateTo
		Dim xBackUpDateFrom
		Dim xBackUpDateTo
		xBackUpDateFrom = Format(DateAdd("d", -1, Left(cfSetDatetime(), 10)), "yyyy/mm/dd")
		xBackUpDateTo   = Format(DateAdd("d", 1, Left(cfSetDatetime(), 10)), "yyyy/mm/dd")
		Select Case xSaveKbn
			Case 0 '年度ごとにバックアップする場合
				'対象期間を年度に変換
				Select Case Len(xstrTargetFrom)
					Case 10	'日⇒年月⇒年度に変換
						Call csGetGetudo(xstrTargetFrom, xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xTargetDateFrom)
						Call csGetGetudo(xstrTargetTo  , xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xTargetDateTo)
						xTargetDateFrom = cfGetNendo(xTargetDateFrom, CStr(xKigyoTbl(1, xIdx)), xKigyoTbl(3, xIdx))
						xTargetDateTo   = cfGetNendo(xTargetDateTo  , CStr(xKigyoTbl(1, xIdx)), xKigyoTbl(3, xIdx))
					Case 7	'年月⇒年度に変換
						xTargetDateFrom = cfGetNendo(xstrTargetFrom, CStr(xKigyoTbl(1, xIdx)), xKigyoTbl(3, xIdx))
						xTargetDateTo   = cfGetNendo(xstrTargetTo  , CStr(xKigyoTbl(1, xIdx)), xKigyoTbl(3, xIdx))
					Case 4	'年度
						xTargetDateFrom = xstrTargetFrom
						xTargetDateTo   = xstrTargetTo
				End Select
				'バックアップ日のシフト⇒月度⇒年度に変換
				xBackUpDateFrom = Format(DateAdd("yyyy", xSaveSpan, xBackUpDateFrom), "yyyy/mm/dd")
				xBackUpDateTo   = Format(DateAdd("yyyy", xSaveSpan, xBackUpDateTo  ), "yyyy/mm/dd")
				Call csGetGetudo(xBackUpDateFrom, xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xBackUpDateFrom)
				Call csGetGetudo(xBackUpDateTo  , xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xBackUpDateTo)
				xBackUpDateFrom = cfGetNendo(xBackUpDateFrom, CStr(xKigyoTbl(1, xIdx)), xKigyoTbl(3, xIdx))
				xBackUpDateTo   = cfGetNendo(xBackUpDateTo  , CStr(xKigyoTbl(1, xIdx)), xKigyoTbl(3, xIdx))
			Case 1 '月度ごとにバックアップする場合
				'対象期間を月度に変換
				Select Case Len(xstrTargetFrom)
					Case 10	'日⇒年月に変換
						Call csGetGetudo(xstrTargetFrom, xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xTargetDateFrom)
						Call csGetGetudo(xstrTargetTo  , xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xTargetDateTo)
					Case 7	'年月
						xTargetDateFrom = xstrTargetFrom
						xTargetDateTo   = xstrTargetTo
					Case 4	'年度⇒日⇒年月に変換
						Call csChangeNendo(xstrTargetFrom, CStr(xKigyoTbl(1, xIdx)), CStr(xKigyoTbl(2, xIdx)), xKigyoTbl(3, xIdx), xKigyoTbl(4, xIdx), xTargetDateFrom, xTemp)
						Call csChangeNendo(xstrTargetTo  , CStr(xKigyoTbl(1, xIdx)), CStr(xKigyoTbl(2, xIdx)), xKigyoTbl(3, xIdx), xKigyoTbl(4, xIdx), xTemp, xTargetDateTo)
						Call csGetGetudo(xTargetDateFrom, xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xTargetDateFrom)
						Call csGetGetudo(xTargetDateTo  , xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xTargetDateTo)
				End Select
				'バックアップ年月を取得
				xBackUpDateFrom = Format(DateAdd("m", xSaveSpan, xBackUpDateFrom), "yyyy/mm/dd")
				xBackUpDateTo   = Format(DateAdd("m", xSaveSpan, xBackUpDateTo  ), "yyyy/mm/dd")
				Call csGetGetudo(xBackUpDateFrom, xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xBackUpDateFrom)
				Call csGetGetudo(xBackUpDateTo  , xKigyoTbl(2, xIdx), xKigyoTbl(4, xIdx), xBackUpDateTo)
			Case 2 '日ごとにバックアップする場合
				'対象期間を日付に変換
				Select Case Len(xstrTargetFrom)
					Case 10
						xTargetDateFrom = xstrTargetFrom
						xTargetDateTo   = xstrTargetTo
					Case 7	'年月⇒日に変換
						Call csGetGetudoDate(xstrTargetFrom, CStr(xKigyoTbl(2, xIdx)), xKigyoTbl(4, xIdx), xTargetDateFrom, xTemp)
						Call csGetGetudoDate(xstrTargetTo  , CStr(xKigyoTbl(2, xIdx)), xKigyoTbl(4, xIdx), xTemp, xTargetDateTo)
					Case 4	'年度⇒日に変換
						Call csChangeNendo(xstrTargetFrom, CStr(xKigyoTbl(1, xIdx)), CStr(xKigyoTbl(2, xIdx)), xKigyoTbl(3, xIdx), xKigyoTbl(4, xIdx), xTargetDateFrom, xTemp)
						Call csChangeNendo(xstrTargetTo  , CStr(xKigyoTbl(1, xIdx)), CStr(xKigyoTbl(2, xIdx)), xKigyoTbl(3, xIdx), xKigyoTbl(4, xIdx), xTemp, xTargetDateTo)
				End Select
				'バックアップ日を取得
				xBackUpDateFrom = Format(DateAdd("d", xSaveSpan, xBackUpDateFrom), "yyyy/mm/dd")
				xBackUpDateTo   = Format(DateAdd("d", xSaveSpan, xBackUpDateTo  ), "yyyy/mm/dd")
		End Select
		'取得した判断日付を元に、取得テーブルを判別
		xFlgJissekiTbl = ((xFlgJissekiTbl = True) Or (CStr(xTargetDateTo) > CStr(xBackUpDateFrom)))
		xFlgBukupTbl   = ((xFlgBukupTbl = True) Or (CStr(xTargetDateFrom) <= CStr(xBackUpDateTo)))
	Next
	
	'------------------------------------------------------
	' 返却SQLを生成する
	'------------------------------------------------------
	xSubQuery = ""
	If (xFlgJissekiTbl = True) Then
		xSubQuery = xSubQuery & "SELECT " & xstrTableName & ".*"
		xSubQuery = xSubQuery & "  FROM " & xstrTableName & " WITH(NOLOCK) "
		If Trim(xstrSqlWhere) = "" Then
			xSubQuery = xSubQuery & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(xintFcMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex, xstrTableName)
			xSubQuery = xSubQuery & "              )"
		Else
			xSubQuery = xSubQuery & " " & xstrSqlWhere
			xSubQuery = xSubQuery & "   AND EXISTS (" & cfGetSelectedTenpoExistsSql(xintFcMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex, xstrTableName)
			xSubQuery = xSubQuery & "              )"
		End If
	End If
	If (xFlgJissekiTbl = True) And (xFlgBukupTbl = True) Then
		xSubQuery = xSubQuery & " UNION ALL "
	End If
	If (xFlgBukupTbl = True) Then
		xSubQuery = xSubQuery & "SELECT " & xKanriTbl(5, 0) & ".*"
		xSubQuery = xSubQuery & "  FROM " & xKanriTbl(5, 0) & " WITH(NOLOCK) "
		If Trim(xstrSqlWhere) = "" Then
			xSubQuery = xSubQuery & " WHERE EXISTS (" & cfGetSelectedTenpoExistsSql(xintFcMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex, xKanriTbl(5, 0))
			xSubQuery = xSubQuery & "              )"
		Else
			xSubQuery = xSubQuery & " " & xstrSqlWhere
			xSubQuery = xSubQuery & "   AND EXISTS (" & cfGetSelectedTenpoExistsSql(xintFcMode, xstrLogonKigyoCd, xstrLogonUserId, xintTenpoKbn, xstrSelectedKigyoCd, xstrSelectedTenpoIndex, xKanriTbl(5, 0))
			xSubQuery = xSubQuery & "              )"
		End If
	End If
	
	'作成したsqlを返却(サブクエリ化してエイリアスを設定)
	cfGetJissekiDataSubQuery = "(" & xSubQuery & ") " & xstrTableName & " "
	
End Function
%>

<%
Function cfIsRegistableJissekiTable(xstrTableName, xstrTargetData, xstrKigyoCd, xblnFlgDbAccess)
'************************************************************************
'*  関数名		: Sub cfIsRegistableJissekiTable()
'*  版数		: 001
'*  機能概要	: 指定テーブルのサブクエリを返却する
'*  引数		: xTableName      : テーブル名
'*              : xstrTargetData  : 登録対象日(YYYY/MM/DD or YYYY/MM or YYYY)
'*              : xstrKigyoCd     : 企業CD
'*      　　　	: xblnFlgDbAccess : DBアクセスフラグ
'*  戻値		: 実績テーブルに登録可能な場合Trueを返却、登録不可の場合はFalseを返却
'*  備考		: 
'*  更新履歴	: 2011/05/11 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xTemp
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xintSaveKbn		'保存区分
	Dim xintSaveSpan	'保存期間
	Dim xintKessanMonth	'決算月
	Dim xintKessanDay	'決算日
	Dim xintNendoFlag	'年度ﾌﾗｸﾞ
	Dim xintGatsudoFlag	'月度ﾌﾗｸﾞ
	Dim xBackUpDate		'バックアップ日
	Dim xCompareDate	'比較日
	
	cfIsRegistableJissekiTable = False
	
	
	'------------------------------------------------------
	' ﾃｰﾌﾞﾙ保存設定値を取得
	'------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT IsNull(M_ﾃｰﾌﾞﾙ保存企業別期間管理.保存区分, M_ﾃｰﾌﾞﾙ保存期間管理.保存区分) AS 保存区分"
	xSql = xSql & "     , IsNull(M_ﾃｰﾌﾞﾙ保存企業別期間管理.保存期間, M_ﾃｰﾌﾞﾙ保存期間管理.保存期間) AS 保存期間"
	xSql = xSql & "  FROM M_ﾃｰﾌﾞﾙ保存期間管理"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾃｰﾌﾞﾙ保存企業別期間管理"
	xSql = xSql & "    ON M_ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙID = M_ﾃｰﾌﾞﾙ保存企業別期間管理.ﾃｰﾌﾞﾙID"
	xSql = xSql & "   AND M_ﾃｰﾌﾞﾙ保存企業別期間管理.企業CD = " & xstrKigyoCd
	xSql = xSql & " WHERE M_ﾃｰﾌﾞﾙ保存期間管理.ﾃｰﾌﾞﾙ名 = '" & xstrTableName & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xblnFlgDbAccess)
		Case SQL_SUCCESS
			xintSaveKbn  = CInt(Trim(CStr(xTempTbl(0, 0))))
			xintSaveSpan = -1 * CInt(Trim(CStr(xTempTbl(1, 0))))
		Case SQL_DATA_NONE
			cfIsRegistableJissekiTable = True
			Exit Function
		Case Else
			Exit Function
	End Select
	
	
	'------------------------------------------------------
	' 企業情報を取得
	'------------------------------------------------------
	xSql = ""
	xSql = xSql & "SELECT 決算月"
	xSql = xSql & "     , 決算日"
	xSql = xSql & "     , 年度ﾌﾗｸﾞ"
	xSql = xSql & "     , 月度ﾌﾗｸﾞ"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " WHERE 企業CD = " & xstrKigyoCd
	Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, xblnFlgDbAccess)
		Case SQL_SUCCESS
			xintKessanMonth = CInt(Trim(CStr(xTempTbl(0, 0))))
			xintKessanDay   = CInt(Trim(CStr(xTempTbl(1, 0))))
			xintNendoFlag   = CInt(Trim(CStr(xTempTbl(2, 0))))
			xintGatsudoFlag = CInt(Trim(CStr(xTempTbl(3, 0))))
		Case Else
			Exit Function
	End Select
	
	
	'------------------------------------------------------
	' 保存区分別にバックアップ日と比較日を取得
	'------------------------------------------------------
	Select Case xintSaveKbn
		Case 0 '年度ごとにバックアップする場合
			'対象日を年度に変換
			Select Case Len(xstrTargetData)
				Case 10	'日⇒年月⇒年度に変換
					Call csGetGetudo(xstrTargetData, xintKessanDay, xintGatsudoFlag, xCompareDate)
					xCompareDate = cfGetNendo(xCompareDate, CStr(xintKessanMonth), xintNendoFlag)
				Case 7	'年月⇒年度に変換
					xCompareDate = cfGetNendo(xstrTargetData, CStr(xintKessanMonth), xintNendoFlag)
				Case 4	'年度
					xCompareDate = xstrTargetData
			End Select
			'バックアップ日のシフト⇒月度⇒年度に変換
			xBackUpDate = Format(DateAdd("yyyy", xintSaveSpan, Left(cfSetDatetime(), 10)), "yyyy/mm/dd")
			Call csGetGetudo(xBackUpDate, xintKessanDay, xintGatsudoFlag, xBackUpDate)
			xBackUpDate = cfGetNendo(xBackUpDate, CStr(xintKessanMonth), xintNendoFlag)
			
		Case 1 '月度ごとにバックアップする場合
			'対象期間を月度に変換
			Select Case Len(xstrTargetData)
				Case 10	'日⇒年月に変換
					Call csGetGetudo(xstrTargetData, xintKessanDay, xintGatsudoFlag, xCompareDate)
				Case 7	'年月
					xCompareDate = xstrTargetData
				Case 4	'年度⇒日⇒年月に変換
					Call csChangeNendo(xstrTargetData, CStr(xintKessanMonth), CStr(xintKessanDay), xintNendoFlag, xintGatsudoFlag, xCompareDate, xTemp)
					Call csGetGetudo(xCompareDate, xintKessanDay, xintGatsudoFlag, xCompareDate)
			End Select
			'バックアップ年月を取得
			xBackUpDate = Format(DateAdd("m", xintSaveSpan, Left(cfSetDatetime(), 10)), "yyyy/mm/dd")
			Call csGetGetudo(xBackUpDate, xintKessanDay, xintGatsudoFlag, xBackUpDate)
			
		Case 2 '日ごとにバックアップする場合
			'対象期間を日付に変換
			Select Case Len(xstrTargetData)
				Case 10
					xCompareDate = xstrTargetData
				Case 7	'年月⇒日に変換
					Call csGetGetudoDate(xstrTargetData, CStr(xintKessanDay), xintGatsudoFlag, xCompareDate, xTemp)
				Case 4	'年度⇒日に変換
					Call csChangeNendo(xstrTargetData, CStr(xintKessanMonth), CStr(xintKessanDay), xintNendoFlag, xintGatsudoFlag, xCompareDate, xTemp)
			End Select
			'バックアップ日を取得
			xBackUpDate = Format(DateAdd("d", xintSaveSpan, Left(cfSetDatetime(), 10)), "yyyy/mm/dd")
	End Select
	
	
	'------------------------------------------------------
	' 結果を返却
	'------------------------------------------------------
	cfIsRegistableJissekiTable = (xBackUpDate < xCompareDate)
	
	
End Function
%>